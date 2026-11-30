"""Phase 5: export human-approved, empty-cell-only Excel corrections.

No API calls. Never updates the input workbook. Accepts only values approved
by the Phase 4 UI and mapped in config/generic_schema.json.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from hashlib import sha256
from io import BytesIO
import math
import re
from typing import Any
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import column_index_from_string
from openpyxl.workbook.properties import CalcProperties


class ExportError(ValueError):
    """An approval or workbook is unsafe to export."""


@dataclass
class ExportResult:
    workbook_bytes: bytes
    input_sha256: str
    output_sha256: str
    changes: list[dict[str, Any]]

    @property
    def applied_count(self) -> int:
        return len(self.changes)

    def audit_dict(self) -> dict[str, Any]:
        return {
            "input_sha256": self.input_sha256,
            "output_sha256": self.output_sha256,
            "applied_count": self.applied_count,
            "changes": self.changes,
            "note": "Only approved empty-cell edits applied; other findings remain pending.",
        }


_SOURCE_RE = re.compile(r"^'((?:[^']|'')+)'!([A-Z]{1,3}[1-9][0-9]*)(#comment)?$")
_UNSUPPORTED = (
    "xl/drawings/", "xl/media/", "xl/threadedComments/",
    "xl/externalLinks/", "xl/embeddings/", "xl/pivotTables/",
    "xl/slicerCaches/", "xl/slicers/", "xl/queryTables/",
    "xl/activeX/", "xl/charts/", "xl/vbaProject.bin",
)


def _parse_ref(ref: Any) -> tuple[str, str, bool]:
    match = _SOURCE_RE.fullmatch(ref) if isinstance(ref, str) else None
    if match is None:
        raise ExportError(f"Invalid source or target reference: {ref!r}")
    return match.group(1).replace("''", "'"), match.group(2), bool(match.group(3))


def _ref(sheet: str, cell: str) -> str:
    return f"'{sheet.replace(chr(39), chr(39) * 2)}'!{cell}"


def _ensure_source(wb: Any, ref: str) -> None:
    sheet_name, address, comment = _parse_ref(ref)
    if sheet_name not in wb.sheetnames:
        raise ExportError(f"Source sheet is missing: {sheet_name}")
    cell = wb[sheet_name][address]
    value = cell.comment.text if comment and cell.comment else cell.value
    if value is None or (isinstance(value, str) and not value.strip()):
        raise ExportError(f"Evidence source is empty: {ref}")


def _guard_package(data: bytes) -> None:
    if not isinstance(data, bytes) or not data or len(data) > 20_000_000:
        raise ExportError("An .xlsx file under 20 MB is required")
    try:
        with ZipFile(BytesIO(data)) as archive:
            if sum(x.file_size for x in archive.infolist()) > 100_000_000:
                raise ExportError("Workbook has excessive uncompressed size")
            for item in archive.namelist():
                if item.startswith(_UNSUPPORTED) or item == "xl/connections.xml":
                    raise ExportError(
                        f"Unsupported workbook feature ({item}); export disabled "
                        "to avoid losing embedded content"
                    )
            if "xl/workbook.xml" not in archive.namelist():
                raise ExportError("The input is not a valid .xlsx workbook")
    except BadZipFile as exc:
        raise ExportError("Invalid or corrupted .xlsx file") from exc


def _formula_map(wb: Any) -> dict[tuple[str, str], str]:
    return {
        (sheet.title, cell.coordinate): cell.value
        for sheet in wb.worksheets
        for row in sheet
        for cell in row
        if cell.data_type == "f"
    }


def _structure(wb: Any) -> list[tuple[Any, ...]]:
    return [
        (
            ws.title,
            ws.sheet_state,
            tuple(sorted(str(r) for r in ws.merged_cells.ranges)),
            len(ws.data_validations.dataValidation) if ws.data_validations else 0,
        )
        for ws in wb.worksheets
    ]


def _convert(value: Any, field: str, rule: dict[str, Any]) -> Any:
    if field == "date" and rule.get("type") == "date":
        if not isinstance(value, str):
            raise ExportError("Dates must use ISO 8601 strings (YYYY-MM-DD)")
        try:
            result = date.fromisoformat(value)
        except ValueError as exc:
            raise ExportError(f"Invalid ISO date: {value!r}") from exc
        if not 1900 <= result.year <= 9999:
            raise ExportError("Excel date is outside the supported date range")
        return result

    if field == "amount" and rule.get("type") == "number":
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ExportError("Amount must be a JSON number, not text")
        if not math.isfinite(value):
            raise ExportError("Non-finite numeric amount")
        if rule.get("positive") and value <= 0:
            raise ExportError("Amount must be positive according to the schema")
        return value

    raise ExportError(f"Unsupported export field/type: {field}")


def _same(a: Any, b: Any) -> bool:
    if isinstance(a, bool) or isinstance(b, bool):
        return type(a) is type(b) and a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isfinite(a) and math.isfinite(b) and a == b
    return type(a) is type(b) and a == b


def export_approved_changes(
    workbook_bytes: bytes,
    review_report: dict[str, Any],
    schema: dict[str, Any],
) -> ExportResult:
    """Apply an allowlisted subset of approved changes to a new workbook in memory.

    Reject stale hashes, unsupported Excel objects, occupied/formula/merged cells,
    ambiguous identities, forged destinations, and duplicate target writes.
    """
    _guard_package(workbook_bytes)
    input_hash = sha256(workbook_bytes).hexdigest()
    if review_report.get("workbook_sha256") != input_hash:
        raise ExportError("Workbook SHA-256 mismatch; use the original reviewed file")

    baseline = review_report.get("validation_report") or {}
    if baseline.get("sha256") != input_hash:
        raise ExportError("Validation report does not match the original workbook")
    if baseline.get("schema_version") != schema.get("schema_version"):
        raise ExportError("Review report and export schema versions differ")

    matches = review_report.get("match_results")
    decisions = review_report.get("review_decisions")
    if not isinstance(matches, list) or not isinstance(decisions, list):
        raise ExportError("Missing matches or human review decisions")

    match_by_id = {}
    for match in matches:
        ident = match.get("match_id") if isinstance(match, dict) else None
        if not ident or ident in match_by_id:
            raise ExportError("Duplicate or missing match ID")
        match_by_id[ident] = match

    if any(not isinstance(d, dict) for d in decisions):
        raise ExportError("Review decisions must be objects")
    approved = [d for d in decisions if d.get("decision") == "APPROVED"]
    if not approved:
        raise ExportError("No approved changes are available for export")

    wb = load_workbook(BytesIO(workbook_bytes), data_only=False, keep_links=False)
    try:
        for sheet in wb.worksheets:
            if sheet.max_row * sheet.max_column > 150_000:
                raise ExportError("Worksheet exceeds safe export size")
        formulas_before = _formula_map(wb)
        structure_before = _structure(wb)
        seen_matches: set[str] = set()
        seen_targets: set[str] = set()
        audit: list[dict[str, Any]] = []

        # Validate *all* edits before making any change to the in-memory workbook.
        edits: list[tuple[Any, Any, dict[str, Any]]] = []
        for decision in approved:
            match_id = decision.get("match_id")
            if match_id in seen_matches:
                raise ExportError(f"Repeated approval for match: {match_id}")
            seen_matches.add(match_id)
            match = match_by_id.get(match_id)
            if match is None:
                raise ExportError(f"Approval refers to an unknown match: {match_id}")
            status = match.get("status")
            if status not in ("EXACT", "REVIEW_IDENTITY"):
                raise ExportError("Cannot approve unmatched or ambiguous records")
            if status == "REVIEW_IDENTITY" and decision.get("identity_confirmed") is not True:
                raise ExportError("First-name match requires confirmed identity")
            if (
                decision.get("source_ref") != match.get("source_ref")
                or decision.get("matched_person") != match.get("matched_person")
            ):
                raise ExportError("Decision provenance does not match proposed record")

            _ensure_source(wb, match["source_ref"])
            category = match.get("category")
            mapping = schema.get("ai_matching", {}).get(category)
            table = schema.get("sheets", {}).get(category)
            if not isinstance(mapping, dict) or not isinstance(table, dict):
                raise ExportError(f"Missing approved mapping for category: {category}")
            if category not in wb.sheetnames:
                raise ExportError(f"Destination worksheet is missing: {category}")
            ws = wb[category]
            if ws.protection.sheet:
                raise ExportError("Destination worksheet is protected")

            rows = match.get("candidate_rows")
            if not isinstance(rows, list) or len(rows) != 1 or type(rows[0]) is not int:
                raise ExportError("Approved match must identify one row")
            row = rows[0]
            if row < int(table["start_row"]) or row > ws.max_row:
                raise ExportError("Target row is outside the supported data table")
            person_col = mapping.get("person_column")
            person_cell = ws[f"{person_col}{row}"]
            if person_cell.value != match.get("matched_person"):
                raise ExportError("Matched person no longer matches the workbook row")

            suggestions = match.get("suggestions", [])
            suggestions_by_ref = {s.get("target_ref"): s for s in suggestions}
            if len(suggestions_by_ref) != len(suggestions):
                raise ExportError("Duplicate suggestions in match")
            if any(s.get("action") == "CONFLICT" for s in suggestions):
                raise ExportError("Conflict in match; resolve separately before export")

            changes = decision.get("approved_changes")
            if not isinstance(changes, list) or not changes:
                raise ExportError("Approval contains no selected cell changes")
            for change in changes:
                target = change.get("target_ref")
                if target in seen_targets:
                    raise ExportError(f"Multiple approvals target the same cell: {target}")
                seen_targets.add(target)
                target_sheet, address, is_comment = _parse_ref(target)
                if is_comment or target_sheet != category:
                    raise ExportError("Destination must be a mapped cell in its category")
                suggestion = suggestions_by_ref.get(target)
                if not suggestion or suggestion.get("action") != "FILL_EMPTY":
                    raise ExportError(f"Unapproved or nonempty-cell suggestion: {target}")
                if change.get("source_ref") != match["source_ref"]:
                    raise ExportError("Change provenance does not match evidence source")
                if not _same(change.get("new_value"), suggestion.get("proposed_value")):
                    raise ExportError("Approved value differs from the reviewed proposal")

                field_name = suggestion.get("field_name")
                column = mapping.get("field_columns", {}).get(field_name)
                if not column or address != f"{column}{row}":
                    raise ExportError(f"Target is not allowed by field mapping: {target}")
                if column_index_from_string(column) > column_index_from_string(table["last_column"]):
                    raise ExportError("Destination column is outside configured table")
                field_rule = table.get("fields", {}).get(column)
                if not isinstance(field_rule, dict):
                    raise ExportError("No schema validation rule for target field")
                value = _convert(change["new_value"], field_name, field_rule)
                cell = ws[address]
                if isinstance(cell, MergedCell) or any(address in merged for merged in ws.merged_cells.ranges):
                    raise ExportError(f"Merged destination cannot be edited: {target}")
                if cell.data_type == "f" or cell.value not in (None, ""):
                    raise ExportError(f"Refusing to overwrite a populated cell: {target}")
                if suggestion.get("existing_value") not in (None, ""):
                    raise ExportError("Suggestion expected an empty destination")
                edits.append((cell, value, {
                    "match_id": match_id,
                    "source_ref": match["source_ref"],
                    "target_ref": target,
                    "field_name": field_name,
                    "old_value": None,
                    "new_value": value.isoformat() if isinstance(value, date) else value,
                }))

        for cell, value, entry in edits:
            cell.value = value
            if isinstance(value, date) and cell.number_format == "General":
                cell.number_format = "yyyy-mm-dd"
            audit.append(entry)

        # Request Excel to recalculate preserved formulas when the file opens.
        # openpyxl does not evaluate formulas or populate cached results.
        if wb.calculation is None:
            wb.calculation = CalcProperties()
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcOnSave = True

        stream = BytesIO()
        wb.save(stream)
        content = stream.getvalue()
    finally:
        wb.close()

    # Verify the saved file, not just the in-memory representation.
    checked = load_workbook(BytesIO(content), data_only=False, keep_links=False)
    try:
        if _formula_map(checked) != formulas_before or _structure(checked) != structure_before:
            raise ExportError("Workbook formulas or supported structure changed during export")
        calc = checked.calculation
        if (
            calc is None
            or calc.calcMode != "auto"
            or calc.fullCalcOnLoad is not True
            or calc.forceFullCalc is not True
            or calc.calcOnSave is not True
        ):
            raise ExportError("Formula recalculation settings were not preserved")
        for item in audit:
            sheet, address, _ = _parse_ref(item["target_ref"])
            value = checked[sheet][address].value
            if item["field_name"] == "date":
                if not isinstance(value, (date,)) or value.isoformat()[:10] != item["new_value"]:
                    raise ExportError("Exported date was not preserved as an Excel date")
            elif not _same(value, item["new_value"]):
                raise ExportError("Exported numeric value does not match approval")
    finally:
        checked.close()

    return ExportResult(
        workbook_bytes=content,
        input_sha256=input_hash,
        output_sha256=sha256(content).hexdigest(),
        changes=audit,
    )


def revalidate_export(
    result: ExportResult,
    original_report: dict[str, Any],
    schema: dict[str, Any],
) -> dict[str, Any]:
    """Rerun Phase 2 rules on a temporary output file, without Gemini calls.

    Findings are matched by rule + source coordinates, not their unstable F-IDs.
    """
    from pathlib import Path
    from tempfile import TemporaryDirectory

    from .excel_reader import extract_workbook
    from .validation import validate_workbook

    with TemporaryDirectory() as temp:
        path = Path(temp) / "sheetwise_export.xlsx"
        path.write_bytes(result.workbook_bytes)
        updated = validate_workbook(
            extract_workbook(path), schema
        ).to_dict()

    before = original_report.get("validation_report", {}).get("findings", [])
    after = updated["findings"]

    def signature(finding: dict[str, Any]) -> tuple[Any, ...]:
        return (
            finding["rule_id"],
            finding["sheet"],
            tuple(finding["source_refs"]),
        )

    prior = {signature(f): f for f in before}
    current = {signature(f): f for f in after}

    return {
        "original_finding_count": len(before),
        "remaining_finding_count": len(after),
        "resolved_findings": [prior[k] for k in sorted(prior.keys() - current.keys())],
        "new_findings": [current[k] for k in sorted(current.keys() - prior.keys())],
        "remaining_findings": after,
        "export_validation_warnings": updated.get("warnings", []),
        "status": "REQUIRES_REVIEW",
    }
