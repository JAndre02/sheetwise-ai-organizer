"""Phase 5: export human-approved, empty-cell-only Excel corrections.

No API calls. Never updates the input workbook. Accepts only values approved
by the Phase 4 UI and mapped in config/generic_schema.json.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from hashlib import sha256
from io import BytesIO
import json
import math
import re
from typing import Any
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import column_index_from_string
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.workbook.properties import CalcProperties

from .cell_updates import convert_proposed_value, is_empty_destination
from .excel_reader import extract_workbook_bytes
from .processing_policy import processing_policy
from .review_report import verify_review_report
from .validation import ValidationReport, validate_workbook
from .workbook_compatibility import inspect_workbook_compatibility_bytes
from .workbook_limits import (
    EXPORT_UNSUPPORTED_PARTS,
    MAX_PROCESSING_FILE_BYTES,
    MAX_PROCESSING_PACKAGE_BYTES,
    MAX_PROCESSING_WORKSHEET_AREA,
)


class ExportError(ValueError):
    """An approval or workbook is unsafe to export."""


@dataclass
class ExportResult:
    workbook_bytes: bytes
    input_sha256: str
    output_sha256: str
    changes: list[dict[str, Any]]
    baseline: ValidationReport
    schema_sha256: str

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


def _parse_ref(ref: Any) -> tuple[str, str, bool]:
    match = _SOURCE_RE.fullmatch(ref) if isinstance(ref, str) else None
    if match is None:
        raise ExportError(f"Invalid source or target reference: {ref!r}")
    return match.group(1).replace("''", "'"), match.group(2), bool(match.group(3))


def _guard_package(data: bytes) -> None:
    if not isinstance(data, bytes) or not data or len(data) > MAX_PROCESSING_FILE_BYTES:
        raise ExportError("An .xlsx file under 20 MB is required")
    try:
        with ZipFile(BytesIO(data)) as archive:
            if sum(x.file_size for x in archive.infolist()) > MAX_PROCESSING_PACKAGE_BYTES:
                raise ExportError("Workbook has excessive uncompressed size")
            for item in archive.namelist():
                if item.startswith(EXPORT_UNSUPPORTED_PARTS) or item == "xl/connections.xml":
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


def _same(a: Any, b: Any) -> bool:
    if isinstance(a, bool) or isinstance(b, bool):
        return type(a) is type(b) and a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isfinite(a) and math.isfinite(b) and a == b
    return type(a) is type(b) and a == b


def _schema_sha256(schema: dict[str, Any]) -> str:
    return sha256(json.dumps(schema, sort_keys=True).encode("utf-8")).hexdigest()


def export_approved_changes(
    workbook_bytes: bytes,
    review_report: dict[str, Any],
    schema: dict[str, Any],
) -> ExportResult:
    """Apply an allowlisted subset of approved changes to a new workbook in memory.

    Require compatible structure and reject stale hashes, unsupported Excel
    objects, occupied/formula/merged cells, ambiguous identities, forged
    destinations, and duplicate target writes.
    """
    _guard_package(workbook_bytes)
    try:
        schema_content = json.dumps(schema).encode("utf-8")
        preflight = inspect_workbook_compatibility_bytes(workbook_bytes, schema_content)
        policy = processing_policy(preflight)
        if policy.correction_block:
            raise ExportError(policy.correction_block)
        schema = json.loads(schema_content)
        extraction = extract_workbook_bytes(workbook_bytes)
        verified = verify_review_report(review_report, extraction, schema)
    except ExportError:
        raise
    except (ValueError, KeyError, TypeError, BadZipFile, InvalidFileException) as error:
        raise ExportError(str(error)) from error

    wb = load_workbook(BytesIO(workbook_bytes), data_only=False, keep_links=False)
    try:
        for sheet in wb.worksheets:
            if sheet.max_row * sheet.max_column > MAX_PROCESSING_WORKSHEET_AREA:
                raise ExportError("Worksheet exceeds safe export size")
        formulas_before = _formula_map(wb)
        structure_before = _structure(wb)
        seen_targets: set[str] = set()
        audit: list[dict[str, Any]] = []

        # Validate *all* edits before making any change to the in-memory workbook.
        edits: list[tuple[Any, Any, dict[str, Any]]] = []
        for match, changes in verified.approvals:
            mapping = schema["ai_matching"][match.category]
            table = schema["sheets"][match.category]
            ws = wb[match.category]
            if ws.protection.sheet:
                raise ExportError("Destination worksheet is protected")

            row = match.candidate_rows[0]
            suggestions = {suggestion.target_ref: suggestion for suggestion in match.suggestions}
            for change in changes:
                target = change.target_ref
                if target in seen_targets:
                    raise ExportError(f"Multiple approvals target the same cell: {target}")
                seen_targets.add(target)
                target_sheet, address, is_comment = _parse_ref(target)
                if is_comment or target_sheet != match.category:
                    raise ExportError("Destination must be a mapped cell in its category")
                field_name = suggestions[target].field_name
                column = mapping.get("field_columns", {}).get(field_name)
                if not column or address != f"{column}{row}":
                    raise ExportError(f"Target is not allowed by field mapping: {target}")
                if column_index_from_string(column) > column_index_from_string(table["last_column"]):
                    raise ExportError("Destination column is outside configured table")
                field_rule = table.get("fields", {}).get(column)
                if not isinstance(field_rule, dict):
                    raise ExportError("No schema validation rule for target field")
                try:
                    value = convert_proposed_value(change.new_value, field_name, field_rule)
                except ValueError as error:
                    raise ExportError(str(error)) from error
                cell = ws[address]
                if isinstance(cell, MergedCell) or any(address in merged for merged in ws.merged_cells.ranges):
                    raise ExportError(f"Merged destination cannot be edited: {target}")
                if not is_empty_destination(cell.value, cell.data_type):
                    raise ExportError(f"Refusing to overwrite a populated cell: {target}")
                edits.append((cell, value, {
                    "match_id": match.match_id,
                    "source_ref": match.source_ref,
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
        input_sha256=extraction.sha256,
        output_sha256=sha256(content).hexdigest(),
        changes=audit,
        baseline=verified.validation,
        schema_sha256=_schema_sha256(schema),
    )


def revalidate_export(
    result: ExportResult,
    original_report: dict[str, Any],
    schema: dict[str, Any],
) -> dict[str, Any]:
    """Rerun Phase 2 rules on the output bytes, without Gemini calls.

    Findings are matched by rule + source coordinates, not their unstable F-IDs.
    """
    if original_report.get("workbook_sha256") != result.input_sha256:
        raise ExportError("Review report does not match the exported workbook's source")
    if _schema_sha256(schema) != result.schema_sha256:
        raise ExportError("Revalidation requires the schema used for export")
    if sha256(result.workbook_bytes).hexdigest() != result.output_sha256:
        raise ExportError("Exported workbook SHA-256 mismatch")

    updated = validate_workbook(extract_workbook_bytes(result.workbook_bytes), schema).to_dict()
    before = result.baseline.to_dict()["findings"]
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
