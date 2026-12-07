
"""Deterministic, read-only validation of SheetWise workbook extractions.

This module never edits Excel files or calls an LLM. Rules come from a
generic JSON schema; source references are retained for human review.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
import json
from pathlib import Path
from typing import Any

from openpyxl.utils.cell import column_index_from_string

from .excel_reader import (
    ExtractedCell,
    ExtractedSheet,
    WorkbookExtraction,
)


@dataclass
class Finding:
    id: str
    rule_id: str
    severity: str
    sheet: str
    source_refs: list[str]
    message: str
    observed: Any = None
    expected: str | None = None
    review_status: str = "PENDING"


@dataclass
class ValidationReport:
    filename: str
    sha256: str
    schema_version: str
    findings: list[Finding] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "filename": self.filename,
            "sha256": self.sha256,
            "schema_version": self.schema_version,
            "finding_count": len(self.findings),
            "findings": [asdict(item) for item in self.findings],
            "warnings": self.warnings,
        }


def load_schema(path: str | Path) -> dict[str, Any]:
    """Read a trusted, local JSON rule configuration."""
    with Path(path).open(encoding="utf-8") as file:
        schema = json.load(file)

    if not isinstance(schema, dict) or not isinstance(
        schema.get("sheets"), dict
    ):
        raise ValueError("Schema must have a 'sheets' object")

    if not isinstance(schema.get("schema_version"), str):
        raise ValueError("Schema must have a string 'schema_version'")

    return schema


def is_missing(cell: ExtractedCell | None) -> bool:
    return (
        cell is None
        or cell.value is None
        or (
            isinstance(cell.value, str)
            and not cell.value.strip()
        )
    )


def _parse_date(cell: ExtractedCell | None) -> date | None:
    if is_missing(cell) or cell.kind == "formula":
        return None

    raw = cell.value

    if not isinstance(raw, str):
        return None

    try:
        return datetime.fromisoformat(raw).date()
    except ValueError:
        try:
            return date.fromisoformat(raw)
        except ValueError:
            return None


def _is_number(cell: ExtractedCell) -> bool:
    return (
        cell.kind == "number"
        and isinstance(cell.value, (int, float))
        and not isinstance(cell.value, bool)
    )


def _source(sheet: str, column: str, row: int) -> str:
    escaped = sheet.replace("'", "''")
    return f"'{escaped}'!{column}{row}"


def _table_rows(
    sheet: ExtractedSheet,
    config: dict[str, Any],
) -> list[tuple[int, dict[int, ExtractedCell]]]:

    start = int(config["start_row"])
    last_col = column_index_from_string(config["last_column"])

    rows: dict[int, dict[int, ExtractedCell]] = defaultdict(dict)

    for cell in sheet.cells:
        if cell.row >= start and cell.column <= last_col:
            rows[cell.row][cell.column] = cell

    return sorted(rows.items())


def validate_workbook(
    extraction: WorkbookExtraction,
    schema: dict[str, Any],
) -> ValidationReport:
    """Apply deterministic validation rules to extracted workbook data.

    Evaluating rules does not establish workbook-level compatibility. Callers
    presenting completed validation should first check the processing policy.
    Excel formulas are not calculated. Overview counts are independently
    computed from the extracted worksheet values.
    """

    report = ValidationReport(
        filename=extraction.filename,
        sha256=extraction.sha256,
        schema_version=schema["schema_version"],
        warnings=list(extraction.warnings),
    )

    sheet_map = {
        sheet.name: sheet for sheet in extraction.sheets
    }

    counts: dict[str, tuple[int, int]] = {}

    def add(
        rule: str,
        severity: str,
        sheet: str,
        refs: list[str],
        message: str,
        observed: Any = None,
        expected: str | None = None,
    ) -> None:

        report.findings.append(
            Finding(
                id=f"F-{len(report.findings) + 1:04d}",
                rule_id=rule,
                severity=severity,
                sheet=sheet,
                source_refs=refs,
                message=message,
                observed=observed,
                expected=expected,
            )
        )

    # ---------------------------------------------------------
    # 1. Validate structured worksheets
    # ---------------------------------------------------------

    for sheet_name, config in schema["sheets"].items():

        sheet = sheet_map.get(sheet_name)

        if sheet is None:
            report.warnings.append(
                f"Configured worksheet missing: {sheet_name}"
            )
            continue

        rows = _table_rows(sheet, config)

        key_col = column_index_from_string(
            config["unique_key"]
        )

        seen: dict[
            str,
            tuple[int, dict[int, ExtractedCell]]
        ] = {}

        id_count = 0

        for row_number, cells in rows:

            key = cells.get(key_col)

            if not is_missing(key) and key.kind != "formula":
                id_count += 1

            # ---------------------------------------------
            # Required fields and data types
            # ---------------------------------------------

            for col_letter, field_config in config["fields"].items():

                col_num = column_index_from_string(col_letter)
                cell = cells.get(col_num)

                ref = _source(
                    sheet_name,
                    col_letter,
                    row_number,
                )

                label = field_config.get(
                    "label",
                    col_letter,
                )

                if is_missing(cell):

                    if field_config.get("required", False):
                        add(
                            "MISSING_REQUIRED",
                            "ERROR",
                            sheet_name,
                            [ref],
                            f"Required field '{label}' is missing.",
                            expected="Nonempty value",
                        )

                    continue

                expected_type = field_config.get("type")
                valid = True

                if cell.kind == "formula":
                    valid = False

                elif expected_type == "number":
                    valid = _is_number(cell)

                elif expected_type == "date":
                    valid = _parse_date(cell) is not None

                elif expected_type == "text":
                    valid = cell.kind == "text"

                if not valid:
                    add(
                        "INVALID_TYPE",
                        "ERROR",
                        sheet_name,
                        [ref],
                        f"Field '{label}' is not a valid "
                        f"{expected_type} value.",
                        observed=cell.value,
                        expected=str(expected_type),
                    )
                    continue

                # Numeric constraints

                if (
                    field_config.get("positive")
                    and _is_number(cell)
                    and cell.value <= 0
                ):
                    add(
                        "NON_POSITIVE_NUMBER",
                        "ERROR",
                        sheet_name,
                        [ref],
                        f"Field '{label}' must be greater than zero.",
                        observed=cell.value,
                        expected="Positive number",
                    )

                # Dropdown / category validation

                allowed = field_config.get("allowed")

                if allowed is not None and cell.value not in allowed:
                    add(
                        "INVALID_OPTION",
                        "ERROR",
                        sheet_name,
                        [ref],
                        f"Field '{label}' is not an approved option.",
                        observed=cell.value,
                        expected=", ".join(allowed),
                    )

            # ---------------------------------------------
            # Conditional field requirements
            # ---------------------------------------------

            for conditional in config.get(
                "conditional_rules", []
            ):

                trigger_col = column_index_from_string(
                    conditional["when_column"]
                )

                trigger = cells.get(trigger_col)

                if (
                    is_missing(trigger)
                    or trigger.value != conditional["equals"]
                ):
                    continue

                for col_letter in conditional.get(
                    "required_columns", []
                ):

                    target = cells.get(
                        column_index_from_string(col_letter)
                    )

                    if is_missing(target):
                        add(
                            "CONDITIONAL_REQUIRED",
                            "ERROR",
                            sheet_name,
                            [
                                _source(
                                    sheet_name,
                                    col_letter,
                                    row_number,
                                )
                            ],
                            f"Column {col_letter} is required when "
                            f"{conditional['when_column']}="
                            f"{conditional['equals']}.",
                        )

                for col_letter in conditional.get(
                    "empty_columns", []
                ):

                    target = cells.get(
                        column_index_from_string(col_letter)
                    )

                    if not is_missing(target):
                        add(
                            "CONDITIONAL_EMPTY",
                            "WARNING",
                            sheet_name,
                            [
                                _source(
                                    sheet_name,
                                    col_letter,
                                    row_number,
                                )
                            ],
                            f"Column {col_letter} should be empty when "
                            f"{conditional['when_column']}="
                            f"{conditional['equals']}.",
                        )

            # ---------------------------------------------
            # Date comparison
            # ---------------------------------------------

            for order in config.get(
                "date_order_rules", []
            ):

                earlier = _parse_date(
                    cells.get(
                        column_index_from_string(
                            order["earlier_column"]
                        )
                    )
                )

                later = _parse_date(
                    cells.get(
                        column_index_from_string(
                            order["later_column"]
                        )
                    )
                )

                if (
                    earlier is not None
                    and later is not None
                    and later < earlier
                ):
                    add(
                        "DATE_ORDER",
                        "ERROR",
                        sheet_name,
                        [
                            _source(
                                sheet_name,
                                order["later_column"],
                                row_number,
                            ),
                            _source(
                                sheet_name,
                                order["earlier_column"],
                                row_number,
                            ),
                        ],
                        "Later date is earlier than the starting date.",
                        observed=(
                            f"{earlier.isoformat()} > "
                            f"{later.isoformat()}"
                        ),
                    )

            # ---------------------------------------------
            # Duplicate identifiers and contradictions
            # ---------------------------------------------

            if not is_missing(key) and key.kind == "text":

                id_value = str(key.value).strip()

                if id_value in seen:

                    previous_row, previous_cells = seen[id_value]

                    add(
                        "DUPLICATE_ID",
                        "ERROR",
                        sheet_name,
                        [
                            _source(
                                sheet_name,
                                config["unique_key"],
                                row_number,
                            ),
                            _source(
                                sheet_name,
                                config["unique_key"],
                                previous_row,
                            ),
                        ],
                        f"Identifier {id_value!r} is used "
                        "in multiple records.",
                        observed=id_value,
                    )

                    configured_columns = {
                        column_index_from_string(c)
                        for c in config["fields"]
                    }

                    changed_columns = []

                    for col in sorted(
                        set(previous_cells) | set(cells)
                    ):

                        if col == key_col:
                            continue

                        if col not in configured_columns:
                            continue

                        old_cell = previous_cells.get(col)
                        new_cell = cells.get(col)

                        old_value = (
                            old_cell.value if old_cell else None
                        )
                        new_value = (
                            new_cell.value if new_cell else None
                        )

                        if old_value != new_value:
                            changed_columns.append(col)

                    if changed_columns:
                        add(
                            "CONFLICTING_DUPLICATE",
                            "WARNING",
                            sheet_name,
                            [
                                key.source,
                                previous_cells[key_col].source,
                            ],
                            "Duplicate identifier has different "
                            f"values in columns {changed_columns}.",
                            observed=id_value,
                        )

                else:
                    seen[id_value] = (
                        row_number,
                        cells,
                    )

        counts[sheet_name] = (
            len(rows),
            id_count,
        )

        # ---------------------------------------------
        # Text / values outside the configured table
        # ---------------------------------------------

        last_col = column_index_from_string(
            config["last_column"]
        )

        for cell in sheet.cells:

            if (
                cell.row >= int(config["start_row"])
                and cell.column > last_col
                and not is_missing(cell)
            ):
                add(
                    "OUTSIDE_TABLE_CONTENT",
                    "INFO",
                    sheet_name,
                    [cell.source],
                    "Nonempty content appears outside "
                    "the configured data table.",
                    observed=cell.value,
                )

    # ---------------------------------------------------------
    # 2. Validate Overview worksheet
    # ---------------------------------------------------------

    overview = schema.get("overview")

    if overview:

        summary = sheet_map.get(overview["sheet"])

        if summary is None:
            report.warnings.append(
                f"Overview worksheet missing: {overview['sheet']}"
            )

        else:

            by_address = {
                (cell.row, cell.column): cell
                for cell in summary.cells
            }

            sheet_column = column_index_from_string(
                overview["sheet_column"]
            )

            reported_column = column_index_from_string(
                overview["reported_column"]
            )

            for row in range(
                int(overview["start_row"]),
                summary.max_row + 1,
            ):

                name = by_address.get(
                    (row, sheet_column)
                )

                if (
                    name is None
                    or name.value not in overview["targets"]
                ):
                    continue

                reported = by_address.get(
                    (row, reported_column)
                )

                if (
                    reported is None
                    or not _is_number(reported)
                    or int(reported.value) != reported.value
                ):

                    add(
                        "INVALID_SUMMARY",
                        "ERROR",
                        overview["sheet"],
                        [
                            _source(
                                overview["sheet"],
                                overview["reported_column"],
                                row,
                            )
                        ],
                        "Reported count must be a whole number.",
                        observed=(
                            reported.value if reported else None
                        ),
                    )

                    continue

                if name.value not in counts:

                    report.warnings.append(
                        "Cannot check summary for missing "
                        f"worksheet: {name.value}"
                    )

                    continue

                actual_rows, populated_ids = counts[name.value]

                if reported.value != populated_ids:

                    add(
                        "SUMMARY_ID_COUNT_MISMATCH",
                        "WARNING",
                        overview["sheet"],
                        [reported.source],
                        f"Reported count for '{name.value}' "
                        "differs from nonempty IDs.",
                        observed=reported.value,
                        expected=f"Counted IDs: {populated_ids}",
                    )

                if reported.value != actual_rows:

                    add(
                        "SUMMARY_ROW_COUNT_MISMATCH",
                        "WARNING",
                        overview["sheet"],
                        [reported.source],
                        f"Reported count for '{name.value}' "
                        "differs from populated data rows.",
                        observed=reported.value,
                        expected=f"Populated rows: {actual_rows}",
                    )

    return report
