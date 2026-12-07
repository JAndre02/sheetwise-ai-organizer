"""Read .xlsx workbooks into traceable, JSON-compatible records.

This module does not modify or save the input workbook. It intentionally keeps
Excel extraction separate from validation rules and AI interpretation.
"""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import date, datetime, time
import hashlib
from io import BytesIO
import math
from pathlib import Path
from typing import Any
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from .workbook_limits import (
    MAX_PROCESSING_FILE_BYTES,
    MAX_PROCESSING_PACKAGE_BYTES,
    MAX_PROCESSING_WORKSHEET_AREA,
)


@dataclass
class ExtractedCell:
    """A source value, formula, or comment, with its original Excel address."""

    source: str
    coordinate: str
    row: int
    column: int
    kind: str
    value: str | int | float | bool | None
    excel_data_type: str
    number_format: str
    comment: str | None = None


@dataclass
class ExtractedSheet:
    name: str
    state: str
    max_row: int
    max_column: int
    merged_ranges: list[str] = field(default_factory=list)
    data_validation_count: int = 0
    formula_count: int = 0
    comment_count: int = 0
    cells: list[ExtractedCell] = field(default_factory=list)
    protected: bool = False


@dataclass
class WorkbookExtraction:
    filename: str
    sha256: str
    sheets: list[ExtractedSheet]
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        result = asdict(self)
        result["sheet_count"] = len(self.sheets)
        result["cell_count"] = sum(len(sheet.cells) for sheet in self.sheets)
        return result


def _safe_value(value: Any) -> str | int | float | bool | None:
    """Ensure extracted values can be represented in ordinary JSON."""
    if value is None or isinstance(value, (str, bool, int)):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else str(value)
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    return str(value)


def _kind(value: Any, excel_data_type: str) -> str:
    if excel_data_type == "f":
        return "formula"
    if excel_data_type == "e":
        return "error"
    if value is None:
        return "empty"
    if isinstance(value, (date, datetime, time)):
        return "date_or_time"
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, (float, int)):
        return "number"
    if isinstance(value, str):
        return "text"
    return "other"


def _zip_warnings(zipped: ZipFile) -> list[str]:
    """Identify Office objects that this reader does not reliably interpret."""
    members = set(zipped.namelist())
    rules = [
        ("xl/drawings/", "drawing or floating shape"),
        ("xl/media/", "embedded image or media"),
        ("xl/threadedComments/", "threaded comment"),
        ("xl/externalLinks/", "external workbook link"),
        ("xl/embeddings/", "embedded attachment"),
    ]
    warnings: list[str] = []
    for prefix, label in rules:
        if any(name.startswith(prefix) and not name.endswith("/") for name in members):
            warnings.append(
                f"Workbook contains {label} content; full extraction of this object type "
                "is not supported in this version."
            )
    return warnings


def read_workbook_bytes(
    path: str | Path, *, max_file_bytes: int = MAX_PROCESSING_FILE_BYTES,
) -> bytes:
    """Read one bounded snapshot of a local .xlsx workbook."""
    source = Path(path)
    if source.suffix.lower() != ".xlsx":
        raise ValueError("Only .xlsx workbooks are supported in the initial prototype")
    if not source.is_file():
        raise FileNotFoundError(source)
    if source.stat().st_size > max_file_bytes:
        raise ValueError("Workbook exceeds configured maximum file size")
    with source.open("rb") as stream:
        data = stream.read(max_file_bytes + 1)
    if len(data) > max_file_bytes:
        raise ValueError("Workbook exceeds configured maximum file size")
    return data


def extract_workbook(
    path: str | Path,
    *,
    max_file_bytes: int = MAX_PROCESSING_FILE_BYTES,
    max_uncompressed_bytes: int = MAX_PROCESSING_PACKAGE_BYTES,
    max_worksheet_cells: int = MAX_PROCESSING_WORKSHEET_AREA,
) -> WorkbookExtraction:
    """Extract populated cells/formulas/comments from a local synthetic .xlsx file.

    Safety bounds prevent accidentally expanding enormous spreadsheet dimensions.
    Formula expressions are extracted, but **not evaluated**. The input is never saved.

    Raises:
        FileNotFoundError: File does not exist.
        ValueError: Unsupported or excessively large workbook.
        BadZipFile / InvalidFileException: Corrupt or invalid workbook.
    """
    source = Path(path)
    return extract_workbook_bytes(
        read_workbook_bytes(source, max_file_bytes=max_file_bytes),
        filename=source.name,
        max_file_bytes=max_file_bytes,
        max_uncompressed_bytes=max_uncompressed_bytes,
        max_worksheet_cells=max_worksheet_cells,
    )


def extract_workbook_bytes(
    data: bytes,
    *,
    filename: str = "workbook.xlsx",
    max_file_bytes: int = MAX_PROCESSING_FILE_BYTES,
    max_uncompressed_bytes: int = MAX_PROCESSING_PACKAGE_BYTES,
    max_worksheet_cells: int = MAX_PROCESSING_WORKSHEET_AREA,
) -> WorkbookExtraction:
    """Extract and hash the same immutable workbook bytes."""
    if len(data) > max_file_bytes:
        raise ValueError("Workbook exceeds configured maximum file size")

    digest = hashlib.sha256(data).hexdigest()
    stream = BytesIO(data)
    with ZipFile(stream) as zipped:
        total_uncompressed = sum(info.file_size for info in zipped.infolist())
        if total_uncompressed > max_uncompressed_bytes:
            raise ValueError("Workbook exceeds uncompressed size safety limit")
        warnings = _zip_warnings(zipped)

    # Not read_only: standard comments must be inspectable. Never call save().
    workbook = load_workbook(stream, data_only=False, read_only=False, keep_links=False)
    sheets: list[ExtractedSheet] = []
    try:
        for worksheet in workbook.worksheets:
            size = worksheet.max_row * worksheet.max_column
            if size > max_worksheet_cells:
                raise ValueError(
                    f"Worksheet {worksheet.title!r} exceeds the supported inspected "
                    "cell area. No contents were silently skipped."
                )

            sheet = ExtractedSheet(
                name=worksheet.title,
                state=worksheet.sheet_state,
                max_row=worksheet.max_row,
                max_column=worksheet.max_column,
                protected=bool(worksheet.protection.sheet),
                merged_ranges=[str(r) for r in worksheet.merged_cells.ranges],
                data_validation_count=(
                    len(worksheet.data_validations.dataValidation)
                    if worksheet.data_validations is not None
                    else 0
                ),
            )
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.value is None and cell.comment is None:
                        continue
                    excel_type = cell.data_type
                    sheet.cells.append(
                        ExtractedCell(
                            source=f"'{worksheet.title.replace(chr(39), chr(39) * 2)}'!{cell.coordinate}",
                            coordinate=cell.coordinate,
                            row=cell.row,
                            column=cell.column,
                            kind=_kind(cell.value, excel_type),
                            value=_safe_value(cell.value),
                            excel_data_type=excel_type,
                            number_format=cell.number_format,
                            comment=cell.comment.text if cell.comment is not None else None,
                        )
                    )
                    if excel_type == "f":
                        sheet.formula_count += 1
                    if cell.comment is not None:
                        sheet.comment_count += 1
            sheets.append(sheet)
    finally:
        workbook.close()

    return WorkbookExtraction(
        filename=filename,
        sha256=digest,
        sheets=sheets,
        warnings=warnings,
    )
