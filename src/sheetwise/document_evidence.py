"""Load the fictional document fixture and validate saved interpretation claims."""

from dataclasses import dataclass
from datetime import datetime
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from typing import Literal

from openpyxl import load_workbook
from pydantic import BaseModel, ConfigDict

from .document_interpreter import DocumentInterpretation, LeaveRecord
from .gemini_vision import FIXTURE_PLACEMENT, FIXTURE_WORKBOOK_SHA256, verify_fictional_letter
from .image_extractor import ExtractedImage, ImageProvenance, extract_embedded_image
from .workbook_compatibility import MAX_FILE_BYTES, inspect_workbook_compatibility


MAX_REPORT_BYTES = 1_000_000
_SUPPORTING_LETTER_LABELS = {
    "supporting_letter", "fictional_supporting_letter",
    "medical_leave_supporting_letter", "supporting_medical_leave_letter",
}


@dataclass(frozen=True)
class DocumentFixture:
    preflight: dict
    image: ExtractedImage
    record: LeaveRecord


def canonical_document_type(raw_label: str | None) -> str | None:
    """Recognize the supported vocabulary without rewriting the original label."""
    return "supporting_letter" if raw_label in _SUPPORTING_LETTER_LABELS else None


def read_fixture_workbook(path: Path) -> bytes:
    with path.open("rb") as stream:
        data = stream.read(MAX_FILE_BYTES + 1)
    if len(data) > MAX_FILE_BYTES or sha256(data).hexdigest() != FIXTURE_WORKBOOK_SHA256:
        raise ValueError("Use the unchanged bundled fictional image workbook.")
    return data


def _leave_record(data: bytes) -> LeaveRecord:
    workbook = load_workbook(BytesIO(data), read_only=True, keep_links=False)
    try:
        [row] = workbook["Leave Records"].iter_rows(min_row=2, max_row=2, min_col=1, max_col=5, values_only=True)
        identifier, name, start, end, duration = row
        if not (isinstance(identifier, str) and isinstance(name, str) and isinstance(start, datetime)
                and isinstance(end, datetime) and type(duration) is int):
            raise ValueError("The bundled fictional workbook record has an unexpected structure.")
        return LeaveRecord(name, identifier, start.date(), end.date(), duration)
    finally:
        workbook.close()


def load_document_fixture(workbook: Path, schema: Path) -> DocumentFixture:
    data = read_fixture_workbook(workbook)
    preflight = inspect_workbook_compatibility(workbook, schema)
    source = preflight["workbook"]
    if (source["extraction_status"] != "SUCCESS" or source["source_integrity"] != "UNCHANGED"
            or source["sha256_after"] != FIXTURE_WORKBOOK_SHA256):
        raise ValueError("The bundled workbook failed preflight or source verification.")
    objects = preflight["embedded_objects"]
    if objects["identifiable_embedded_image_placements"] != 2 or objects["stored_image_media_entries"] != 2:
        raise ValueError("The fictional image fixture must contain its two expected placements.")
    image = extract_embedded_image(workbook, placement_id=FIXTURE_PLACEMENT,
                                   expected_workbook_sha256=FIXTURE_WORKBOOK_SHA256)
    verify_fictional_letter(image)
    return DocumentFixture(preflight, image, _leave_record(data))


class _Coordinates(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    row: int
    column: int


class _Anchor(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    anchor_type: Literal["one_cell"]
    from_cell: _Coordinates


class _ImageClaim(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    workbook_sha256: str
    worksheet_index: int
    placement_id: str
    anchor: _Anchor
    media_id: str
    mime_type: str
    byte_size: int
    width: int
    height: int
    image_sha256: str


class _WorkbookClaim(BaseModel):
    model_config = ConfigDict(strict=True)
    sha256_before: str
    sha256_after: str
    source_integrity: Literal["UNCHANGED"]
    extraction_status: Literal["SUCCESS"]


class _PreflightClaim(BaseModel):
    workbook: _WorkbookClaim


class _SavedReport(BaseModel):
    model_config = ConfigDict(strict=True)
    response_source: Literal["LIVE_GEMINI_VISION"]
    preflight: _PreflightClaim
    designated_document: _ImageClaim
    interpretation: DocumentInterpretation


def read_interpretation_bytes(path: Path) -> bytes:
    with path.open("rb") as stream:
        return stream.read(MAX_REPORT_BYTES + 1)


def _check_report_size(data: bytes) -> None:
    if not 0 < len(data) <= MAX_REPORT_BYTES:
        raise ValueError("The interpretation JSON must be nonempty and at most 1 MB.")


def load_offline_interpretation(data: bytes) -> DocumentInterpretation:
    _check_report_size(data)
    return DocumentInterpretation.model_validate_json(data)


def load_saved_interpretation(data: bytes, provenance: ImageProvenance) -> DocumentInterpretation:
    """Accept relevant claims only. Comparison, usage, and review metadata carry no authority."""
    _check_report_size(data)
    saved = _SavedReport.model_validate_json(data)
    workbook = saved.preflight.workbook
    if (workbook.sha256_before != provenance.workbook_sha256
            or workbook.sha256_after != provenance.workbook_sha256
            or saved.designated_document.model_dump() != provenance.to_dict()):
        raise ValueError("Report provenance does not match the bundled supporting letter.")
    return saved.interpretation
