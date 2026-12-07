"""Validate untrusted document readings and compare them without approving changes."""

from dataclasses import dataclass
from datetime import date
import re
from typing import Annotated, Literal

from pydantic import BaseModel, ConfigDict, Field, StringConstraints, field_validator, model_validator


DocumentField = Literal["document_type", "employee_name", "employee_id", "issue_date",
                        "leave_start", "leave_end", "stated_duration_days"]
_FIELDS = ("document_type", "employee_name", "employee_id", "issue_date", "leave_start", "leave_end",
           "stated_duration_days")
_ISO_DATE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
_FieldText = Annotated[str, StringConstraints(min_length=1, max_length=120)]
_Excerpt = Annotated[str, StringConstraints(min_length=1, max_length=500)]


class DocumentInterpretation(BaseModel):
    """Model output is transcription evidence. It cannot attest to visual review."""

    model_config = ConfigDict(strict=True, extra="forbid", frozen=True)

    document_type: _FieldText | None
    employee_name: _FieldText | None
    employee_id: _FieldText | None
    issue_date: date | None
    leave_start: date | None
    leave_end: date | None
    stated_duration_days: Annotated[int, Field(gt=0)] | None
    evidence: dict[DocumentField, _Excerpt]
    missing_fields: list[DocumentField]
    unclear_fields: list[DocumentField]

    @field_validator("issue_date", "leave_start", "leave_end", mode="before")
    @classmethod
    def iso_date(cls, value):
        if isinstance(value, str):
            if _ISO_DATE.fullmatch(value) is None:
                raise ValueError("Use an ISO date in YYYY-MM-DD format.")
            return date.fromisoformat(value)
        return value

    @model_validator(mode="after")
    def consistent_evidence(self):
        available = {field for field in _FIELDS if getattr(self, field) is not None}
        missing, unclear = set(self.missing_fields), set(self.unclear_fields)
        if len(missing) != len(self.missing_fields) or len(unclear) != len(self.unclear_fields) or missing & unclear:
            raise ValueError("Missing and unclear fields must be distinct.")
        if missing | unclear != set(_FIELDS) - available:
            raise ValueError("Declare every null field as missing or unclear.")
        if set(self.evidence) != available or any(not excerpt.strip() for excerpt in self.evidence.values()):
            raise ValueError("Provide an evidence excerpt for each non-null value.")
        if any(isinstance(value, str) and not value.strip() for value in (getattr(self, field) for field in available)):
            raise ValueError("Extracted text must contain a value.")
        return self


@dataclass(frozen=True)
class LeaveRecord:
    employee_name: str | None
    employee_id: str | None
    leave_start: date | None
    leave_end: date | None
    entered_duration_days: int | None


def _json_value(value):
    return value.isoformat() if isinstance(value, date) else value


def compare_document(interpretation: DocumentInterpretation, record: LeaveRecord) -> dict:
    """Compare values while holding all document-derived findings for visual verification."""
    comparable = {
        "employee_name": record.employee_name,
        "employee_id": record.employee_id,
        "leave_start": record.leave_start,
        "leave_end": record.leave_end,
        "stated_duration_days": record.entered_duration_days,
    }
    fields = {}
    for name, workbook_value in comparable.items():
        read_value = getattr(interpretation, name)
        if read_value is None or workbook_value is None:
            state = "MISSING_INFORMATION"
        elif read_value == workbook_value:
            state = "MATCH"
        else:
            state = "CONFLICT"
        fields[name] = {
            "state": state,
            "workbook_value": _json_value(workbook_value),
            "document_value": _json_value(read_value),
            "evidence_excerpt": interpretation.evidence.get(name),
            "evidence_state": "UNVERIFIED_EVIDENCE" if read_value is not None else "MISSING_INFORMATION",
        }
    start, end = interpretation.leave_start, interpretation.leave_end
    date_span = (end - start).days + 1 if start is not None and end is not None and end >= start else None
    return {
        "fields": fields,
        "stated_duration_days": interpretation.stated_duration_days,
        "calculated_inclusive_calendar_days": date_span,
        "human_verification_required": True,
        "review_state": "PENDING_VISUAL_VERIFICATION",
        "correction_eligible": False,
    }
