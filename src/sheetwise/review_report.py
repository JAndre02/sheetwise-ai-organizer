"""Verify a saved review against the workbook and active rules."""

from dataclasses import dataclass
import json
from typing import Annotated, Any, Literal

from pydantic import BaseModel, ConfigDict, Field, JsonValue, ValidationError

from .ai_classifier import Proposal, ProposalBatch, verify_workbook_evidence
from .excel_reader import WorkbookExtraction
from .record_matching import MatchResult, build_review_entry, match_proposals
from .validation import ValidationReport, validate_workbook


_Digest = Annotated[str, Field(pattern=r"^[a-f0-9]{64}$")]
_MatchId = Annotated[str, Field(pattern=r"^M-[0-9]{3,}$")]
_SourceRef = Annotated[str, Field(min_length=1)]


class _ReviewModel(BaseModel):
    model_config = ConfigDict(strict=True, extra="forbid", allow_inf_nan=False)


class _ValidationClaim(_ReviewModel):
    filename: str
    sha256: _Digest
    schema_version: str
    finding_count: Annotated[int, Field(ge=0)]
    findings: list[dict[str, JsonValue]]
    warnings: list[str]


class _Suggestion(_ReviewModel):
    target_ref: _SourceRef
    field_name: str
    action: Literal["FILL_EMPTY", "ALREADY_PRESENT", "CONFLICT", "BLOCKED"]
    existing_value: str | int | float | bool | None
    proposed_value: str | int | float


class _MatchClaim(_ReviewModel):
    match_id: _MatchId
    source_ref: _SourceRef
    category: str
    proposed_person: str | None
    matched_person: str | None
    status: Literal["UNMAPPED", "NO_MATCH", "AMBIGUOUS", "REVIEW_IDENTITY", "EXACT"]
    candidate_rows: list[Annotated[int, Field(ge=1, le=1048576)]]
    suggestions: list[_Suggestion]
    unresolved_fields: list[str]
    warnings: list[str]
    proposal: Proposal


class ApprovedChange(_ReviewModel):
    source_ref: _SourceRef
    target_ref: _SourceRef
    new_value: str | int | float


class _Decision(_ReviewModel):
    match_id: _MatchId
    source_ref: _SourceRef
    matched_person: str | None
    decision: Literal["PENDING", "APPROVED", "REJECT", "CLARIFY"]
    identity_confirmed: bool
    approved_changes: list[ApprovedChange]
    unresolved_fields: list[str]


class _ReviewReport(_ReviewModel):
    workbook_sha256: _Digest
    validation_report: _ValidationClaim
    match_results: list[_MatchClaim]
    review_decisions: list[_Decision]
    note: str | None = None


@dataclass
class VerifiedReview:
    validation: ValidationReport
    approvals: list[tuple[MatchResult, list[ApprovedChange]]]


def _parse_report(report: object) -> _ReviewReport:
    try:
        return _ReviewReport.model_validate(report, strict=True)
    except ValidationError as error:
        issues = error.errors(include_url=False, include_input=False, include_context=False)
        if any(issue["type"] == "missing" and issue["loc"][:1] == ("match_results",)
               and issue["loc"][-1:] == ("proposal",) for issue in issues):
            raise ValueError(
                "Review report lacks the original proposal and evidence. "
                "Regenerate the review report in SheetWise."
            ) from error
        issue = issues[0]
        location = ".".join(map(str, issue["loc"])) or "root"
        raise ValueError(f"Malformed review report at {location}: {issue['msg']}") from error


def _canonical_json(value: Any) -> str:
    return json.dumps(value, sort_keys=True, allow_nan=False)


def verify_review_report(
    report: object, extraction: WorkbookExtraction, schema: dict[str, Any]
) -> VerifiedReview:
    """Rebuild record matches and validation from the exact reviewed workbook."""
    parsed = _parse_report(report)
    if parsed.workbook_sha256 != extraction.sha256:
        raise ValueError("Workbook SHA-256 mismatch; use the original reviewed file")

    baseline = parsed.validation_report
    if baseline.sha256 != extraction.sha256:
        raise ValueError("Validation report does not match the original workbook")
    if baseline.schema_version != schema.get("schema_version"):
        raise ValueError("Review report and export schema versions differ")

    validation = validate_workbook(extraction, schema)
    actual_validation = validation.to_dict()
    # An uploaded file can have a different display filename from a CLI input.
    actual_validation.pop("filename")
    if _canonical_json(baseline.model_dump(exclude={"filename"})) != _canonical_json(actual_validation):
        raise ValueError("Validation report differs from the workbook findings; regenerate the review report")

    claims = parsed.match_results
    if len({claim.match_id for claim in claims}) != len(claims):
        raise ValueError("Duplicate match ID in review report")

    batch = ProposalBatch(proposals=[claim.proposal for claim in claims])
    verify_workbook_evidence(batch, extraction)
    matches = match_proposals(extraction, batch, schema)
    for claim, match in zip(claims, matches, strict=True):
        if _canonical_json(claim.model_dump()) != _canonical_json(match.to_dict()):
            raise ValueError(f"Reported match {claim.match_id} differs from the match derived from the workbook")

    matches_by_id = {match.match_id: match for match in matches}
    decisions = parsed.review_decisions
    if len({decision.match_id for decision in decisions}) != len(decisions):
        raise ValueError("Duplicate or contradictory decisions for the same match")

    approvals = []
    for decision in decisions:
        match = matches_by_id.get(decision.match_id)
        if match is None:
            raise ValueError(f"Decision refers to an unknown match: {decision.match_id}")
        _verify_decision(decision, match)
        if decision.decision == "APPROVED":
            approvals.append((match, decision.approved_changes))

    if not approvals:
        raise ValueError("No approved changes are available for export")
    return VerifiedReview(validation=validation, approvals=approvals)


def _verify_decision(decision: _Decision, match: MatchResult) -> None:
    if (
        decision.source_ref != match.source_ref
        or decision.matched_person != match.matched_person
        or decision.unresolved_fields != match.unresolved_fields
    ):
        raise ValueError("Decision provenance does not match proposed record")

    if decision.decision != "APPROVED":
        if decision.approved_changes:
            raise ValueError("Only an approved decision may contain cell changes")
        return

    if match.status == "REVIEW_IDENTITY" and not decision.identity_confirmed:
        raise ValueError("First-name match requires confirmed identity")
    expected = build_review_entry(match, "APPROVE", identity_confirmed=decision.identity_confirmed)
    if not decision.approved_changes:
        raise ValueError("Approval contains no selected cell changes")
    allowed = {change["target_ref"]: change for change in expected["approved_changes"]}
    for change in decision.approved_changes:
        suggestion = allowed.get(change.target_ref)
        if suggestion is None:
            raise ValueError(f"Target is not allowed by field mapping and review: {change.target_ref}")
        if change.source_ref != suggestion["source_ref"]:
            raise ValueError("Change provenance does not match evidence source")
        if change.new_value != suggestion["new_value"]:
            raise ValueError("Approved value differs from the reviewed proposal")
