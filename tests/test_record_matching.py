"""Offline tests for Phase 4 record matching.

Gemini requests: zero.
Excel modifications: zero.
"""

from datetime import datetime
from io import BytesIO
import json
from pathlib import Path

from openpyxl import load_workbook
import pytest

from sheetwise.ai_classifier import (
    ProposalBatch,
    SourceNote,
    collect_notes,
    validate_response,
)
from sheetwise.excel_reader import extract_workbook, extract_workbook_bytes
from sheetwise.excel_writer import ExportError, export_approved_changes
from sheetwise.record_matching import (
    build_review_entry,
    match_proposals,
)
from sheetwise.validation import load_schema, validate_workbook


ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"
SCHEMA = ROOT / "config" / "generic_schema.json"
FIXTURE = ROOT / "samples" / "ai_demo_response.json"


def _run():

    extracted = extract_workbook(SAMPLE)

    data = FIXTURE.read_text(encoding="utf-8")

    notes = [
        SourceNote(
            source_ref=c.source,
            text=c.value,
        )
        for s in extracted.sheets
        for c in s.cells
        if c.source in {
            "'Notes'!C7",
            "'Notes'!C8",
        }
    ]

    batch = validate_response(data, notes)

    return match_proposals(
        extracted,
        batch,
        json.loads(
            SCHEMA.read_text(encoding="utf-8")
        ),
    )


def _custom_proposal(person, amount):

    return ProposalBatch.model_validate({
        "proposals": [{
            "source_ref": "'Notes'!C7",
            "category": "Expenses",
            "person": person,
            "amount": amount,
            "date": None,
            "evidence_quote": "Jordan",
            "suggested_action": "fill_missing",
            "missing_information": [],
        }]
    })


def test_jordan_matches_existing_row():

    jordan = _run()[0]

    assert jordan.status == "REVIEW_IDENTITY"
    assert jordan.candidate_rows == [8]
    assert jordan.matched_person == "Jordan Lee"

    fills = [
        s for s in jordan.suggestions
        if s.action == "FILL_EMPTY"
    ]

    assert [
        (s.target_ref, s.proposed_value)
        for s in fills
    ] == [
        ("'Expenses'!E8", "2026-11-21")
    ]


def test_jordan_existing_amount_not_overwritten():

    jordan = _run()[0]

    assert any(
        s.action == "ALREADY_PRESENT"
        and s.target_ref == "'Expenses'!D8"
        for s in jordan.suggestions
    )

    assert any(
        "Record ID" in field
        for field in jordan.unresolved_fields
    )


def test_taylor_missing_amount():

    taylor = _run()[1]

    assert taylor.status == "REVIEW_IDENTITY"
    assert taylor.candidate_rows == [9]

    fills = [
        s for s in taylor.suggestions
        if s.action == "FILL_EMPTY"
    ]

    assert [
        (s.target_ref, s.proposed_value)
        for s in fills
    ] == [
        ("'Expenses'!D9", 90.0)
    ]

    assert taylor.unresolved_fields == []


def test_conflicting_amount_is_not_a_fill():

    extracted = extract_workbook(SAMPLE)
    schema = json.loads(SCHEMA.read_text())

    result = match_proposals(
        extracted,
        _custom_proposal("Jordan Lee", 99),
        schema,
    )[0]

    assert result.status == "EXACT"
    assert result.suggestions[0].action == "CONFLICT"


def test_unknown_person_cannot_be_matched():

    extracted = extract_workbook(SAMPLE)
    schema = json.loads(SCHEMA.read_text())

    result = match_proposals(
        extracted,
        _custom_proposal("Unknown Person", 99),
        schema,
    )[0]

    assert result.status == "NO_MATCH"
    assert result.suggestions == []


def test_ambiguous_name_does_not_select_row():

    extracted = extract_workbook(SAMPLE)
    schema = json.loads(SCHEMA.read_text())

    from sheetwise.excel_reader import ExtractedCell

    sheet = next(
        s for s in extracted.sheets
        if s.name == "Expenses"
    )

    sheet.cells.append(
        ExtractedCell(
            source="'Expenses'!B15",
            coordinate="B15",
            row=15,
            column=2,
            kind="text",
            value="Jordan Smith",
            excel_data_type="s",
            number_format="General",
        )
    )

    result = match_proposals(
        extracted,
        _custom_proposal("Jordan", 75),
        schema,
    )[0]

    assert result.status == "AMBIGUOUS"
    assert result.suggestions == []


def test_approval_requires_identity_confirmation():

    jordan = _run()[0]

    with pytest.raises(ValueError, match="Confirm"):
        build_review_entry(
            jordan,
            "APPROVE",
        )

    approved = build_review_entry(
        jordan,
        "APPROVE",
        identity_confirmed=True,
    )

    assert approved["decision"] == "APPROVED"

    assert approved["approved_changes"] == [{
        "target_ref": "'Expenses'!E8",
        "new_value": "2026-11-21",
        "source_ref": "'Notes'!C7",
    }]


def test_conflicts_cannot_be_approved():

    extracted = extract_workbook(SAMPLE)
    schema = json.loads(SCHEMA.read_text())

    result = match_proposals(
        extracted,
        _custom_proposal("Jordan Lee", 99),
        schema,
    )[0]

    with pytest.raises(ValueError, match="Conflicting"):
        build_review_entry(
            result,
            "APPROVE",
        )

    rejected = build_review_entry(
        result,
        "REJECT",
    )

    assert rejected["approved_changes"] == []


def _review_workbook(book, *, person="Jordan", amount=75):
    stream = BytesIO()
    book.save(stream)
    book.close()
    source = stream.getvalue()
    extraction = extract_workbook_bytes(source)
    schema = load_schema(SCHEMA)
    raw = json.loads(FIXTURE.read_text(encoding="utf-8"))
    proposal = raw["proposals"][0]
    proposal.update(person=person, amount=amount)
    batch = validate_response(json.dumps({"proposals": [proposal]}), collect_notes(extraction, schema))
    match, = match_proposals(extraction, batch, schema)
    report = {
        "workbook_sha256": extraction.sha256,
        "validation_report": validate_workbook(extraction, schema).to_dict(),
        "match_results": [match.to_dict()],
        "review_decisions": [],
    }
    return source, schema, match, report


@pytest.mark.parametrize(
    ("person", "status", "confirm"),
    [(" Jordan  Lee ", "EXACT", False), ("Jordan", "REVIEW_IDENTITY", True)],
)
def test_padded_workbook_names_match_and_export(person, status, confirm):
    book = load_workbook(SAMPLE)
    book["Expenses"]["B8"] = " Jordan Lee "
    source, schema, match, report = _review_workbook(book, person=person)
    assert match.matched_person == "Jordan Lee"
    assert match.candidate_rows == [8]
    assert match.status == status
    decision = build_review_entry(match, "APPROVE", identity_confirmed=confirm)
    report["review_decisions"] = [decision]
    result = export_approved_changes(source, report, schema)
    assert [change["target_ref"] for change in result.changes] == ["'Expenses'!E8"]


def test_single_token_candidate_does_not_override_another_first_name_match():
    book = load_workbook(SAMPLE)
    book["Expenses"]["B15"] = "Jordan"
    _, _, match, _ = _review_workbook(book)
    assert match.status == "AMBIGUOUS"
    assert match.candidate_rows == [8, 15]
    with pytest.raises(ValueError, match="No unique workbook record"):
        build_review_entry(match, "APPROVE", identity_confirmed=True)


@pytest.mark.parametrize(
    "value", ["   ", datetime(2026, 11, 22), "=DATE(2026,11,22)"],
    ids=["whitespace", "populated", "formula"],
)
def test_occupied_destination_is_never_approvable(value):
    book = load_workbook(SAMPLE)
    book["Expenses"]["E8"] = value
    source, schema, match, report = _review_workbook(book)
    date_suggestion = next(s for s in match.suggestions if s.target_ref == "'Expenses'!E8")
    assert date_suggestion.action == "CONFLICT"
    if value == "   ":
        assert any(
            finding["rule_id"] == "MISSING_REQUIRED" and finding["source_refs"] == ["'Expenses'!E8"]
            for finding in report["validation_report"]["findings"]
        )

    with pytest.raises(ValueError, match="Conflicting populated cells"):
        build_review_entry(match, "APPROVE", identity_confirmed=True)

    decision = build_review_entry(match, "PENDING", identity_confirmed=True)
    decision["decision"] = "APPROVED"
    decision["approved_changes"] = [{
        "source_ref": match.source_ref,
        "target_ref": date_suggestion.target_ref,
        "new_value": date_suggestion.proposed_value,
    }]
    report["review_decisions"] = [decision]
    with pytest.raises(ExportError, match="Conflicting populated cells"):
        export_approved_changes(source, report, schema)


@pytest.mark.parametrize("feature", ["merged", "protected", "invalid_amount"])
def test_other_ineligible_destinations_block_approval(feature):
    book = load_workbook(SAMPLE)
    sheet = book["Expenses"]
    amount = 75
    if feature == "merged":
        sheet.merge_cells("E8:E9")
    elif feature == "protected":
        sheet.protection.sheet = True
    else:
        sheet["D8"] = None
        amount = -75

    _, _, match, _ = _review_workbook(book, amount=amount)
    assert any(s.action == "BLOCKED" for s in match.suggestions)
    with pytest.raises(ValueError, match="not eligible for export"):
        build_review_entry(match, "APPROVE", identity_confirmed=True)
