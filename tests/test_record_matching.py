"""Offline tests for Phase 4 record matching.

Gemini requests: zero.
Excel modifications: zero.
"""

import json
from pathlib import Path

import pytest

from sheetwise.ai_classifier import (
    ProposalBatch,
    SourceNote,
    validate_response,
)
from sheetwise.excel_reader import extract_workbook
from sheetwise.record_matching import (
    build_review_entry,
    match_proposals,
)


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
