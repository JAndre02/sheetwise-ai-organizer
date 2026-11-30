
"""Offline tests for Phase 3.

No Gemini API requests or credentials required.
"""

import json
from pathlib import Path

import pytest

from sheetwise.ai_classifier import (
    SourceNote,
    collect_notes,
    make_prompt,
    validate_response,
)
from sheetwise.excel_reader import extract_workbook


ROOT = Path(__file__).resolve().parents[1]

SAMPLE = (
    ROOT / "samples" / "sheetwise_messy_sample.xlsx"
)

FIXTURE = (
    ROOT / "samples" / "ai_demo_response.json"
)


def test_selects_only_two_notes_by_default():

    notes = collect_notes(
        extract_workbook(SAMPLE)
    )

    assert [n.source_ref for n in notes] == [
        "'Notes'!C7",
        "'Notes'!C8",
    ]

    assert "Jordan" in notes[0].text


def test_can_find_pasted_outside_table_text():

    schema = {
        "sheets": {
            "Expenses": {
                "start_row": 7,
                "last_column": "G",
            }
        }
    }

    notes = collect_notes(
        extract_workbook(SAMPLE),
        schema,
        max_notes=5,
        max_total_chars=2200,
    )

    assert "'Expenses'!I7" in [
        n.source_ref for n in notes
    ]


def test_validates_offline_fixture():

    notes = collect_notes(
        extract_workbook(SAMPLE)
    )

    result = validate_response(
        FIXTURE.read_text(encoding="utf-8"),
        notes,
    )

    assert len(result.proposals) == 2
    assert result.proposals[0].person == "Jordan"
    assert result.proposals[0].date == "2026-11-21"


def test_rejects_hallucinated_source():

    notes = [
        SourceNote(
            source_ref="'Notes'!C7",
            text="Jordan spent $75",
        )
    ]

    raw = {
        "proposals": [
            {
                "source_ref": "'Notes'!C99",
                "category": "Expenses",
                "person": "Jordan",
                "amount": 75,
                "date": None,
                "evidence_quote": "Jordan spent $75",
                "suggested_action": "fill_missing",
                "missing_information": [],
            }
        ]
    }

    with pytest.raises(
        ValueError,
        match="Unknown source",
    ):
        validate_response(
            json.dumps(raw),
            notes,
        )


def test_rejects_unquoted_evidence():

    notes = [
        SourceNote(
            source_ref="'Notes'!C7",
            text="Jordan spent $75",
        )
    ]

    raw = {
        "proposals": [
            {
                "source_ref": "'Notes'!C7",
                "category": "Expenses",
                "person": "Jordan",
                "amount": 75,
                "date": None,
                "evidence_quote": "An invented fact",
                "suggested_action": "fill_missing",
                "missing_information": [],
            }
        ]
    }

    with pytest.raises(
        ValueError,
        match="evidence quote",
    ):
        validate_response(
            json.dumps(raw),
            notes,
        )


def test_request_size_limited():

    extraction = extract_workbook(SAMPLE)

    with pytest.raises(
        ValueError,
        match="max_notes",
    ):
        collect_notes(
            extraction,
            max_notes=100,
        )

    with pytest.raises(
        ValueError,
        match="max_total_chars",
    ):
        collect_notes(
            extraction,
            max_total_chars=20000,
        )


def test_prompt_excludes_full_workbook():

    notes = collect_notes(
        extract_workbook(SAMPLE)
    )

    prompt = make_prompt(notes)

    assert "Jordan's $75" in prompt
    assert "N-009" not in prompt
    assert "Overview" not in prompt
