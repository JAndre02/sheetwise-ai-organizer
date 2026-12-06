"""Offline checkpoint regression for the bundled demo at baseline 276bcec."""

from contextlib import closing
from datetime import datetime
from hashlib import sha256
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
import pytest

from sheetwise.ai_classifier import collect_notes, validate_response
from sheetwise.excel_reader import extract_workbook
from sheetwise.excel_writer import export_approved_changes, revalidate_export
from sheetwise.record_matching import build_review_entry, match_proposals
from sheetwise.validation import load_schema, validate_workbook


ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"
SCHEMA = ROOT / "config" / "generic_schema.json"
PROPOSALS = ROOT / "samples" / "ai_demo_response.json"


def _cell_contents(sheet, excluded):
    return {
        cell.coordinate: (cell.value, cell.data_type)
        for row in sheet.iter_rows()
        for cell in row
        if cell.coordinate not in excluded
    }


def _finding_keys(findings):
    return {
        (finding["rule_id"], finding["sheet"], tuple(finding["source_refs"]))
        for finding in findings
    }


def _assert_corrected_workbook(original_bytes, output_bytes):
    assert output_bytes != original_bytes
    with (
        closing(load_workbook(BytesIO(original_bytes), data_only=False)) as original,
        closing(load_workbook(BytesIO(output_bytes), data_only=False)) as output,
    ):
        assert output.sheetnames == original.sheetnames == [
            "Overview", "Expenses", "Schedule Changes", "Requests", "Notes"
        ]

        expenses = output["Expenses"]
        assert expenses["E8"].data_type == "d"
        assert expenses["E8"].value == datetime(2026, 11, 21)
        assert expenses["D9"].data_type == "n"
        assert expenses["D9"].value == 90
        assert expenses["D8"].value == 75
        assert expenses["A8"].value is None

        for before in original.worksheets:
            after = output[before.title]
            assert after.sheet_state == before.sheet_state
            assert after.calculate_dimension() == before.calculate_dimension()
            assert after.merged_cells == before.merged_cells
            assert after.data_validations == before.data_validations
            assert after.freeze_panes == before.freeze_panes
            excluded = {"E8", "D9"} if before.title == "Expenses" else set()
            # Comparing both values and types preserves formula expressions.
            assert _cell_contents(after, excluded) == _cell_contents(before, excluded)

        assert output.calculation.calcMode == "auto"
        assert output.calculation.fullCalcOnLoad is True
        assert output.calculation.forceFullCalc is True
        assert output.calculation.calcOnSave is True


def test_bundled_demo_end_to_end():
    original_bytes = SAMPLE.read_bytes()
    original_hash = sha256(original_bytes).hexdigest()
    extraction = extract_workbook(SAMPLE)
    assert extraction.sha256 == original_hash

    schema = load_schema(SCHEMA)
    validation = validate_workbook(extraction, schema).to_dict()
    assert validation["sha256"] == original_hash
    assert validation["finding_count"] == 21

    notes = collect_notes(extraction, schema)
    batch = validate_response(PROPOSALS.read_text(encoding="utf-8"), notes)
    assert len(batch.proposals) == 2
    matches = match_proposals(extraction, batch, schema)
    assert len(matches) == 2
    assert {
        match.source_ref: (match.matched_person, match.candidate_rows, match.status)
        for match in matches
    } == {
        "'Notes'!C7": ("Jordan Lee", [8], "REVIEW_IDENTITY"),
        "'Notes'!C8": ("Taylor Reed", [9], "REVIEW_IDENTITY"),
    }

    for match in matches:
        with pytest.raises(ValueError, match="Confirm the first-name identity"):
            build_review_entry(match, "APPROVE")

    decisions = [
        build_review_entry(match, "APPROVE", identity_confirmed=True)
        for match in matches
    ]
    assert all(decision["decision"] == "APPROVED" for decision in decisions)
    approved_changes = [change for decision in decisions for change in decision["approved_changes"]]
    expected_changes = {
        ("'Notes'!C7", "'Expenses'!E8", "2026-11-21"),
        ("'Notes'!C8", "'Expenses'!D9", 90),
    }
    assert len(approved_changes) == 2
    assert {
        (change["source_ref"], change["target_ref"], change["new_value"])
        for change in approved_changes
    } == expected_changes

    report = {
        "workbook_sha256": extraction.sha256,
        "validation_report": validation,
        "match_results": [match.to_dict() for match in matches],
        "review_decisions": decisions,
    }
    exported = export_approved_changes(original_bytes, report, schema)
    audit = exported.audit_dict()
    assert audit["input_sha256"] == original_hash
    assert audit["output_sha256"] == sha256(exported.workbook_bytes).hexdigest()
    assert audit["applied_count"] == 2
    assert {
        (change["source_ref"], change["target_ref"], change["new_value"])
        for change in audit["changes"]
    } == expected_changes
    _assert_corrected_workbook(original_bytes, exported.workbook_bytes)

    revalidation = revalidate_export(exported, report, schema)
    assert revalidation["original_finding_count"] == 21
    assert revalidation["remaining_finding_count"] == 19
    assert len(revalidation["resolved_findings"]) == 2
    assert revalidation["new_findings"] == []

    resolved = _finding_keys(revalidation["resolved_findings"])
    assert resolved == {
        ("MISSING_REQUIRED", "Expenses", ("'Expenses'!E8",)),
        ("MISSING_REQUIRED", "Expenses", ("'Expenses'!D9",)),
    }
    remaining = _finding_keys(revalidation["remaining_findings"])
    assert remaining == _finding_keys(validation["findings"]) - resolved
    assert ("MISSING_REQUIRED", "Expenses", ("'Expenses'!A8",)) in remaining
    assert SAMPLE.read_bytes() == original_bytes
