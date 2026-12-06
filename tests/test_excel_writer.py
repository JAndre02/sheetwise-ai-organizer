"""Phase 5 tests: never call Gemini or edit the original workbook."""

import copy
from datetime import datetime
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from openpyxl import load_workbook

from sheetwise.ai_classifier import collect_notes, validate_response
from sheetwise.excel_reader import extract_workbook, extract_workbook_bytes
from sheetwise.excel_writer import (
    ExportError,
    export_approved_changes,
    revalidate_export,
)
from sheetwise.record_matching import build_review_entry, match_proposals
from sheetwise.validation import load_schema, validate_workbook


ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"


@pytest.fixture
def setup():
    content = SAMPLE.read_bytes()
    extraction = extract_workbook(SAMPLE)
    schema = load_schema(ROOT / "config" / "generic_schema.json")
    raw = (ROOT / "samples" / "ai_demo_response.json").read_text(encoding="utf-8")
    batch = validate_response(raw, collect_notes(extraction, schema))
    matches = match_proposals(extraction, batch, schema)
    report = {
        "workbook_sha256": extraction.sha256,
        "validation_report": validate_workbook(extraction, schema).to_dict(),
        "match_results": [match.to_dict() for match in matches],
        "review_decisions": [
            build_review_entry(match, "APPROVE", identity_confirmed=True)
            for match in matches
        ],
    }
    return content, report, schema


def test_exports_only_two_approved_empty_cells(setup):

    source, report, schema = setup

    result = export_approved_changes(
        source,
        report,
        schema,
    )

    assert result.applied_count == 2

    assert (
        result.input_sha256
        == sha256(source).hexdigest()
    )

    assert (
        result.output_sha256
        != result.input_sha256
    )

    assert [
        c["target_ref"]
        for c in result.changes
    ] == [
        "'Expenses'!E8",
        "'Expenses'!D9",
    ]

    original = load_workbook(BytesIO(source))

    output = load_workbook(
        BytesIO(result.workbook_bytes)
    )

    try:
        assert original["Expenses"]["E8"].value is None
        assert original["Expenses"]["D9"].value is None

        assert (
            output["Expenses"]["E8"].value
            == datetime(2026, 11, 21)
        )

        assert (
            output["Expenses"]["E8"].data_type
            == "d"
        )

        assert output["Expenses"]["D9"].value == 90
        assert output["Expenses"]["D8"].value == 75

        assert output.sheetnames == original.sheetnames

        assert (
            output["Overview"]["C7"].value
            == original["Overview"]["C7"].value
        )

    finally:
        original.close()
        output.close()


def test_refuses_stale_workbook_hash(setup):

    source, report, schema = setup

    report["workbook_sha256"] = "0" * 64

    with pytest.raises(
        ExportError,
        match="SHA-256 mismatch",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_requires_identity_confirmation(setup):

    source, report, schema = setup

    report["review_decisions"][0][
        "identity_confirmed"
    ] = False

    with pytest.raises(
        ExportError,
        match="confirmed identity",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_cannot_write_unmapped_cell(setup):

    source, report, schema = setup

    report["match_results"][0]["suggestions"][1][
        "target_ref"
    ] = "'Expenses'!A8"

    report["review_decisions"][0][
        "approved_changes"
    ][0]["target_ref"] = "'Expenses'!A8"

    with pytest.raises(
        ExportError,
        match="differs from the match derived from the workbook",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_refuses_duplicate_target_even_if_values_agree(setup):

    source, report, schema = setup

    duplicate_match = copy.deepcopy(
        report["match_results"][0]
    )

    duplicate_match["match_id"] = "M-003"

    duplicate_decision = copy.deepcopy(
        report["review_decisions"][0]
    )

    duplicate_decision["match_id"] = "M-003"

    report["match_results"].append(
        duplicate_match
    )

    report["review_decisions"].append(
        duplicate_decision
    )

    with pytest.raises(
        ExportError,
        match="same cell",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_refuses_to_overwrite_cell_modified_since_review(setup):

    source, report, schema = setup

    wb = load_workbook(BytesIO(source))

    wb["Expenses"]["E8"] = datetime(
        2026, 11, 22
    )

    altered = BytesIO()
    wb.save(altered)
    wb.close()

    new_source = altered.getvalue()
    new_hash = sha256(new_source).hexdigest()

    report["workbook_sha256"] = new_hash

    report["validation_report"] = validate_workbook(extract_workbook_bytes(new_source), schema).to_dict()

    with pytest.raises(
        ExportError,
        match="differs from the match derived from the workbook",
    ):
        export_approved_changes(
            new_source,
            report,
            schema,
        )


def test_rejects_invalid_date_and_incorrect_model_value(setup):

    source, report, schema = setup

    report["match_results"][0]["suggestions"][1][
        "proposed_value"
    ] = "2026-02-30"
    report["match_results"][0]["proposal"]["date"] = "2026-02-30"

    report["review_decisions"][0][
        "approved_changes"
    ][0]["new_value"] = "2026-02-30"

    with pytest.raises(
        ExportError,
        match="Invalid ISO date",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_blocks_embedded_drawings_without_exposing_or_modifying_content(
    setup,
):

    source, report, schema = setup

    out = BytesIO()

    with (
        ZipFile(BytesIO(source)) as original,
        ZipFile(out, "w", ZIP_DEFLATED) as target,
    ):
        for item in original.infolist():
            target.writestr(
                item,
                original.read(item.filename),
            )

        target.writestr(
            "xl/drawings/unsupported.xml",
            "<x/>",
        )

    with pytest.raises(
        ExportError,
        match="Unsupported workbook feature",
    ):
        export_approved_changes(
            out.getvalue(),
            report,
            schema,
        )


def test_fails_if_approved_value_is_changed_after_review(setup):

    source, report, schema = setup

    report["review_decisions"][1][
        "approved_changes"
    ][0]["new_value"] = 999

    with pytest.raises(
        ExportError,
        match="reviewed proposal",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


@pytest.mark.parametrize("field", ["review_decisions", "validation_report", "match_results"])
def test_rejects_malformed_report_sections(setup, field):
    source, report, schema = setup
    report[field] = "malformed"
    with pytest.raises(ExportError, match=f"Malformed review report at {field}"):
        export_approved_changes(source, report, schema)


@pytest.mark.parametrize(
    ("field", "value"),
    [("match_id", "wrong-id"), ("decision", "APPROVE"), ("identity_confirmed", "true")],
)
def test_rejects_invalid_decision_fields(setup, field, value):
    source, report, schema = setup
    report["review_decisions"][0][field] = value
    with pytest.raises(ExportError, match=rf"Malformed review report at review_decisions\.0\.{field}"):
        export_approved_changes(source, report, schema)


def test_requires_regeneration_of_report_without_original_proposal(setup):
    source, report, schema = setup
    del report["match_results"][0]["proposal"]
    with pytest.raises(ExportError, match="Regenerate the review report in SheetWise"):
        export_approved_changes(source, report, schema)


@pytest.mark.parametrize("decision_label", ["APPROVED", "REJECT"])
def test_rejects_duplicate_and_contradictory_decisions(setup, decision_label):
    source, report, schema = setup
    duplicate = copy.deepcopy(report["review_decisions"][0])
    duplicate["decision"] = decision_label
    if decision_label == "REJECT":
        duplicate["approved_changes"] = []
    report["review_decisions"].append(duplicate)
    with pytest.raises(ExportError, match="Duplicate or contradictory decisions"):
        export_approved_changes(source, report, schema)


@pytest.mark.parametrize(
    ("field", "value"),
    [("status", "EXACT"), ("candidate_rows", [9]), ("matched_person", "Taylor Reed")],
)
def test_rejects_mismatched_workbook_dependent_claims(setup, field, value):
    source, report, schema = setup
    report["match_results"][0][field] = value
    if field == "matched_person":
        report["review_decisions"][0][field] = value
    with pytest.raises(ExportError, match="differs from the match derived from the workbook"):
        export_approved_changes(source, report, schema)


def test_rejects_altered_baseline_finding(setup):
    source, report, schema = setup
    report["validation_report"]["findings"][0]["source_refs"] = ["'Expenses'!A7"]
    with pytest.raises(ExportError, match="Validation report differs from the workbook findings"):
        export_approved_changes(source, report, schema)


def test_revalidation_uses_independent_baseline(setup):
    source, report, schema = setup
    exported = export_approved_changes(source, report, schema)
    report["validation_report"]["findings"].clear()
    revalidation = revalidate_export(exported, report, schema)
    assert revalidation["original_finding_count"] == 21
    assert revalidation["remaining_finding_count"] == 19
    assert len(revalidation["resolved_findings"]) == 2
    assert revalidation["new_findings"] == []


def test_export_cli_accepts_a_saved_review_with_evidence(setup, tmp_path):
    source, report, _ = setup
    review = tmp_path / "review.json"
    review.write_text(json.dumps(report), encoding="utf-8")
    output = tmp_path / "organized.xlsx"
    run = subprocess.run(
        [sys.executable, str(ROOT / "scripts" / "export_review.py"),
         "--review", str(review), "--output", str(output)],
        capture_output=True, text=True, timeout=30,
    )
    assert run.returncode == 0, run.stderr
    audit = json.loads(output.with_suffix(".audit.json").read_text(encoding="utf-8"))
    assert audit["export"]["input_sha256"] == sha256(source).hexdigest()
    assert audit["export"]["output_sha256"] == sha256(output.read_bytes()).hexdigest()
    assert audit["export"]["applied_count"] == 2
    assert audit["revalidation"]["remaining_finding_count"] == 19


@pytest.mark.parametrize("ref", ["'Notes'!C99", "'Notes'!C7#comment", "Notes!C7"])
def test_rejects_unavailable_or_invalid_evidence_source(setup, ref):
    source, report, schema = setup
    report["match_results"][0]["proposal"]["source_ref"] = ref
    with pytest.raises(ExportError, match="Unknown source"):
        export_approved_changes(source, report, schema)


def test_rejects_evidence_quote_absent_from_source(setup):
    source, report, schema = setup
    report["match_results"][0]["proposal"]["evidence_quote"] = "different note"
    with pytest.raises(ExportError, match="evidence quote is absent"):
        export_approved_changes(source, report, schema)


def test_rejects_approved_destination_outside_reverified_suggestions(setup):
    source, report, schema = setup
    report["review_decisions"][0]["approved_changes"][0]["target_ref"] = "'Expenses'!A8"
    with pytest.raises(ExportError, match="not allowed by field mapping and review"):
        export_approved_changes(source, report, schema)


@pytest.mark.parametrize("decision_label", ["PENDING", "REJECT", "CLARIFY"])
def test_unapproved_decisions_never_write(setup, decision_label):
    source, report, schema = setup
    decision = report["review_decisions"][0]
    decision["decision"] = decision_label
    with pytest.raises(ExportError, match="Only an approved decision"):
        export_approved_changes(source, report, schema)

    decision["approved_changes"] = []
    exported = export_approved_changes(source, report, schema)
    assert [change["target_ref"] for change in exported.changes] == ["'Expenses'!D9"]
