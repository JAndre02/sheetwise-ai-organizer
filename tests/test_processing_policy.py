"""Exercise the same structural gates through validation, review, and export."""

from hashlib import sha256
import json
from pathlib import Path
import shutil
import subprocess
import sys
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
import pytest

from sheetwise import __main__ as validation_cli, workbook_compatibility
from sheetwise.ai_classifier import collect_notes, validate_response
from sheetwise.excel_reader import extract_workbook_bytes
from sheetwise.excel_writer import ExportError, export_approved_changes
from sheetwise.processing_policy import processing_policy
from sheetwise.record_matching import build_review_entry, match_proposals
from sheetwise.review_report import verify_review_report
from sheetwise.validation import validate_workbook
from sheetwise.workbook_compatibility import inspect_workbook_compatibility_bytes


ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"
PROPOSALS = ROOT / "samples" / "ai_demo_response.json"
SCHEMA = ROOT / "config" / "generic_schema.json"
EXPORT = ROOT / "scripts" / "export_review.py"


def _run(cwd, *command):
    return subprocess.run(
        [sys.executable, *map(str, command)], cwd=cwd, capture_output=True, text=True, timeout=30
    )


def _variant(directory, scenario):
    path = directory / "source.xlsx"
    book = Workbook() if scenario in {"unsupported", "indeterminate"} else load_workbook(SAMPLE)
    try:
        if scenario == "indeterminate":
            book.active.title = "Expenses"
        elif scenario == "partial":
            book["Expenses"]["A6"] = "Fictional altered header"
        elif scenario in {"protected", "protected-with-rich-data"}:
            book["Notes"].protection.sheet = True
        elif scenario == "zero-coverage":
            for sheet in book:
                sheet.delete_rows(7, sheet.max_row)
        elif scenario == "combined-area":
            for index in range(4):
                book.create_sheet(f"Fictional Extra {index}")["O10000"] = "Sparse marker"
        book.save(path)
    finally:
        book.close()
    if scenario in {"rich-data", "protected-with-rich-data"}:
        with ZipFile(path, "a") as package:
            package.writestr("xl/richData/richValue.xml", b"<fictionalRichData/>")
    return path


def _approved_review(source, schema):
    extraction = extract_workbook_bytes(source)
    batch = validate_response(PROPOSALS.read_text(encoding="utf-8"), collect_notes(extraction, schema))
    matches = match_proposals(extraction, batch, schema)
    return {
        "workbook_sha256": extraction.sha256,
        "validation_report": validate_workbook(extraction, schema).to_dict(),
        "match_results": [match.to_dict() for match in matches],
        "review_decisions": [
            build_review_entry(match, "APPROVE", identity_confirmed=True) for match in matches
        ],
    }


@pytest.mark.parametrize(("scenario", "state", "reason", "existing_output"), [
    ("unsupported", "UNSUPPORTED", "UNSUPPORTED", False),
    ("unsupported", "UNSUPPORTED", "UNSUPPORTED", True),
    ("indeterminate", "INDETERMINATE", "INDETERMINATE", True),
    ("zero-coverage", "COMPATIBLE", "No applicable validation checks", True),
    ("rich-data", "COMPATIBLE", "prevent safe deterministic processing", True),
    ("protected-with-rich-data", "COMPATIBLE", "prevent safe deterministic processing", True),
    ("combined-area", "COMPATIBLE", "combined worksheet area", True),
])
def test_cli_blocks_ineligible_layouts_without_writing(tmp_path, scenario, state, reason, existing_output):
    workbook = _variant(tmp_path, scenario)
    original = workbook.read_bytes()
    report = inspect_workbook_compatibility_bytes(original, SCHEMA.read_bytes())
    assert report["schema_compatibility"]["state"] == state
    assert processing_policy(report).inspection_succeeded
    output = tmp_path / "validation.json"
    if existing_output:
        output.write_bytes(b"previous validation")

    result = _run(tmp_path, "-m", "sheetwise", workbook, "--validate", "--schema", SCHEMA, "--output", output)

    assert result.returncode == 2
    assert reason in result.stderr
    assert "Validation findings" not in result.stdout
    assert workbook.read_bytes() == original
    if existing_output:
        assert output.read_bytes() == b"previous validation"
    else:
        assert not output.exists()


def test_unsupported_workbook_can_still_be_extracted_without_validation(tmp_path):
    workbook = _variant(tmp_path, "unsupported")
    output = tmp_path / "extraction.json"
    result = _run(tmp_path, "-m", "sheetwise", workbook, "--output", output)
    assert result.returncode == 0, result.stderr
    report = json.loads(output.read_text(encoding="utf-8"))
    assert len(report["sheets"]) == 1
    assert "findings" not in report


def test_cli_reports_unavailable_schema_without_writing(tmp_path):
    output = tmp_path / "validation.json"
    result = _run(
        tmp_path, "-m", "sheetwise", SAMPLE, "--validate", "--schema", tmp_path / "missing.json",
        "--output", output,
    )
    assert result.returncode == 2
    assert "SCHEMA_UNAVAILABLE" in result.stderr
    assert not output.exists()


@pytest.mark.parametrize(("scenario", "state", "reason"), [
    ("partial", "PARTIALLY_COMPATIBLE", "PARTIALLY_COMPATIBLE"),
    ("protected", "COMPATIBLE", "worksheet is protected"),
])
def test_export_entry_points_reject_structure_despite_verified_approvals(tmp_path, scenario, state, reason):
    workbook = _variant(tmp_path, scenario)
    original = workbook.read_bytes()
    schema = json.loads(SCHEMA.read_bytes())
    preflight = inspect_workbook_compatibility_bytes(original, SCHEMA.read_bytes())
    assert preflight["schema_compatibility"]["state"] == state

    report = _approved_review(original, schema)
    verified = verify_review_report(report, extract_workbook_bytes(original), schema)
    assert sum(len(changes) for _, changes in verified.approvals) == 2
    with pytest.raises(ExportError, match=reason):
        export_approved_changes(original, report, schema)

    review = tmp_path / "review.json"
    review.write_text(json.dumps(report), encoding="utf-8")
    output = tmp_path / "corrected.xlsx"
    audit = output.with_suffix(".audit.json")
    output.write_bytes(b"previous workbook")
    audit.write_bytes(b"previous audit")
    result = _run(
        tmp_path, EXPORT, "--workbook", workbook, "--review", review, "--schema", SCHEMA, "--output", output
    )
    assert result.returncode == 2
    assert reason in result.stderr
    assert output.read_bytes() == b"previous workbook"
    assert audit.read_bytes() == b"previous audit"
    assert workbook.read_bytes() == original

    if scenario == "protected":
        validation = _run(tmp_path, "-m", "sheetwise", workbook, "--validate", "--schema", SCHEMA)
        assert validation.returncode == 0, validation.stderr
        assert "Validation findings: 21" in validation.stdout


def test_bundled_invalid_data_still_has_a_compatible_layout():
    data = SAMPLE.read_bytes()
    schema = SCHEMA.read_bytes()
    report = inspect_workbook_compatibility_bytes(data, schema)
    assert report["schema_compatibility"]["state"] == "COMPATIBLE"
    policy = processing_policy(report)
    assert policy.validation_block is None and policy.correction_block is None
    assert len(validate_workbook(extract_workbook_bytes(data), json.loads(schema)).findings) == 21


def test_policy_blocks_unavailable_rule_coverage(monkeypatch):
    monkeypatch.setattr(workbook_compatibility, "MAX_SCHEMA_CHECK_WORK", 0)
    report = inspect_workbook_compatibility_bytes(SAMPLE.read_bytes(), SCHEMA.read_bytes())
    assert report["schema_compatibility"]["state"] == "COMPATIBLE"
    policy = processing_policy(report)
    assert "coverage is unavailable" in policy.validation_block
    assert policy.correction_block == policy.validation_block


def test_cli_preflight_uses_the_same_snapshots_as_validation(tmp_path, monkeypatch):
    workbook = tmp_path / "source.xlsx"
    shutil.copyfile(SAMPLE, workbook)
    original = workbook.read_bytes()
    schema_path = tmp_path / "schema.json"
    schema_content = SCHEMA.read_bytes()
    schema_path.write_bytes(schema_content)
    output = tmp_path / "validation.json"

    def inspect_and_replace(data, schema):
        assert (data, schema) == (original, schema_content)
        report = inspect_workbook_compatibility_bytes(data, schema)
        workbook.write_bytes(b"replacement workbook")
        schema_path.write_bytes(b"replacement schema")
        return report

    monkeypatch.setattr(validation_cli, "inspect_workbook_compatibility_bytes", inspect_and_replace)
    monkeypatch.setattr(sys, "argv", [
        "sheetwise", str(workbook), "--validate", "--schema", str(schema_path), "--output", str(output),
    ])

    assert validation_cli.main() == 0
    report = json.loads(output.read_bytes())
    assert report["finding_count"] == 21
    assert report["sha256"] == sha256(original).hexdigest()


def test_successful_cli_validation_prints_rule_warnings(tmp_path):
    workbook = load_workbook(SAMPLE)
    workbook["Overview"]["A7"] = "Fictional Unconfigured Worksheet"
    workbook["Overview"]["B7"] = 0
    source = tmp_path / "source.xlsx"
    workbook.save(source)
    workbook.close()
    schema = json.loads(SCHEMA.read_bytes())
    schema["overview"]["targets"].append("Fictional Unconfigured Worksheet")
    schema_path = tmp_path / "schema.json"
    schema_path.write_text(json.dumps(schema), encoding="utf-8")
    output = tmp_path / "validation.json"

    result = _run(tmp_path, "-m", "sheetwise", source, "--validate", "--schema", schema_path, "--output", output)

    assert result.returncode == 0, result.stderr
    warning = "Cannot check summary for missing worksheet: Fictional Unconfigured Worksheet"
    assert "Validation warnings:" in result.stdout and warning in result.stdout
    assert warning in json.loads(output.read_bytes())["warnings"]
