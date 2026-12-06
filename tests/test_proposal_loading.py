"""Exercise local proposal selection and recovery without model requests."""

from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
import pytest

from sheetwise.excel_reader import extract_workbook, extract_workbook_bytes
from sheetwise.proposal_loading import (
    DETERMINISTIC_ONLY,
    OFFLINE_FIXTURE,
    SAVED_RESPONSE,
    UPLOADED_JSON,
    load_proposals,
)


SAMPLES = Path(__file__).resolve().parents[1] / "samples"
SAMPLE = SAMPLES / "sheetwise_messy_sample.xlsx"
FIXTURE = SAMPLES / "ai_demo_response.json"


@pytest.fixture
def workbook():
    return extract_workbook(SAMPLE)


def test_missing_saved_response_uses_bundled_fixture(workbook, tmp_path):
    selection = load_proposals(workbook, saved_response=tmp_path / "missing.json", offline_fixture=FIXTURE)

    assert selection.source == OFFLINE_FIXTURE
    assert len(selection.batch.proposals) == 2
    assert selection.warnings == ()


def test_valid_saved_response_takes_precedence(workbook, tmp_path):
    saved = tmp_path / "saved.json"
    saved.write_bytes(FIXTURE.read_bytes())
    selection = load_proposals(workbook, saved_response=saved, offline_fixture=tmp_path / "missing.json")

    assert selection.source == SAVED_RESPONSE
    assert len(selection.batch.proposals) == 2
    assert selection.warnings == ()


@pytest.mark.parametrize(
    ("bad_bytes", "reason"),
    [(b"not JSON", "required fields"), (b"\xff\xfe", "UTF-8")],
)
def test_invalid_saved_response_warns_and_uses_fixture(workbook, tmp_path, bad_bytes, reason):
    saved = tmp_path / "saved.json"
    saved.write_bytes(bad_bytes)
    selection = load_proposals(workbook, saved_response=saved, offline_fixture=FIXTURE)

    assert selection.source == OFFLINE_FIXTURE
    assert len(selection.batch.proposals) == 2
    warning, = selection.warnings
    assert SAVED_RESPONSE in warning and reason in warning


def test_unreadable_saved_response_falls_back_without_exposing_error_details(workbook, tmp_path, monkeypatch):
    saved = tmp_path / "saved.json"
    read_bytes = Path.read_bytes

    def read(path):
        if path == saved:
            raise PermissionError("internal test diagnostic")
        return read_bytes(path)

    monkeypatch.setattr(Path, "read_bytes", read)
    selection = load_proposals(workbook, saved_response=saved, offline_fixture=FIXTURE)

    assert selection.source == OFFLINE_FIXTURE
    warning, = selection.warnings
    assert "could not be read" in warning
    assert "internal test diagnostic" not in warning


@pytest.mark.parametrize("exists", [False, True], ids=["missing", "malformed"])
def test_unusable_fixture_leaves_deterministic_mode(workbook, tmp_path, exists):
    fixture = tmp_path / "offline.json"
    if exists:
        fixture.write_text("{}", encoding="utf-8")

    selection = load_proposals(workbook, offline_fixture=fixture)

    assert selection.source == DETERMINISTIC_ONLY
    assert selection.batch is None
    warning, = selection.warnings
    assert OFFLINE_FIXTURE in warning
    assert ("required fields" if exists else "missing") in warning


def test_invalid_explicit_upload_never_falls_back(workbook):
    selection = load_proposals(workbook, uploaded=b"not JSON", offline_fixture=FIXTURE)

    assert selection.source == DETERMINISTIC_ONLY
    assert selection.batch is None
    warning, = selection.warnings
    assert UPLOADED_JSON in warning


def test_uploaded_evidence_must_match_the_selected_workbook(workbook):
    content = FIXTURE.read_bytes()
    assert load_proposals(workbook, uploaded=content).source == UPLOADED_JSON

    stream = BytesIO()
    book = load_workbook(SAMPLE)
    book["Notes"]["C7"] = "This fictional note concerns a different expense."
    book.save(stream)
    book.close()

    selection = load_proposals(extract_workbook_bytes(stream.getvalue()), uploaded=content)

    assert selection.source == DETERMINISTIC_ONLY
    assert selection.batch is None
    warning, = selection.warnings
    assert "evidence against the selected workbook" in warning
