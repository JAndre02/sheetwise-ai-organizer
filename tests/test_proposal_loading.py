"""Exercise local proposal selection and recovery without model requests."""

from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
import pytest

from sheetwise.excel_reader import extract_workbook, extract_workbook_bytes
from sheetwise.proposal_loading import (
    DETERMINISTIC_ONLY,
    MAX_PROPOSAL_BYTES,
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
    saved.write_bytes(b"{}")
    open_path = Path.open

    def unreadable(path, *args, **kwargs):
        if path == saved:
            raise PermissionError("internal test diagnostic")
        return open_path(path, *args, **kwargs)

    monkeypatch.setattr(Path, "open", unreadable)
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


def test_exact_decimal_megabyte_limit_accepts_a_valid_proposal_json(workbook):
    padded_json = FIXTURE.read_bytes().ljust(MAX_PROPOSAL_BYTES, b" ")

    class BoundedUpload(BytesIO):
        def read(self, size):
            assert size == MAX_PROPOSAL_BYTES + 1
            return super().read(size)

    selection = load_proposals(workbook, uploaded=BoundedUpload(padded_json))
    assert selection.source == UPLOADED_JSON
    assert selection.warnings == ()
    assert len(selection.batch.proposals) == 2


@pytest.mark.parametrize(("rejected_source", "expected"), [
    (UPLOADED_JSON, DETERMINISTIC_ONLY),
    (SAVED_RESPONSE, OFFLINE_FIXTURE),
    (OFFLINE_FIXTURE, DETERMINISTIC_ONLY),
])
def test_oversized_proposal_is_rejected_with_correct_fallback(workbook, tmp_path, monkeypatch,
                                                            rejected_source, expected):
    content = FIXTURE.read_bytes().ljust(MAX_PROPOSAL_BYTES + 1, b" ")
    oversized = tmp_path / "oversized.json"
    oversized.write_bytes(content)
    open_path = Path.open

    def guarded_open(path, *args, **kwargs):
        assert path != oversized, "Known oversized local inputs must be rejected before opening"
        return open_path(path, *args, **kwargs)

    monkeypatch.setattr(Path, "open", guarded_open)
    selection = load_proposals(
        workbook,
        uploaded=content if rejected_source == UPLOADED_JSON else None,
        saved_response=oversized if rejected_source == SAVED_RESPONSE else None,
        offline_fixture=oversized if rejected_source == OFFLINE_FIXTURE else FIXTURE,
    )
    assert selection.source == expected
    assert (selection.batch is not None) == (expected == OFFLINE_FIXTURE)
    warning, = selection.warnings
    assert rejected_source in warning and "exceeds the 1 MB limit" in warning
