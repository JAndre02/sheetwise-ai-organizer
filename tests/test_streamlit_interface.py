"""Check the offline UI and its review report through Streamlit AppTest."""

from io import BytesIO
import json

from openpyxl import Workbook, load_workbook
import pytest
import streamlit as st
from streamlit.testing.v1 import AppTest

from sheetwise.proposal_loading import DETERMINISTIC_ONLY, OFFLINE_FIXTURE, SAVED_RESPONSE, UPLOADED_JSON
from test_streamlit_snapshot import isolated_app  # noqa: F401


def _metrics(app):
    return {metric.label: metric.value for metric in app.metric}


def _assert_source(app, label):
    assert not app.exception and not app.error
    assert any(f"**Proposal source** · {label}" == item.value for item in app.markdown)


def _upload(name, data):
    file = BytesIO(data)
    file.name = name
    file.size = len(data)
    return file


def _workbook_bytes(book):
    buffer = BytesIO()
    book.save(buffer)
    book.close()
    return buffer.getvalue()


@pytest.fixture
def review_download(monkeypatch):
    reports = []
    download_button = st.download_button

    def capture(label, data, **options):
        if options.get("key") == "download_review_report":
            reports.append(json.loads(data))
        return download_button(label, data, **options)

    monkeypatch.setattr(st, "download_button", capture)
    return reports


def test_overview_tabs_and_workbook_metadata(isolated_app):
    app = AppTest.from_file(str(isolated_app)).run()

    _assert_source(app, OFFLINE_FIXTURE)
    assert [tab.label for tab in app.tabs] == [
        "Workbook Overview", "Deterministic Validation", "AI Proposals and Human Review", "Export and Results"
    ]
    assert app.tabs[0].text[0].value == "sheetwise_messy_sample.xlsx"
    metrics = _metrics(app)
    assert [metrics[label] for label in (
        "Worksheets", "Deterministic findings", "Valid AI proposals", "Extraction warnings"
    )] == ["5", "21", "2", "0"]


def test_workbook_upload_displays_and_enforces_the_twenty_mb_limit(isolated_app, monkeypatch):
    app = AppTest.from_file(str(isolated_app)).run()
    assert any(
        widget.proto.label == "Synthetic Excel workbook (20 MB maximum)"
        for widget in app.get("file_uploader")
    )

    app.checkbox[0].set_value(True)
    app.radio[0].set_value("APPROVE").run()
    assert "phase5_export_snapshot" in app.session_state

    class OversizedWorkbook:
        size = 20_000_001

        def getvalue(self):
            pytest.fail("The workbook must be rejected before its bytes are read")

    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: (
        OversizedWorkbook() if key == "workbook_upload" else None
    ))
    app.run()

    assert not app.exception
    assert [error.value for error in app.error] == ["The workbook exceeds the 20 MB limit."]
    assert "phase5_export_snapshot" not in app.session_state


def test_malformed_saved_response_shows_rejection_and_fallback(isolated_app):
    saved = isolated_app.parent / "results" / "ai_proposals.json"
    saved.parent.mkdir()
    saved.write_text("test diagnostic text outside JSON", encoding="utf-8")

    app = AppTest.from_file(str(isolated_app)).run()

    _assert_source(app, OFFLINE_FIXTURE)
    assert _metrics(app)["Valid AI proposals"] == "2"
    assert len(app.radio) == 2
    assert any("Saved local AI response rejected" in warning.value for warning in app.warning)
    assert all("test diagnostic text" not in warning.value for warning in app.warning)


@pytest.mark.parametrize("exists", [False, True], ids=["missing", "malformed"])
def test_deterministic_report_stays_available_without_usable_proposals(isolated_app, review_download, exists):
    fixture = isolated_app.parent / "samples" / "ai_demo_response.json"
    if exists:
        fixture.write_text("{}", encoding="utf-8")
    else:
        fixture.unlink()

    app = AppTest.from_file(str(isolated_app)).run()

    _assert_source(app, DETERMINISTIC_ONLY)
    assert _metrics(app)["Valid AI proposals"] == "0"
    assert _metrics(app)["Deterministic findings"] == "21"
    assert len(app.radio) == 0
    assert "phase5_export_snapshot" not in app.session_state
    assert len(app.tabs[1].dataframe[0].value) == 21
    assert len(review_download[-1]["validation_report"]["findings"]) == 21
    assert review_download[-1]["match_results"] == []


@pytest.mark.parametrize("scenario", ["missing", "invalid", "mismatched", "valid"])
def test_uploaded_workbook_uses_only_its_explicit_proposals(isolated_app, monkeypatch, scenario):
    samples = isolated_app.parent / "samples"
    workbook = samples / "sheetwise_messy_sample.xlsx"
    proposals = (samples / "ai_demo_response.json").read_bytes()
    workbook_data = workbook.read_bytes()
    if scenario == "mismatched":
        variation = load_workbook(workbook)
        variation["Notes"]["C7"] = "This fictional note refers to a different expense."
        workbook_data = _workbook_bytes(variation)
    uploads = {"workbook_upload": _upload("fictional-upload.xlsx", workbook_data)}
    if scenario != "missing":
        proposal_data = b"invalid proposal JSON" if scenario == "invalid" else proposals
        uploads["proposal_upload"] = _upload("proposals.json", proposal_data)
    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: uploads.get(key))

    app = AppTest.from_file(str(isolated_app)).run()

    _assert_source(app, UPLOADED_JSON if scenario == "valid" else DETERMINISTIC_ONLY)
    assert _metrics(app)["Valid AI proposals"] == ("2" if scenario == "valid" else "0")
    assert _metrics(app)["Deterministic findings"] == "21"
    assert app.tabs[0].text[0].value == "fictional-upload.xlsx"
    if scenario in {"invalid", "mismatched"}:
        assert any("Uploaded proposal JSON rejected" in warning.value for warning in app.warning)
    if scenario == "mismatched":
        assert any("quoted evidence against the selected workbook" in warning.value for warning in app.warning)


def test_switching_to_saved_proposals_retires_previous_approval_even_with_identical_content(isolated_app):
    app = AppTest.from_file(str(isolated_app)).run()
    app.checkbox[0].set_value(True)
    app.radio[0].set_value("APPROVE").run()
    assert app.session_state["phase5_export_snapshot"]["audit"]["export"]["applied_count"] == 1

    saved = isolated_app.parent / "results" / "ai_proposals.json"
    saved.parent.mkdir()
    saved.write_bytes((isolated_app.parent / "samples" / "ai_demo_response.json").read_bytes())
    app.run()

    _assert_source(app, SAVED_RESPONSE)
    assert all(radio.value == "PENDING" for radio in app.radio)
    assert "phase5_export_snapshot" not in app.session_state
    assert {button.proto.label for button in app.get("download_button")} == {"Download reviewed findings (JSON)"}


def test_findings_filters_compose_and_preserve_review_and_export(isolated_app, review_download):
    app = AppTest.from_file(str(isolated_app)).run()
    original_report = review_download[-1]["validation_report"]
    totals = _metrics(app)
    assert sum(int(totals[label]) for label in ("Errors", "Warnings", "Informational")) == 21

    filters = {widget.label: widget for widget in app.tabs[1].multiselect}
    filters["Severity"].set_value(["ERROR"])
    filters["Worksheet"].set_value(["Expenses"])
    filters["Rule identifier"].set_value(["MISSING_REQUIRED"]).run()

    table = app.tabs[1].dataframe[0].value
    assert set(table["Source"]) == {"'Expenses'!A8", "'Expenses'!D9", "'Expenses'!E8"}
    assert set(table["Expected"]) == {"Nonempty value"}
    assert set(table["Observed"]) == {""}
    assert _metrics(app) == totals
    assert review_download[-1]["validation_report"] == original_report

    next(widget for widget in app.multiselect if widget.label == "Worksheet").set_value(["Schedule Changes"]).run()
    assert not app.tabs[1].dataframe
    assert any(item.value == "No findings match these filters." for item in app.info)
    app.checkbox[0].set_value(True)
    app.checkbox[1].set_value(True)
    app.radio[0].set_value("APPROVE")
    app.radio[1].set_value("APPROVE").run()

    assert not app.exception and not app.error
    assert review_download[-1]["validation_report"] == original_report
    assert app.session_state["phase5_export_snapshot"]["audit"]["export"]["applied_count"] == 2


def test_no_findings_displays_zero_totals_without_filters(isolated_app, monkeypatch):
    book = Workbook()
    book.active.title = "Overview"
    for title in ("Expenses", "Schedule Changes", "Requests", "Notes"):
        book.create_sheet(title)
    workbook = _upload("empty-fictional.xlsx", _workbook_bytes(book))
    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: (
        workbook if key == "workbook_upload" else None
    ))

    app = AppTest.from_file(str(isolated_app)).run()

    _assert_source(app, DETERMINISTIC_ONLY)
    metrics = _metrics(app)
    assert [metrics[label] for label in ("Deterministic findings", "Errors", "Warnings", "Informational")] == ["0"] * 4
    assert not app.multiselect
    assert any(item.value == "The configured rules reported no findings." for item in app.info)


def test_review_displays_evidence_record_and_eligibility(isolated_app, review_download):
    app = AppTest.from_file(str(isolated_app)).run()
    review = app.tabs[2]
    report = review_download[-1]
    jordan = report["match_results"][0]
    assert jordan["source_ref"] in {item.value for item in review.text}
    assert "Jordan" in {item.value for item in review.text}
    assert "Jordan Lee · Expenses row 8" in {item.value for item in review.text}
    assert "Match status · Tentative first-name match" in {item.value for item in review.text}
    assert jordan["proposal"]["evidence_quote"] in {item.value for item in review.code}
    assert any("Record ID ('Expenses'!A8)" in item.value for item in review.text)

    suggestions = review.dataframe[0].value.set_index("Target cell")
    assert suggestions.loc["'Expenses'!D8", "Existing value"] == "75"
    assert suggestions.loc["'Expenses'!D8", "Destination eligibility"] == "Value already present"
    assert suggestions.loc["'Expenses'!E8", "Existing value"] == "Empty"
    assert suggestions.loc["'Expenses'!E8", "Proposed value"] == "2026-11-21"
    assert suggestions.loc["'Expenses'!E8", "Destination eligibility"] == "Eligible empty cell"

    app.radio[0].set_value("REJECT")
    app.radio[1].set_value("CLARIFY").run()
    assert {item.value for item in app.tabs[2].info} >= {"Rejected.", "Clarification requested."}
    assert [item["decision"] for item in review_download[-1]["review_decisions"]] == ["REJECT", "CLARIFY"]


def test_conflict_explains_blocked_approval_and_keeps_report_pending(isolated_app, monkeypatch, review_download):
    samples = isolated_app.parent / "samples"
    book = load_workbook(samples / "sheetwise_messy_sample.xlsx")
    book["Expenses"]["E8"] = "   "
    uploads = {
        "workbook_upload": _upload("fictional-upload.xlsx", _workbook_bytes(book)),
        "proposal_upload": _upload("fictional.json", (samples / "ai_demo_response.json").read_bytes()),
    }
    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: uploads[key])

    app = AppTest.from_file(str(isolated_app)).run()
    app.checkbox[0].set_value(True)
    app.radio[0].set_value("APPROVE").run()

    assert not app.error and not app.exception
    suggestions = app.tabs[2].dataframe[0].value.set_index("Target cell")
    assert suggestions.loc["'Expenses'!E8", "Destination eligibility"] == "Conflict with existing content"
    assert any("Approval blocked. Conflicting populated cells" in warning.value for warning in app.warning)
    assert review_download[-1]["review_decisions"][0]["decision"] == "PENDING"
    assert review_download[-1]["review_decisions"][0]["approved_changes"] == []
    assert "phase5_export_snapshot" not in app.session_state


def test_changed_workbook_retires_previous_approval(isolated_app, monkeypatch):
    samples = isolated_app.parent / "samples"
    workbook = samples / "sheetwise_messy_sample.xlsx"
    uploads = {
        "workbook_upload": _upload("fictional-upload.xlsx", workbook.read_bytes()),
        "proposal_upload": _upload("fictional.json", (samples / "ai_demo_response.json").read_bytes()),
    }
    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: uploads[key])
    app = AppTest.from_file(str(isolated_app)).run()
    app.checkbox[0].set_value(True)
    app.radio[0].set_value("APPROVE").run()
    assert app.session_state["phase5_export_snapshot"]["audit"]["export"]["applied_count"] == 1

    book = load_workbook(workbook)
    book["Notes"]["A1"] = "A renamed fictional notes heading"
    uploads["workbook_upload"] = _upload("fictional-upload.xlsx", _workbook_bytes(book))
    app.run()

    _assert_source(app, UPLOADED_JSON)
    assert all(radio.value == "PENDING" for radio in app.radio)
    assert "phase5_export_snapshot" not in app.session_state


def test_export_presents_resolved_and_outstanding_findings(isolated_app):
    app = AppTest.from_file(str(isolated_app)).run()
    for checkbox in app.checkbox:
        checkbox.set_value(True)
    for radio in app.radio:
        radio.set_value("APPROVE")
    app.run()

    assert not app.error and not app.exception
    export = app.tabs[3]
    assert {metric.label: metric.value for metric in export.metric} == {
        "Approved cell changes": "2", "Applied cell changes": "2",
        "Original findings": "21", "Resolved findings": "2",
        "Remaining findings": "19", "New findings": "0",
    }
    assert any("SHA-256 matches the audit" in item.value for item in export.caption)
    assert any("spreadsheet application to recalculate formulas" in item.value for item in export.caption)
    assert set(export.dataframe[0].value["Source"]) == {"'Expenses'!E8", "'Expenses'!D9"}
    remaining = export.dataframe[1].value
    assert len(remaining) == 19
    assert "'Expenses'!A8" in set(remaining.loc[remaining["Rule"] == "MISSING_REQUIRED", "Source"])
