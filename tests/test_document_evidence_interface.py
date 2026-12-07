"""Offline interface coverage for the isolated fictional document demonstration."""

from io import BytesIO
import json
import shutil
import socket

from openpyxl import Workbook
from openpyxl.drawing.image import Image
import pytest
import streamlit as st
from streamlit.testing.v1 import AppTest

from sheetwise import gemini_vision
from sheetwise.document_evidence import canonical_document_type, load_document_fixture, load_saved_interpretation
from test_image_document_demo import RESPONSE, SCHEMA, WORKBOOK
from test_streamlit_snapshot import EXPORT_DOWNLOADS, SNAPSHOT, isolated_app  # noqa: F401
from test_workbook_compatibility import PNG_PIXEL


_TITLE = "Document Evidence — Experimental"
_REVIEW_STATE_KEY = "document_evidence_review"


@pytest.fixture
def image_app(isolated_app):
    for path in (WORKBOOK, RESPONSE):
        shutil.copyfile(path, isolated_app.parent / "samples" / path.name)
    return isolated_app


@pytest.fixture
def fictional_fixture():
    return load_document_fixture(WORKBOOK, SCHEMA)


@pytest.fixture
def saved_claim(fictional_fixture):
    interpretation = json.loads(RESPONSE.read_bytes())
    interpretation["document_type"] = "fictional_supporting_letter"
    # Build an unsigned, fictional claim independently of any previously generated results.
    return {
        "response_source": "LIVE_GEMINI_VISION",
        "preflight": {"workbook": fictional_fixture.preflight["workbook"]},
        "designated_document": fictional_fixture.image.provenance.to_dict(),
        "interpretation": interpretation,
        "inference": {"request_count": 900, "latency_seconds": 999},
        "workbook_comparison": {"fields": {"stated_duration_days": {"workbook_value": "forged"}}},
        "review_state": "APPROVED",
        "correction_eligible": True,
    }


def _upload(data):
    uploaded = BytesIO(data)
    uploaded.name = "fictional-upload.json"
    uploaded.size = len(data)
    return uploaded


def _open(path):
    app = AppTest.from_file(str(path)).run()
    app.toggle(key="document_evidence_open").set_value(True).run()
    assert not app.exception
    return app


def _panel(app):
    return next(expander for expander in app.expander if expander.label == _TITLE)


def _rows(app):
    return _panel(app).dataframe[0].value.set_index("Field")


def _record_button(app):
    return next(button for button in _panel(app).button if button.label == "Record visual review")


def _set_review(app, default="Confirmed", **exceptions):
    for widget in _panel(app).selectbox:
        widget.set_value(exceptions.get(widget.label, default))
    app.run()


@pytest.mark.parametrize("raw, canonical", [
    ("supporting_letter", "supporting_letter"),
    ("fictional_supporting_letter", "supporting_letter"),
    ("supporting_medical_leave_letter", "supporting_letter"),
    ("medical_leave_supporting_letter", "supporting_letter"),
    ("fictional_letter_unknown", None),
    ("Supporting Letter", None),
    (None, None),
])
def test_canonical_document_vocabulary(raw, canonical):
    assert canonical_document_type(raw) == canonical


@pytest.mark.parametrize("claim_path, bad_value", [
    (("response_source",), "CHECKED_IN_OFFLINE_FIXTURE"),
    (("preflight", "workbook", "sha256_after"), "0" * 64),
    (("designated_document", "workbook_sha256"), "0" * 64),
    (("designated_document", "image_sha256"), "0" * 64),
    (("designated_document", "placement_id"), "sheet-1-drawing-1-anchor-1-picture-1"),
    (("designated_document", "anchor", "from_cell", "column"), 8),
    (("designated_document", "width"), "800"),
    (("interpretation", "leave_end"), "invalid"),
    (("interpretation",), None),
])
def test_saved_interpretation_requires_compatible_provenance_and_strict_fields(
    fictional_fixture, saved_claim, claim_path, bad_value,
):
    parent = saved_claim
    for key in claim_path[:-1]:
        parent = parent[key]
    parent[claim_path[-1]] = bad_value
    with pytest.raises(ValueError):
        load_saved_interpretation(json.dumps(saved_claim).encode(), fictional_fixture.image.provenance)


def test_offline_panel_shows_only_designated_letter_and_real_comparison(image_app, fictional_fixture, monkeypatch):
    images = []
    original_image = st.image

    def capture_image(data, *args, **kwargs):
        images.append((data, kwargs.get("caption")))
        return original_image(data, *args, **kwargs)

    def unexpected(*args, **kwargs):
        pytest.fail("Document evidence UI must run offline.")

    original_connect = socket.socket.connect

    def connect_loopback_only(connection, address):
        # AppTest may start a Windows asyncio event loop with a loopback self-pipe.
        if not isinstance(address, tuple) or address[0] not in {"127.0.0.1", "::1"}:
            unexpected()
        return original_connect(connection, address)

    monkeypatch.setattr(st, "image", capture_image)
    monkeypatch.setattr(socket.socket, "connect", connect_loopback_only)
    monkeypatch.setattr(socket, "create_connection", unexpected)
    monkeypatch.setattr(gemini_vision, "run_live_inference", unexpected)
    app = _open(image_app)
    panel = _panel(app)

    assert images == [(fictional_fixture.image.data, "Fictional supporting letter at Leave Records!G4")]
    assert {item.label: item.value for item in panel.metric} == {
        "Fictional worksheets": "2", "Stored images": "2", "Identifiable placements": "2",
    }
    assert any(fictional_fixture.image.provenance.image_sha256 in item.value for item in panel.caption)
    assert any("Offline fixture interpretation" in item.value for item in panel.markdown)
    rows = _rows(app)
    assert rows.loc["Employee ID", "Comparison"] == "Match"
    assert rows.loc["Leave start", "Comparison"] == "Match"
    assert rows.loc["Leave end", "Comparison"] == "Match"
    assert list(rows.loc["Stated duration (days)", ["Worksheet value", "Document value", "Comparison"]]) == [
        "5", "3", "Conflict",
    ]
    assert rows.loc["Issue date", "Comparison"] == "Missing"
    assert any("**Calculated inclusive calendar span** · 3 days" == item.value for item in panel.markdown)
    assert any("Visual verification pending" in item.value for item in panel.info)
    assert not panel.get("download_button")
    assert SNAPSHOT not in app.session_state


def test_import_preserves_raw_label_and_recomputes_untrusted_results(image_app, saved_claim, monkeypatch):
    upload = _upload(json.dumps(saved_claim).encode())
    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: (
        upload if key == "document_evidence_report_upload" else None
    ))
    app = _open(image_app)
    panel = _panel(app)
    assert any("Imported report claiming a saved live interpretation" in item.value for item in panel.markdown)
    assert any("unsigned" in item.value for item in panel.caption)
    assert any("Canonical document type · supporting_letter" in item.value for item in panel.caption)
    rows = _rows(app)
    assert rows.loc["Document type", "Document value"] == "fictional_supporting_letter"
    assert rows.loc["Document type", "Evidence excerpt"] == "FICTIONAL SUPPORTING LETTER"
    assert rows.loc["Stated duration (days)", "Worksheet value"] == "5"
    assert _REVIEW_STATE_KEY not in app.session_state
    assert _record_button(app).proto.disabled
    assert not panel.get("download_button")


def test_unknown_type_and_unreadable_date_are_explicit(image_app, saved_claim, monkeypatch):
    selected = saved_claim["interpretation"]
    selected["document_type"] = "unrecognized_label"
    selected["leave_end"] = None
    selected["unclear_fields"] = ["leave_end"]
    del selected["evidence"]["leave_end"]
    upload = _upload(json.dumps(saved_claim).encode())
    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: (
        upload if key == "document_evidence_report_upload" else None
    ))
    app = _open(image_app)
    panel = _panel(app)
    rows = _rows(app)
    assert rows.loc["Document type", "Document value"] == "unrecognized_label"
    assert rows.loc["Leave end", "Comparison"] == "Unclear"
    assert any("Unsupported label" in item.value for item in panel.caption)
    assert any("**Calculated inclusive calendar span** · Unavailable" == item.value for item in panel.markdown)


def test_visual_review_requires_each_check_resets_on_edit_and_can_record_exceptions(image_app):
    app = _open(image_app)
    assert len(_panel(app).selectbox) == 7 and _record_button(app).proto.disabled
    _panel(app).selectbox[0].set_value("Confirmed").run()
    assert _record_button(app).proto.disabled and _REVIEW_STATE_KEY not in app.session_state
    _set_review(app)
    assert not _record_button(app).proto.disabled and _REVIEW_STATE_KEY not in app.session_state
    _record_button(app).click().run()
    assert _REVIEW_STATE_KEY in app.session_state
    assert any("Visual verification recorded" in item.value for item in _panel(app).success)

    _set_review(app, **{"Review issue date": "Unreadable", "Review employee name": "Disputed"})
    assert _REVIEW_STATE_KEY not in app.session_state
    _record_button(app).click().run()
    assert any("disputed or unreadable" in item.value for item in _panel(app).info)
    saved = app.session_state[_REVIEW_STATE_KEY]
    assert saved["decisions"]["issue_date"] == "Unreadable"
    assert saved["decisions"]["employee_name"] == "Disputed"
    assert not _panel(app).get("download_button")


def test_switching_interpretations_or_invalid_import_clears_review(image_app, saved_claim, monkeypatch):
    uploads = {}
    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: uploads.get(key))
    app = _open(image_app)
    _set_review(app)
    _record_button(app).click().run()
    assert _REVIEW_STATE_KEY in app.session_state

    upload_key = "document_evidence_report_upload"
    uploads[upload_key] = _upload(json.dumps(saved_claim).encode())
    app.run()
    assert _REVIEW_STATE_KEY not in app.session_state
    assert all(item.value == "Not reviewed" for item in _panel(app).selectbox)
    _set_review(app)
    _record_button(app).click().run()

    saved_claim["designated_document"]["image_sha256"] = "0" * 64
    uploads[upload_key] = _upload(json.dumps(saved_claim).encode())
    app.run()
    assert any("Invalid or incompatible" in item.value for item in _panel(app).error)
    assert _REVIEW_STATE_KEY not in app.session_state
    assert not _panel(app).dataframe
    assert not any("Offline fixture interpretation" in item.value for item in _panel(app).markdown)

    uploads[upload_key] = _upload(b"{broken")
    app.run()
    assert any("Invalid or incompatible" in item.value for item in _panel(app).error)
    uploads.clear()
    app.run()
    assert all(item.value == "Not reviewed" for item in _panel(app).selectbox)
    assert _record_button(app).proto.disabled


def test_primary_workbook_image_and_export_are_separate(image_app, fictional_fixture, monkeypatch):
    book = Workbook()
    book.active.title = "Unrelated fictional worksheet"
    book.active.add_image(Image(BytesIO(PNG_PIXEL)), "A1")
    workbook = BytesIO()
    book.save(workbook)
    book.close()
    upload = _upload(workbook.getvalue())
    upload.name = "unrelated-fictional.xlsx"
    monkeypatch.setattr(st, "file_uploader", lambda *args, key, **kwargs: upload if key == "workbook_upload" else None)

    captured = []
    original_image = st.image

    def image(data, *args, **kwargs):
        captured.append(data)
        return original_image(data, *args, **kwargs)

    monkeypatch.setattr(st, "image", image)
    app = _open(image_app)
    assert captured == [fictional_fixture.image.data]
    assert any("separate bundled fictional workbook" in item.value for item in _panel(app).caption)
    assert any("Unrelated fictional worksheet" not in item.value for item in _panel(app).caption)
    assert not app.radio and not app.get("download_button")
    assert SNAPSHOT not in app.session_state
    assert not EXPORT_DOWNLOADS & {item.proto.label for item in app.get("download_button")}
