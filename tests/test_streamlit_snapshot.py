"""Drive the offline review interface with Streamlit's AppTest."""

from hashlib import sha256
import json
from pathlib import Path
import shutil

import pytest
from streamlit.testing.v1 import AppTest


ROOT = Path(__file__).resolve().parents[1]
SNAPSHOT = "phase5_export_snapshot"
EXPORT_DOWNLOADS = {
    "Download organized Excel (.xlsx)",
    "Download export audit (.json)",
}


@pytest.fixture
def isolated_app(tmp_path):
    for fixture in ("samples/sheetwise_messy_sample.xlsx", "samples/ai_demo_response.json",
                    "config/generic_schema.json"):
        target = tmp_path / fixture
        target.parent.mkdir(exist_ok=True)
        shutil.copyfile(ROOT / fixture, target)
    return shutil.copyfile(ROOT / "app.py", tmp_path / "app.py")


def _download_labels(app):
    return {button.proto.label for button in app.get("download_button")}


def _assert_no_export(app):
    assert not app.exception
    assert SNAPSHOT not in app.session_state
    assert _download_labels(app).isdisjoint(EXPORT_DOWNLOADS)


def _approve(app, index):
    app.checkbox[index].set_value(True)
    app.radio[index].set_value("APPROVE").run()


def test_confirmed_review_reuses_and_invalidates_snapshot(isolated_app):
    app = AppTest.from_file(str(isolated_app)).run()
    assert not app.error
    metrics = {metric.label: metric.value for metric in app.metric}
    assert metrics["Worksheets"] == "5"
    assert metrics["Deterministic findings"] == "21"
    assert metrics["Extraction warnings"] == "0"
    assert metrics["Valid AI proposals"] == "2"
    assert len(app.checkbox) == len(app.radio) == 2
    _assert_no_export(app)

    app.radio[0].set_value("APPROVE").run()
    assert any(warning.value.startswith("Approval blocked.") for warning in app.warning)
    _assert_no_export(app)

    _approve(app, 0)
    assert not app.exception and not app.error
    assert EXPORT_DOWNLOADS <= _download_labels(app)
    first = app.session_state[SNAPSHOT]
    assert first["audit"]["export"]["applied_count"] == 1

    _approve(app, 1)
    assert not app.exception and not app.error
    both = app.session_state[SNAPSHOT]
    assert both["fingerprint"] != first["fingerprint"]
    assert both["workbook_bytes"] != first["workbook_bytes"]
    audit = json.loads(both["audit_bytes"])
    assert audit["export"]["applied_count"] == 2
    assert audit["export"]["output_sha256"] == sha256(both["workbook_bytes"]).hexdigest()
    assert audit["revalidation"]["remaining_finding_count"] == 19

    app.run()
    assert not app.exception and not app.error
    assert app.session_state[SNAPSHOT] is both
    assert app.session_state[SNAPSHOT]["workbook_bytes"] == both["workbook_bytes"]
    assert app.session_state[SNAPSHOT]["audit_bytes"] == both["audit_bytes"]
    assert EXPORT_DOWNLOADS <= _download_labels(app)

    app.radio[0].set_value("REJECT")
    app.radio[1].set_value("CLARIFY").run()
    _assert_no_export(app)


def test_export_failure_clears_previous_successful_snapshot(isolated_app):
    proposals = isolated_app.parent / "samples" / "ai_demo_response.json"
    fixture = json.loads(proposals.read_text(encoding="utf-8"))
    fixture["proposals"].append(fixture["proposals"][0])
    proposals.write_text(json.dumps(fixture), encoding="utf-8")

    app = AppTest.from_file(str(isolated_app)).run()
    _approve(app, 0)
    assert EXPORT_DOWNLOADS <= _download_labels(app)
    assert app.session_state[SNAPSHOT]["audit"]["export"]["applied_count"] == 1

    _approve(app, 2)
    assert any("Multiple approvals target the same cell" in error.value for error in app.error)
    _assert_no_export(app)


def test_schema_change_requires_fresh_review_and_clears_snapshot(isolated_app):
    app = AppTest.from_file(str(isolated_app)).run()
    _approve(app, 0)
    assert EXPORT_DOWNLOADS <= _download_labels(app)

    schema_path = isolated_app.parent / "config" / "generic_schema.json"
    schema = json.loads(schema_path.read_text(encoding="utf-8"))
    schema["schema_version"] = "1.1"
    schema_path.write_text(json.dumps(schema), encoding="utf-8")

    app.run()
    assert not app.error
    assert all(radio.value == "PENDING" for radio in app.radio)
    _assert_no_export(app)
