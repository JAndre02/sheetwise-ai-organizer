"""Exercise image provenance and the read-only fictional document workflow."""

from datetime import date
from hashlib import sha256
from io import BytesIO
import json
import re
import runpy
import shutil
import socket
import sys
from zipfile import ZipFile

from PIL import Image
from pydantic import ValidationError
import pytest

from sheetwise import image_extractor, workbook_compatibility
from sheetwise.document_interpreter import DocumentInterpretation, LeaveRecord, compare_document
from sheetwise.excel_writer import ExportError, export_approved_changes
from sheetwise.image_extractor import ImageExtractionError, extract_embedded_image
from test_workbook_compatibility import ROOT, SCHEMA, _rewrite_package


WORKBOOK = ROOT / "samples/sheetwise_image_demo.xlsx"
RESPONSE = ROOT / "samples/image_demo_response.json"
SCRIPT = ROOT / "scripts/run_image_demo.py"
DOCUMENT_ID = "sheet-2-drawing-1-anchor-1-picture-1"
LOGO_ID = "sheet-1-drawing-1-anchor-1-picture-1"
IMAGE_REL = "xl/drawings/_rels/drawing2.xml.rels"
DOCUMENT_PART = "xl/media/image2.png"
LOGO_PART = "xl/media/image1.png"


def _extract(path, placement=DOCUMENT_ID, expected_hash=None):
    return extract_embedded_image(path, placement_id=placement,
                                  expected_workbook_sha256=expected_hash or sha256(path.read_bytes()).hexdigest())


def _response(**updates):
    payload = json.loads(RESPONSE.read_bytes())
    payload.update(updates)
    return payload


def _validate(payload):
    return DocumentInterpretation.model_validate_json(json.dumps(payload))


def _main_in(tmp_path, monkeypatch, args=()):
    main = runpy.run_path(str(SCRIPT))["main"]
    monkeypatch.setitem(main.__globals__, "ROOT", tmp_path)
    monkeypatch.setitem(main.__globals__, "RESULTS", tmp_path / "results")
    monkeypatch.setattr(sys, "argv", [str(SCRIPT), *map(str, args)])
    return main


@pytest.fixture
def workbook_copy(tmp_path):
    workbook = tmp_path / "fictional.xlsx"
    shutil.copyfile(WORKBOOK, workbook)
    return workbook


def test_explicit_selection_keeps_image_and_placement_provenance():
    report = workbook_compatibility.inspect_workbook_compatibility(WORKBOOK, SCHEMA)
    objects = report["embedded_objects"]
    assert objects["stored_image_media_entries"] == objects["identifiable_embedded_image_placements"] == 2
    assert [sheet["worksheet_index"] for sheet in objects["image_placements_by_worksheet"]] == [1, 2]
    letter = _extract(WORKBOOK)
    logo = _extract(WORKBOOK, LOGO_ID)
    assert letter.provenance.workbook_sha256 == report["workbook"]["sha256_before"]
    assert letter.provenance.worksheet_index == 2
    assert letter.provenance.placement_id == DOCUMENT_ID
    assert letter.provenance.anchor["from_cell"] == {"row": 4, "column": 7}
    assert (letter.provenance.width, letter.provenance.height, letter.provenance.mime_type) == (800, 416, "image/png")
    assert letter.provenance.byte_size == len(letter.data)
    assert letter.provenance.image_sha256 == sha256(letter.data).hexdigest()
    assert letter.provenance.media_id != logo.provenance.media_id
    assert letter.provenance.image_sha256 != logo.provenance.image_sha256
    with pytest.raises(ImageExtractionError, match="explicit"):
        _extract(WORKBOOK, "")
    with pytest.raises(ImageExtractionError, match="SHA-256"):
        _extract(WORKBOOK, expected_hash="0" * 64)


def test_reused_media_has_same_media_id_but_distinct_placements(workbook_copy):
    _rewrite_package(workbook_copy, {IMAGE_REL: lambda data: data.replace(b"image2.png", b"image1.png")})
    first, second = _extract(workbook_copy, LOGO_ID), _extract(workbook_copy)
    assert first.provenance.placement_id != second.provenance.placement_id
    assert first.provenance.worksheet_index != second.provenance.worksheet_index
    assert first.provenance.media_id == second.provenance.media_id
    assert first.provenance.image_sha256 == second.provenance.image_sha256


@pytest.mark.parametrize("target, extra", [
    (b"/xl/media/missing.png", b""),
    (b"https://example.invalid/image.png", b' TargetMode="External"'),
    (b"/../../xl/media/image2.png", b""),
    (b"%2e%2e/media/image2.png", b""),
])
def test_missing_external_and_unsafe_relationship_targets_are_rejected(workbook_copy, target, extra):
    def change(data):
        return re.sub(rb'Target="[^"]+image2\.png"', rb'Target="' + target + b'"' + extra, data)

    _rewrite_package(workbook_copy, {IMAGE_REL: change})
    with pytest.raises(ImageExtractionError, match="no supported internal image"):
        _extract(workbook_copy)


def test_unsafe_zip_member_is_rejected(workbook_copy):
    _rewrite_package(workbook_copy, {}, {"../unsafe.png": b"fictional invalid member"})
    with pytest.raises(ImageExtractionError, match="malformed, unsafe"):
        _extract(workbook_copy)


def test_malformed_image_and_wrong_declared_mime_are_rejected(workbook_copy):
    _rewrite_package(workbook_copy, {DOCUMENT_PART: lambda _data: b"not an image"})
    with pytest.raises(ImageExtractionError, match="malformed or disagrees"):
        _extract(workbook_copy)
    _rewrite_package(workbook_copy, {
        "[Content_Types].xml": lambda data: data.replace(b'image/png', b'image/gif'),
    })
    with pytest.raises(ImageExtractionError, match="format is unsupported"):
        _extract(workbook_copy)


def test_jpeg_decoding_requires_matching_package_mime(workbook_copy):
    jpeg = BytesIO()
    Image.new("RGB", (12, 10), "white").save(jpeg, format="JPEG")
    _rewrite_package(workbook_copy, {DOCUMENT_PART: lambda _data: jpeg.getvalue()})
    with pytest.raises(ImageExtractionError, match="malformed or disagrees"):
        _extract(workbook_copy)
    _rewrite_package(workbook_copy, {
        "[Content_Types].xml": lambda data: data.replace(b'image/png', b'image/jpeg'),
    })
    image = _extract(workbook_copy)
    assert (image.provenance.mime_type, image.provenance.width, image.provenance.height) == ("image/jpeg", 12, 10)


@pytest.mark.parametrize("limit, maximum, expected", [
    ("MAX_IMAGE_BYTES", 100, "excessive byte size"),
    ("MAX_IMAGE_EDGE", 200, "dimension limit"),
    ("MAX_IMAGE_PIXELS", 100_000, "dimension limit"),
    ("MAX_UNCOMPRESSED_BYTES", 100, "exceeds inspection limits"),
])
def test_extraction_enforces_resource_limits(monkeypatch, limit, maximum, expected):
    module = workbook_compatibility if limit == "MAX_UNCOMPRESSED_BYTES" else image_extractor
    monkeypatch.setattr(module, limit, maximum)
    with pytest.raises(ImageExtractionError, match=expected):
        _extract(WORKBOOK)


@pytest.mark.parametrize("changes", [
    {"employee_name": 42}, {"stated_duration_days": "3"}, {"stated_duration_days": 3.0},
    {"stated_duration_days": True}, {"stated_duration_days": 0}, {"stated_duration_days": -1},
    {"leave_start": "2026-2-09"}, {"leave_end": "2026-02-30"}, {"issue_date": "2026-11-01T00:00:00"},
    {"missing_fields": []}, {"missing_fields": ["issue_date", "issue_date"]},
    {"unclear_fields": ["issue_date"]}, {"unclear_fields": ["employee_id"]},
    {"missing_fields": ["unexpected_field"]}, {"evidence": {"employee_id": "  "}},
    {"human_verification_required": False}, {"approved_changes": []},
])
def test_response_schema_rejects_bad_types_dates_durations_and_review_claims(changes):
    with pytest.raises(ValidationError):
        _validate(_response(**changes))


def test_malformed_json_and_nullable_unreadable_fields():
    with pytest.raises(ValidationError):
        DocumentInterpretation.model_validate_json("{invalid")
    payload = _response(employee_id=None, unclear_fields=["employee_id"])
    del payload["evidence"]["employee_id"]
    result = _validate(payload)
    assert result.issue_date is None and result.employee_id is None
    assert result.missing_fields == ["issue_date"] and result.unclear_fields == ["employee_id"]
    record = LeaveRecord("Alex Example", "DEMO-001", date(2026, 11, 10), date(2026, 11, 12), 5)
    comparison = compare_document(result, record)
    assert comparison["fields"]["employee_id"]["state"] == "MISSING_INFORMATION"
    assert comparison["fields"]["employee_name"]["state"] == "MATCH"
    assert comparison["fields"]["employee_name"]["evidence_state"] == "UNVERIFIED_EVIDENCE"
    assert comparison["human_verification_required"] and not comparison["correction_eligible"]


def test_stated_duration_is_independent_of_inclusive_date_span():
    payload = _response(stated_duration_days=2)
    payload["evidence"]["stated_duration_days"] = "Stated duration: 2 days"
    result = _validate(payload)
    record = LeaveRecord("Alex Example", "DEMO-001", date(2026, 11, 10), date(2026, 11, 12), 2)
    comparison = compare_document(result, record)
    assert comparison["stated_duration_days"] == 2
    assert comparison["calculated_inclusive_calendar_days"] == 3
    assert comparison["fields"]["stated_duration_days"]["state"] == "MATCH"
    payload["stated_duration_days"] = None
    del payload["evidence"]["stated_duration_days"]
    payload["missing_fields"].append("stated_duration_days")
    comparison = compare_document(_validate(payload), record)
    assert comparison["stated_duration_days"] is None
    assert comparison["calculated_inclusive_calendar_days"] == 3
    assert comparison["fields"]["stated_duration_days"]["state"] == "MISSING_INFORMATION"


def test_default_cli_has_no_network_and_only_reads_selected_document_image(tmp_path, monkeypatch):
    workbook_before, response_before = WORKBOOK.read_bytes(), RESPONSE.read_bytes()
    original_open = ZipFile.open
    image_reads = []

    def read(archive, entry, *args, **kwargs):
        name = entry if isinstance(entry, str) else entry.filename
        if name.startswith("xl/media/"):
            image_reads.append(name)
        return original_open(archive, entry, *args, **kwargs)

    def network_blocked(*args, **kwargs):
        pytest.fail("The offline CLI must make no network calls.")

    monkeypatch.setattr(ZipFile, "open", read)
    monkeypatch.setattr(socket.socket, "connect", network_blocked)
    monkeypatch.setattr(socket, "create_connection", network_blocked)
    _main_in(tmp_path, monkeypatch)()
    [output] = list((tmp_path / "results").glob("image-demo-*.json"))
    report = json.loads(output.read_bytes())
    assert image_reads == [DOCUMENT_PART]
    assert report["response_source"] == "CHECKED_IN_OFFLINE_FIXTURE"
    assert report["preflight"]["embedded_objects"]["identifiable_embedded_image_placements"] == 2
    assert report["preflight"]["export_compatibility"]["state"] == "RESTRICTIONS_DETECTED"
    assert report["designated_document"]["placement_id"] == DOCUMENT_ID
    comparison = report["workbook_comparison"]
    assert comparison["fields"]["stated_duration_days"] == {
        "state": "CONFLICT", "workbook_value": 5, "document_value": 3, "evidence_excerpt": "Stated duration: 3 days",
        "evidence_state": "UNVERIFIED_EVIDENCE",
    }
    assert comparison["review_state"] == "PENDING_VISUAL_VERIFICATION"
    assert comparison["calculated_inclusive_calendar_days"] == 3
    assert all(item["state"] == "MATCH" for item in report["fictional_ground_truth_comparison"].values())
    assert WORKBOOK.read_bytes() == workbook_before and RESPONSE.read_bytes() == response_before
    with pytest.raises(ExportError, match="Unsupported workbook feature"):
        export_approved_changes(workbook_before, report, {})


@pytest.mark.parametrize("collision", ["workbook", "response", "existing", "outside", "live"])
def test_cli_rejects_unapproved_and_existing_output_paths(tmp_path, monkeypatch, collision):
    workbook_before, response_before = WORKBOOK.read_bytes(), RESPONSE.read_bytes()
    existing = tmp_path / "results/existing.json"
    existing.parent.mkdir()
    existing.write_bytes(b"keep")
    paths = {"workbook": WORKBOOK, "response": RESPONSE, "existing": existing, "outside": tmp_path / "outside.json"}
    args = ("--live",) if collision == "live" else ("--output", paths[collision])
    with pytest.raises(SystemExit) as error:
        _main_in(tmp_path, monkeypatch, args)()
    assert error.value.code == 2
    assert WORKBOOK.read_bytes() == workbook_before and RESPONSE.read_bytes() == response_before
    assert existing.read_bytes() == b"keep"
    assert not (tmp_path / "outside.json").exists()


def test_fixture_generator_produces_reproducible_workbooks(tmp_path):
    generate = runpy.run_path(str(ROOT / "scripts/generate_image_fixture.py"))["generate_fixture"]
    path = tmp_path / "regenerated.xlsx"
    path.write_bytes(generate())
    assert generate() == path.read_bytes()
    assert _extract(path).provenance.anchor["from_cell"] == {"row": 4, "column": 7}
