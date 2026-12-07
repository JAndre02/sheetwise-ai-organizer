"""Exercise anonymous XLSX diagnostics with public and generated fictional inputs."""

from base64 import b64decode
from hashlib import sha256
import json
import os
from pathlib import Path
import subprocess
import sys
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
import pytest

from sheetwise import workbook_compatibility as diagnostics
from sheetwise.excel_reader import extract_workbook
from sheetwise.validation import load_schema, validate_workbook


ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"
SCHEMA = ROOT / "config" / "generic_schema.json"
SCRIPT = ROOT / "scripts" / "inspect_workbook_compatibility.py"
SHEET_XML = "xl/worksheets/sheet1.xml"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
PNG_PIXEL = b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jfQ0AAAAASUVORK5CYII=")


def _save(path, workbook):
    workbook.save(path)
    workbook.close()
    return path


def _rewrite_package(path, edits, additions=None):
    with ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for name, edit in edits.items():
        parts[name] = edit(parts[name])
    if additions:
        parts.update(additions)
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)


def _run(*args):
    return subprocess.run(
        [sys.executable, str(SCRIPT), *map(str, args)],
        cwd=ROOT, capture_output=True, text=True, timeout=30,
    )


def _schema(path, name):
    path.write_text(json.dumps({
        "schema_version": "1",
        "sheets": {name: {"start_row": 2, "last_column": "B", "unique_key": "A",
                          "layout": {"header_row": 1, "headers": {"A": "Fictional Identifier", "B": "Fictional Amount"}},
                          "fields": {
            "A": {"label": "Fictional Identifier", "type": "text", "required": True},
            "B": {"label": "Fictional Amount", "type": "number", "required": True, "positive": True},
        }}},
    }), encoding="utf-8")
    return path


def test_public_sample_diagnoses_layout_without_writing_source():
    original = SAMPLE.read_bytes()
    report = diagnostics.inspect_workbook_compatibility(SAMPLE, SCHEMA)
    file = report["workbook"]
    assert file["file_size_bytes"] == len(original)
    assert file["sha256_before"] == file["sha256_after"] == sha256(original).hexdigest()
    assert file["extraction_status"] == "SUCCESS"
    assert file["source_integrity"] == "UNCHANGED"
    assert file["inspection_seconds"] >= 0
    assert SAMPLE.read_bytes() == original

    sheets = report["worksheets"]
    assert sheets["worksheet_count"] == sheets["visible_count"] == 5
    assert [sheet["index"] for sheet in sheets["details"]] == [1, 2, 3, 4, 5]
    assert sheets["populated_cell_count"] == 243
    assert sheets["formula_count"] == 6
    assert sheets["details"][0]["formula_cache"]["with_cached_result"] == 6
    assert report["schema_compatibility"]["state"] == "COMPATIBLE"
    assert report["schema_compatibility"]["recognized_data_worksheets"] == 3
    assert report["schema_compatibility"]["configured_worksheets_found"] == 4
    assert report["schema_compatibility"]["additional_worksheet_indices"] == [5]
    assert report["schema_compatibility"]["applicable_rule_coverage"]["total_candidate_checks"] > 0
    assert report["export_compatibility"]["state"] == "NO_KNOWN_STRUCTURAL_RESTRICTION"
    assert validate_workbook(extract_workbook(SAMPLE), load_schema(SCHEMA)).to_dict()["finding_count"] == 21


def test_hidden_worksheets_and_merged_ranges_are_counted_by_index(tmp_path):
    book = Workbook()
    book.active.title = "Fictional visible tab"
    book.active["B2"] = 9
    book.active.merge_cells("B2:C4")
    book.create_sheet("Fictional hidden tab").sheet_state = "hidden"
    book.create_sheet("Fictional very hidden tab").sheet_state = "veryHidden"
    report = diagnostics.inspect_workbook_compatibility(_save(tmp_path / "visibility.xlsx", book), SCHEMA)

    sheets = report["worksheets"]
    assert [sheets[key] for key in ("visible_count", "hidden_count", "very_hidden_count")] == [1, 1, 1]
    assert [sheet["visibility"] for sheet in sheets["details"]] == ["visible", "hidden", "veryHidden"]
    assert sheets["details"][0]["observed_dimensions"] == {"max_row": 4, "max_column": 3}
    assert sheets["details"][0]["merged_range_count"] == 1
    assert sheets["details"][0]["cell_types"] == {"number": 1}
    assert sheets["details"][0]["populated_cell_count"] == 1


def test_formula_cache_distinguishes_zero_error_empty_and_missing(tmp_path):
    book = Workbook()
    sheet = book.active
    for row, expression in enumerate(("=9-9", "=1/0", "=7+5", "=4+1"), start=1):
        sheet.cell(row=row, column=1, value=expression)
    sheet["B1"] = "#N/A"
    workbook = _save(tmp_path / "formula-caches.xlsx", book)

    def add_caches(data):
        root = ET.fromstring(data)
        cells = {cell.get("r"): cell for cell in root.iter(MAIN + "c")}
        cells["A1"].find(MAIN + "v").text = "0"
        cells["A2"].set("t", "e")
        cells["A2"].find(MAIN + "v").text = "#DIV/0!"
        cells["A3"].remove(cells["A3"].find(MAIN + "v"))
        return ET.tostring(root, encoding="utf-8")

    _rewrite_package(workbook, {SHEET_XML: add_caches})
    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)
    sheet_report = report["worksheets"]["details"][0]
    assert sheet_report["formula_count"] == 4
    assert sheet_report["cell_types"] == {"formula": 4, "error": 1}
    assert sheet_report["formula_cache"] == {
        "with_cached_result": 2, "without_cached_result": 2, "cached_errors": 1,
    }
    payload = json.dumps(report)
    assert all(marker not in payload for marker in ("9-9", "1/0", "#DIV/0!", "#N/A"))


def test_counts_traditional_comments_and_detects_threaded_comment_metadata(tmp_path):
    book = Workbook()
    book.active["A1"].comment = Comment("Fictional private comment marker", "Fictional reviewer")
    workbook = _save(tmp_path / "comments.xlsx", book)
    _rewrite_package(workbook, {}, {"xl/threadedComments/threadedComment1.xml": b"<threadedComments/>"})

    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)
    assert report["worksheets"]["traditional_comment_count"] == 1
    assert report["worksheets"]["details"][0]["traditional_comment_count"] == 1
    assert report["embedded_objects"]["threaded_comments_present"] is True
    assert "Fictional private comment marker" not in json.dumps(report)


def test_image_metadata_separates_stored_files_from_placements(tmp_path, monkeypatch):
    workbook = _save(tmp_path / "images.xlsx", Workbook())

    def attach_drawing(data):
        root = ET.fromstring(data)
        ET.SubElement(root, MAIN + "drawing", {f"{{{REL}}}id": "rId1"})
        return ET.tostring(root, encoding="utf-8")

    sheet_rels = f'<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>'
    drawing_rels = f'<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/image" Target="../media/image1.png"/></Relationships>'
    picture = '<xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic>'
    start = "<xdr:from><xdr:col>1</xdr:col><xdr:row>3</xdr:row></xdr:from>"
    end = "<xdr:to><xdr:col>5</xdr:col><xdr:row>8</xdr:row></xdr:to>"
    drawing = (
        f'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}">'
        f'<xdr:oneCellAnchor>{start}{picture}</xdr:oneCellAnchor>'
        f'<xdr:twoCellAnchor>{start}{end}{picture}</xdr:twoCellAnchor>'
        f'<xdr:absoluteAnchor><xdr:pos x="100" y="200"/>{picture}</xdr:absoluteAnchor></xdr:wsDr>'
    )
    _rewrite_package(workbook, {SHEET_XML: attach_drawing}, {
        "xl/worksheets/_rels/sheet1.xml.rels": sheet_rels.encode(),
        "xl/drawings/_rels/drawing1.xml.rels": drawing_rels.encode(),
        "xl/drawings/drawing1.xml": drawing.encode(),
        "xl/media/image1.png": PNG_PIXEL,
    })
    original_open = ZipFile.open

    def guard(archive, name, *args, **kwargs):
        part = name if isinstance(name, str) else name.filename
        assert not part.startswith("xl/media/"), "Inspection must not open image payloads"
        return original_open(archive, name, *args, **kwargs)

    monkeypatch.setattr(ZipFile, "open", guard)
    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)
    objects = report["embedded_objects"]
    assert objects["stored_image_media_entries"] == 1
    assert objects["identifiable_embedded_image_placements"] == 3
    media_id = "media-" + sha256(b"xl/media/image1.png").hexdigest()
    assert objects["image_placements_by_worksheet"] == [{
        "worksheet_index": 1, "placement_count": 3,
        "placements": [
            {"anchor_type": "one_cell", "from_cell": {"row": 4, "column": 2},
             "placement_id": "sheet-1-drawing-1-anchor-1-picture-1", "media_id": media_id},
            {"anchor_type": "two_cell", "from_cell": {"row": 4, "column": 2}, "to_cell": {"row": 9, "column": 6},
             "placement_id": "sheet-1-drawing-1-anchor-2-picture-1", "media_id": media_id},
            {"anchor_type": "absolute", "position_emu": {"x": 100, "y": 200},
             "placement_id": "sheet-1-drawing-1-anchor-3-picture-1", "media_id": media_id},
        ],
    }]
    assert objects["image_placement_inspection"] == "STANDARD_DRAWING_ANCHORS_CHECKED"
    assert objects["drawings_present"] is True
    assert report["export_compatibility"]["state"] == "RESTRICTIONS_DETECTED"

    monkeypatch.setattr(diagnostics, "MAX_REPORTED_IMAGE_PLACEMENTS", 1)
    limited = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)["embedded_objects"]
    assert limited["image_placement_inspection"] == "INCOMPLETE"
    assert limited["identifiable_embedded_image_placements"] == 3
    assert len(limited["image_placements_by_worksheet"][0]["placements"]) == 1


def test_report_flags_unsupported_features_and_sparse_area_without_expanding_cells(tmp_path):
    book = Workbook()
    book.active["C200000"] = 3
    book.active.protection.sheet = True
    workbook = _save(tmp_path / "restricted.xlsx", book)
    _rewrite_package(workbook, {}, {
        "xl/charts/chart1.xml": b"<chart/>",
        "xl/externalLinks/externalLink1.xml": b"<externalLink/>",
        "xl/embeddings/object.bin": b"fictional object",
        "xl/vbaProject.bin": b"fictional metadata fixture",
        "xl/pivotTables/pivotTable1.xml": b"<pivotTable/> in a fictional fixture",
    })

    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)
    sheet = report["worksheets"]["details"][0]
    assert sheet["observed_dimensions"] == {"max_row": 200_000, "max_column": 3}
    assert sheet["cell_record_count"] == sheet["populated_cell_count"] == 1
    objects = report["embedded_objects"]
    assert all(objects[kind] for kind in ("charts_present", "external_links_present",
                                         "embedded_objects_present", "macros_present"))
    assert objects["other_unsupported_features"] == ["pivot_tables"]
    assert set(report["export_compatibility"]["restrictions"]) == {
        "UNSUPPORTED_PACKAGE_FEATURES", "EXPORT_WORKSHEET_AREA_LIMIT", "PROTECTED_DESTINATION_WORKSHEET",
    }


def test_chart_sheet_is_reported_separately_from_worksheets(tmp_path):
    book = Workbook()
    book.active["A1"] = 12
    chart = BarChart()
    chart.add_data(Reference(book.active, min_col=1, min_row=1, max_row=1))
    book.create_chartsheet("Fictional chart tab").add_chart(chart)
    report = diagnostics.inspect_workbook_compatibility(_save(tmp_path / "chart.xlsx", book), SCHEMA)

    assert report["worksheets"]["worksheet_count"] == 1
    assert report["worksheets"]["other_sheet_count"] == 1
    assert report["embedded_objects"]["charts_present"] is True
    assert "non_worksheet_sheets" in report["embedded_objects"]["other_unsupported_features"]
    assert report["export_compatibility"]["state"] == "RESTRICTIONS_DETECTED"


def test_detected_cell_image_metadata_leaves_export_compatibility_indeterminate(tmp_path):
    workbook = _save(tmp_path / "fictional-rich-data.xlsx", Workbook())
    _rewrite_package(workbook, {}, {"xl/richData/richValue.xml": b"<fictionalRichData/>"})

    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)
    assert report["embedded_objects"]["image_placement_inspection"] == "INCOMPLETE"
    assert report["export_compatibility"]["state"] == "INDETERMINATE"
    assert report["export_compatibility"]["unverified_features"] == ["rich_data_or_cell_images"]


def test_orphan_drawing_metadata_leaves_image_inspection_incomplete(tmp_path):
    workbook = _save(tmp_path / "fictional-orphan-drawing.xlsx", Workbook())
    _rewrite_package(workbook, {}, {"xl/drawings/drawing1.xml": b"<fictionalDrawing/>"})

    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)
    inventory = report["embedded_objects"]
    assert inventory["drawings_present"] is True
    assert inventory["image_placement_inspection"] == "INCOMPLETE"
    assert inventory["image_placements_by_worksheet"] == []


def test_upload_snapshot_and_cli_use_the_same_inspection():
    from_path = diagnostics.inspect_workbook_compatibility(SAMPLE, SCHEMA)
    from_upload = diagnostics.inspect_workbook_compatibility_bytes(SAMPLE.read_bytes(), SCHEMA.read_bytes())
    for report in (from_path, from_upload):
        assert report["workbook"].pop("inspection_seconds") >= 0
    assert from_upload == from_path


def test_missing_configured_sheets_are_reported_without_names(tmp_path):
    workbook = _save(tmp_path / "different.xlsx", Workbook())
    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)["schema_compatibility"]
    assert report["state"] == "UNSUPPORTED"
    assert report["configured_worksheet_count"] == report["missing_configured_worksheets"] == 4
    assert report["configured_worksheets_found"] == report["applicable_rule_coverage"]["total_candidate_checks"] == 0
    assert report["additional_worksheet_indices"] == [1]


def test_matching_name_without_data_leaves_compatibility_indeterminate(tmp_path):
    book = Workbook()
    book.active.title = "Fictional records"
    book.active["A1"] = "Header only"
    schema = _schema(tmp_path / "schema.json", book.active.title)
    workbook = _save(tmp_path / "header-only.xlsx", book)

    result = diagnostics.inspect_workbook_compatibility(workbook, schema)["schema_compatibility"]
    assert result["configured_worksheets_found"] == 1
    assert result["state"] == "INDETERMINATE"
    assert result["applicable_rule_coverage"]["total_candidate_checks"] == 0


@pytest.mark.parametrize("amount, checks", [(-3, 1), ("Fictional invalid amount", 0), (None, 0)])
def test_recognized_layout_is_compatible_independent_of_data_values(tmp_path, amount, checks):
    book = Workbook()
    book.active.title = "Fictional records"
    book.active.append(["  Fictional identifier ", "FICTIONAL AMOUNT"])
    book.active.append(["Fictional ID", amount])
    schema = _schema(tmp_path / "schema.json", book.active.title)
    workbook = _save(tmp_path / "typed-data.xlsx", book)

    result = diagnostics.inspect_workbook_compatibility(workbook, schema)["schema_compatibility"]
    assert result["state"] == "COMPATIBLE"
    assert result["configured_table_coverage"][0]["observed_data_rows"] == 1
    assert result["applicable_rule_coverage"]["positive_number_checks"] == checks
    [_, amount_coverage] = result["configured_table_coverage"][0]["fields"]
    assert amount_coverage["missing_required_cells"] == (amount is None)
    assert amount_coverage["type_mismatches"] == isinstance(amount, str)


def test_correct_worksheet_name_with_unrelated_headers_is_unsupported(tmp_path):
    book = Workbook()
    book.active.title = "Fictional records"
    book.active.append(["Unrelated heading", "Another unrelated heading"])
    book.active.append(["Fictional ID", 10])
    schema = _schema(tmp_path / "schema.json", book.active.title)
    workbook = _save(tmp_path / "unrelated.xlsx", book)

    result = diagnostics.inspect_workbook_compatibility(workbook, schema)["schema_compatibility"]
    assert result["state"] == "UNSUPPORTED"
    assert result["configured_worksheets_found"] == 1
    assert result["recognized_data_worksheets"] == 0
    assert result["applicable_rule_coverage"]["total_candidate_checks"] == 0


@pytest.mark.parametrize("gap", ["missing_sheet", "shifted_required_header", "missing_overview"])
def test_missing_required_layout_is_partially_compatible(tmp_path, gap):
    book = load_workbook(SAMPLE)
    if gap == "missing_sheet":
        del book["Requests"]
    elif gap == "missing_overview":
        del book["Overview"]
    else:
        book["Requests"]["F6"] = None
        book["Requests"]["J6"] = "Due Date"
    workbook = _save(tmp_path / "partial.xlsx", book)

    result = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)["schema_compatibility"]
    assert result["state"] == "PARTIALLY_COMPATIBLE"
    assert result["recognized_data_worksheets"] == (3 if gap == "missing_overview" else 2)
    assert result["applicable_rule_coverage"]["total_candidate_checks"] > 0


def test_recognized_header_only_template_has_zero_candidate_checks(tmp_path):
    book = Workbook()
    book.active.title = "Fictional records"
    book.active.append(["Fictional Identifier", "Fictional Amount"])
    schema = _schema(tmp_path / "schema.json", book.active.title)
    workbook = _save(tmp_path / "header-only.xlsx", book)

    result = diagnostics.inspect_workbook_compatibility(workbook, schema)["schema_compatibility"]
    assert result["state"] == "COMPATIBLE"
    assert result["applicable_rule_coverage"]["total_candidate_checks"] == 0


def test_schema_without_layout_expectations_cannot_use_matching_data_types_as_evidence(tmp_path):
    book = Workbook()
    book.active.title = "Fictional records"
    book.active.append(["Fictional Identifier", "Fictional Amount"])
    book.active.append(["Fictional ID", 3])
    workbook = _save(tmp_path / "fictional-legacy.xlsx", book)
    schema = _schema(tmp_path / "schema.json", "Fictional records")
    rules = json.loads(schema.read_text(encoding="utf-8"))
    del rules["sheets"]["Fictional records"]["layout"]
    schema.write_text(json.dumps(rules), encoding="utf-8")

    result = diagnostics.inspect_workbook_compatibility(workbook, schema)["schema_compatibility"]
    assert result["state"] == "INDETERMINATE"
    assert result["configured_table_layouts"] == [{"worksheet_index": 1, "state": "NO_HEADER_EXPECTATIONS"}]
    assert result["applicable_rule_coverage"]["total_candidate_checks"] == 0


def test_invalid_schema_keeps_workbook_metrics_and_sanitizes_reporting(tmp_path):
    schema = tmp_path / "Fictional private schema path.json"
    schema.write_text('{"schema_version":"1","sheets":{"Fictional private marker":false}}', encoding="utf-8")
    result = _run("--workbook", SAMPLE, "--schema", schema)
    assert result.returncode == 0, result.stderr
    report = json.loads(result.stdout)
    assert report["worksheets"]["worksheet_count"] == 5
    assert report["schema_compatibility"] == {"state": "INDETERMINATE", "reason": "SCHEMA_INVALID_OR_UNSUPPORTED"}
    assert "Fictional private" not in result.stdout + result.stderr


def test_malformed_workbook_returns_a_sanitized_failure(tmp_path):
    workbook = tmp_path / "Fictional sensitive workbook.xlsx"
    workbook.write_bytes(b"Fictional sensitive contents")
    output = tmp_path / "sanitized.json"
    result = _run("--workbook", workbook, "--output", output)

    assert result.returncode == 1
    payload = output.read_text(encoding="utf-8")
    report = json.loads(payload)
    assert report["workbook"]["extraction_status"] == "FAILED"
    assert report["workbook"]["source_integrity"] == "UNCHANGED"
    assert report["workbook"]["failure_code"] == "MALFORMED_OR_UNSUPPORTED_XLSX"
    assert report["schema_compatibility"]["state"] == report["export_compatibility"]["state"] == "INDETERMINATE"
    assert "Fictional sensitive" not in payload + result.stderr + result.stdout
    assert str(tmp_path) not in payload + result.stderr + result.stdout


def test_successful_report_never_contains_workbook_text(tmp_path):
    book = Workbook()
    book.active.title = "Fictional private worksheet"
    book.active.append(["Fictional Header", "Fictional amount"])
    book.active.append(["Fictional Employee X32", 808080])
    book.active["C3"] = '=LEN("Fictional formula contents")'
    book.active["C2"].comment = Comment("Fictional confidential comment", "Fictional author")
    schema = _schema(tmp_path / "Fictional private schema.json", book.active.title)
    workbook = _save(tmp_path / "Fictional private file.xlsx", book)
    before = workbook.read_bytes()
    output = tmp_path / "summary.json"

    result = _run("--workbook", workbook, "--schema", schema, "--output", output)
    assert result.returncode == 0, result.stderr
    payload = output.read_text(encoding="utf-8")
    report = json.loads(payload)
    assert report["worksheets"]["details"][0]["index"] == 1
    assert report["workbook"]["sha256_before"] == report["workbook"]["sha256_after"] == sha256(before).hexdigest()
    for marker in ("Fictional", "808080", str(tmp_path)):
        assert marker not in payload + result.stdout + result.stderr
    assert workbook.read_bytes() == before


@pytest.mark.parametrize("kind", ["workbook", "schema", "hard_link", "existing_report"])
def test_output_collision_is_rejected_before_writing(tmp_path, kind):
    workbook = _save(tmp_path / "Fictional input.xlsx", Workbook())
    schema = _schema(tmp_path / "Fictional schema.json", "Sheet")
    output = {"workbook": workbook, "schema": schema}.get(kind, tmp_path / "Fictional report.json")
    if kind == "hard_link":
        try:
            os.link(workbook, output)
        except (NotImplementedError, OSError) as error:
            pytest.skip(f"Test directory does not support hard links: {error}")
    elif kind == "existing_report":
        output.write_text("Existing fictional output", encoding="utf-8")
    before = {path: path.read_bytes() for path in (workbook, schema, output)}

    result = _run("--workbook", workbook, "--schema", schema, "--output", output)

    assert result.returncode == 2
    assert "Output path" in result.stderr or "Output file already exists" in result.stderr
    assert "Fictional" not in result.stderr and str(tmp_path) not in result.stderr
    assert {path: path.read_bytes() for path in before} == before


def test_bounded_inspection_leaves_oversized_workbook_unverified(monkeypatch):
    monkeypatch.setattr(diagnostics, "MAX_FILE_BYTES", 100)
    report = diagnostics.inspect_workbook_compatibility(SAMPLE, SCHEMA)
    assert report["workbook"]["failure_code"] == "FILE_SIZE_LIMIT"
    assert report["workbook"]["source_integrity"] == "UNVERIFIED"
    assert report["workbook"]["sha256_before"] is None
    assert report["worksheets"] is None
    assert report["export_compatibility"]["state"] == "INDETERMINATE"


def test_bounded_cell_records_fail_without_guessing_worksheet_shape(monkeypatch):
    monkeypatch.setattr(diagnostics, "MAX_CELLS", 1)
    report = diagnostics.inspect_workbook_compatibility(SAMPLE, SCHEMA)
    assert report["workbook"]["failure_code"] == "CELL_RECORD_LIMIT"
    assert report["workbook"]["source_integrity"] == "UNCHANGED"
    assert report["worksheets"] is None


def test_large_schema_workload_does_not_invalidate_structural_metrics(monkeypatch):
    monkeypatch.setattr(diagnostics, "MAX_SCHEMA_CHECK_WORK", 1)
    report = diagnostics.inspect_workbook_compatibility(SAMPLE, SCHEMA)

    assert report["workbook"]["extraction_status"] == "SUCCESS"
    assert report["worksheets"]["worksheet_count"] == 5
    assert report["schema_compatibility"]["state"] == "COMPATIBLE"
    assert report["schema_compatibility"]["rule_coverage_limitation"] == "SCHEMA_COVERAGE_LIMIT"
    assert report["schema_compatibility"]["applicable_rule_coverage"] is None
    assert report["schema_compatibility"]["configured_worksheets_found"] == 4


def test_xml_dtd_is_rejected_even_with_utf16_encoding(tmp_path):
    workbook = _save(tmp_path / "fictional-dtd.xlsx", Workbook())
    xml = ('<?xml version="1.0" encoding="UTF-16"?>'
           '<!DOCTYPE worksheet [<!ENTITY marker "Fictional entity">]>'
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           '<sheetData>&marker;</sheetData></worksheet>')
    _rewrite_package(workbook, {SHEET_XML: lambda data: xml.encode("utf-16")})

    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)
    assert report["workbook"]["failure_code"] == "XML_DTD_UNSUPPORTED"
    assert report["schema_compatibility"]["state"] == "INDETERMINATE"
    assert "Fictional entity" not in json.dumps(report)


def test_a_changed_source_discards_inspection_results(tmp_path, monkeypatch):
    workbook = _save(tmp_path / "fictional-volatile.xlsx", Workbook())
    inspect = diagnostics._inspect_package

    def change_after_read(*args):
        report = inspect(*args)
        with workbook.open("ab") as stream:
            stream.write(b"fictional concurrent change")
        return report

    monkeypatch.setattr(diagnostics, "_inspect_package", change_after_read)
    report = diagnostics.inspect_workbook_compatibility(workbook, SCHEMA)
    file = report["workbook"]
    assert file["sha256_before"] != file["sha256_after"]
    assert file["source_integrity"] == "CHANGED"
    assert file["extraction_status"] == "FAILED"
    assert report["worksheets"] is None
    assert report["export_compatibility"]["state"] == "INDETERMINATE"
