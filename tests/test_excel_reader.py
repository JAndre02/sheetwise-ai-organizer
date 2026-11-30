from datetime import datetime
from pathlib import Path
from zipfile import BadZipFile

import pytest
from openpyxl import Workbook
from openpyxl.comments import Comment

from sheetwise import extract_workbook

SAMPLE = Path(__file__).resolve().parents[1] / "samples" / "sheetwise_messy_sample.xlsx"


def test_synthetic_example_has_all_five_sheets():
    result = extract_workbook(SAMPLE)
    assert [sheet.name for sheet in result.sheets] == [
        "Overview", "Expenses", "Schedule Changes", "Requests", "Notes"
    ]
    assert result.to_dict()["sheet_count"] == 5
    assert result.to_dict()["cell_count"] > 50


def test_overview_title_and_formulas_preserved():
    result = extract_workbook(SAMPLE)
    overview = result.sheets[0]
    by_coord = {cell.coordinate: cell for cell in overview.cells}
    assert "SHEETWISE" in by_coord["A1"].value
    assert overview.formula_count >= 1
    assert any(cell.kind == "formula" and cell.value.startswith("=") for cell in overview.cells)
    assert by_coord["A1"].source == "'Overview'!A1"


def test_detects_pasted_text_outside_table():
    result = extract_workbook(SAMPLE)
    expense_cells = {cell.coordinate: cell for cell in result.sheets[1].cells}
    assert "Jordan" in expense_cells["I7"].value
    assert expense_cells["I7"].source == "'Expenses'!I7"


def test_missing_fields_remain_missing_not_invented():
    result = extract_workbook(SAMPLE)
    expenses = result.sheets[1]
    coordinates = {cell.coordinate for cell in expenses.cells}
    assert "A8" not in coordinates  # missing expense identifier
    assert "D9" not in coordinates  # missing amount


def test_json_output_does_not_contain_datetime_objects():
    result = extract_workbook(SAMPLE)
    expense_dates = [c for c in result.sheets[1].cells if c.kind == "date_or_time"]
    assert expense_dates
    assert all(isinstance(c.value, str) for c in expense_dates)


def test_custom_workbook_captures_comment_and_formula(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "My Sample"
    sheet["A1"] = "Title"
    sheet["B3"] = 123
    sheet["B3"].comment = Comment("An explanatory note", "Fictional")
    sheet["C3"] = "=B3*2"
    sheet["D3"] = datetime(2026, 11, 29)
    path = tmp_path / "example.xlsx"
    book.save(path)

    result = extract_workbook(path)
    cells = {cell.coordinate: cell for cell in result.sheets[0].cells}
    assert cells["B3"].comment == "An explanatory note"
    assert cells["B3"].kind == "number"
    assert cells["C3"].kind == "formula"
    assert cells["C3"].value == "=B3*2"
    assert cells["D3"].kind == "date_or_time"
    assert result.sheets[0].comment_count == 1
    assert result.sheets[0].formula_count == 1
    assert cells["C3"].source == "'My Sample'!C3"


def test_rejects_wrong_file_type_and_missing_files(tmp_path):
    fake_csv = tmp_path / "fake.csv"
    fake_csv.write_text("hello", encoding="utf8")
    with pytest.raises(ValueError, match="Only .xlsx"):
        extract_workbook(fake_csv)
    with pytest.raises(FileNotFoundError):
        extract_workbook(tmp_path / "missing.xlsx")


def test_rejects_excessively_large_declared_worksheet_area(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "hi"
    sheet["D100"] = "end"
    path = tmp_path / "oversized.xlsx"
    book.save(path)
    with pytest.raises(ValueError, match="inspected cell area"):
        extract_workbook(path, max_worksheet_cells=100)


def test_reader_does_not_modify_source():
    original = SAMPLE.read_bytes()
    extract_workbook(SAMPLE)
    assert SAMPLE.read_bytes() == original
