"""Offline regression checks for the Phase 5 stabilization patch.

No Gemini API calls are made by these tests.
"""

from hashlib import sha256
from io import BytesIO

from openpyxl import load_workbook

from sheetwise.excel_writer import export_approved_changes

# Reuses the public synthetic setup fixture from test_excel_writer.py.
from test_excel_writer import setup  # noqa: F401


def test_export_audit_hash_matches_exact_downloaded_bytes(setup):
    source, report, schema = setup
    exported = export_approved_changes(source, report, schema)
    audit = exported.audit_dict()
    assert sha256(exported.workbook_bytes).hexdigest() == audit["output_sha256"]
    assert audit["input_sha256"] == sha256(source).hexdigest()
    assert audit["applied_count"] == 2


def test_excel_recalculation_flags_and_formulas_preserved(setup):
    source, report, schema = setup
    exported = export_approved_changes(source, report, schema)
    original = load_workbook(BytesIO(source), data_only=False)
    output = load_workbook(BytesIO(exported.workbook_bytes), data_only=False)
    try:
        assert output.calculation.calcMode == "auto"
        assert output.calculation.fullCalcOnLoad is True
        assert output.calculation.forceFullCalc is True
        assert output.calculation.calcOnSave is True
        for sheet in original.sheetnames:
            left = original[sheet]
            right = output[sheet]
            for row in left:
                for cell in row:
                    if cell.data_type == "f":
                        assert right[cell.coordinate].value == cell.value
    finally:
        original.close()
        output.close()
