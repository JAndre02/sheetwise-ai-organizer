"""Phase 5 tests: never call Gemini or edit the original workbook."""

import copy
from datetime import datetime
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from openpyxl import load_workbook

from sheetwise.excel_writer import (
    ExportError,
    export_approved_changes,
)


SAMPLE = (
    Path(__file__).resolve().parents[1]
    / "samples"
    / "sheetwise_messy_sample.xlsx"
)


@pytest.fixture
def setup():

    content = SAMPLE.read_bytes()
    digest = sha256(content).hexdigest()

    schema = {
        "schema_version": "1.0",
        "sheets": {
            "Expenses": {
                "start_row": 7,
                "last_column": "G",
                "fields": {
                    "D": {
                        "type": "number",
                        "positive": True,
                    },
                    "E": {
                        "type": "date",
                    },
                },
            },
        },
        "ai_matching": {
            "Expenses": {
                "person_column": "B",
                "field_columns": {
                    "amount": "D",
                    "date": "E",
                },
            },
        },
    }

    report = {
        "workbook_sha256": digest,
        "validation_report": {
            "sha256": digest,
            "schema_version": "1.0",
        },
        "match_results": [
            {
                "match_id": "M-001",
                "source_ref": "'Notes'!C7",
                "category": "Expenses",
                "status": "REVIEW_IDENTITY",
                "candidate_rows": [8],
                "matched_person": "Jordan Lee",
                "suggestions": [
                    {
                        "target_ref": "'Expenses'!D8",
                        "field_name": "amount",
                        "action": "ALREADY_PRESENT",
                        "existing_value": 75,
                        "proposed_value": 75.0,
                    },
                    {
                        "target_ref": "'Expenses'!E8",
                        "field_name": "date",
                        "action": "FILL_EMPTY",
                        "existing_value": None,
                        "proposed_value": "2026-11-21",
                    },
                ],
            },
            {
                "match_id": "M-002",
                "source_ref": "'Notes'!C8",
                "category": "Expenses",
                "status": "REVIEW_IDENTITY",
                "candidate_rows": [9],
                "matched_person": "Taylor Reed",
                "suggestions": [
                    {
                        "target_ref": "'Expenses'!D9",
                        "field_name": "amount",
                        "action": "FILL_EMPTY",
                        "existing_value": None,
                        "proposed_value": 90.0,
                    },
                ],
            },
        ],
        "review_decisions": [
            {
                "match_id": "M-001",
                "source_ref": "'Notes'!C7",
                "matched_person": "Jordan Lee",
                "decision": "APPROVED",
                "identity_confirmed": True,
                "approved_changes": [
                    {
                        "target_ref": "'Expenses'!E8",
                        "new_value": "2026-11-21",
                        "source_ref": "'Notes'!C7",
                    },
                ],
            },
            {
                "match_id": "M-002",
                "source_ref": "'Notes'!C8",
                "matched_person": "Taylor Reed",
                "decision": "APPROVED",
                "identity_confirmed": True,
                "approved_changes": [
                    {
                        "target_ref": "'Expenses'!D9",
                        "new_value": 90.0,
                        "source_ref": "'Notes'!C8",
                    },
                ],
            },
        ],
    }

    return content, report, schema


def test_exports_only_two_approved_empty_cells(setup):

    source, report, schema = setup

    result = export_approved_changes(
        source,
        report,
        schema,
    )

    assert result.applied_count == 2

    assert (
        result.input_sha256
        == sha256(source).hexdigest()
    )

    assert (
        result.output_sha256
        != result.input_sha256
    )

    assert [
        c["target_ref"]
        for c in result.changes
    ] == [
        "'Expenses'!E8",
        "'Expenses'!D9",
    ]

    original = load_workbook(BytesIO(source))

    output = load_workbook(
        BytesIO(result.workbook_bytes)
    )

    try:
        assert original["Expenses"]["E8"].value is None
        assert original["Expenses"]["D9"].value is None

        assert (
            output["Expenses"]["E8"].value
            == datetime(2026, 11, 21)
        )

        assert (
            output["Expenses"]["E8"].data_type
            == "d"
        )

        assert output["Expenses"]["D9"].value == 90
        assert output["Expenses"]["D8"].value == 75

        assert output.sheetnames == original.sheetnames

        assert (
            output["Overview"]["C7"].value
            == original["Overview"]["C7"].value
        )

    finally:
        original.close()
        output.close()


def test_refuses_stale_workbook_hash(setup):

    source, report, schema = setup

    report["workbook_sha256"] = "0" * 64

    with pytest.raises(
        ExportError,
        match="SHA-256 mismatch",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_requires_identity_confirmation(setup):

    source, report, schema = setup

    report["review_decisions"][0][
        "identity_confirmed"
    ] = False

    with pytest.raises(
        ExportError,
        match="confirmed identity",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_cannot_write_unmapped_cell(setup):

    source, report, schema = setup

    report["match_results"][0]["suggestions"][1][
        "target_ref"
    ] = "'Expenses'!A8"

    report["review_decisions"][0][
        "approved_changes"
    ][0]["target_ref"] = "'Expenses'!A8"

    with pytest.raises(
        ExportError,
        match="not allowed by field mapping",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_refuses_duplicate_target_even_if_values_agree(setup):

    source, report, schema = setup

    duplicate_match = copy.deepcopy(
        report["match_results"][0]
    )

    duplicate_match["match_id"] = "M-003"

    duplicate_decision = copy.deepcopy(
        report["review_decisions"][0]
    )

    duplicate_decision["match_id"] = "M-003"

    report["match_results"].append(
        duplicate_match
    )

    report["review_decisions"].append(
        duplicate_decision
    )

    with pytest.raises(
        ExportError,
        match="same cell",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_refuses_to_overwrite_cell_modified_since_review(setup):

    source, report, schema = setup

    wb = load_workbook(BytesIO(source))

    wb["Expenses"]["E8"] = datetime(
        2026, 11, 22
    )

    altered = BytesIO()
    wb.save(altered)
    wb.close()

    new_source = altered.getvalue()
    new_hash = sha256(new_source).hexdigest()

    report["workbook_sha256"] = new_hash

    report["validation_report"]["sha256"] = new_hash

    with pytest.raises(
        ExportError,
        match="Refusing to overwrite",
    ):
        export_approved_changes(
            new_source,
            report,
            schema,
        )


def test_rejects_invalid_date_and_incorrect_model_value(setup):

    source, report, schema = setup

    report["match_results"][0]["suggestions"][1][
        "proposed_value"
    ] = "2026-02-30"

    report["review_decisions"][0][
        "approved_changes"
    ][0]["new_value"] = "2026-02-30"

    with pytest.raises(
        ExportError,
        match="Invalid ISO date",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )


def test_blocks_embedded_drawings_without_exposing_or_modifying_content(
    setup,
):

    source, report, schema = setup

    out = BytesIO()

    with (
        ZipFile(BytesIO(source)) as original,
        ZipFile(out, "w", ZIP_DEFLATED) as target,
    ):
        for item in original.infolist():
            target.writestr(
                item,
                original.read(item.filename),
            )

        target.writestr(
            "xl/drawings/unsupported.xml",
            "<x/>",
        )

    with pytest.raises(
        ExportError,
        match="Unsupported workbook feature",
    ):
        export_approved_changes(
            out.getvalue(),
            report,
            schema,
        )


def test_fails_if_approved_value_is_changed_after_review(setup):

    source, report, schema = setup

    report["review_decisions"][1][
        "approved_changes"
    ][0]["new_value"] = 999

    with pytest.raises(
        ExportError,
        match="reviewed proposal",
    ):
        export_approved_changes(
            source,
            report,
            schema,
        )
