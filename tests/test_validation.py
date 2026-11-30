
"""Tests for the public synthetic workbook only."""

import json
from pathlib import Path

from sheetwise.excel_reader import extract_workbook
from sheetwise.validation import load_schema, validate_workbook


ROOT = Path(__file__).resolve().parents[1]

SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"
SCHEMA = ROOT / "config" / "generic_schema.json"


def _findings():
    report = validate_workbook(
        extract_workbook(SAMPLE),
        load_schema(SCHEMA),
    )

    found = {
        (finding.rule_id, reference)
        for finding in report.findings
        for reference in finding.source_refs
    }

    return report, found


def test_required_fields_are_detected():

    _, findings = _findings()

    assert (
        "MISSING_REQUIRED",
        "'Expenses'!A8",
    ) in findings

    assert (
        "MISSING_REQUIRED",
        "'Expenses'!D9",
    ) in findings

    assert (
        "MISSING_REQUIRED",
        "'Requests'!A9",
    ) in findings

    assert (
        "CONDITIONAL_REQUIRED",
        "'Schedule Changes'!D8",
    ) in findings


def test_invalid_types_and_values_are_detected():

    _, findings = _findings()

    assert (
        "INVALID_TYPE",
        "'Expenses'!D10",
    ) in findings

    assert (
        "INVALID_TYPE",
        "'Expenses'!E13",
    ) in findings

    assert (
        "INVALID_TYPE",
        "'Schedule Changes'!D9",
    ) in findings

    assert (
        "NON_POSITIVE_NUMBER",
        "'Expenses'!D12",
    ) in findings

    assert (
        "INVALID_OPTION",
        "'Requests'!D8",
    ) in findings


def test_duplicate_and_conflicting_rows():

    _, findings = _findings()

    assert (
        "DUPLICATE_ID",
        "'Expenses'!A11",
    ) in findings

    assert (
        "DUPLICATE_ID",
        "'Schedule Changes'!A12",
    ) in findings

    assert (
        "CONFLICTING_DUPLICATE",
        "'Schedule Changes'!A12",
    ) in findings


def test_conditional_and_date_comparison_rules():

    _, findings = _findings()

    assert (
        "CONDITIONAL_EMPTY",
        "'Schedule Changes'!D10",
    ) in findings

    assert (
        "DATE_ORDER",
        "'Requests'!F10",
    ) in findings


def test_detects_overview_discrepancies_and_outside_text():

    _, findings = _findings()

    assert (
        "SUMMARY_ID_COUNT_MISMATCH",
        "'Overview'!B7",
    ) in findings

    assert (
        "SUMMARY_ID_COUNT_MISMATCH",
        "'Overview'!B8",
    ) in findings

    assert (
        "SUMMARY_ID_COUNT_MISMATCH",
        "'Overview'!B9",
    ) in findings

    assert (
        "OUTSIDE_TABLE_CONTENT",
        "'Expenses'!I7",
    ) in findings


def test_valid_values_are_not_flagged():

    _, findings = _findings()

    assert (
        "INVALID_TYPE",
        "'Expenses'!D7",
    ) not in findings

    assert (
        "DATE_ORDER",
        "'Requests'!F7",
    ) not in findings


def test_report_is_json_serializable_and_repeatable():

    extracted = extract_workbook(SAMPLE)
    schema = load_schema(SCHEMA)

    first = validate_workbook(
        extracted,
        schema,
    ).to_dict()

    second = validate_workbook(
        extracted,
        schema,
    ).to_dict()

    assert first == second
    assert first["finding_count"] > 0

    json.dumps(first)
