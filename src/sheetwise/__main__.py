
"""Command-line interface for SheetWise."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

from .excel_reader import extract_workbook
from .output_paths import check_output_paths
from .validation import load_schema, validate_workbook


def main() -> int:

    parser = argparse.ArgumentParser(
        description="Inspect and validate a synthetic Excel workbook"
    )

    parser.add_argument(
        "workbook",
        type=Path,
        help="Path to the .xlsx workbook",
    )

    parser.add_argument(
        "--output",
        type=Path,
        help="Optional JSON output path",
    )

    parser.add_argument(
        "--validate",
        action="store_true",
        help="Run schema-based validation",
    )

    parser.add_argument(
        "--schema",
        type=Path,
        default=Path("config/generic_schema.json"),
        help="Validation schema path",
    )

    args = parser.parse_args()

    if args.output:
        try:
            check_output_paths(
                outputs=(args.output,),
                inputs=(args.workbook, args.schema, Path(__file__)),
            )
        except ValueError as exc:
            parser.error(str(exc))

    try:
        extraction = extract_workbook(args.workbook)

    except Exception as exc:
        print(
            f"Extraction failed: {type(exc).__name__}: {exc}",
            file=sys.stderr,
        )
        return 2

    print(
        f"Workbook: {extraction.filename} | "
        f"sheets: {len(extraction.sheets)}"
    )

    for sheet in extraction.sheets:
        print(
            f"  {sheet.name}: "
            f"{len(sheet.cells)} source cells, "
            f"{sheet.formula_count} formulas, "
            f"{sheet.comment_count} comments"
        )

    if extraction.warnings:
        print("Uninspected content warnings:")

        for warning in extraction.warnings:
            print("  - " + warning)

    result = extraction.to_dict()

    if args.validate:

        try:
            schema = load_schema(args.schema)
            report = validate_workbook(extraction, schema)

        except (OSError, ValueError, KeyError, TypeError) as exc:
            print(
                f"Validation failed: {type(exc).__name__}: {exc}",
                file=sys.stderr,
            )
            return 2

        result = report.to_dict()

        print(
            f"Validation findings: {len(report.findings)}"
        )

        for finding in report.findings:
            print(
                f"  [{finding.severity}] "
                f"{finding.rule_id}: "
                f"{finding.source_refs[0]}"
            )

    if args.output:

        args.output.parent.mkdir(
            parents=True,
            exist_ok=True,
        )

        args.output.write_text(
            json.dumps(
                result,
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )

        print(
            f"JSON report saved: {args.output}"
        )

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
