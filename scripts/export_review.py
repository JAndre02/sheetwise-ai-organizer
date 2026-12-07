
"""Export an approved SheetWise review without Gemini.

Run from repository root:
    python scripts/export_review.py --review results/sheetwise_review_report.json
"""

import argparse
import json
from pathlib import Path

from sheetwise.excel_reader import read_workbook_bytes
from sheetwise.excel_writer import (
    export_approved_changes,
    revalidate_export,
)
from sheetwise.output_paths import check_output_paths
from sheetwise.validation import load_schema


ROOT = Path(__file__).resolve().parents[1]


def main() -> int:

    parser = argparse.ArgumentParser()

    parser.add_argument(
        "--workbook",
        type=Path,
        default=ROOT / "samples" / "sheetwise_messy_sample.xlsx",
    )

    parser.add_argument(
        "--review",
        type=Path,
        required=True,
    )

    parser.add_argument(
        "--schema",
        type=Path,
        default=ROOT / "config" / "generic_schema.json",
    )

    parser.add_argument(
        "--output",
        type=Path,
        default=ROOT / "results" / "sheetwise_organized.xlsx",
    )

    args = parser.parse_args()

    try:
        audit_path = args.output.with_suffix(".audit.json")
        check_output_paths(
            outputs=(args.output, audit_path),
            inputs=(args.workbook, args.review, args.schema, Path(__file__)),
        )
    except ValueError as error:
        parser.error(str(error))

    try:
        report = json.loads(args.review.read_text(encoding="utf-8"))
        schema = load_schema(args.schema)
        result = export_approved_changes(
            read_workbook_bytes(args.workbook),
            report,
            schema,
        )

        validation = revalidate_export(
            result,
            report,
            schema,
        )

    except (OSError, ValueError) as error:
        parser.error(str(error))

    args.output.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    args.output.write_bytes(
        result.workbook_bytes
    )

    audit_path.write_text(
        json.dumps(
            {
                "export": result.audit_dict(),
                "revalidation": validation,
            },
            indent=2,
        ),
        encoding="utf-8",
    )

    print(f"New workbook: {args.output}")
    print(f"Audit report: {audit_path}")
    print(
        f"Applied {result.applied_count} cell changes"
    )

    print(
        f"Findings: "
        f"{validation['original_finding_count']} before, "
        f"{validation['remaining_finding_count']} after; "
        f"{len(validation['resolved_findings'])} resolved"
    )

    print(
        "Other findings still require review; "
        "export is not a fully validated workbook"
    )

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
