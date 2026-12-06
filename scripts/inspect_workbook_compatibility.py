"""Write an anonymous, offline compatibility report for a local XLSX workbook."""

import argparse
import json
from pathlib import Path
import sys

from sheetwise.output_paths import check_output_paths
from sheetwise.workbook_compatibility import inspect_workbook_compatibility


DEFAULT_SCHEMA = Path(__file__).resolve().parents[1] / "config" / "generic_schema.json"


class _Parser(argparse.ArgumentParser):
    def error(self, message):
        # argparse's default error can echo an unrecognized input path.
        self.print_usage(sys.stderr)
        self.exit(2, "Invalid arguments. Use --help for the available options.\n")


def main() -> int:
    parser = _Parser(prog="inspect_workbook_compatibility.py", description=__doc__, allow_abbrev=False)
    parser.add_argument("--workbook", type=Path, required=True, help="Path to a local .xlsx workbook")
    parser.add_argument("--schema", type=Path, default=DEFAULT_SCHEMA, help="Optional schema JSON path")
    parser.add_argument("--output", type=Path, help="New JSON report path; omit to print the report")
    args = parser.parse_args()

    if args.output is not None:
        try:
            check_output_paths(outputs=(args.output,), inputs=(args.workbook, args.schema, Path(__file__)))
        except ValueError:
            parser.exit(2, "Output path is unsafe or conflicts with an input.\n")

    try:
        report = inspect_workbook_compatibility(args.workbook, args.schema)
        payload = json.dumps(report, indent=2, allow_nan=False) + "\n"
    except Exception:
        parser.exit(1, "Workbook inspection could not be completed.\n")

    if args.output is None:
        sys.stdout.write(payload)
    else:
        try:
            args.output.parent.mkdir(parents=True, exist_ok=True)
            # Exclusive creation also protects inputs if an alias appeared after the preflight check.
            with args.output.open("x", encoding="utf-8") as stream:
                stream.write(payload)
        except FileExistsError:
            parser.exit(2, "Output file already exists. Choose a new report path.\n")
        except (OSError, ValueError):
            parser.exit(2, "The diagnostic report could not be written.\n")

    return int(report["workbook"]["extraction_status"] == "FAILED")


if __name__ == "__main__":
    raise SystemExit(main())
