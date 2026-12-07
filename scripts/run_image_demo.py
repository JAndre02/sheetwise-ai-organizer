"""Compare the bundled fictional supporting letter offline or with one explicit Gemini request."""

import argparse
import json
from pathlib import Path
from uuid import uuid4

from pydantic import ValidationError

from sheetwise.document_evidence import (
    load_document_fixture, load_offline_interpretation, read_fixture_workbook, read_interpretation_bytes,
)
from sheetwise.document_interpreter import DocumentInterpretation, compare_document
from sheetwise.gemini_vision import run_live_inference
from sheetwise.image_extractor import ImageExtractionError
from sheetwise.output_paths import check_output_paths


ROOT = Path(__file__).resolve().parents[1]
RESULTS = ROOT / "results"
WORKBOOK = ROOT / "samples" / "sheetwise_image_demo.xlsx"
RESPONSE = ROOT / "samples" / "image_demo_response.json"
SCHEMA = ROOT / "config" / "generic_schema.json"

# Authored separately from the response fixture and kept out of any inference path.
LETTER_GROUND_TRUTH = {
    "document_type": "supporting_letter",
    "employee_name": "Alex Example",
    "employee_id": "DEMO-001",
    "issue_date": None,
    "leave_start": "2026-11-10",
    "leave_end": "2026-11-12",
    "stated_duration_days": 3,
}


def _prepare_report():
    fixture = load_document_fixture(WORKBOOK, SCHEMA)
    report = {
        "read_only": True,
        "preflight": fixture.preflight,
        "designated_document": fixture.image.provenance.to_dict(),
        "interpretation": None,
        "workbook_comparison": None,
        "fictional_ground_truth_comparison": None,
        "human_verification_required": True,
        "review_state": "PENDING_VISUAL_VERIFICATION",
        "correction_eligible": False,
        "limitations": [
            "Evidence excerpts require human visual verification against the selected image.",
            "Inclusive calendar days are independent of the stated duration and do not determine working or payroll days.",
            "This report cannot approve leave, authenticate documents, or supply changes to workbook export.",
        ],
    }
    return report, fixture.image, fixture.record


def _ground_truth_state(field, actual, expected, *, live):
    if not live:
        return "MATCH" if actual == expected else "CONFLICT"
    if actual == expected:
        return "CORRECT"
    if field == "document_type" and actual in {"medical_leave_supporting_letter", "supporting_medical_leave_letter"}:
        return "CORRECT"
    if expected is None:
        return "UNSUPPORTED_OR_FABRICATED"
    if actual is None:
        return "MISSING"
    return "INCORRECT"


def _add_comparison(report, interpretation, record, *, live):
    extracted = interpretation.model_dump(mode="json")
    report["interpretation"] = extracted
    report["workbook_comparison"] = compare_document(interpretation, record)
    report["fictional_ground_truth_comparison"] = {
        name: {"expected": expected, "response": extracted[name],
               "state": _ground_truth_state(name, extracted[name], expected, live=live)}
        for name, expected in LETTER_GROUND_TRUTH.items()
    }


def build_report() -> dict:
    report, _, record = _prepare_report()
    report["response_source"] = "CHECKED_IN_OFFLINE_FIXTURE"
    report["limitations"].insert(0, "The response is a fictional fixture. No model or OCR ran.")
    interpretation = load_offline_interpretation(read_interpretation_bytes(RESPONSE))
    _add_comparison(report, interpretation, record, live=False)
    read_fixture_workbook(WORKBOOK)
    return report


def build_live_report(receipt: Path, raw_response: Path, model_output: Path) -> dict:
    report, image, record = _prepare_report()
    attempt = run_live_inference(image, dotenv_path=ROOT / ".env", receipt=receipt)
    report["response_source"] = "LIVE_GEMINI_VISION" if attempt.raw_response is not None else "LIVE_GEMINI_VISION_ATTEMPT"
    report["limitations"].insert(0, "The ground-truth comparison covers one fictional letter.")
    report["inference"] = attempt.metrics()
    report["structured_response_validation"] = "UNAVAILABLE"
    artifacts = report["artifacts"] = {}
    if receipt.is_file():
        artifacts["request_receipt"] = receipt.name
    if attempt.raw_response is not None:
        with raw_response.open("xb") as output:
            output.write(attempt.raw_response)
        artifacts["raw_response"] = raw_response.name
    if attempt.model_text is not None:
        with model_output.open("xb") as output:
            output.write(attempt.model_text.encode("utf-8"))
        artifacts["model_output"] = model_output.name
        try:
            interpretation = DocumentInterpretation.model_validate_json(attempt.model_text)
        except ValidationError:
            report["structured_response_validation"] = "FAILED"
        else:
            report["structured_response_validation"] = "PASSED"
    try:
        read_fixture_workbook(WORKBOOK)
    except (OSError, ValueError):
        report["source_integrity_after_inference"] = "CHANGED_OR_UNVERIFIED"
    else:
        report["source_integrity_after_inference"] = "UNCHANGED"
        if (attempt.status == "RESPONSE_RECEIVED" and attempt.request_count == 1
                and report["structured_response_validation"] == "PASSED"):
            _add_comparison(report, interpretation, record, live=True)
    return report


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, help="New JSON report path inside results/")
    parser.add_argument("--live", action="store_true", help="Explicitly allow one live Gemini vision inference")
    args = parser.parse_args()
    if args.live and args.output is None:
        parser.error("--live requires a new --output path for the evidence and request receipt.")
    output = args.output or RESULTS / f"image-demo-{uuid4().hex}.json"
    try:
        check_output_paths(outputs=(output,), inputs=(WORKBOOK, RESPONSE, SCHEMA, Path(__file__)))
        resolved = output.resolve()
        if RESULTS.resolve() != RESULTS or not resolved.is_relative_to(RESULTS) or resolved.suffix.lower() != ".json":
            raise ValueError
        artifacts = (resolved.with_suffix(".attempt.json"), resolved.with_suffix(".response.json"),
                     resolved.with_suffix(".model.txt")) if args.live else ()
        check_output_paths(outputs=(resolved, *artifacts), inputs=(WORKBOOK, RESPONSE, SCHEMA, Path(__file__)))
        if any(path.resolve() != path for path in artifacts):
            raise ValueError
    except (OSError, RuntimeError, ValueError):
        parser.exit(2, "Choose a new .json output path inside results/ that does not refer to an input.\n")
    try:
        if any(path.exists() for path in (resolved, *artifacts)):
            raise FileExistsError
        resolved.parent.mkdir(parents=True, exist_ok=True)
        report = build_live_report(*artifacts) if args.live else build_report()
        with resolved.open("x", encoding="utf-8") as stream:
            json.dump(report, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
    except FileExistsError:
        parser.exit(2, "An output or request receipt already exists. Choose a new path for an authorized run.\n")
    except (ValidationError, ImageExtractionError, OSError, ValueError):
        parser.exit(1, "The image demonstration could not complete. Check the bundled fixtures and dependencies.\n")
    if args.live:
        print(f"Gemini vision attempt report saved to {resolved.relative_to(ROOT)}")
        if report["workbook_comparison"] is None:
            parser.exit(1, "Live verification did not produce a complete validated comparison. See the report for status.\n")
    else:
        print(f"Offline fixture evidence report saved to {resolved.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
