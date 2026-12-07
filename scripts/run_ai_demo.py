
"""Run offline classification or an explicit Gemini request.

From repository root:
    python scripts/run_ai_demo.py
    python scripts/run_ai_demo.py --live
"""

import argparse
import hashlib
import json
import os
from pathlib import Path

from sheetwise.ai_classifier import (
    call_gemini,
    collect_notes,
    make_prompt,
    validate_response,
)
from sheetwise.excel_reader import extract_workbook, extract_workbook_bytes, read_workbook_bytes
from sheetwise.output_paths import check_output_paths
from sheetwise.proposal_loading import read_proposal_bytes


ROOT = Path(__file__).resolve().parents[1]

SAMPLE = (
    ROOT / "samples" / "sheetwise_messy_sample.xlsx"
)
LIVE_SAMPLE_SHA256 = "c193c0b70a359bd84e2d91447d3c735f2d5e4a9cc102e53f03219dadec649bb7"

SCHEMA = ROOT / "config" / "generic_schema.json"

FIXTURE = (
    ROOT / "samples" / "ai_demo_response.json"
)


def main() -> None:

    parser = argparse.ArgumentParser()

    parser.add_argument(
        "--live",
        action="store_true",
        help="Allow a Gemini text request for the verified fictional workbook",
    )

    parser.add_argument(
        "--max-notes",
        type=int,
        default=2,
        help="Maximum 1-5 notes; default 2",
    )

    parser.add_argument(
        "--refresh",
        action="store_true",
        help="Request new results even when cached",
    )

    parser.add_argument(
        "--output",
        type=Path,
        default=ROOT / "results" / "ai_proposals.json",
    )

    args = parser.parse_args()

    dotenv_path = ROOT / ".env"
    input_paths = (SAMPLE, SCHEMA, FIXTURE, Path(__file__), dotenv_path)
    try:
        check_output_paths(outputs=(args.output,), inputs=input_paths)
    except ValueError as error:
        parser.error(str(error))

    if args.live:
        try:
            workbook_bytes = read_workbook_bytes(SAMPLE)
        except (OSError, ValueError):
            parser.error("Live text mode could not read the approved fictional workbook.")
        if hashlib.sha256(workbook_bytes).hexdigest() != LIVE_SAMPLE_SHA256:
            parser.error("Live text mode requires the approved fictional workbook SHA-256.")
        extraction = extract_workbook_bytes(workbook_bytes, filename=SAMPLE.name)
    else:
        extraction = extract_workbook(SAMPLE)

    schema = (
        json.loads(SCHEMA.read_text(encoding="utf-8"))
        if SCHEMA.is_file()
        else None
    )

    notes = collect_notes(
        extraction,
        schema,
        max_notes=args.max_notes,
    )

    print(
        f"Selected {len(notes)} notes; "
        f"live={args.live}"
    )

    if not notes:
        print(
            "No notes selected. "
            "No API request was made."
        )
        return

    # ------------------------------------------
    # Live Gemini mode
    # ------------------------------------------

    if args.live:

        from dotenv import load_dotenv

        load_dotenv(dotenv_path)

        model = os.getenv(
            "GEMINI_MODEL",
            "gemini-3.5-flash-lite",
        )

        cache_key = hashlib.sha256(
            (model + make_prompt(notes)).encode("utf-8")
        ).hexdigest()

        cache_path = (
            ROOT
            / "results"
            / "ai_cache"
            / f"{cache_key}.json"
        )

        try:
            check_output_paths(outputs=(args.output, cache_path), inputs=input_paths)
        except ValueError as error:
            parser.error(str(error))

        if cache_path.exists() and not args.refresh:

            try:
                raw = read_proposal_bytes(cache_path).decode("utf-8-sig")
            except ValueError as error:
                parser.error(str(error))
            except OSError:
                parser.error("The cached text response could not be read.")

            tokens = {
                "input_tokens": None,
                "output_tokens": None,
            }

            print(
                "Using cached Gemini response. "
                "0 new API requests."
            )

        else:

            print(
                "Calling Gemini with fictional notes..."
            )

            raw, tokens = call_gemini(
                notes,
                model=model,
            )

            # Never cache an invalid response.
            validate_response(raw, notes)

            cache_path.parent.mkdir(
                parents=True,
                exist_ok=True,
            )

            cache_path.write_text(
                raw,
                encoding="utf-8",
            )

        print(f"Usage: {tokens}")

    # ------------------------------------------
    # Offline demonstration mode
    # ------------------------------------------

    else:

        try:
            raw = read_proposal_bytes(FIXTURE).decode("utf-8-sig")
        except ValueError as error:
            parser.error(str(error))
        except OSError:
            parser.error("The offline text fixture could not be read.")

        print(
            "OFFLINE demonstration: "
            "0 Gemini requests, 0 API tokens."
        )

    # ------------------------------------------
    # Validate and save output
    # ------------------------------------------

    batch = validate_response(raw, notes)

    args.output.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    args.output.write_text(
        json.dumps(
            batch.model_dump(),
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    print(
        f"{len(batch.proposals)} review-only "
        f"proposals saved to: {args.output}"
    )


if __name__ == "__main__":
    main()
