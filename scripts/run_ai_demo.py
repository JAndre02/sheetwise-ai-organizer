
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
from sheetwise.excel_reader import extract_workbook
from sheetwise.output_paths import check_output_paths


ROOT = Path(__file__).resolve().parents[1]

SAMPLE = (
    ROOT / "samples" / "sheetwise_messy_sample.xlsx"
)

SCHEMA = ROOT / "config" / "generic_schema.json"

FIXTURE = (
    ROOT / "samples" / "ai_demo_response.json"
)


def main() -> None:

    parser = argparse.ArgumentParser()

    parser.add_argument(
        "--live",
        action="store_true",
        help="Explicitly permit one Gemini API call",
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

    # Public synthetic workbook only.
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

            raw = cache_path.read_text(
                encoding="utf-8"
            )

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

        raw = FIXTURE.read_text(
            encoding="utf-8"
        )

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
