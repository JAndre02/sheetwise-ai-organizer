"""SheetWise Phase 4: interactive review interface.

No Gemini calls. No Excel modifications.
Run: python -m streamlit run app.py
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory

import streamlit as st

from sheetwise.ai_classifier import (
    ProposalBatch,
    SourceNote,
    validate_response,
)
from sheetwise.excel_reader import (
    WorkbookExtraction,
    extract_workbook,
)
from sheetwise.record_matching import (
    build_review_entry,
    match_proposals,
)
from sheetwise.validation import (
    load_schema,
    validate_workbook,
)
from sheetwise.excel_writer import (
    ExportError,
    export_approved_changes,
    revalidate_export,
)


ROOT = Path(__file__).resolve().parent

SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"
SCHEMA = ROOT / "config" / "generic_schema.json"
OFFLINE_AI = ROOT / "samples" / "ai_demo_response.json"
LIVE_AI = ROOT / "results" / "ai_proposals.json"


def extract_uploaded(uploaded) -> WorkbookExtraction:
    """Extract synthetic upload and delete temporary copy."""

    if uploaded.size > 20_000_000:
        raise ValueError("Workbook exceeds 20 MB safety limit.")

    with TemporaryDirectory() as temp_dir:
        path = Path(temp_dir) / "uploaded.xlsx"
        path.write_bytes(uploaded.getvalue())
        return extract_workbook(path)


def verify_proposal_sources(
    extraction: WorkbookExtraction,
    raw: str,
) -> ProposalBatch:
    """Check AI evidence against the loaded workbook."""

    parsed = ProposalBatch.model_validate_json(raw)

    by_ref: dict[str, str] = {}

    for sheet in extraction.sheets:
        for cell in sheet.cells:

            if (
                cell.kind == "text"
                and isinstance(cell.value, str)
            ):
                by_ref[cell.source] = cell.value

            if cell.comment:
                by_ref[cell.source + "#comment"] = cell.comment

    needed = {
        proposal.source_ref
        for proposal in parsed.proposals
    }

    source_notes = [
        SourceNote(
            source_ref=ref,
            text=by_ref[ref],
        )
        for ref in needed
        if ref in by_ref
    ]

    return validate_response(raw, source_notes)


def get_stable_export_snapshot(
    original_bytes: bytes,
    review_report: dict,
    schema: dict,
) -> dict:
    """Prepare one export per review state.

    The workbook and its audit always share
    the same output SHA-256.
    """

    fingerprint_data = {
        "input_sha256": hashlib.sha256(
            original_bytes
        ).hexdigest(),
        "review_report": review_report,
        "schema": schema,
        "export_version": "phase5-stabilized-v1",
    }

    fingerprint = hashlib.sha256(
        json.dumps(
            fingerprint_data,
            sort_keys=True,
            ensure_ascii=False,
        ).encode("utf-8")
    ).hexdigest()

    saved = st.session_state.get(
        "phase5_export_snapshot"
    )

    if (
        saved is None
        or saved["fingerprint"] != fingerprint
    ):
        exported = export_approved_changes(
            original_bytes,
            review_report,
            schema,
        )

        revalidation = revalidate_export(
            exported,
            review_report,
            schema,
        )

        audit = {
            "export": exported.audit_dict(),
            "revalidation": revalidation,
        }

        saved = {
            "fingerprint": fingerprint,
            "workbook_bytes": exported.workbook_bytes,
            "audit": audit,
            "audit_bytes": json.dumps(
                audit,
                ensure_ascii=False,
                indent=2,
            ).encode("utf-8"),
        }

        st.session_state[
            "phase5_export_snapshot"
        ] = saved

    actual_hash = hashlib.sha256(
        saved["workbook_bytes"]
    ).hexdigest()

    expected_hash = saved[
        "audit"
    ]["export"]["output_sha256"]

    if actual_hash != expected_hash:
        st.session_state.pop(
            "phase5_export_snapshot",
            None,
        )
        raise ExportError(
            "Export integrity check failed: "
            "Excel and audit hashes differ."
        )

    return saved



# -------------------------------------------------
# Page configuration
# -------------------------------------------------

st.set_page_config(
    page_title="SheetWise AI Organizer",
    page_icon="📊",
    layout="wide",
)

st.title("SheetWise AI Organizer")

st.caption(
    "Phase 4: deterministic checks + "
    "AI-proposal review · synthetic data only"
)

st.warning(
    "Synthetic data only. No Gemini calls. "
    "The original Excel workbook is never modified."
)


# -------------------------------------------------
# Input selection
# -------------------------------------------------

with st.sidebar:

    st.header("Input files")

    uploaded = st.file_uploader(
        "Synthetic Excel workbook (.xlsx)",
        type=["xlsx"],
    )

    ai_uploaded = st.file_uploader(
        "Optional AI proposals (.json)",
        type=["json"],
    )

    if uploaded is None:
        st.info("Using the bundled fictional workbook.")

    if ai_uploaded is None and uploaded is not None:
        st.info(
            "Upload matching AI-proposal JSON to "
            "enable the AI review section."
        )


# -------------------------------------------------
# Workbook extraction and deterministic validation
# -------------------------------------------------

try:
    extraction = (
        extract_uploaded(uploaded)
        if uploaded is not None
        else extract_workbook(SAMPLE)
    )

    schema = load_schema(SCHEMA)

    validation = validate_workbook(
        extraction,
        schema,
    )

except Exception as exc:
    st.error(
        f"Cannot analyze workbook: "
        f"{type(exc).__name__}: {exc}"
    )
    st.stop()


st.subheader("Workbook inspection")

col1, col2, col3 = st.columns(3)

col1.metric(
    "Worksheets",
    len(extraction.sheets),
)

col2.metric(
    "Rule findings",
    len(validation.findings),
)

col3.metric(
    "Extraction warnings",
    len(extraction.warnings),
)


if extraction.warnings:

    with st.expander("Extraction limitations"):

        for warning in extraction.warnings:
            st.warning(warning)


with st.expander(
    "Deterministic findings",
    expanded=True,
):

    st.dataframe(
        [
            {
                "Severity": f.severity,
                "Rule": f.rule_id,
                "Location(s)": ", ".join(f.source_refs),
                "Explanation": f.message,
            }
            for f in validation.findings
        ],
        hide_index=True,
        use_container_width=True,
    )


# -------------------------------------------------
# Load AI proposals without making API requests
# -------------------------------------------------

if ai_uploaded is not None:

    raw_ai = ai_uploaded.getvalue().decode("utf-8")
    ai_label = "Uploaded proposals JSON"

elif uploaded is None:

    ai_path = (
        LIVE_AI
        if LIVE_AI.is_file()
        else OFFLINE_AI
    )

    raw_ai = ai_path.read_text(encoding="utf-8")

    ai_label = (
        f"Local file: {ai_path.relative_to(ROOT)}"
    )

else:
    raw_ai = None
    ai_label = "No proposals supplied"


st.subheader("AI-proposal matching")

st.caption(
    ai_label + " · no new model inference"
)


# -------------------------------------------------
# Source validation and matching
# -------------------------------------------------

matches = []

if raw_ai is not None:

    try:
        batch = verify_proposal_sources(
            extraction,
            raw_ai,
        )

        matches = match_proposals(
            extraction,
            batch,
            schema,
        )

    except Exception as exc:

        st.error(
            f"Cannot validate proposals: "
            f"{type(exc).__name__}: {exc}"
        )

        st.warning(
            "Proposals were not used. "
            "Check JSON and evidence references."
        )

else:
    st.info(
        "Only deterministic findings are "
        "available for this workbook."
    )


# -------------------------------------------------
# Human review
# -------------------------------------------------

review_entries = []

run_id = hashlib.sha256(
    (
        extraction.sha256
        + (raw_ai or "")
    ).encode("utf-8")
).hexdigest()[:16]


for result in matches:

    with st.container(border=True):

        st.markdown(
            f"**{result.match_id} — {result.category}**"
        )

        st.write(
            f"**Source:** `{result.source_ref}`"
        )

        st.write(
            f"**AI person:** "
            f"{result.proposed_person or '(not specified)'}"
        )

        st.write(
            f"**Matched row:** "
            f"{result.matched_person or 'No unique match'}"
        )

        st.write(
            f"**Match status:** `{result.status}`"
        )

        for warning in result.warnings:
            st.warning(warning)

        if result.suggestions:

            st.dataframe(
                [
                    {
                        "Target cell": s.target_ref,
                        "Field": s.field_name,
                        "Existing": s.existing_value,
                        "Proposed": s.proposed_value,
                        "Classification": s.action,
                    }
                    for s in result.suggestions
                ],
                hide_index=True,
                use_container_width=True,
            )

        if result.unresolved_fields:

            st.info(
                "Still missing: "
                + ", ".join(result.unresolved_fields)
            )

        # First-name matches require confirmation.
        confirmed = True

        if result.status == "REVIEW_IDENTITY":

            confirmed = st.checkbox(
                f"I confirm that "
                f"{result.proposed_person!r} refers to "
                f"{result.matched_person!r} "
                f"in row {result.candidate_rows[0]}",
                key=(
                    f"confirm_{run_id}_{result.match_id}"
                ),
            )

        label = st.radio(
            f"Review decision for {result.match_id}",
            [
                "PENDING",
                "APPROVE",
                "REJECT",
                "CLARIFY",
            ],
            horizontal=True,
            key=f"decision_{run_id}_{result.match_id}",
        )

        try:

            entry = build_review_entry(
                result,
                label,
                identity_confirmed=confirmed,
            )

            if label == "APPROVE":
                st.success(
                    "Approved for future export; "
                    "original Excel remains unchanged."
                )

        except ValueError as exc:

            st.warning(
                f"Approval blocked: {exc}"
            )

            entry = build_review_entry(
                result,
                "PENDING",
                identity_confirmed=confirmed,
            )

        review_entries.append(entry)


# -------------------------------------------------
# Report generation
# -------------------------------------------------

report = {
    "workbook_sha256": extraction.sha256,
    "validation_report": validation.to_dict(),
    "match_results": [
        result.to_dict()
        for result in matches
    ],
    "review_decisions": review_entries,
    "note": (
        "No Excel file was modified. "
        "Approvals are proposals for Phase 5."
    ),
}


st.subheader("Download review report")

approved = sum(
    entry["decision"] == "APPROVED"
    for entry in review_entries
)

st.write(
    f"{approved} approved proposal(s); "
    "changes are not applied to Excel in Phase 4."
)

st.download_button(
    label="Download reviewed findings (JSON)",
    data=json.dumps(
        report,
        indent=2,
        ensure_ascii=False,
    ),
    file_name="sheetwise_review_report.json",
    mime="application/json",
)

# -------------------------------------------------
# Phase 5.1: Stable Excel and audit downloads
# -------------------------------------------------

st.subheader("Export approved Excel changes")

approved_count = sum(
    entry["decision"] == "APPROVED"
    for entry in review_entries
)

if approved_count == 0:

    st.session_state.pop(
        "phase5_export_snapshot",
        None,
    )

    st.info(
        "Approve a suggested change to enable Excel export."
    )

else:

    try:
        original_bytes = (
            uploaded.getvalue()
            if uploaded is not None
            else SAMPLE.read_bytes()
        )

        snapshot = get_stable_export_snapshot(
            original_bytes,
            report,
            schema,
        )

        audit = snapshot["audit"]

        applied_count = audit[
            "export"
        ]["applied_count"]

        remaining_count = audit[
            "revalidation"
        ]["remaining_finding_count"]

        st.success(
            f"Prepared {applied_count} "
            "approved cell change(s)."
        )

        st.warning(
            f"{remaining_count} validation finding(s) "
            "still require review. "
            "This workbook is not fully validated."
        )

        st.download_button(
            label="Download organized Excel (.xlsx)",
            data=snapshot["workbook_bytes"],
            file_name="sheetwise_organized.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            key="download_organized_excel",
        )

        st.download_button(
            label="Download export audit (.json)",
            data=snapshot["audit_bytes"],
            file_name="sheetwise_export_audit.json",
            mime="application/json",
            key="download_export_audit",
        )

        st.caption(
            "Both downloads refer to the same "
            "export snapshot and SHA-256 hash."
        )

    except (ExportError, ValueError, OSError) as error:
        st.error(
            f"Export blocked: {error}"
        )
