"""Streamlit presentation and session-scoped visual review for the fictional letter."""

from hashlib import sha256
from inspect import signature
import json
from pathlib import Path

import streamlit as st

from .document_evidence import (
    MAX_REPORT_BYTES, canonical_document_type, load_document_fixture, load_offline_interpretation,
    load_saved_interpretation, read_interpretation_bytes,
)
from .document_interpreter import compare_document


_SCOPE_KEY = "document_evidence_scope"
_REVIEW_KEY = "document_evidence_review"
_FIELD_LABELS = {
    "document_type": "Document type", "employee_name": "Employee name", "employee_id": "Employee ID",
    "issue_date": "Issue date", "leave_start": "Leave start", "leave_end": "Leave end",
    "stated_duration_days": "Stated duration (days)",
}
_COMPARISON_LABELS = {"MATCH": "Match", "CONFLICT": "Conflict", "MISSING_INFORMATION": "Missing information"}
_REVIEW_OPTIONS = ("Not reviewed", "Confirmed", "Disputed", "Unreadable")


def _clear_visual_review():
    old_scope = st.session_state.pop(_SCOPE_KEY, None)
    st.session_state.pop(_REVIEW_KEY, None)
    if old_scope is not None:
        for field in _FIELD_LABELS:
            st.session_state.pop(f"document_visual_{old_scope}_{field}", None)


def _render_visual_review(scope: str):
    if st.session_state.get(_SCOPE_KEY) != scope:
        _clear_visual_review()
        st.session_state[_SCOPE_KEY] = scope

    with st.expander("Visual review", expanded=False):
        st.caption("Check each extracted value and its excerpt against the letter before confirming. "
                   "For an absent field, confirm that the value is absent. Reviewer identity is unauthenticated.")
        columns = st.columns(2)
        decisions = {
            field: columns[index % 2].selectbox(
                f"Review {label.lower()}", options=_REVIEW_OPTIONS, key=f"document_visual_{scope}_{field}"
            )
            for index, (field, label) in enumerate(_FIELD_LABELS.items())
        }
        saved = st.session_state.get(_REVIEW_KEY)
        if saved is not None and saved["decisions"] != decisions:
            st.session_state.pop(_REVIEW_KEY)
            saved = None
        complete = all(decision != "Not reviewed" for decision in decisions.values())
        if st.button("Record visual review", key="document_record_review", disabled=not complete) and complete:
            saved = {"scope": scope, "decisions": decisions}
            st.session_state[_REVIEW_KEY] = saved
        st.caption("Visual review checks the displayed transcription. It conveys no document authentication, "
                   "leave authorization, or workbook correction approval.")
    if saved is None:
        st.info("Visual verification pending. Complete every field check and record the review.")
    elif all(decision == "Confirmed" for decision in saved["decisions"].values()):
        st.success("Visual verification recorded for this session.")
    else:
        st.info("Visual review recorded with disputed or unreadable fields.")


def _render_interpretation(interpretation, record):
    extracted = interpretation.model_dump(mode="json")
    comparison = compare_document(interpretation, record)
    rows = []
    for field, label in _FIELD_LABELS.items():
        value = extracted[field]
        compared = comparison["fields"].get(field)
        if field in interpretation.missing_fields:
            status = "Missing"
        elif field in interpretation.unclear_fields:
            status = "Unclear"
        elif compared:
            status = _COMPARISON_LABELS[compared["state"]]
        else:
            status = "Document only"
        worksheet_value = None if compared is None else compared["workbook_value"]
        rows.append({
            "Field": label,
            "Worksheet value": "—" if worksheet_value is None else str(worksheet_value),
            "Document value": "—" if value is None else str(value),
            "Comparison": status,
            "Evidence excerpt": interpretation.evidence.get(field, "—"),
        })
    st.dataframe(rows, hide_index=True, width="stretch")
    canonical = canonical_document_type(interpretation.document_type)
    if canonical:
        st.caption(f"Canonical document type · {canonical}")
    elif interpretation.document_type is not None:
        st.caption("Canonical document type · Unsupported label")
    span = comparison["calculated_inclusive_calendar_days"]
    st.write(f"**Calculated inclusive calendar span** · {span} days" if span is not None
             else "**Calculated inclusive calendar span** · Unavailable")
    st.caption("This calculation uses calendar dates. It does not determine working or payable days.")


def render_document_evidence(root: Path, schema: Path):
    with st.expander("Document Evidence — Experimental", expanded=False):
        st.caption("This read-only demonstration uses a separate bundled fictional workbook. "
                   "The main workbook uploader does not supply documents to this panel.")
        if not st.toggle("Open fictional document demonstration", key="document_evidence_open"):
            _clear_visual_review()
            return

        try:
            fixture = load_document_fixture(root / "samples" / "sheetwise_image_demo.xlsx", schema)
        except (OSError, ValueError):
            _clear_visual_review()
            st.error("The bundled fictional workbook failed preflight or image verification.")
            return
        provenance = fixture.image.provenance
        images = fixture.preflight["embedded_objects"]
        counts = st.columns(3)
        counts[0].metric("Fictional worksheets", fixture.preflight["worksheets"]["worksheet_count"])
        counts[1].metric("Stored images", images["stored_image_media_entries"])
        counts[2].metric("Identifiable placements", images["identifiable_embedded_image_placements"])
        st.caption("Workbook inspection succeeded. The bundled workbook has structural restrictions on Excel export.")

        uploader_options = {}
        if "max_upload_size" in signature(st.file_uploader).parameters:
            uploader_options["max_upload_size"] = MAX_REPORT_BYTES // 1_000_000
        uploaded = st.file_uploader(
            "Optional saved Gemini vision evidence report (JSON)", type=["json"],
            key="document_evidence_report_upload", **uploader_options,
        )
        preview, fields = st.columns([1, 1.3])
        with preview:
            st.image(fixture.image.data, caption="Fictional supporting letter at Leave Records!G4", width="stretch")
            st.caption(f"Placement {provenance.placement_id} · {provenance.mime_type} · "
                       f"{provenance.width} × {provenance.height} pixels · {provenance.byte_size:,} bytes")
            st.caption(f"Workbook SHA-256 · {provenance.workbook_sha256}")
            st.caption(f"Image SHA-256 · {provenance.image_sha256}")
            st.caption(f"Media ID · {provenance.media_id}")
        with fields:
            try:
                if uploaded is None:
                    source = "Offline fixture interpretation"
                    data = read_interpretation_bytes(root / "samples" / "image_demo_response.json")
                    interpretation = load_offline_interpretation(data)
                else:
                    if uploaded.size > MAX_REPORT_BYTES:
                        raise ValueError("Uploaded report is too large.")
                    source = "Imported report claiming a saved live interpretation"
                    data = uploaded.getvalue()
                    interpretation = load_saved_interpretation(data, provenance)
            except (OSError, ValueError):
                _clear_visual_review()
                st.error("Invalid or incompatible saved interpretation report."
                         if uploaded is not None else "The offline document response fixture could not be loaded.")
                return
            st.write(f"**{source}**")
            if uploaded is not None:
                st.caption("The report is unsigned. Its claimed inference origin and prior review are unauthenticated.")
            st.caption("Evidence excerpts require independent visual review.")
            _render_interpretation(interpretation, fixture.record)

        binding = json.dumps([source, provenance.to_dict(), sha256(data).hexdigest()],
                             ensure_ascii=False, sort_keys=True)
        _render_visual_review(sha256(binding.encode("utf-8")).hexdigest())
