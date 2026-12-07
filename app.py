"""Offline Streamlit interface for workbook validation, review, and export."""

from __future__ import annotations

from collections import Counter
import hashlib
from inspect import signature
import json
from pathlib import Path

import streamlit as st

from sheetwise.document_evidence_ui import render_document_evidence
from sheetwise.excel_reader import extract_workbook_bytes
from sheetwise.record_matching import (
    build_review_entry,
    match_proposals,
)
from sheetwise.proposal_loading import load_proposals
from sheetwise.validation import validate_workbook
from sheetwise.excel_writer import (
    ExportError,
    export_approved_changes,
    revalidate_export,
)
from sheetwise.workbook_compatibility import (
    MAX_CELLS,
    MAX_SCHEMA_BYTES,
    inspect_workbook_compatibility_bytes,
)


ROOT = Path(__file__).resolve().parent

SAMPLE = ROOT / "samples" / "sheetwise_messy_sample.xlsx"
SCHEMA = ROOT / "config" / "generic_schema.json"
OFFLINE_AI = ROOT / "samples" / "ai_demo_response.json"
SAVED_RESPONSE = ROOT / "results" / "ai_proposals.json"
SNAPSHOT_KEY = "phase5_export_snapshot"
PREFLIGHT_KEY = "workbook_preflight"
WORKBOOK_LIMIT_MB = 20

MATCH_LABELS = {
    "EXACT": "Unique full-name match",
    "REVIEW_IDENTITY": "Tentative first-name match",
    "AMBIGUOUS": "Multiple possible records",
    "NO_MATCH": "No matching record",
    "UNMAPPED": "No configured destination",
}
ELIGIBILITY_LABELS = {
    "FILL_EMPTY": "Eligible empty cell",
    "ALREADY_PRESENT": "Value already present",
    "CONFLICT": "Conflict with existing content",
    "BLOCKED": "Ineligible destination or value",
}
DECISION_LABELS = {
    "PENDING": "Pending",
    "APPROVE": "Approve",
    "REJECT": "Reject",
    "CLARIFY": "Request clarification",
}
EXPORT_RESTRICTION_LABELS = {
    "EXPORT_FILE_SIZE_LIMIT": "File size exceeds export limits.",
    "EXPORT_PACKAGE_SIZE_LIMIT": "Expanded package exceeds export limits.",
    "WORKBOOK_LAYOUT_OUTSIDE_EXPORT_SUPPORT": "Package layout is outside export support.",
    "UNSUPPORTED_PACKAGE_FEATURES": "Package contains features outside export support.",
    "EXPORT_WORKSHEET_AREA_LIMIT": "A worksheet exceeds the supported inspection area.",
    "PROTECTED_DESTINATION_WORKSHEET": "A worksheet is protected.",
}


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
        "export_version": "phase6.2-verified-review",
    }

    fingerprint = hashlib.sha256(
        json.dumps(
            fingerprint_data,
            sort_keys=True,
            ensure_ascii=False,
        ).encode("utf-8")
    ).hexdigest()

    saved = st.session_state.get(SNAPSHOT_KEY)

    if (
        saved is None
        or saved["fingerprint"] != fingerprint
    ):
        st.session_state.pop(SNAPSHOT_KEY, None)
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

        st.session_state[SNAPSHOT_KEY] = saved

    actual_hash = hashlib.sha256(
        saved["workbook_bytes"]
    ).hexdigest()

    expected_hash = saved[
        "audit"
    ]["export"]["output_sha256"]

    if actual_hash != expected_hash:
        st.session_state.pop(SNAPSHOT_KEY, None)
        raise ExportError(
            "Export integrity check failed: "
            "Excel and audit hashes differ."
        )

    return saved


def _scope_id(*inputs):
    return hashlib.sha256(json.dumps(inputs, sort_keys=True).encode("utf-8")).hexdigest()[:16]


def _clear_workbook_review():
    st.session_state.pop(SNAPSHOT_KEY, None)
    for key in list(st.session_state):
        if key.startswith(("confirm_", "decision_")):
            del st.session_state[key]


def _get_preflight(original_bytes, schema_content, filename, is_upload):
    inputs = (original_bytes, schema_content, filename, is_upload)
    cached = st.session_state.get(PREFLIGHT_KEY)
    if cached is None or cached["inputs"] != inputs:
        _clear_workbook_review()
        cached = {"inputs": inputs, "report": inspect_workbook_compatibility_bytes(original_bytes, schema_content)}
        st.session_state[PREFLIGHT_KEY] = cached
    return cached


def _anchor_label(position):
    if position is None:
        return "Unavailable"
    return f"Row {position['row']}, column {position['column']}"


def render_preflight(report):
    with st.expander("Workbook Preflight", expanded=True):
        workbook = report["workbook"]
        schema = report["schema_compatibility"]
        export = report["export_compatibility"]
        extraction_col, schema_col, export_col = st.columns(3)
        extraction_col.metric("Extraction", workbook["extraction_status"].title())
        schema_col.metric("Schema structure", schema["state"].replace("_", " ").title())
        export_labels = {
            "NO_KNOWN_STRUCTURAL_RESTRICTION": "No known restriction",
            "RESTRICTIONS_DETECTED": "Restricted",
            "INDETERMINATE": "Indeterminate",
        }
        export_col.metric("Structural export assessment", export_labels[export["state"]])
        for restriction in export["restrictions"]:
            st.write(EXPORT_RESTRICTION_LABELS[restriction])
        if export.get("merged_destinations_restricted"):
            st.caption("The exporter checks merged-cell destinations individually.")
        if workbook["extraction_status"] == "FAILED":
            st.warning(f"Preflight could not inspect the workbook ({workbook['failure_code']}).")
            return

        sheets = report["worksheets"]
        formulas = sheets["formula_cache"]
        objects = report["embedded_objects"]
        sheet_col, formula_col, object_col = st.columns(3)
        sheet_col.write(f"**Worksheets** · {sheets['worksheet_count']}")
        sheet_col.write(f"{sheets['visible_count']} visible · {sheets['hidden_count']} hidden · "
                        f"{sheets['very_hidden_count']} very hidden")
        sheet_col.write(f"**Populated cells** · {sheets['populated_cell_count']}")
        sheet_col.write(f"**Merged ranges** · {sheets['merged_range_count']}")

        formula_col.write(f"**Formulas** · {sheets['formula_count']}")
        formula_col.write(f"**Cached formula errors** · {formulas['cached_errors']}")
        formula_col.write(f"**Missing cached results** · {formulas['without_cached_result']}")
        formula_col.write(f"**Traditional comments** · {sheets['traditional_comment_count']}")
        formula_col.write("**Threaded comments** · " + ("Detected" if objects["threaded_comments_present"] else "Undetected"))

        object_col.write(f"**Stored image files** · {objects['stored_image_media_entries']}")
        object_col.write(f"**Identifiable image placements** · {objects['identifiable_embedded_image_placements']}")
        object_col.write(f"**Worksheets with identifiable placements** · {len(objects['image_placements_by_worksheet'])}")
        incomplete = objects["image_placement_inspection"] == "INCOMPLETE"
        object_col.write("**Image inspection** · " + ("Incomplete" if incomplete else "Standard drawing anchors checked"))
        feature_labels = (
            ("drawings_present", "Drawings"), ("charts_present", "Charts"),
            ("external_links_present", "External links"), ("embedded_objects_present", "Embedded objects"),
            ("macros_present", "Macros"),
        )
        features = [label for key, label in feature_labels if objects[key]]
        features.extend(feature.replace("_", " ").capitalize() for feature in objects["other_unsupported_features"])
        if features:
            st.write("**Detected package features** · " + ", ".join(features))
        placements = []
        for worksheet in objects["image_placements_by_worksheet"]:
            for anchor in worksheet["placements"]:
                start = _anchor_label(anchor.get("from_cell"))
                if position := anchor.get("position_emu"):
                    start = f"X {position['x']}, Y {position['y']} EMU"
                placements.append({
                    "Worksheet index": worksheet["worksheet_index"],
                    "Anchor": anchor["anchor_type"].replace("_", " ").capitalize(),
                    "Start or position": start,
                    "End": _anchor_label(anchor.get("to_cell")) if anchor["anchor_type"] == "two_cell" else "—",
                })
        if placements:
            st.dataframe(placements, hide_index=True, width="stretch")
        if "configured_worksheet_count" in schema:
            st.write(f"**Configured worksheets found** · {schema['configured_worksheets_found']} "
                     f"of {schema['configured_worksheet_count']} by name · "
                     f"{schema['recognized_data_worksheets']} data layouts recognized")
        if coverage := schema.get("applicable_rule_coverage"):
            st.caption(f"Candidate validation checks on recognized layouts · {coverage['total_candidate_checks']}")
        elif schema.get("rule_coverage_limitation"):
            st.caption("Candidate rule coverage exceeded the inspection limit.")
        st.caption("Formula results come from the saved cache, where empty values can be ambiguous. "
                   "Image inspection uses metadata only. Legacy drawings, shape fills, and some in-cell images "
                   "can leave the inventory incomplete.")


def _validation_block(report):
    schema = report["schema_compatibility"]
    if schema["state"] != "COMPATIBLE":
        return ("Inspection only. The configured validation rules cannot establish data quality "
                "for this workbook's layout. Correction approval and export are unavailable.")
    coverage = schema.get("applicable_rule_coverage")
    if not coverage:
        return "Inspection only. Candidate rule coverage is unavailable, so data quality cannot be assessed."
    if not coverage["total_candidate_checks"]:
        return "Inspection only. No applicable validation checks were identified, so data quality cannot be assessed."
    export = report["export_compatibility"]
    if export["state"] == "INDETERMINATE" or set(export["restrictions"]) - {"PROTECTED_DESTINATION_WORKSHEET"}:
        return "Inspection only. Detected package features or limits prevent safe deterministic processing."
    # The normal extractor visits the dense grid. Bound its combined area across sheets.
    area = sum(sheet["observed_dimensions"]["max_row"] * sheet["observed_dimensions"]["max_column"]
               for sheet in report["worksheets"]["details"])
    if area > MAX_CELLS:
        return "Inspection only. The combined worksheet area exceeds the deterministic processing limit."
    return None


def _finding_table(findings):
    st.dataframe(
        [
            {
                "Severity": finding["severity"],
                "Worksheet": finding["sheet"],
                "Rule": finding["rule_id"],
                "Source": ", ".join(finding["source_refs"]),
                "Finding": finding["message"],
                "Observed": "" if finding["observed"] is None else str(finding["observed"]),
                "Expected": finding["expected"] or "",
            }
            for finding in findings
        ],
        hide_index=True,
        width="stretch",
    )


def render_overview(extraction, findings, selection):
    st.caption("Selected workbook")
    st.text(extraction.filename)
    worksheet_col, findings_col, proposals_col, warnings_col = st.columns(4)
    worksheet_col.metric("Worksheets", len(extraction.sheets))
    findings_col.metric("Deterministic findings", len(findings))
    proposals_col.metric("Valid AI proposals", len(selection.batch.proposals) if selection.batch else 0)
    warnings_col.metric("Extraction warnings", len(extraction.warnings))
    st.write(f"**Proposal source** · {selection.source}")
    for warning in selection.warnings:
        st.warning(warning)
    for warning in extraction.warnings:
        st.warning(warning)


def render_validation(validation, scope):
    findings = validation["findings"]
    totals = Counter(finding["severity"] for finding in findings)
    error_col, warning_col, info_col = st.columns(3)
    error_col.metric("Errors", totals["ERROR"])
    warning_col.metric("Warnings", totals["WARNING"])
    info_col.metric("Informational", totals["INFO"])

    for warning in validation["warnings"]:
        st.warning(warning)

    if not findings:
        st.info("The configured rules reported no findings.")
        return

    severity_col, sheet_col, rule_col = st.columns(3)
    severities = severity_col.multiselect(
        "Severity", sorted(totals), key=f"finding_severity_{scope}"
    )
    worksheets = sheet_col.multiselect(
        "Worksheet", sorted({f["sheet"] for f in findings}), key=f"finding_sheet_{scope}"
    )
    rules = rule_col.multiselect(
        "Rule identifier", sorted({f["rule_id"] for f in findings}), key=f"finding_rule_{scope}"
    )
    visible = [
        finding for finding in findings
        if (not severities or finding["severity"] in severities)
        and (not worksheets or finding["sheet"] in worksheets)
        and (not rules or finding["rule_id"] in rules)
    ]
    st.caption(f"Showing {len(visible)} of {len(findings)} findings.")
    if visible:
        _finding_table(visible)
    else:
        st.info("No findings match these filters.")


def _render_proposal(match, scope):
    with st.container(border=True):
        st.subheader(f"{match.match_id} · {match.category}")
        st.caption("Evidence source")
        st.text(match.source_ref)
        if match.proposal is not None:
            model_action = match.proposal.suggested_action
            st.write(f"**Model-suggested action** · `{model_action}`")
            if model_action == "add_record" and match.status in {"EXACT", "REVIEW_IDENTITY"}:
                st.warning("The model suggested a new record. SheetWise matched an existing row. "
                           "Only eligible empty-cell changes on that row can be approved.")
            st.caption("Evidence quote")
            st.code(match.proposal.evidence_quote, language=None, wrap_lines=True)

        proposed_col, matched_col = st.columns(2)
        proposed_col.caption("Proposed person")
        proposed_col.text(match.proposed_person or "Unspecified")
        matched_col.caption("Matched workbook record")
        if match.matched_person:
            matched_col.text(f"{match.matched_person} · {match.category} row {match.candidate_rows[0]}")
        else:
            matched_col.text("No unique record")
        st.text(f"Match status · {MATCH_LABELS[match.status]}")

        if match.status == "AMBIGUOUS":
            st.text("Candidate rows · " + ", ".join(map(str, match.candidate_rows)))
        for warning in match.warnings:
            st.warning(warning)

        if match.suggestions:
            st.dataframe(
                [
                    {
                        "Target cell": suggestion.target_ref,
                        "Field": suggestion.field_name,
                        "Existing value": "Empty" if suggestion.existing_value is None else str(suggestion.existing_value),
                        "Proposed value": str(suggestion.proposed_value),
                        "Destination eligibility": ELIGIBILITY_LABELS[suggestion.action],
                    }
                    for suggestion in match.suggestions
                ],
                hide_index=True,
                width="stretch",
            )

        if match.unresolved_fields:
            st.caption("Remaining unresolved fields")
            st.text("\n".join(match.unresolved_fields))

        confirmed = True
        if match.status == "REVIEW_IDENTITY":
            confirmed = st.checkbox(
                f"I confirm the matched workbook record for {match.match_id}.",
                key=f"confirm_{scope}_{match.match_id}",
            )

        decision = st.radio(
            f"Review decision for {match.match_id}",
            list(DECISION_LABELS),
            format_func=DECISION_LABELS.__getitem__,
            horizontal=True,
            key=f"decision_{scope}_{match.match_id}",
        )
        try:
            entry = build_review_entry(match, decision, identity_confirmed=confirmed)
        except ValueError as error:
            st.warning(f"Approval blocked. {error}")
            return build_review_entry(match, "PENDING", identity_confirmed=confirmed)

        if entry["decision"] == "APPROVED":
            st.success("Approved for export.")
        elif entry["decision"] == "REJECT":
            st.info("Rejected.")
        elif entry["decision"] == "CLARIFY":
            st.info("Clarification requested.")
        return entry


def render_review(extraction, selection, schema, scope):
    st.caption(selection.source)
    if selection.batch is None:
        st.info("See Workbook Overview for proposal availability. You can still review deterministic findings.")
        return [], []
    if not selection.batch.proposals:
        st.info("The selected response contains no proposals to review.")
        return [], []

    try:
        matches = match_proposals(extraction, selection.batch, schema)
    except (KeyError, TypeError, ValueError):
        st.warning("Proposals could not be matched with the current configuration. Deterministic findings remain available.")
        return [], []
    return matches, [_render_proposal(match, scope) for match in matches]


def render_export(original_bytes, report, schema):
    st.download_button(
        label="Download reviewed findings (JSON)",
        data=json.dumps(report, indent=2, ensure_ascii=False),
        file_name="sheetwise_review_report.json",
        mime="application/json",
        key="download_review_report",
    )

    approved_count = sum(
        len(entry["approved_changes"])
        for entry in report["review_decisions"]
        if entry["decision"] == "APPROVED"
    )
    if not approved_count:
        st.session_state.pop(SNAPSHOT_KEY, None)
        st.info("Approve an eligible correction to prepare a corrected workbook.")
        return

    try:
        snapshot = get_stable_export_snapshot(original_bytes, report, schema)
    except (ValueError, OSError) as error:
        st.session_state.pop(SNAPSHOT_KEY, None)
        st.error(f"Export blocked. {error}")
        return

    audit = snapshot["audit"]
    revalidation = audit["revalidation"]
    resolved = revalidation["resolved_findings"]
    remaining = revalidation["remaining_findings"]
    remaining_count = revalidation["remaining_finding_count"]

    st.success("Corrected copy prepared.")
    approved_col, applied_col = st.columns(2)
    approved_col.metric("Approved cell changes", approved_count)
    applied_col.metric("Applied cell changes", audit["export"]["applied_count"])

    initial_col, resolved_col, remaining_col, new_col = st.columns(4)
    initial_col.metric("Original findings", revalidation["original_finding_count"])
    resolved_col.metric("Resolved findings", len(resolved))
    remaining_col.metric("Remaining findings", remaining_count)
    new_col.metric("New findings", len(revalidation["new_findings"]))

    if remaining_count:
        st.warning(f"{remaining_count} findings still require review.")
    else:
        st.info("The configured rules reported no remaining findings.")
    for warning in revalidation["export_validation_warnings"]:
        st.warning(warning)

    st.caption("Integrity verified. The workbook SHA-256 matches the audit.")
    workbook_col, audit_col = st.columns(2)
    workbook_col.download_button(
        label="Download organized Excel (.xlsx)",
        data=snapshot["workbook_bytes"],
        file_name="sheetwise_organized.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_organized_excel",
    )
    audit_col.download_button(
        label="Download export audit (.json)",
        data=snapshot["audit_bytes"],
        file_name="sheetwise_export_audit.json",
        mime="application/json",
        key="download_export_audit",
    )
    st.caption("Open the corrected copy in a compatible spreadsheet application to recalculate formulas.")

    if resolved:
        st.subheader("Resolved findings")
        _finding_table(resolved)
    if remaining:
        with st.expander("Outstanding validation issues", expanded=True):
            _finding_table(remaining)


def main():
    st.set_page_config(page_title="SheetWise AI Organizer", layout="wide")
    st.title("SheetWise AI Organizer")
    st.caption("Academic prototype for AI-assisted spreadsheet validation and human review.")

    with st.sidebar:
        st.header("Input files")
        # Older Streamlit versions use the server-wide transport limit in the widget.
        upload_options = {}
        if "max_upload_size" in signature(st.file_uploader).parameters:
            upload_options["max_upload_size"] = WORKBOOK_LIMIT_MB
        uploaded = st.file_uploader(
            f"Synthetic Excel workbook ({WORKBOOK_LIMIT_MB} MB maximum)",
            type=["xlsx"],
            key="workbook_upload",
            **upload_options,
        )
        ai_uploaded = st.file_uploader("Optional AI proposal JSON", type=["json"], key="proposal_upload")
        st.caption("Leave the workbook upload empty to use the fictional sample.")

    if uploaded is not None and uploaded.size > WORKBOOK_LIMIT_MB * 1_000_000:
        st.session_state.pop(PREFLIGHT_KEY, None)
        _clear_workbook_review()
        st.error(f"The workbook exceeds the {WORKBOOK_LIMIT_MB} MB limit.")
        render_document_evidence(ROOT, SCHEMA)
        st.stop()

    try:
        if uploaded is None:
            original_bytes = SAMPLE.read_bytes()
            filename = SAMPLE.name
        else:
            original_bytes = uploaded.getvalue()
            filename = Path(uploaded.name).name
    except (OSError, ValueError):
        st.session_state.pop(PREFLIGHT_KEY, None)
        _clear_workbook_review()
        st.error("The workbook could not be read.")
        render_document_evidence(ROOT, SCHEMA)
        st.stop()

    try:
        with SCHEMA.open("rb") as stream:
            schema_content = stream.read(MAX_SCHEMA_BYTES + 1)
    except OSError:
        schema_content = None
    cached = _get_preflight(original_bytes, schema_content, filename, uploaded is not None)
    preflight = cached["report"]
    render_preflight(preflight)
    render_document_evidence(ROOT, SCHEMA)
    block = _validation_block(preflight)
    if block:
        _clear_workbook_review()
        st.warning(block)
        return

    if "validation" not in cached:
        try:
            schema = json.loads(schema_content)
            extraction = extract_workbook_bytes(original_bytes, filename=filename)
            validation = validate_workbook(extraction, schema).to_dict()
        except Exception:
            _clear_workbook_review()
            st.error("Deterministic processing could not complete. The preflight results are still available.")
            return
        cached.update(extraction=extraction, schema=schema, validation=validation)
    extraction, schema, validation = cached["extraction"], cached["schema"], cached["validation"]
    if preflight["export_compatibility"]["state"] != "NO_KNOWN_STRUCTURAL_RESTRICTION":
        _clear_workbook_review()
        st.warning("Deterministic findings are available for review. Structural restrictions block correction approval and export.")
        st.subheader("Deterministic Validation")
        render_validation(validation, _scope_id(extraction.sha256, schema))
        return

    selection = load_proposals(
        extraction,
        uploaded=ai_uploaded.getvalue() if ai_uploaded is not None else None,
        saved_response=SAVED_RESPONSE if uploaded is None else None,
        offline_fixture=OFFLINE_AI if uploaded is None else None,
    )
    review_scope = _scope_id(
        extraction.sha256,
        schema,
        filename,
        uploaded is not None,
        selection.source,
        ai_uploaded.name if ai_uploaded is not None else None,
        selection.batch.model_dump() if selection.batch is not None else None,
    )
    overview_tab, validation_tab, review_tab, export_tab = st.tabs([
        "Workbook Overview",
        "Deterministic Validation",
        "AI Proposals and Human Review",
        "Export and Results",
    ])

    with overview_tab:
        render_overview(extraction, validation["findings"], selection)
    with validation_tab:
        render_validation(validation, _scope_id(extraction.sha256, schema))
    with review_tab:
        matches, decisions = render_review(extraction, selection, schema, review_scope)
    with export_tab:
        report = {
            "workbook_sha256": extraction.sha256,
            "validation_report": validation,
            "match_results": [match.to_dict() for match in matches],
            "review_decisions": decisions,
        }
        render_export(original_bytes, report, schema)


if __name__ == "__main__":
    main()
