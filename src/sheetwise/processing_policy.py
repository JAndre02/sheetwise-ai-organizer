"""Decide which operations a structural preflight report supports."""

from dataclasses import dataclass

from .workbook_compatibility import MAX_CELLS


@dataclass(frozen=True)
class ProcessingPolicy:
    inspection_succeeded: bool
    validation_block: str | None
    correction_block: str | None


def processing_policy(report: dict) -> ProcessingPolicy:
    """Leave structural diagnostics available and gate validation and correction separately."""
    workbook = report["workbook"]
    if workbook["extraction_status"] != "SUCCESS":
        reason = ("Inspection only. Preflight could not inspect the workbook, so the configured "
                  f"rules cannot establish data quality ({workbook['failure_code']}).")
        return ProcessingPolicy(False, reason, reason)

    block = _validation_block(report)
    if block:
        return ProcessingPolicy(True, block, block)

    if report["export_compatibility"]["state"] == "RESTRICTIONS_DETECTED":
        return ProcessingPolicy(
            True, None, "Structural restrictions block correction approval and export. "
            "A worksheet is protected."
        )
    return ProcessingPolicy(True, None, None)


def _validation_block(report: dict) -> str | None:
    schema = report["schema_compatibility"]
    if schema["state"] != "COMPATIBLE":
        assessment = schema["state"]
        if schema["state"] == "INDETERMINATE" and schema.get("reason"):
            assessment += f", {schema['reason']}"
        return ("Inspection only. The configured validation rules cannot establish data quality "
                f"for this workbook's layout ({assessment}). Correction approval and export are unavailable.")
    coverage = schema.get("applicable_rule_coverage")
    if not coverage:
        return "Inspection only. Candidate rule coverage is unavailable, so data quality cannot be assessed."
    if coverage["total_candidate_checks"] <= 0:
        return "Inspection only. No applicable validation checks were identified, so data quality cannot be assessed."

    export = report["export_compatibility"]
    restrictions = set(export["restrictions"])
    protection_only = (
        export["state"] == "RESTRICTIONS_DETECTED"
        and restrictions == {"PROTECTED_DESTINATION_WORKSHEET"}
    )
    unrestricted = export["state"] == "NO_KNOWN_STRUCTURAL_RESTRICTION" and not restrictions
    if export.get("unverified_features") or not (unrestricted or protection_only):
        return "Inspection only. Detected package features or limits prevent safe deterministic processing."

    # Extraction visits the dense grid. Bound the combined area across sheets.
    area = sum(sheet["observed_dimensions"]["max_row"] * sheet["observed_dimensions"]["max_column"]
               for sheet in report["worksheets"]["details"])
    if area > MAX_CELLS:
        return "Inspection only. The combined worksheet area exceeds the deterministic processing limit."
    return None
