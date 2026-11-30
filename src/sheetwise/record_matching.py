
"""Match AI proposals to existing Excel rows.

No Excel modifications occur here.

Exact full-name matches and unique first-name matches
have different review requirements.
"""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from typing import Any
import unicodedata

from openpyxl.utils.cell import column_index_from_string

from .ai_classifier import ProposalBatch
from .excel_reader import ExtractedCell, WorkbookExtraction


@dataclass
class CellSuggestion:
    target_ref: str
    field_name: str
    existing_value: Any
    proposed_value: Any
    action: str


@dataclass
class MatchResult:
    match_id: str
    source_ref: str
    category: str
    proposed_person: str | None
    matched_person: str | None
    status: str
    candidate_rows: list[int] = field(default_factory=list)
    suggestions: list[CellSuggestion] = field(default_factory=list)
    unresolved_fields: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _normalize(value: str) -> str:
    decomposed = unicodedata.normalize("NFKD", value)
    plain = "".join(
        c for c in decomposed
        if not unicodedata.combining(c)
    )
    return " ".join(plain.casefold().split())


def _empty(cell: ExtractedCell | None) -> bool:
    return (
        cell is None
        or cell.value is None
        or (
            isinstance(cell.value, str)
            and not cell.value.strip()
        )
    )


def _source(sheet: str, column: str, row: int) -> str:
    escaped = sheet.replace("'", "''")
    return f"'{escaped}'!{column}{row}"


def _equal_value(
    existing: Any,
    proposed: Any,
    field_name: str,
) -> bool:

    if field_name == "date":
        if isinstance(existing, str) and isinstance(proposed, str):
            try:
                existing_date = datetime.fromisoformat(existing).date()
                proposed_date = date.fromisoformat(proposed)
                return existing_date == proposed_date
            except ValueError:
                return False

    if field_name == "amount":
        return (
            isinstance(existing, (int, float))
            and not isinstance(existing, bool)
            and float(existing) == float(proposed)
        )

    return existing == proposed


def match_proposals(
    extraction: WorkbookExtraction,
    batch: ProposalBatch,
    schema: dict[str, Any],
) -> list[MatchResult]:
    """Propose field changes without modifying workbooks.

    The model's suggested_action and missing_information
    are not trusted as statements about existing Excel rows.
    """

    sheet_map = {
        sheet.name: sheet
        for sheet in extraction.sheets
    }

    results: list[MatchResult] = []

    for index, proposal in enumerate(
        batch.proposals, start=1
    ):

        result = MatchResult(
            match_id=f"M-{index:03d}",
            source_ref=proposal.source_ref,
            category=proposal.category,
            proposed_person=proposal.person,
            matched_person=None,
            status="UNMAPPED",
        )

        results.append(result)

        rule = schema.get(
            "ai_matching", {}
        ).get(proposal.category)

        sheet = sheet_map.get(proposal.category)

        table = schema.get(
            "sheets", {}
        ).get(proposal.category)

        if not rule or not sheet or not table:
            result.warnings.append(
                "This category has no approved matching configuration."
            )
            continue

        if not proposal.person or not proposal.person.strip():
            result.status = "NO_MATCH"
            result.warnings.append(
                "Proposal does not identify a person."
            )
            continue

        person_column = column_index_from_string(
            rule["person_column"]
        )

        last_column = column_index_from_string(
            table["last_column"]
        )

        first_row = int(table["start_row"])

        rows: dict[int, dict[int, ExtractedCell]] = {}

        for cell in sheet.cells:
            if (
                cell.row >= first_row
                and cell.column <= last_column
            ):
                rows.setdefault(
                    cell.row, {}
                )[cell.column] = cell

        target_name = _normalize(proposal.person)

        exact = []
        tentative = []

        for row_number, cells in sorted(rows.items()):

            person_cell = cells.get(person_column)

            if (
                _empty(person_cell)
                or not isinstance(person_cell.value, str)
            ):
                continue

            workbook_name = person_cell.value.strip()
            normalized_name = _normalize(workbook_name)

            if normalized_name == target_name:
                exact.append(
                    (row_number, cells, workbook_name)
                )

            elif (
                " " not in target_name
                and normalized_name.split(" ")[0] == target_name
            ):
                tentative.append(
                    (row_number, cells, workbook_name)
                )

        # Prefer exact matches over first-name-only matches.
        candidates = exact if exact else tentative

        result.candidate_rows = [
            row for row, _, _ in candidates
        ]

        if not candidates:
            result.status = "NO_MATCH"
            result.warnings.append(
                "No matching person found in this category."
            )
            continue

        if len(candidates) > 1:
            result.status = "AMBIGUOUS"
            result.warnings.append(
                "Multiple rows match; no target cells were proposed."
            )
            continue

        row, row_cells, full_name = candidates[0]

        result.matched_person = full_name
        result.status = (
            "EXACT" if exact else "REVIEW_IDENTITY"
        )

        if result.status == "REVIEW_IDENTITY":
            result.warnings.append(
                "First-name-only match: reviewer must confirm identity."
            )

        filled_by_proposal: set[str] = set()

        # Compare AI values with configured Excel columns.
        for field_name, column_letter in rule.get(
            "field_columns", {}
        ).items():

            proposed_value = getattr(
                proposal, field_name, None
            )

            if proposed_value is None:
                continue

            col = column_index_from_string(column_letter)
            existing = row_cells.get(col)

            if _empty(existing):
                action = "FILL_EMPTY"

            elif _equal_value(
                existing.value,
                proposed_value,
                field_name,
            ):
                action = "ALREADY_PRESENT"

            else:
                action = "CONFLICT"

            ref = _source(
                proposal.category,
                column_letter,
                row,
            )

            result.suggestions.append(
                CellSuggestion(
                    target_ref=ref,
                    field_name=field_name,
                    existing_value=(
                        existing.value if existing else None
                    ),
                    proposed_value=proposed_value,
                    action=action,
                )
            )

            if action == "FILL_EMPTY":
                filled_by_proposal.add(column_letter)

            if action == "CONFLICT":
                result.warnings.append(
                    f"{ref} already has a different value; "
                    "no automatic overwrite."
                )

        # Identify required fields that remain unresolved.
        for column_letter, field_config in table.get(
            "fields", {}
        ).items():

            if not field_config.get("required"):
                continue

            col = column_index_from_string(column_letter)

            if (
                _empty(row_cells.get(col))
                and column_letter not in filled_by_proposal
            ):
                label = field_config.get(
                    "label", column_letter
                )

                result.unresolved_fields.append(
                    f"{label} "
                    f"({_source(proposal.category, column_letter, row)})"
                )

        if not result.suggestions:
            result.warnings.append(
                "No supported date or amount was proposed."
            )

    return results


def build_review_entry(
    result: MatchResult,
    decision: str,
    *,
    identity_confirmed: bool = False,
) -> dict[str, Any]:
    """Build a review decision without editing Excel.

    Only filling previously empty cells can be approved.
    Conflicting values require a separate resolution.
    """

    allowed = {
        "PENDING",
        "APPROVE",
        "REJECT",
        "CLARIFY",
    }

    if decision not in allowed:
        raise ValueError(
            f"Unsupported review decision: {decision}"
        )

    changes: list[dict[str, Any]] = []

    if decision == "APPROVE":

        if result.status not in {
            "EXACT",
            "REVIEW_IDENTITY",
        }:
            raise ValueError(
                "No unique workbook record was matched."
            )

        if (
            result.status == "REVIEW_IDENTITY"
            and not identity_confirmed
        ):
            raise ValueError(
                "Confirm the first-name identity before approval."
            )

        if any(
            s.action == "CONFLICT"
            for s in result.suggestions
        ):
            raise ValueError(
                "Conflicting populated cells cannot be auto-approved."
            )

        changes = [
            {
                "target_ref": s.target_ref,
                "new_value": s.proposed_value,
                "source_ref": result.source_ref,
            }
            for s in result.suggestions
            if s.action == "FILL_EMPTY"
        ]

        if not changes:
            raise ValueError(
                "No empty-cell changes are available for approval."
            )

    return {
        "match_id": result.match_id,
        "source_ref": result.source_ref,
        "matched_person": result.matched_person,
        "decision": (
            "APPROVED"
            if decision == "APPROVE"
            else decision
        ),
        "identity_confirmed": identity_confirmed,
        "approved_changes": changes,
        "unresolved_fields": result.unresolved_fields,
    }
