"""Select offline proposals and verify their evidence against the current workbook."""

from dataclasses import dataclass
from pathlib import Path
from stat import S_ISREG
from typing import BinaryIO

from pydantic import ValidationError

from .ai_classifier import ProposalBatch, verify_workbook_evidence
from .excel_reader import WorkbookExtraction


SAVED_RESPONSE = "Saved local AI response"
OFFLINE_FIXTURE = "Bundled offline demonstration fixture"
UPLOADED_JSON = "Uploaded proposal JSON"
DETERMINISTIC_ONLY = "Deterministic-only mode"
MAX_PROPOSAL_BYTES = 1_000_000


class ProposalSizeError(ValueError):
    """A text proposal JSON input exceeds the size limit."""


def read_proposal_bytes(candidate: Path | bytes | BinaryIO) -> bytes:
    """Read at most the limit plus one byte from a local file or upload."""
    if isinstance(candidate, Path):
        details = candidate.stat()
        if not S_ISREG(details.st_mode):
            raise OSError("A regular proposal file is required.")
        if details.st_size > MAX_PROPOSAL_BYTES:
            raise ProposalSizeError("The proposal JSON exceeds the 1 MB limit.")
        with candidate.open("rb") as stream:
            content = stream.read(MAX_PROPOSAL_BYTES + 1)
    elif isinstance(candidate, bytes):
        content = candidate
    else:
        candidate.seek(0)
        content = candidate.read(MAX_PROPOSAL_BYTES + 1)
    if len(content) > MAX_PROPOSAL_BYTES:
        raise ProposalSizeError("The proposal JSON exceeds the 1 MB limit.")
    return content


@dataclass(frozen=True)
class ProposalSelection:
    source: str
    batch: ProposalBatch | None
    warnings: tuple[str, ...]


def load_proposals(
    extraction: WorkbookExtraction,
    *,
    uploaded: bytes | BinaryIO | None = None,
    saved_response: Path | None = None,
    offline_fixture: Path | None = None,
) -> ProposalSelection:
    """Prefer explicit uploads and use local fallbacks only when supplied by the caller."""
    candidates = (
        [(UPLOADED_JSON, uploaded)] if uploaded is not None
        else [(SAVED_RESPONSE, saved_response), (OFFLINE_FIXTURE, offline_fixture)]
    )
    warnings = []
    for source, candidate in candidates:
        if candidate is None:
            continue
        try:
            content = read_proposal_bytes(candidate)
            batch = ProposalBatch.model_validate_json(content.decode("utf-8-sig"))
            verify_workbook_evidence(batch, extraction)
        except FileNotFoundError:
            if source == SAVED_RESPONSE:
                continue
            reason = "The file is missing."
        except OSError:
            reason = "The file could not be read."
        except UnicodeDecodeError:
            reason = "Use a UTF-8 encoded JSON file."
        except ValidationError:
            reason = "Check the proposal JSON and its required fields."
        except ProposalSizeError as error:
            reason = str(error)
        except ValueError:
            reason = "Check the proposal dates and quoted evidence against the selected workbook."
        else:
            return ProposalSelection(source, batch, tuple(warnings))
        warnings.append(f"{source} rejected. {reason}")

    return ProposalSelection(DETERMINISTIC_ONLY, None, tuple(warnings))
