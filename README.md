# SheetWise AI Organizer

**An AI-assisted Excel validation and organization prototype built with Python, Gemini, and Streamlit.**

SheetWise analyzes a deliberately messy Excel workbook, detects rule-based data issues, interprets selected free-form notes, matches proposed information to existing records, and lets a reviewer approve safe corrections. Approved changes are written to **a new workbook**, with an audit report and a second validation pass.

> **Academic checkpoint / proof of concept.** This repository uses entirely fictional sample data and a workbook designed from scratch. It is not a general-purpose spreadsheet repair service or a production-ready data processing system.

## What the prototype demonstrates

```text
Synthetic .xlsx workbook
        |
        v
Workbook reader + source references
        |
        v
Deterministic validation
        |
        v
Gemini interpretation of selected notes
        |
        v
Deterministic record matching
        |
        v
Human review in Streamlit
        |
        v
Corrected .xlsx + Audit JSON + Revalidation
```

**Gemini suggests; Python validates and matches; a person approves.** The model never edits the workbook directly.

## Development phases

| Phase | Implementation | Checkpoint outcome |
| --- | --- | --- |
| **1 — Excel extraction** | `excel_reader.py` | Reads Excel worksheets, values, coordinates, formulas, dates, comments, and structural metadata without changing the source. |
| **2 — Deterministic validation** | `validation.py`, `generic_schema.json` | Identifies missing fields, invalid types, unsupported options, duplicates, contradictory entries, date errors, and summary inconsistencies. |
| **3 — AI interpretation** | `ai_classifier.py`, `run_ai_demo.py` | Uses Gemini to convert fictional notes into structured JSON proposals, with offline fixtures and local caching. |
| **4 — Record matching and review** | `record_matching.py`, `app.py` | Matches AI proposals to existing rows, identifies cell-level changes, and requires human confirmation when identity matches are tentative. |
| **5 — Controlled Excel export** | `excel_writer.py`, `export_review.py` | Writes only approved corrections to a separate workbook, generates audit information, and reruns validation. |
| **5.1 — Stabilization** | Export snapshot and formula recalculation safeguards | Links the Excel download and audit through the same SHA-256 hash and requests Excel formula recalculation. |

## Example checkpoint results

The bundled fictional demonstration yielded:

| Measurement | Observed result |
| --- | ---: |
| Worksheets in sample | 5 |
| Initial deterministic findings | 21 |
| AI proposals examined | 2 |
| Human-approved cell updates | 2 |
| Findings remaining after export | 19 |
| New findings after export | 0 |

The two approved examples populate a missing expense date and a missing expense amount. Other issues, such as an unresolved record ID, **remain flagged**.

These results describe one synthetic demonstration, not overall model accuracy. The final local stabilization check confirmed that the exported workbook's SHA-256 matched the hash recorded in the audit report.

## Repository structure

```text
sheetwise-ai-organizer/
├── app.py
├── config/
│   └── generic_schema.json
├── samples/
│   ├── sheetwise_messy_sample.xlsx
│   └── ai_demo_response.json
├── scripts/
│   ├── run_ai_demo.py
│   └── export_review.py
├── src/sheetwise/
│   ├── excel_reader.py
│   ├── validation.py
│   ├── ai_classifier.py
│   ├── record_matching.py
│   ├── excel_writer.py
│   └── __main__.py
├── tests/
├── pyproject.toml
├── .env.example
├── .gitignore
└── README.md
```

The `results/` directory is used locally for generated reports, cached AI responses, and exported files. It should not be committed to GitHub.

## Requirements and installation

- Python 3.10 or later.
- A terminal and web browser.
- An optional Gemini API key for live AI inference.

From the repository root, on Windows PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e ".[dev,ai,ui]"
```

On macOS/Linux, activate the virtual environment using `source .venv/bin/activate` before installing dependencies.

### Optional Gemini configuration

Create a private `.env` file in the project root:

```dotenv
GEMINI_API_KEY=your_key_here
GEMINI_MODEL=gemini-3.5-flash-lite
```

Use a model available to your Gemini API account.

Do not commit `.env` or API credentials. The `.env.example` file documents configuration without exposing secrets.

## How to reproduce the checkpoint

### Step 1 — Inspect and validate the workbook

```powershell
python -m sheetwise samples/sheetwise_messy_sample.xlsx --validate --schema config/generic_schema.json --output results/validation.json
```

This extracts workbook information and generates deterministic findings with original Excel source references.

No Gemini requests are made.

### Step 2 — Run AI interpretation

For the offline demonstration:

```powershell
python scripts/run_ai_demo.py
```

This uses the fictional JSON response in `samples/ai_demo_response.json`.

For optional live Gemini classification:

```powershell
python scripts/run_ai_demo.py --live
```

Live mode sends a small selection of fictional notes rather than the entire workbook. Successful results are cached to avoid unnecessary API usage.

Automated tests and the offline demonstration require **zero Gemini API calls**.

### Step 3 — Launch the interface

```powershell
python -m streamlit run app.py
```

The Streamlit application provides a visual interface for workbook inspection, deterministic findings, AI proposals, record matching, and reviewer decisions.

For the bundled demonstration, leave the workbook uploader empty to load the fictional sample.

The interface uses local AI proposals or the included offline fixture; it does not independently call Gemini.

### Step 4 — Review and export corrections

Confirm the relevant record identities and approve the suggested corrections.

The application generates two downloadable artifacts:

- `sheetwise_organized.xlsx` — a new workbook containing approved changes.
- `sheetwise_export_audit.json` — records changes, source references, integrity hashes, and validation results.

The original workbook remains unchanged.

Alternatively, use the command-line exporter after saving an approved review report to `results/sheetwise_review_report.json`:

```powershell
python scripts/export_review.py --review results/sheetwise_review_report.json
```

### Step 5 — Run automated tests

```powershell
python -m pytest -q
```

The tests cover extraction, deterministic validation, classification output, record matching, approval rules, export protections, and stabilization behavior.

These tests do not require Gemini API access.

## Safety and validation safeguards

The prototype incorporates the following safeguards:

- **Synthetic data only:** Public demonstration files are fictional.
- **Source preservation:** The uploaded workbook is never edited in place.
- **Human approval:** AI proposals require review before modifications are exported.
- **Restricted writes:** Only approved suggestions for configured, previously empty cells are eligible for export.
- **Traceability:** Each correction retains a reference to the original information.
- **Hash verification:** The exporter checks workbook integrity against the review report.
- **Conflict prevention:** Duplicate destinations and conflicting changes are rejected.
- **Post-export validation:** The generated workbook is checked again for remaining issues.
- **Formula preservation:** Formula expressions are preserved, and Excel recalculation is requested when the output is opened.

## Limitations and future improvements

The checkpoint is designed around a specific synthetic workbook schema and is not intended to repair arbitrary Excel files.

The current AI component interprets selected text notes, rather than performing unrestricted analysis of all workbook content. Complex drawings, images, embedded objects, macros, and certain advanced Excel features are outside the supported export scope.

AI interpretations may still be incorrect even when their JSON structure is valid. For that reason, record matching, deterministic validation, and human approval remain essential.

The exporter requests formula recalculation but does not evaluate Excel formulas using Python.

Future improvements may include additional synthetic datasets, more flexible schema configurations, stronger record matching, expanded review metadata, and formal performance and classification accuracy evaluations.

## Public repository and academic-use notice

SheetWise AI Organizer is an **academic software engineering prototype** intended to demonstrate a modular AI-assisted spreadsheet workflow.

It is not designed for consequential production decisions or the processing of confidential information.

All public demonstration data is fictional. API keys, private workbooks, generated reports containing sensitive information, and local credentials must remain outside the public repository.

The project demonstrates a complete checkpoint workflow:

**Excel extraction → Deterministic validation → AI interpretation → Record matching → Human review → Controlled Excel export.**