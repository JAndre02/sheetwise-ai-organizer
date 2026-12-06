# SheetWise AI Organizer

**An academic software engineering prototype for AI-assisted Excel validation and review.**

SheetWise analyzes a deliberately messy Excel workbook, detects rule-based data issues, interprets selected free-form notes, matches proposed information to existing records, and lets a reviewer approve safe corrections. Approved changes are written to **a new workbook**, with an audit report and a second validation pass.

The bundled workbook and proposal fixture were created for the academic demonstration using fictional data. The default workflow runs offline.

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
Evidence-checked proposals from a local JSON response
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

Gemini can interpret selected notes. Python validates the workbook independently, checks proposal evidence, and matches records. A reviewer approves eligible corrections before Python exports a corrected copy.

## Development phases

| Phase | Implementation | Checkpoint outcome |
| --- | --- | --- |
| **1 — Excel extraction** | `excel_reader.py` | Reads Excel worksheets, values, coordinates, formulas, dates, comments, and structural metadata without changing the source. |
| **2 — Deterministic validation** | `validation.py`, `generic_schema.json` | Identifies missing fields, invalid types, unsupported options, duplicates, contradictory entries, date errors, and summary inconsistencies. |
| **3 — AI interpretation** | `ai_classifier.py`, `run_ai_demo.py` | Uses Gemini to convert fictional notes into structured JSON proposals, with offline fixtures and local caching. |
| **4 — Record matching and review** | `record_matching.py`, `app.py` | Matches AI proposals to existing rows, identifies cell-level changes, and requires human confirmation when identity matches are tentative. |
| **5 — Controlled Excel export** | `excel_writer.py`, `export_review.py` | Writes only approved corrections to a separate workbook, generates audit information, and reruns validation. |
| **5.1 — Stabilization** | Export snapshot and formula recalculation safeguards | Links the Excel download and audit through the same SHA-256 hash and requests Excel formula recalculation. |
| **6.0 — Baseline audit** | Reference commit `276bcec` | Recorded the existing architecture, tests, and offline demo results. |
| **6.1 — End-to-end integration** | `tests/test_end_to_end.py` | Reproduces the bundled demo from extraction through export and revalidation. |
| **6.2 — Core reliability** | `review_report.py`, `cell_updates.py`, `output_paths.py`, snapshot tests | Revalidates review claims, guards CLI paths, and checks snapshot invalidation. |
| **6.3 — Interface and AI fallback** | `app.py`, `proposal_loading.py` | Reports proposal sources and rejected files, filters findings, and explains review and export results. |
| **6.4 — Academic release verification** | Clean-install, browser, and test verification | Verified the offline demo and downloaded workbook/audit pair, aligned workbook upload guidance with the 20 MB inspection limit, and documented release limitations. |

## Verified demonstration results

The bundled fictional demonstration yielded:

| Measurement | Observed result |
| --- | ---: |
| Worksheets in sample | 5 |
| Initial deterministic findings | 21 |
| AI proposals examined | 2 |
| Human-approved cell updates | 2 |
| Findings remaining after export | 19 |
| Resolved findings | 2 |
| New findings after export | 0 |

The browser export filled `Expenses!E8` with the native Excel date `2026-11-21` and `Expenses!D9` with numeric `90`. The existing `75` in `D8` stayed in place, and `A8` remained blank and flagged. The source workbook was byte-for-byte unchanged, and the downloaded workbook SHA-256 matched its audit.

These results apply to the bundled fictional dataset. The automated test also checks the other cell values, worksheet names, formulas, supported worksheet structures, and recalculation flags. Desktop Excel 16.0 recalculated all six Overview formulas in a read-only check. The source and downloaded workbook hashes stayed unchanged during that check.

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
│   ├── proposal_loading.py
│   ├── record_matching.py
│   ├── cell_updates.py
│   ├── review_report.py
│   ├── excel_writer.py
│   ├── output_paths.py
│   └── __main__.py
├── tests/
├── pyproject.toml
├── .env.example
├── .gitignore
└── README.md
```

The `results/` directory is used locally for generated reports, cached AI responses, and exported files. It should not be committed to GitHub.

## Requirements and installation

- Use Python 3.11 to match the Ubuntu GitHub Actions workflow, or Python 3.14.7 for the verified Windows setup. The base package declares Python 3.10 as its minimum. The Streamlit and Gemini versions installed during release verification require Python 3.11 or newer.
- SheetWise uses `openpyxl` and `pydantic` for the core workflow. The `dev` extra installs `pytest`, `ui` installs Streamlit, and `ai` installs the Gemini client and `python-dotenv`.
- Use a terminal and web browser for the offline workflow. An API key is required only when requesting live Gemini inference.

From the repository root, on Windows PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e ".[dev,ai,ui]"
```

On macOS or Linux, activate the virtual environment with `source .venv/bin/activate`. Install `.[dev,ui]` to run the offline demo and full test suite with the optional Gemini packages omitted.

### Optional Gemini configuration

For live inference, create a private `.env` file in the project root using settings such as these.

```dotenv
GEMINI_API_KEY=your_key_here
GEMINI_MODEL=gemini-3.5-flash-lite
```

Use a model available to your Gemini API account.

Keep `.env` private and outside Git. The public `.env.example` uses a credential placeholder.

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

The default command validates the fictional response in `samples/ai_demo_response.json` and writes `results/ai_proposals.json`. The latter is a saved local response even when its contents come from the offline fixture.

For optional live Gemini classification:

```powershell
python scripts/run_ai_demo.py --live
```

Live mode uses a cache when a valid response is available. An uncached or explicitly refreshed request sends selected fictional notes to Gemini. The resulting JSON is saved locally for later review.

Automated tests and the offline demonstration require **zero Gemini API calls**.

### Step 3 — Launch the interface

```powershell
python -m streamlit run app.py
```

The Streamlit application has four tabs for workbook overview, deterministic validation, AI proposals and human review, and export results. Findings filters change the table display while the review report includes every finding.

For the bundled demonstration, leave the workbook uploader empty to load the fictional sample. Workbook inspection enforces a 20 MB limit. Older Streamlit versions can display a larger server transport limit in the upload control.

For the bundled workbook, the interface checks any saved local response before using the offline fixture. Workbook uploads use explicitly uploaded proposals. The overview identifies the active source and any rejected file. It reports deterministic-only mode when no usable proposals are present, and the findings remain available in the UI and review-report download.

### Step 4 — Review and export corrections

Confirm the relevant record identities and approve the suggested corrections.

The **Export and Results** tab includes the review report and, after approval, the corrected workbook and its audit.

- `sheetwise_organized.xlsx` — a new workbook containing approved changes.
- `sheetwise_export_audit.json` — records changes, source references, integrity hashes, and validation results.
- `sheetwise_review_report.json` — records the complete findings, original proposals, matches, and review decisions.

The original workbook remains unchanged.

Alternatively, use the command-line exporter after saving an approved review report to `results/sheetwise_review_report.json`:

```powershell
python scripts/export_review.py --review results/sheetwise_review_report.json
```

The CLI writes `results/sheetwise_organized.xlsx` and `results/sheetwise_organized.audit.json` by default. For a review of a different workbook, supply the same source with `--workbook` and the same rules with `--schema`.

Review reports must include the original AI proposal and evidence quote for each
match. Regenerate older review reports in Streamlit before using them for export.
The exporter reruns validation and matching against the source workbook and
checks the quoted evidence. These checks establish consistency with the workbook.
The reviewer remains responsible for assessing the proposed values and identity.

### Step 5 — Run automated tests

```powershell
python -m pytest -q
```

The tests cover extraction, deterministic validation, classification output, record matching, approval rules, export protections, and stabilization behavior.

The release check in a clean Windows environment recorded **115 passed, 0 failed, and 1 skipped**. Windows denied permission to create the symbolic link used by one CLI regression. The Ubuntu CI workflow installs `.[dev,ui]` and is the intended environment for that check. The suite runs offline.

If Windows denies access to the default pytest temporary folder, use a fresh test directory under `results/`.

```powershell
$testTemp = Join-Path 'results' ('pytest-' + [guid]::NewGuid().ToString('N'))
python -m pytest -q -rs -p no:cacheprovider --basetemp $testTemp
```

## Safety and validation safeguards

The prototype incorporates the following safeguards:

- **Synthetic data only:** Public demonstration files are fictional.
- **Source preservation:** The uploaded workbook is never edited in place.
- **Human approval:** AI proposals require review before modifications are exported.
- **Restricted writes:** Only approved suggestions for configured, previously empty cells are eligible for export.
- **Traceability:** Each correction retains a reference to the original information.
- **Hash verification:** The exporter checks the input SHA-256, and the Streamlit workbook and audit share one verified export snapshot.
- **Independent review checks:** The exporter rebuilds baseline findings and record matches from the source and checks the proposal's cited evidence.
- **Conflict prevention:** Duplicate decisions, duplicate destinations, conflicts, and CLI paths that alias inputs or other outputs are rejected before writing.
- **Post-export validation:** The generated workbook is checked again for remaining issues.
- **Formula preservation:** Formula expressions are preserved, and Excel recalculation is requested when the output is opened.

## Limitations and future improvements

The demo assumes a configured workbook layout and uses selected text notes. Complex drawings, images, embedded objects, macros, external links, and certain advanced Excel features are outside the supported export scope.

Review JSON records a decision and is unsigned. It cannot authenticate a reviewer. Evidence checks establish that a quote occurs in the source, and the reviewer must assess the interpretation and record identity. The exporter preserves formula expressions and requests recalculation in a compatible spreadsheet application. Actual formula evaluation happens in that application.

CLI path checks run before writes. Concurrent filesystem changes can invalidate a preflight check. The CLI writes the workbook and audit separately, so an interrupted export can leave an incomplete pair. Verify the audit hash against the workbook before relying on the pair.

Future work may cover additional fictional datasets, more flexible schemas, stronger matching, and measured classification accuracy. OCR, complex workbook object handling, external integrations, and authenticated approvals are deferred.

## Public repository and academic-use notice

SheetWise AI Organizer is an **academic software engineering prototype** intended to demonstrate a modular AI-assisted spreadsheet workflow.

The release is limited to academic use with fictional data. Production decisions, medical-document analysis, and payroll processing are outside its scope. Keep API keys, private workbook files, generated reports, and caches out of the public repository.

The project demonstrates a complete checkpoint workflow:

**Excel extraction → Deterministic validation → AI interpretation → Record matching → Human review → Controlled Excel export.**
