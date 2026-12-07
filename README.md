# SheetWise AI Organizer

**An academic software engineering prototype for AI-assisted Excel validation and review.**

SheetWise analyzes a deliberately messy Excel workbook, detects rule-based data issues, interprets selected free-form notes, matches proposed information to existing records, and lets a reviewer approve safe corrections. Approved changes are written to **a new workbook**, with an audit report and a second validation pass.

Both bundled workbooks and their response fixtures were created for the academic demonstration using fictional data. The default workflows run offline.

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
| **6.5A–D — Workbook compatibility** | `workbook_compatibility.py`, preflight, and the image inventory | Checks layout and rule coverage, reports known structural export restrictions, and identifies drawing placements without opening image contents. |
| **6.5E–F — Controlled inference experiments** | Text inference, `image_extractor.py`, `document_interpreter.py`, and `gemini_vision.py` | Verified one live text inference and one live image inference on the fictional fixtures. Document comparison stays separate from the Excel correction pipeline. |
| **6.6A — Document Evidence interface** | `document_evidence.py` and `document_evidence_ui.py` | Reviews the bundled letter offline or from a compatible saved report, verifies provenance, recomputes comparisons, and records session-scoped visual review. |
| **6.6B — Final academic release verification** | Local verification and Ubuntu CI configuration | Checks the clean installation, offline demos, controlled review and export, and release dependencies. |

## Verified demonstration results

The bundled fictional demonstration yielded:

| Measurement | Observed result |
| --- | ---: |
| Worksheets in sample | 5 |
| Structural schema compatibility | `COMPATIBLE` |
| Initial deterministic findings | 21 |
| AI proposals examined | 2 |
| Human-approved cell updates | 2 |
| Findings remaining after export | 19 |
| Resolved findings | 2 |
| New findings after export | 0 |

The browser export filled `Expenses!E8` with the native Excel date `2026-11-21` and `Expenses!D9` with numeric `90`. The existing `75` in `D8` stayed in place, and `A8` remained blank and flagged. The source workbook was byte-for-byte unchanged, and the downloaded workbook SHA-256 matched its audit.

These results apply to the bundled fictional dataset. The automated test also checks the other cell values, worksheet names, formulas, supported worksheet structures, and recalculation flags. Desktop Excel 16.0 recalculated all six Overview formulas in a read-only check. The source and downloaded workbook hashes stayed unchanged during that check.

### Recorded Gemini experiments

Both experiments used `gemini-3.5-flash-lite` with Gemini SDK `3.6.1`. Each experiment made one request and received HTTP 200. The final release verification uses offline fixtures and mocked requests.

| Experiment | Input | Latency | Input tokens | Output tokens | Total tokens |
| --- | --- | ---: | ---: | ---: | ---: |
| Text interpretation | Two fictional notes | 1.028 s | 174 | 164 | 338 |
| Image interpretation | One fictional supporting letter | 2.196 s | 1,257 | 232 | 1,489 |

Reasoning-token usage was unreported for both experiments. The text response produced two structurally valid proposals with matching evidence. One suggested adding a record where SheetWise matched an existing row. Correction eligibility and identity confirmation still followed deterministic rules. The image response produced **six exact field matches out of seven**. Its returned document type, `fictional_supporting_letter`, was semantically consistent with the expected `supporting_letter` and counted as an exact label mismatch. The Streamlit panel displays the canonical type alongside the original value. The experiment’s scoring remains unchanged.

## Repository structure

```text
sheetwise-ai-organizer/
├── app.py
├── config/
│   └── generic_schema.json
├── samples/
│   ├── sheetwise_messy_sample.xlsx and ai_demo_response.json
│   └── sheetwise_image_demo.xlsx and image_demo_response.json
├── scripts/
│   ├── run_ai_demo.py
│   ├── export_review.py
│   ├── inspect_workbook_compatibility.py
│   ├── generate_image_fixture.py
│   └── run_image_demo.py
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
│   ├── workbook_compatibility.py
│   ├── processing_policy.py and workbook_limits.py
│   ├── image_extractor.py
│   ├── document_interpreter.py
│   ├── document_evidence.py and document_evidence_ui.py
│   ├── gemini_vision.py
│   └── __main__.py
├── tests/
├── pyproject.toml
├── .env.example
├── .gitignore
└── README.md
```

The `results/` directory is used locally for generated reports, cached AI responses, and exported files. It should not be committed to GitHub.

## Requirements and installation

- The Ubuntu GitHub Actions workflow uses Python 3.11. The local final release check uses Python 3.14.7 on Windows. The base package declares Python 3.10 as its minimum, and the UI and AI extras can require a newer Python.
- SheetWise uses `openpyxl` and `pydantic` for the core workflow. The `dev` extra installs `pytest`, `ui` installs Streamlit, and `ai` installs the Gemini client, `python-dotenv`, and the HTTPX transport used by the guarded vision call and SDK-backed tests.
- Use a terminal and web browser for the offline workflow. An API key is required only when requesting live Gemini inference.

From the repository root, on Windows PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e ".[dev,ui,ai]" "google-genai==3.6.1"
python -m pip check
```

On macOS or Linux, activate the virtual environment with `source .venv/bin/activate`. The `.[dev,ui]` extras are enough for the offline demos. Use the full installation above for release testing so the Gemini transport mocks also run without credentials.

### Optional Gemini configuration

For live inference, create a private `.env` file in the project root using settings such as these.

```dotenv
GEMINI_API_KEY=your_key_here
GEMINI_MODEL=gemini-3.5-flash-lite
```

Use a model available to your Gemini API account.

Keep `.env` private and outside Git. Use placeholders only in the public `.env.example` template.

## How to reproduce the checkpoint

### Step 1 — Inspect and validate the workbook

```powershell
python -m sheetwise samples/sheetwise_messy_sample.xlsx --validate --schema config/generic_schema.json --output results/validation.json
```

The CLI checks workbook structure and candidate rule coverage before extracting cells for validation. It inspects and validates the same workbook and schema bytes. If preflight blocks validation, the command exits with a reason and leaves the JSON output untouched. A structurally compatible workbook can still have deterministic findings. Sheet protection alone permits validation and blocks correction approval and export.

Omit `--validate` to extract cells, formulas, and comments without making a data quality assessment. Use the structural diagnostic CLI below for a read-only overview without cell values. All of these commands run offline.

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

Live mode checks the SHA-256 of the bundled fictional workbook before selecting notes or consulting the cache. The required digest is `c193c0b70a359bd84e2d91447d3c735f2d5e4a9cc102e53f03219dadec649bb7`. A changed workbook is rejected even when a cache exists or `--refresh` is supplied. Live text mode requires explicit opt-in and configures SDK retry limits. The transport-level request budget applies to the vision demo only. An uncached or refreshed text run sends selected fictional notes to Gemini and saves the validated JSON locally for review.

Automated tests and the offline demonstration require **zero Gemini API calls**.

### Step 3 — Launch the interface

```powershell
python -m streamlit run app.py
```

The Streamlit application has four tabs for workbook overview, deterministic validation, AI proposals and human review, and export results. Findings filters change the table display while the review report includes every finding.

For the bundled demonstration, leave the workbook uploader empty to load the fictional sample. Workbook inspection enforces a 20 MB limit. Older Streamlit versions can display a larger server transport limit in the upload control.

The text proposal JSON limit is 1 MB (1,000,000 bytes) per uploaded, saved, or bundled response. Without an explicit upload, the bundled workbook can use the offline fixture if the saved response is missing or rejected. A rejected explicit upload leaves the workbook in deterministic-only mode. The overview identifies the active source and explains rejections. Changing or rejecting a proposal source clears obsolete approvals and the prepared export. Findings remain available in the UI and review-report download for eligible workbooks.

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
python -m pytest -q -rs
```

Tests cover extraction, deterministic validation, mocked Gemini text and vision requests, preflight, saved evidence loading, visual review, and guarded Excel export. The Ubuntu CI job installs the development, UI, and AI extras, checks the installed SDK and dependencies, and runs the offline suite with skip reasons visible.

The reviewed academic release (`fe3c587`) had these pre-maintenance results.

- Clean Windows on Python 3.14.7 reported **241 passed, 0 failed, and 1 skipped** after **153 targeted tests** passed. Windows collected an additional case-insensitive path-alias test. The skip occurred because Windows denied permission to create a symbolic link.
- Ubuntu on Python 3.11 reported **241 passed, 0 failed, and 0 skipped** in **24.68 seconds** on the feature branch. [Feature-branch CI](https://github.com/JAndre02/sheetwise-ai-organizer/actions/runs/47720910159)
- The workflow on `main` succeeded. Its exact pytest summary has not been independently inspected. [Main CI](https://github.com/JAndre02/sheetwise-ai-organizer/actions/runs/47722130990)
- The symbolic-link regression passed in the independent Linux check.

Phase 6.7 maintenance verification on Windows with Python 3.14.7 and `google-genai` 3.6.1 recorded **268 passed, 0 failed, and 1 skipped**. The focused run passed 131 tests, including all 29 cases in the Gemini text and vision test modules. Windows skipped the symbolic-link regression because of filesystem permissions. Ubuntu CI for the maintenance patch is pending.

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

## Offline workbook compatibility diagnostics

Open **Workbook Preflight** in Streamlit to inspect a workbook before deterministic validation. The panel shows extraction, worksheet and formula counts, comments, schema structure, candidate rule coverage, embedded objects, and structural export restrictions. The existing 20 MB upload limit applies. Streamlit keeps the current inspection in the browser session's server-side state and clears previous approvals and the export snapshot when the workbook changes.

On recognized layouts with applicable checks, deterministic findings remain separate from preflight. The bundled workbook is structurally compatible and still produces 21 findings. Streamlit, CLI validation, and the Excel exporter use the same processing policy. Partial, unsupported, indeterminate, and zero-coverage workbooks stay in inspection mode. The policy also checks package restrictions, indeterminate export assessments, and the combined worksheet area. The exporter independently checks the source bytes and active schema before reconstructing the workbook.

From the repository root, run the structural diagnostic on a local `.xlsx` file. The default schema is `config/generic_schema.json`. Pass `--schema` for a different local schema, or omit `--output` to print the JSON.

```powershell
$run = [guid]::NewGuid().ToString('N')
python scripts/inspect_workbook_compatibility.py --workbook 'C:\path\to\Workbook1.xlsx' --output "results/compatibility-$run/workbook-1.json"
python scripts/inspect_workbook_compatibility.py --workbook 'C:\path\to\Workbook2.xlsx' --output "results/compatibility-$run/workbook-2.json"
```

Use a new report path for each run. The tool checks for aliases to its inputs and creates the report exclusively. It hashes the source before and after inspection. Worksheet indices are one-based, and the JSON contains aggregate structure and rule coverage without workbook names, cell values, formula expressions, comment text, or input paths.

| Schema state | Meaning |
| --- | --- |
| `COMPATIBLE` | The expected headers match at their configured positions for every data sheet and the configured overview, if present. |
| `PARTIALLY_COMPATIBLE` | At least one data layout matches fully or has multiple matching headers, with required structural coverage missing elsewhere. |
| `UNSUPPORTED` | The configured data sheets are absent or have unrelated headers, with no recognized data layout. |
| `INDETERMINATE` | The inspection or schema was unusable, or the available header evidence was insufficient. |

Custom schemas can specify a `layout` with `header_row` and a `headers` map from column letters to expected label text. Matching ignores case and normalizes spaces. Matching worksheet names is only a preliminary count. Invalid values, missing required values, and duplicate records remain the responsibility of deterministic validation. A recognized layout can have zero candidate checks, such as a workbook containing only matching headers. Candidate coverage estimates where checks could apply on fully matched layouts. A zero count cannot establish data quality. Export assessment separately reports detected restrictions, no known structural restriction, or an indeterminate result. Controlled export still requires validation, review, and eligibility checks.

Observed dimensions use stored cell coordinates and merged ranges. Cache counts reflect stored formula values. Empty cache elements may represent missing results or empty strings. The tool identifies standard DrawingML picture placements through relationships and counts stored image entries separately. Image inventory groups placements by anonymous worksheet index and reports available one-based cell coordinates or absolute positions in English Metric Units (EMU). Image payloads are unopened. Legacy drawings, grouped shapes, shape fills, unresolved references, and some in-cell images can make placement counts incomplete.

Inspection is bounded to 64 MB on disk, 256 MB of declared expanded ZIP size, 16 MB per inspected XML part, 4,096 package entries, 128 sheets, and 500,000 cell records. Rule coverage has a separate workload limit and can be unavailable even when the layout is recognized. The image report lists up to 10,000 placements and marks any truncated inventory incomplete. A size or inspection failure produces a sanitized diagnostic when possible. Files too large to hash have unverified integrity.

## Offline embedded-document demonstration

The image demonstration uses a separate fictional workbook with a decorative logo on **Overview** and a supporting letter on **Leave Records**. The CLI inventories both placements, then reads only the designated letter at `G4` from the verified bundled workbook. It uses the checked-in response fixture and makes zero model requests. Pillow is available through the existing UI extra.

To use the Streamlit demonstration, run `python -m streamlit run app.py`. Open **Document Evidence — Experimental** and turn on **Open fictional document demonstration**. The panel uses the bundled image workbook independently of the main workbook uploader. It previews the letter and compares the structured fields with the bundled worksheet record. An optional JSON upload accepts a compatible saved Gemini vision evidence report. SheetWise matches the workbook, image, and placement provenance and recomputes the comparison. An unsigned report cannot authenticate its claimed inference origin. The panel runs offline.

The supported canonical document type is `supporting_letter`. The exact aliases `fictional_supporting_letter`, `medical_leave_supporting_letter`, and `supporting_medical_leave_letter` display that canonical label alongside the original value. Other labels remain unsupported and visible as returned. This presentation leaves the historical vision experiment at six exact matches out of seven, with the document-type label mismatch preserved.

Open **Visual review**, compare each field and its excerpt with the letter, select a decision for all seven fields, then choose **Record visual review**. Disputed or unreadable fields remain recorded as exceptions. The session review resets when the interpretation or its source changes. Reviewer identity is unauthenticated. The document review is independent of Excel correction approval and export.

From the repository root in PowerShell:

```powershell
$run = [guid]::NewGuid().ToString('N')
python scripts/run_image_demo.py --output "results/image-demo-$run.json"
```

Optional fixture regeneration writes a separate workbook for inspection. The demo CLI accepts the exact bundled workbook hash. Generated archive bytes can vary by Pillow, openpyxl, or compression version.

```powershell
python scripts/generate_image_fixture.py --output "results/recreated-image-demo-$run.xlsx"
```

The extractor accepts an explicit worksheet drawing placement from preflight and the corresponding workbook SHA-256. The supported formats are single-frame PNG and JPEG with a matching package MIME type. Each selected image is limited to 5 MB, 4,096 pixels per edge, and 8 million pixels. Package limits from preflight also apply. The JSON includes anonymous placement and media identifiers, the workbook and image hashes, and image dimensions. Grouped drawings, VML, external images, and some in-cell images are outside extraction support.

The fictional letter omits an issue date and states three days for November 10–12, 2026. The workbook lists five days for Alex Example (`DEMO-001`). The report records the two-day discrepancy and stores the calculated inclusive calendar span separately from the stated duration. The fixture comparison checks against values established when the fictional letter was authored. All excerpts still require human visual verification. The report is read-only and cannot provide approved changes to Excel export.

An explicitly authorized Gemini verification uses `--live` with a new `--output` under `results/` and the same optional Gemini configuration as the text demo. The request is limited to the verified fictional letter, extraction instructions, and the response schema. The transport permits one request for the report and writes a receipt before dispatch. SDK retries, redirects, automatic continuation, and function follow-ups are disabled. The live report preserves the provider response and model text when available, records token usage when the service reports it, and keeps the comparison pending visual verification. The offline command above remains the default and works without the AI extra.

## Limitations and future improvements

The demo assumes a configured workbook layout and uses selected text notes. Complex drawings, images, embedded objects, macros, external links, and certain advanced Excel features are outside the supported export scope.

Document Evidence is a read-only exercise on the bundled fictional letter. Visual review records what a reviewer reports seeing. Medical-document authentication, leave authorization, image-derived corrections, and safe reconstruction of arbitrary complex Excel workbooks are outside the academic release scope.

Review JSON records a decision and is unsigned. It cannot authenticate a reviewer. Evidence checks establish that a quote occurs in the source, and the reviewer must assess the interpretation and record identity. The exporter preserves formula expressions and requests recalculation in a compatible spreadsheet application. Actual formula evaluation happens in that application.

CLI path checks run before writes. Concurrent filesystem changes can invalidate a preflight check. The CLI writes the workbook and audit separately, so an interrupted export can leave an incomplete pair. Verify the audit hash against the workbook before relying on the pair.

Future work may cover additional fictional datasets, more flexible schemas, stronger matching, and measured classification accuracy. OCR, complex workbook object handling, external integrations, and authenticated approvals are deferred.

## Public repository and academic-use notice

SheetWise AI Organizer is an **academic software engineering prototype** intended to demonstrate a modular AI-assisted spreadsheet workflow.

The release is limited to academic use with fictional data. Production decisions, medical-document analysis, and payroll processing are outside its scope. Keep API keys, private workbook files, generated reports, and caches out of the public repository.

The project demonstrates a complete checkpoint workflow:

**Excel extraction → Deterministic validation → AI interpretation → Record matching → Human review → Controlled Excel export.**
