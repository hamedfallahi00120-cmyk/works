# Phase 06 — Quality gates, regression and end-to-end acceptance

Phase 06 makes one delivery decision for every report path.  The gate answers a
technical question per stage; `RunStatus` answers the product question: may this
run be described as a completed report at all?  A clean extraction alone is not
enough, and a build or unit-test pass is not product acceptance.

The implementation is on `phase-06-quality-gates-acceptance` and is not merged to
`main`.  Owner acceptance is required before Phase 07.

## 1. One gate, seventeen stages

`src/local_office_ai/quality/models.py` defines `GateStage` in fixed order:

| # | Stage | Pre-production | Final |
| :- | :--- | :---: | :---: |
| 1 | `SOURCE_AVAILABILITY` | yes | yes |
| 2 | `SOURCE_INTEGRITY` | yes | yes |
| 3 | `FILE_READABILITY` | yes | yes |
| 4 | `EXTRACTION_COMPLETENESS` | yes | yes |
| 5 | `BLOCK_DETECTION` | yes | yes |
| 6 | `PERIOD_IDENTIFICATION` | yes | yes |
| 7 | `SEMANTIC_CLASSIFICATION` | yes | yes |
| 8 | `DATA_QUALITY` | yes | yes |
| 9 | `STATISTICAL_VALIDITY` | yes | yes |
| 10 | `DUPLICATE_DETECTION` | yes | yes |
| 11 | `CROSS_SOURCE_RECONCILIATION` | yes | yes |
| 12 | `PROVENANCE_COMPLETENESS` | yes | yes |
| 13 | `AI_PARTICIPATION` | after AI runs | yes |
| 14 | `REQUEST_FULFILLMENT` | yes | yes |
| 15 | `OUTPUT_FORMAT` | **no** | after the writer |
| 16 | `DOCUMENT_INTEGRITY` | **no** | after the writer |
| 17 | `REPORT_COMPLETENESS` | **no** | after the writer |

`QualityGateReport` keeps `pre_production` as a nested report, so the final gate
can be traced back to the exact pre-production verdict.  `missing_stages` lists
stages that were not evaluated.  `OUTPUT_FORMAT`, `DOCUMENT_INTEGRITY` and
`REPORT_COMPLETENESS` are never evaluated before a real writer has produced a
real file.

A blocking failure in a critical stage (source availability, readability,
extraction, semantic classification, provenance, output format, document
integrity) or an explicitly blocking finding sets `blocked=True`.
`SOURCE_INTEGRITY` compares the recorded SHA-256 with the current file; a changed
source is a `FAIL` and a `FAILED` delivery, not a blocked gate.  The
pre-production gate is checked before the writer: a blocked run returns
`BLOCKED`, writes no report and never calls the generator.

## 2. Independent delivery statuses

`src/local_office_ai/quality/status.py` defines five statuses:

| Status | Meaning | CLI exit |
| :--- | :--- | :---: |
| `COMPLETED` | clean gate, requested output present, input unchanged | 0 |
| `COMPLETED_WITH_WARNINGS` | valid report with warnings/non-blocking failures | 0 |
| `PARTIALLY_COMPLETED` | requested comparison/AI not fulfilled, missing output, file failure | 3 |
| `FAILED` | no usable report or changed input | 4 |
| `BLOCKED` | critical gate failure; no valid report produced | 5 |

`USAGE` remains exit code 2 for argument errors and user abort.  An unknown
status is never treated as success.

Rules enforced by `run_status_from_gate`:

- a blocked gate is always `BLOCKED`;
- a missing requested output is `PARTIALLY_COMPLETED`;
- a changed input is `FAILED`;
- a required-AI failure, an unfulfilled request or a failed source file is
  `PARTIALLY_COMPLETED`;
- an ordinary non-blocking failure or warning is `COMPLETED_WITH_WARNINGS`;
- only a clean `PASS` is `COMPLETED`.

The single-file CLI, folder CLI and `--acceptance` path all return these codes.

## 3. AI participation (QG-02)

The gate records one of five values:

- `AI_COMPLETED`
- `AI_PARTIAL`
- `AI_FAILED`
- `AI_OFFLINE_ONLY`
- `AI_NOT_REQUESTED`

The stage evidence keeps the raw AI status, the model, the mode, the telemetry
call count, the error and whether AI was requested/required.

- AI not requested is a clean `PASS`; the stage summary explicitly says the
  output is rule-based and offline.
- A requested model that failed, returned a partial answer, or stayed offline is
  a `FAIL`/`WARNING` and is never presented as a successful intelligent
  analysis.
- A required AI failure (explicit `--require-ai`, an explicit model request in
  the Persian text, or `--require-ai` with `--no-ai`) is a `FAIL` with
  `required=True`; the delivery becomes `PARTIALLY_COMPLETED`, not success.
- The AI stage is not a critical data stage, so it does not block the report.  It
  does prevent a successful-intelligent-analysis claim.

## 4. Request fulfillment (QG-03)

`REQUEST_FULFILLMENT` reads the real `RequestAnalyzer` intent and the real
`request_answers`, `indicator_periods` and `multi_source` comparisons.  A request
for a period comparison with no produced comparison is `FAIL`, even when every
file was extracted perfectly.  Ranking and trend requests produce `WARNING` when
their answer kind is missing.  A request with no data at all is `WARNING`; a run
with no request is `PASS` with a clear note.

This closes the false-success case where “files were read” was mistaken for
“the user's question was answered”.

## 5. Paths that now share the gate

- `app/workflow.py` — single-file pre-production gate (stages 1–11 + request),
  final gate after the writer, `RunResult.quality_gate`, `RunResult.status`.
- `app/folder_workflow.py` — folder pre-production gate over all files and the
  final gate after the XLSX/DOCX writer; cross-file totals are refused when the
  duplicate-control decision is not `ALLOWED`.
- `app/document_set_workflow.py` — mixed-document path now builds the same
  pre/final gate instead of returning an ungated result.
- `quality/acceptance.py` — acceptance runs the folder workflow, then applies the
  same false-success checks, including AI status and request fulfillment.
- `ui/cli.py` — `--acceptance`, `--acceptance-input`, `--acceptance-dir`,
  `--checkpoints`, `--require-ai`; every path returns the shared exit code.

`mixed_report_writer.py` remains a writer, not a workflow: it is only reached
through the gated document-set path and never writes a “final valid report” on
its own.

## 6. Acceptance and false-success checks

`AcceptanceRunner` still requires the requested DOCX, a reopened/valid package,
grounded numbers, complete provenance, no critical failure and verified
checkpoints.  It now also records:

- `ai_participation` — `FAIL`/`WARNING` when the model failed or was partial;
- `request_fulfillment` — `FAIL` when the gate says the request was not fulfilled;
- a blocked gate makes the acceptance status `FAILED` before any other check.

A diagnostic file may exist after a partial/failed run, but the acceptance status
and CLI exit code never call it an accepted final report.

## 7. Test evidence (actual commands, this sandbox)

```bash
python -m pytest tests/test_phase06_quality_gates.py -o addopts="" -q
-> 19 passed in 5.56s (exit 0)

python -m pytest tests/test_phase06_quality_gates.py tests/test_quality_gate.py \
  tests/test_end_to_end_acceptance.py tests/test_cli.py \
  -o addopts="" -q -m "not requires_sample and not requires_ollama"
-> 58 passed, 3 deselected in 23.07s (exit 0)

python -m pytest tests -o addopts="" -q -m "not requires_sample and not requires_ollama"
-> 531 passed, 2 skipped, 37 deselected in 142.16s (exit 0)

python scripts/build_release.py --test-evidence ...
-> archive: dist/Local-Office-AI_Integrated_Release_71eeca5.zip
-> members: 219 (hashed 216); verification: OK
-> manifest source_commit 71eeca5; branch phase-06-quality-gates-acceptance
```

The two skips are `tests/test_floating_monitor.py` and `tests/test_modern_ui.py`
(PySide6 cannot load `libEGL.so.1` in this sandbox).  The opt-in real-Ollama
module is excluded by `-m "not requires_ollama"`; neither skip is counted as a
pass.

### CI [GHA-WIN]

GitHub Actions `Windows / Python 3.14.7` completed with `success` for commits
`cded3c9` and `71eeca5` (PR #19). This is the Windows CI gate, not the owner's
installed environment and not real-file acceptance.

### Regression report

The full public gate is green.  The suites directly affected by Phase 06 are:

- `tests/test_phase06_quality_gates.py` — new, 19 tests (adds source-hash integrity, report completeness, explicit offline AI status in folder XLSX/DOCX and a three-source Word + analytical Excel run);
- `tests/test_quality_gate.py` — 9 tests;
- `tests/test_end_to_end_acceptance.py` — 24 tests;
- `tests/test_cli.py` — 9 tests;
- `tests/test_workflow_v42.py`, `tests/test_workflow_generic.py`,
  `tests/test_output_quality.py`, `tests/test_multiformat_ingestion.py`,
  `tests/test_ollama_reliability.py`, `tests/test_phase04_multi_source.py`,
  `tests/test_phase05_reporting.py` — all green in the full run.

No test was removed, skipped or weakened to make the build green.  One real
behavior was corrected while testing: a simple workbook with no declared total
used to turn the statistical stage into `WARNING` just because there was nothing
to reconcile.  That informational note is now advisory; a substantive
reconciliation warning still fails/warns the stage.  A second real bug was
corrected: the single-file request stage ignored row-indicator comparisons and
would report a fulfilled comparison as unfulfilled.

### The 38 sample-dependent tests

```bash
python -m pytest tests -o addopts="" -q -m "requires_sample"
-> 1 failed, 2 skipped, 35 errors in 3.29s
```

They are **not** counted as successful.  The single failure is
`test_packaging.py::test_sample_workbook_lives_in_data_input`; the 35 errors are
`sample_path` fixture errors because
`data/input/Book2_AI_V4_2_Monitored.xlsx` is not in this public repository.  The
two skips are environment-dependent.  These tests must be run by the owner on
the Windows target where the real workbook exists.

### End-to-end report

The real three-file scenario (five-month accident statistics, five-month
violation statistics, old Word report) cannot be run here: the owner's files are
not in the repository.  The synthetic equivalent is exercised by
`tests/test_phase06_quality_gates.py::test_three_source_folder_produces_word_and_analytical_excel`
and by `tests/test_end_to_end_acceptance.py::test_acceptance_two_excel_sources_and_word_reference`:
two real openpyxl workbooks plus a real DOCX reference produce a new DOCX, a
folder analytical XLSX, per-source comparisons, a completed AI stage (fake model
contract), grounded numbers, provenance and a final gate.  The model server is
not available in this sandbox, so the test asserts the real `AIAnalyzer` call
contract; real Qwen narrative remains owner-side.  This is pipeline evidence,
not acceptance of the owner's data.

### AI participation report

`NOT VERIFIED — OWNER WINDOWS TARGET REQUIRED`.  This sandbox has no Ollama
service and no Qwen model.  The gate contract is tested with real `AIOutcome`
statuses and the Phase 02/04 test servers; no real Qwen narrative was produced
here.  The owner must run the acceptance command with `use_ai=True` on the
target and confirm `AI_ANALYSIS_COMPLETED` in the gate evidence.

### Remaining errors and limits

1. The owner's real workbooks and old Word report are not in the repository;
   real-file acceptance remains owner-side.
2. Real Qwen execution is unverified in this sandbox.
3. Windows Word rendering, B Nazanin/Tahoma availability and the PySide6 UI are
   not verifiable on Linux; tests assert OOXML properties only.
4. `REQUEST_FULFILLMENT` understands the intents the existing analyzer produces.
   A free-form request that the analyzer does not classify gets a warning, not a
   guessed comparison.
5. `RELEASE_MANIFEST.json` and `dist/Local-Office-AI_Integrated_Release_71eeca5.zip`
   were rebuilt from commit `71eeca5` (Phase 06). The package was extracted and
   verified by the builder. Owner acceptance is still required before merge.
6. A partial delivery may leave a diagnostic file by design.  It is labelled
   partial and returns exit code 3; it is never called an accepted final report.

## 8. Owner acceptance command

On the Windows target, with the real files:

```bat
venv\Scripts\python.exe run_engine.py --acceptance ^
  --acceptance-input "path\to\accidents.xlsx" ^
  --acceptance-input "path\to\violations.xlsx" ^
  --acceptance-input "path\to\old-report.docx" ^
  --checkpoints checkpoints.json ^
  --output report.docx --acceptance-dir acceptance ^
  --require-ai
```

Expected:

- exit code 0 only for `accepted`;
- `AI_ANALYSIS_COMPLETED` in the AI stage;
- `REQUEST_FULFILLMENT` `PASS` for the requested comparison;
- every stage `PASS`, a reopened/valid DOCX, grounded numbers and complete
  provenance.

Any other combination is `partial` (3), `failed` (4) or `unverified`/blocked
(5), and must not be reported as a successful final report.
