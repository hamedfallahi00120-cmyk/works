# Release stabilization — integration audit

Stage: release engineering, integration audit, quality control and transfer packaging.
Branch: `chore/release-stabilization-and-package`. Base: `main` at
`9784d31d3f2256964a268828cfd29181d59cb14f`.

This stage does **not** re-implement, re-merge or re-audit any stage. It verifies the
accepted state, fixes only provable defects and documents what is still unverified.

## 1. Method

1. Read the real repository state from the GitHub API and from the working clone, not
   from the documentation.
2. Read `AGENTS.md`, `MASTER_PROJECT_HANDOVER_PUBLIC.txt`, `PHASE0_BASELINE_AUDIT.md`,
   `README.md`, `docs/quality_evidence.md`, `docs/NEXT_AGENT_START_HERE.md`,
   `DEPLOY.md`, `Deploy_Update.bat`, `docs/PROMPT_05B_ACCEPTANCE.md`.
3. Map every module and its imports, then follow each produced artefact to its consumer.
4. Run the focused suites and the public gate on CPython 3.14.7 in an isolated venv.
5. Exercise real end-to-end runs with generated workbooks (single file, folder, XLSX,
   DOCX, rejected formats) and inspect the produced files.
6. Change only what a finding justifies; add a test for every changed contract.

## 2. Baseline verification

- GitHub reports `hamedfallahi00120-cmyk/works`, default branch `main`, **public**.
- `origin/main` = `9784d31d3f2256964a268828cfd29181d59cb14f`, identical to the merge
  commit of PR #13 and to the clone HEAD before this stage.
- All ten pull requests are merged (`merged: true`, `merged_at` recorded):

| Stage | PR | Merge commit | Merged at (UTC) |
| :--- | :---: | :--- | :--- |
| 01A | #4 | `f572c47c6359bf352e6e5e80e56caaad26ec7ec6` | 2026-11-27 12:12 |
| 01B | #5 | `113cc1f6b4a80d95ea2afa134df63414246d1359` | 2026-11-27 13:08 |
| 02A | #6 | `d173465bf14d3becc84d3a32532eeb1120b1b774` | 2026-11-27 15:29 |
| 02B | #7 | `891b6626bbc0474ec48c536245957c04175c5d50` | 2026-11-27 16:55 |
| 03A | #8 | `0b075a86a9226d8d15960281a81b45cbea2faf15` | 2026-11-27 18:29 |
| 03B | #9 | `18fb3d4a228c91e36c2d13cea09d4a84239fd1ef` | 2026-11-27 20:28 |
| 04A | #10 | `4741a9842fbc84ad4c30023a787dfce7e4036e53` | 2026-11-27 22:01 |
| 04B | #11 | `8f77c25e0405b0367daad85ba0e3f82f1d4ce4a6` | 2026-11-28 07:51 |
| 05A | #12 | `96f1e1a32e61ee846a1dcc305a8cc24dd499ac62` | 2026-11-28 09:01 |
| 05B | #13 | `9784d31d3f2256964a268828cfd29181d59cb14f` | 2026-11-28 09:57 |

`main` had not moved past the stated baseline when this stage started, so the baseline was
used as given and no divergence had to be recorded.

## 3. Stage presence and behaviour (verified, not re-implemented)

Each stage's key modules are present in `main` and its focused suite passes on this
commit:

| Stage | Key modules | Focused suite | Result |
| :--- | :--- | :--- | :--- |
| 01A | `excel/period_detection.py`, `excel/extraction_model.py`, `excel/structure_intelligence.py` | `test_extraction_model.py`, `test_structure_intelligence.py`, `test_period_detection.py` | pass |
| 01B | `excel/row_classification.py`, `excel/table_detector.py` | `test_multiblock_extraction.py` | pass |
| 02A | `excel/semantic_vocabulary.py`, `excel/semantic_classification.py`, `excel/data_quality.py` | `test_semantic_quality.py` | pass |
| 02B | `excel/statistical_reconciliation.py` | `test_statistical_reconciliation.py` | pass |
| 03A | `excel/period_alignment.py`, `excel/semantic_matching.py` | `test_semantic_matching.py` | 23 passed |
| 03B | `excel/duplicate_control.py` | `test_duplicate_control.py` | 18 passed |
| 04A | `reporting/formats.py`, `reporting/specification.py`, `reporting/template.py`, `reporting/generator.py` | `test_report_output_formats.py` | pass |
| 04B | `reporting/docx_report_writer.py`, `reporting/docx_rtl.py`, `reporting/docx_validation.py` | `test_docx_report_writer.py` | pass |
| 05A | `quality/models.py`, `quality/provenance.py`, `quality/gate.py` | `test_quality_gate.py` | 9 passed |
| 05B | `excel/indicator_periods.py`, `excel/accident_semantics.py`, `reporting/multi_source.py`, `quality/acceptance.py` | `test_end_to_end_acceptance.py` | 24 passed |

## 4. Pipeline order (from the code, not from the diagram)

`app/workflow.py::_analyze` runs: read → detect tables → structure intelligence →
semantics → quality → period matrix → statistics → reconciliation → matching →
duplicate control → provenance → gate (stages 1–11). `::run` then resolves the report
specification, routes to one writer and re-evaluates stages 12–13 on the delivered file.
`app/folder_workflow.py` repeats the same order across files and adds the folder-level
gate.

Two orderings that look different from the conceptual diagram are deliberate and were
not changed:

- `StructuralExtractionModel` is built **after** structure intelligence and matching,
  because it projects their evidence and must not re-detect. Blocking, header and column
  identity all come from the earlier stages.
- Statistical reconciliation runs **after** the period matrix and semantic matching runs
  **after** sheet-level period evidence is final. Reordering them to match the diagram
  would break period-aware matching.

## 5. Inter-module contracts

### 5.1 Artefact → consumer

| Artefact | Produced by | Consumed by | Note |
| :--- | :--- | :--- | :--- |
| `AnalysisResult.extraction` | `ExtractionModelBuilder` | gate stages 3–6, audit sheets «مدل استخراج» | not read by the clean writer by design |
| `AnalysisResult.semantics` | `SemanticClassifier` | quality, reconciliation, matching, gate, report writer | |
| `AnalysisResult.quality` | `DataQualityAnalyzer` | gate stage 7, clean «اعتبارسنجی داده», audit «کیفیت داده (تفصیلی)» | |
| `AnalysisResult.statistical_reconciliation` | reconciliation engine | report writer, `ReportContent`, AI context, gate stage 8 | |
| `AnalysisResult.semantic_matching` | `match_across_sources` | audit sheet, folder content, gate stage 10 | |
| `AnalysisResult.duplicate_control` | `DuplicateControlAnalyzer` | folder comparison, aggregation decisions, gate stage 9, reconciliation exclusion | |
| `AnalysisResult.provenance` | `ProvenanceLedger` | gate stage 11, audit «ردیابی منبع (شواهد)», `ReportContent` | |
| `AnalysisResult.quality_gate` | `QualityGate.evaluate` | `RunResult.status`, console, UI banner, audit «دروازه کیفیت» | |
| `FolderResult.matching/_control/gate` | folder workflow | folder report, multi-source DOCX, acceptance | |
| `ReportContent` | `specification.py` | XLSX writer (values) and DOCX writer (narrative + tables) | single numeric bridge |
| `AcceptanceRunner` verdict | `quality/acceptance.py` | CLI exit code, acceptance audit files | |

No artefact is produced and ignored. The single documented exception is `extraction`,
which is intentionally not part of the clean profile (it is a technical model; the clean
report shows only requested results).

### 5.2 Single authorities

`Decimal` arithmetic, `row_classification`, `semantic_vocabulary`,
`period_alignment`, `semantic_matching`, `duplicate_control`, `provenance`,
`QualityGate`, `answer_request` and `ReportContent` each have exactly one implementation.
The gate composes the existing analyzers instead of validating a second time; the
reconciliation engine consumes the parent-row exclusion recorded by duplicate control
instead of computing its own overlap rule; the folder workflow merges per-file ledgers
instead of rebuilding them. No parallel validation engine and no duplicated period
parser were found.

### 5.3 Status vocabulary

`quality`/`data_quality`/`gate` share `PASS` / `WARNING` / `FAIL`; matching uses
`matched` / `probable` / `ambiguous` / `rejected` / `comparable`; acceptance uses
`accepted` / `partial` / `failed` / `unverified`. Every one of these serializes to the
processed JSON with its Persian label. Verified by loading the processed JSON of the
real runs below.

### 5.4 None, missing and unresolved input

- A missing component stays `None` (never `0`); a missing denominator yields
  `WARNING` with no average; a zero baseline yields `percent=None`.
- An undetected period stays `not_detected`; a conflict stays `conflicting` and is
  reported, never resolved by preferring one source.
- A missing identifier keeps coverage at `REVIEW`; a missing source cell blocks a derived
  provenance record.
- No code path was found that coerces a blank to zero in the analysis stages.

### 5.5 Single-file vs folder, CLI vs UI

The CLI and the PySide6 UI both call `Coordinator.run`, and the folder button calls
`FolderWorkflow`; both paths run the same analysis stages and the same gate. Format
resolution happens once in `reporting/formats.py` for both. Verified by running the same
workbook through the CLI (`run_engine.py`) and through `Coordinator.run` and comparing
gate status and written sheets.

### 5.6 Structural checks added to this audit

- **Import cycles:** an AST pass over all 103 modules of `src/local_office_ai` (module-level
  `import`/`from ... import` of project modules only, resolved to the defining module)
  reports **0 cycles**. Lazy in-function imports are used where a stage must import a later
  one, so no cycle had to be broken by moving code.
- **Serialization vs deserialization:** every artefact is serialized to the processed JSON
  by `to_dict()`; the analysis JSON is **never read back** into the models. The only JSON
  loaded at runtime is `config/*.json` (settings, UI settings, synonyms) and the
  acceptance checkpoints file, which is input, not re-imported state. There is therefore
  no second deserialization contract that could drift from the serializer.
- **Secrets and personal data:** the packaged tree was scanned for GitHub/Slack/AWS/Google
  token shapes, private-key blocks, `.env` files and credential filenames. No hit was
  found outside the scanner's own marker list; `config/settings.json`,
  `config/ui_settings.json` and `config/synonyms.json` contain only defaults (no host
  names, users, tokens or paths other than `data`). Repository visibility was **not**
  changed, and the builder refuses to package a file that contains a credential marker.
- **Single-file vs folder parity:** the same workbook run through the CLI and through
  `Coordinator.run` produced the same gate status and the same sheet set.

## 6. Findings and fixes

| # | Finding | Severity | Fix |
| :--- | :--- | :--- | :--- |
| F1 | `Run_Tests.bat` ran the **whole** suite as the default, so every owner without the private reference workbook saw a red run (36 `requires_sample` failures). It also installed nothing but gave no guidance. | high (false red gate) | Default is now the public gate `-m "not requires_sample" -ra`; `--all` is explicit, refuses when the workbook is absent, and reports `deselected` as not-passing. `Deploy_Update.bat --test` uses the same gate. Tests: `test_packaging.py::test_default_test_launcher_runs_the_public_gate`. |
| F2 | `Deploy_Update.bat` was a bare overlay: it copied over the target with no backup, no staging, no copy-error detection, no rollback, no report and no list of stale target files. A failed `xcopy` still printed a success-looking summary. | high (data loss risk) | Rewritten: stage in `%TEMP%` → verify the staged package → timestamped backup in `backups\deploy_<stamp>` → copy → verify entry points and compare copied bytes (`fc /b`) → list extra target entries → write `logs\deploy_<stamp>.log` → rollback and exit 8 on failure. Never removes a file, never mirrors, never creates a venv, never installs. Tests: `test_deploy_manifest.py` (six new tests). |
| F3 | `DEPLOY.md` and `Deploy_Update.bat` described different policies, `requirements-dev.txt` was not part of the deployment manifest, and the document claimed a test policy the script did not implement. | high (doc/behaviour mismatch) | `DEPLOY.md` rewritten as the single policy; `requirements-dev.txt` is copied but never installed; the document states the public gate, the meaning of `deselected`, and the rollback limits. Tests: `test_deploy_manifest.py`, `test_packaging.py` assert the two files agree. |
| F4 | Documentation presented historical states as current: PR #8 “open”, 05B “local, not merged”, “repository is private”, old test counts (191/207/324) as today's numbers, a `reports/final_run/` sample that does not exist, and three files claiming “24 tests” where the file has 23 test functions. | medium (misleading status) | Corrected in `README.md`, `docs/NEXT_AGENT_START_HERE.md`, `docs/quality_evidence.md`, `AGENTS.md`. Historical stage sections are kept and explicitly marked historical/superseded. |
| F5 | There was no reproducible transfer package and no way to rebuild it; `dist/` was git-ignored but no builder existed. | medium (delivery risk) | Added `scripts/build_release.py` and `Build_Release.bat`: fixed include/exclude policy, sorted member order, fixed timestamps, secret scan, per-file SHA-256 listing, `RELEASE_MANIFEST.json`, `RELEASE_NOTES.md`, `testzip()`, extraction re-verification, `.sha256` sidecar. Tests: `test_release_package.py` (9 tests). |
| F6 | CI path filter ignored `scripts/**` and the two new launchers, so a packaging-only change could land without running the suite that validates it. | low | `scripts/**`, `Build_Release.bat`, `Run_Tests.bat` added to the PR path filter. |
| F9 | Found during the self-review by running the suite **inside the extracted package**: `.gitignore` was not packaged, so the new `test_generated_reports_never_enter_version_control` failed after extraction. A package must pass its own gate. | medium (package not self-contained) | `.gitignore` added to `INCLUDE_FILES`; `test_release_package.py::test_extracted_package_can_run_its_own_hygiene_test` asserts it stays packaged. |
| F8 | Found during the self-review: `.gitignore` excluded only `data/output/*.xlsx`, `*.json` and `images/`, so a generated `.docx`/`.md`/`.csv` report (or an acceptance audit) could be committed and later shipped inside the package. | medium (user data in version control) | `data/output/*` with `!data/output/.gitkeep`; regression test `test_generated_reports_never_enter_version_control`. |
| F7 | Found during the self-review of this stage: the deployment report recorded only the **count** of extra target entries, while the requirement is that those files appear in the report. The names went to the console only. | medium (incomplete requirement) | The report is now opened before the scan and each extra entry is appended by name (`- <name>`), followed by `extra count: N` (or `- none`). Test updated: `test_bat_writes_a_deployment_report_and_lists_extras`. |

### What was checked and deliberately **not** changed

- No change to analysis, classification, period parsing, reconciliation, matching,
  duplicate control, gate logic, report layout or UI behaviour.
- `QualityGateReport.can_claim_valid_report` stays “no *blocking* failure”. A no-table
  workbook can therefore have `can_claim_valid_report=True` while
  `is_complete_success=False` and `RunResult.status="completed_with_warnings"`. That is
  the documented 05A contract (the audit sheet prints «گزارش معتبر؟» with the qualifier
  «بدون شکست مسدودکننده»), the console prints the gate as failed, and the desktop banner
  renders blocked/failed runs as «ناموفق — گزارش معتبر نیست». It was recorded, not
  “fixed”, because changing it would change a tested contract without a defect.
- Row/matrix behaviour, matching vocabulary, template replacement limits and PDF
  non-support are unchanged; they remain listed as limitations.

## 7. Tests actually executed

Environment: isolated venv, **CPython 3.14.7**, `QT_QPA_PLATFORM=offscreen`, Linux
sandbox. Every number below is copied from the command output of this stage.

| Command | Result |
| :--- | :--- |
| `pytest tests/test_semantic_matching.py -q -m "not requires_sample"` | **23 passed** in 1.91s |
| `pytest tests/test_duplicate_control.py -q` | **18 passed** in 2.32s |
| `pytest tests/test_quality_gate.py -q` | **9 passed** in 1.48s |
| `pytest tests/test_end_to_end_acceptance.py -q` | **24 passed** in 4.95s |
| `pytest tests/test_deploy_manifest.py -q` | **11 passed** in 0.01s |
| `pytest tests/test_packaging.py -q -m "not requires_sample"` | **7 passed, 1 deselected** |
| `pytest tests/test_release_package.py -q` | **10 passed** in 0.27s |
| `pytest tests -q -ra -m "not requires_sample"` (public gate) | **402 passed, 2 skipped, 36 deselected** in 49.21s |

Not counted as successes:

- 36 `requires_sample` tests: they need the owner's private
  `data/input/Book2_AI_V4_2_Monitored.xlsx`, which is not in the repository or the
  package. They are `deselected`, never skipped or xfailed.
- 2 skips (`test_floating_monitor.py`, `test_modern_ui.py`): `libEGL.so.1` is missing in
  the Linux sandbox, so PySide6 cannot start. They must be confirmed on Windows.

## 8. Behavioural verification (real runs, generated workbooks)

Inputs: synthetic openpyxl workbooks (duplicate table, indicator rows over 1403/1404,
two monthly files, a file with no table) plus a DOCX source. All runs used
`--no-ai` so no model was involved.

| Case | Result |
| :--- | :--- |
| Single workbook, clean profile | exit 0; 7 sheets: داشبورد، خلاصه اجرایی، شناسنامه داده، آمار توصیفی، توزیع فراوانی، اعتبارسنجی داده، موارد نیازمند بررسی. No technical sheet. |
| Single workbook, `--audit` | exit 0; 31 sheets including «مدل استخراج»، «نقش‌های معنایی»، «تطبیق آماری و صحت محاسبات»، «تطبیق معنایی منابع»، «کنترل تکرار و تجمیع»، «دروازه کیفیت»، «ردیابی منبع (شواهد)». |
| Duplicate/derived content | gate `WARNING` (PASS 12 / WARNING 1 / FAIL 0); stage `duplicate_detection` reports 1 duplicate group and 2 blocked aggregation decisions; `status=completed_with_warnings`, `complete_success=False`. |
| Indicator table over two years | gate `PASS` (13/13), `status=completed`, `complete_success=True`; per-indicator change produced with both source cells. |
| Workbook with no table | gate `FAIL` (PASS 8 / WARNING 4 / FAIL 1), status `completed_with_warnings`, no statistics/period sheets are invented — the report contains only داشبورد، خلاصه اجرایی، اعتبارسنجی داده، موارد نیازمند بررسی. |
| Folder of two monthly files, XLSX | exit 0; 5 sheets: خلاصه پوشه، فهرست فایل‌ها، تطبیق شاخص‌ها بین منابع، کنترل تکرار و تجمیع بین فایل‌ها، موارد نیازمند بررسی. Gate `FAIL` (non-blocking), status `completed_with_warnings`. |
| Folder of two monthly files, DOCX | exit 0; valid DOCX package (19 members, `testzip()` clean), `word/document.xml` present, 397 `w:bidi`, 195 `w:rtl`, 7 tables, footer with a real `PAGE` field. |
| `--format pdf` | exit 2, «تولید سند PDF در این مرحله پشتیبانی نمی‌شود» — no silent fallback. |
| `--output x.docx --format xlsx` | exit 2, «قالب خروجی متناقض است» — no Excel content under a Word name. |
| Corrupt (non-zip) workbook | exit **1**, explicit «فایل یک بسته Excel معتبر نیست», **no output file written** |
| Acceptance with a missing input | exit **5**, status «تأیید نشده — فایل‌های منبع موجود نیستند», no report file |
| Input integrity | SHA-256 of every input file and the DOCX source is identical before and after all runs. |

### 8.1 Mapping of the required behavioural checks

| Required check | Where it is exercised | Observed |
| :--- | :--- | :--- |
| single-file Excel analysis | clean / audit runs above | 7 and 31 sheets, exit 0 |
| folder analysis with two or more files | folder XLSX/DOCX runs | 5-sheet folder report, valid DOCX |
| similar indicators with different names | `test_semantic_matching.py` (synonym, reordered tables with an extra column) + real matching run (1 probable, 4 ambiguous) | matched only with role/unit/period evidence |
| rejection of a wrong match | `test_semantic_matching.py` (aggregation-label rejection, similar names for different indicators) | `rejected` with a reason |
| Jalali vs Gregorian periods | `test_semantic_matching.py`, `test_period_detection.py` | `overlapping` unless the ranges are identical |
| different units and scales | `test_semantic_matching.py`, `test_statistical_reconciliation.py` | dimension/scale mismatch ⇒ not comparable |
| ambiguous decision | `test_semantic_matching.py` (two close candidates) + real run (4 ambiguous) | every candidate kept, `comparable=False` |
| duplicate table control | `test_duplicate_control.py` + real duplicate run | duplicate group + 2 blocked aggregation decisions |
| non-independent sources never summed | `test_duplicate_control.py` (`safe_to_aggregate=False`) + folder run | cross-file total suppressed/`REVIEW` |
| quality and provenance | `test_quality_gate.py` + audit «دروازه کیفیت» / «ردیابی منبع» | 13 stages, blocking provenance failure on a derived value without a source |
| clean and audit XLSX | runs above | no technical sheet in clean; gate/provenance sheets only in audit |
| Persian DOCX + validation | folder DOCX run + `test_docx_report_writer.py` | reopened, `w:bidi`/`w:rtl`/tables/PAGE field present |
| no success output when the gate fails | corrupt-workbook run, no-table file | exit 1 / gate FAIL, status `completed_with_warnings`, no invented sheets |
| `partial`/`unverified` for insufficient input | acceptance run with a missing input | exit 5, `unverified` |

## 9. Deployment review

Requirement → implemented behaviour in `Deploy_Update.bat`:

| Requirement | Where |
| :--- | :--- |
| clear source and destination | `SRC`/`DST` resolution; default `F:\Local-Office-AI`; explicit argument wins; prints both |
| timestamped backup before replacing | `BACKUP=%DST%\backups\deploy_%STAMP%`; abort with exit 4 when the backup fails |
| new files prepared and checked in a temporary location | `%TEMP%\loa_deploy_stage_%STAMP%`; abort with exit 2/3 before touching the target |
| copy errors detected | `if errorlevel 1` after every `xcopy`/`copy`; `APPLY_FAILED` |
| restore on failure | `:rollback` restores directories, files, launchers and the script itself; exit 8 |
| required files and structure verified after copy | entry-point loop + `fc /b` byte comparison + `data` subfolders |
| deployment result recorded | `%DST%\logs\deploy_%STAMP%.log` |
| extra target files identified | `dir` + exact-match lookup; every extra entry is printed **and written by name** into the report with a total count |
| extra files never deleted automatically | no `del`, `rmdir`, `rd /s`, `robocopy`, `/MIR` anywhere (asserted by tests) |
| no destructive mirroring | same |

Preserved paths: `venv`, `tools`, `data` (input/output/processed/temp), `logs` content,
`reports`, `reference`, `config` values, `backups`, `F:\work`, `legacy` content.
`config\*.json` defaults are copied **only** when the file is missing.

Limitation: `cmd.exe` semantics cannot be executed on the Linux sandbox. The script was
verified statically (manifest parsing, ordering, forbidden-command scan, entry-point
checks) and it is executed by the CI and by the owner on Windows; a real Windows run of
this stage is **not yet recorded** — see §11.

## 10. Differences from the previous version

Added:

- `scripts/build_release.py` — deterministic release packager with manifest, hashes and
  extraction verification.
- `Build_Release.bat` — venv-only launcher for the packager (never installs anything).
- `tests/test_release_package.py` — 9 tests for contents, exclusions, manifest honesty,
  integrity, extraction and the secret scan.
- `docs/RELEASE_STABILIZATION_AUDIT.md` — this report.

Rewritten:

- `DEPLOY.md` — single deployment policy, honest test policy, rollback and limitations.
- `Deploy_Update.bat` — stage/backup/copy/verify/report/rollback, no destructive command.
- `Run_Tests.bat` — public gate by default; `--all` opt-in only with the private workbook.
- `docs/NEXT_AGENT_START_HERE.md` — integrated-release handover instead of a prompt-stage
  note.

Updated:

- `README.md` — release status table with the ten merge commits, current test evidence,
  no historical counts as today's numbers, no phantom sample report.
- `docs/quality_evidence.md` — status table with all ten merges, historical stage states
  marked historical, `24 → 23` test-function corrections for the three files that have 23
  test functions, release-stabilization evidence appended.
- `AGENTS.md` — public visibility, merged state, packaging/deployment contract, commands.
- `.github/workflows/python-ci.yml` — `scripts/**`, `Build_Release.bat`, `Run_Tests.bat`
  in the PR path filter.
- `.gitignore` — `backups/`, release archives, `.zip.sha256`, and every generated report
  under `data/output/` (all extensions, not just `.xlsx`/`.json`).
- `tests/test_deploy_manifest.py` (+6 tests), `tests/test_packaging.py` (+3 tests).

Removed: nothing. No source file, test, document or asset was deleted, and the old
`Local-Office-AI_UI_UX_Refined.zip` stays in the repository untouched (it is excluded from
the release package only).

## 11. Not verified — owner Windows acceptance required

`NOT VERIFIED — OWNER WINDOWS TARGET ACCEPTANCE REQUIRED`

1. Real-file acceptance on `F:\Local-Office-AI` with the owner's three administrative
   workbooks and the historical Word reference
   (`docs/PROMPT_05B_ACCEPTANCE.md`).
2. A real `cmd.exe` run of `Deploy_Update.bat` against the live installation, including
   backup creation and a rollback rehearsal.
3. Windows-only surfaces: GPU counters, LibreHardwareMonitor, Tk window, PySide6
   rendering/fonts, Word rendering of the generated DOCX.
4. The 36 `requires_sample` tests, which need the private workbook.
5. `github-actions` Windows evidence for **this** branch is CI evidence only; it is not
   the owner's installed environment.

## 12. Release package

`Build_Release.bat` (or `scripts/build_release.py`) writes
`dist\Local-Office-AI_Integrated_Release_<commit12>.zip` plus
`Local-Office-AI_Integrated_Release_<commit12>.zip.sha256`.

The archive contains `RELEASE_MANIFEST.json` (release name, repository, branch, commit,
creation time, member count, exclusion policy, content digest, test evidence, known
limitations, Windows target status, real-file acceptance status), `RELEASE_NOTES.md` and
`RELEASE_FILES.sha256` (per-file SHA-256 for every packaged file).

The archive's own SHA-256 cannot be stored inside the archive it describes; it is written
to the `.sha256` sidecar next to the ZIP and reported in the pull request. The manifest's
`sha256.value` is the digest of `RELEASE_FILES.sha256`, which covers every packaged file
except itself and the manifest.

Packaged: `src/`, `tests/`, `docs/`, `config/` defaults, `legacy/`, `scripts/`,
`.github/workflows/`, entry points, launchers, `DEPLOY.md`, `README.md`, `AGENTS.md`,
`.gitignore`, `pytest.ini`, the three requirements files,
`MASTER_PROJECT_HANDOVER_PUBLIC.txt`, `PHASE0_BASELINE_AUDIT.md` and the `data/*/.gitkeep`
placeholders.

Excluded: `.git/`, `venv/`, `.venv/`, `__pycache__/`, `*.pyc`, `.pytest_cache/`, logs,
reports, `reference/`, real `data/input|output|processed|temp` content, `tools/`,
`backups/`, `dist/`, `.env`/credentials/keys and the old
`Local-Office-AI_UI_UX_Refined.zip`. The builder refuses to package a file that contains a
credential marker.
