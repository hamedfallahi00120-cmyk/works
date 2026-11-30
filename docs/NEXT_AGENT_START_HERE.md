# Next Agent / Maintainer Start Here — Integrated Release

This file is the entry point for the next agent or maintainer. It describes the accepted
state of the integrated release, not a stage that is still in progress.

## 1. Verified repository state

| Item | Value |
| :--- | :--- |
| Repository | `hamedfallahi00120-cmyk/works` (visibility: public) |
| Default branch | `main` |
| Accepted `main` commit | `b33e9a0` (merge of Phase 06, PR #19) |
| Phase-0 audit base | `6df625659c97c0b7da1f78f33fa5fc37864a7580` |
| Phase 05 branch | merged to `main` as `e129bc5` (PR #18) |
| Phase 06 branch | merged to `main` as `b33e9a0` (PR #19) |
| Phase 07 branch | `phase-07-hardware-ux-stable-release` (PR #20, draft, owner acceptance pending) |
| Release-stabilization branch | `chore/release-stabilization-and-package` |
| Windows install path | `F:\Local-Office-AI` |
| Windows interpreter | `F:\Local-Office-AI\venv\Scripts\python.exe` (CPython 3.14.7) |

Prompts 01A–05B, Phase 03, Phase 04, Phase 05 and Phase 06 are implemented. Verify the current
branch and evidence yourself before working:

```bash
git fetch origin && git log --oneline -1 origin/main
git rev-parse --is-shallow-repository
```

Then confirm the pull requests are still merged (`merged: true` for #4–#13) through the
GitHub API. The recorded merge commits are:

| Stage | Topic | PR | Merge commit |
| :--- | :--- | :---: | :--- |
| 01A | Extraction model, workbook structure, metadata | #4 | `f572c47c6359bf352e6e5e80e56caaad26ec7ec6` |
| 01B | Multi-block extraction, block boundaries, totals | #5 | `113cc1f6b4a80d95ea2afa134df63414246d1359` |
| 02A | Semantic classification and data-quality validation | #6 | `d173465bf14d3becc84d3a32532eeb1120b1b774` |
| 02B | Statistical reconciliation and calculation integrity | #7 | `891b6626bbc0474ec48c536245957c04175c5d50` |
| 03A | Semantic source matching and period alignment | #8 | `0b075a86a9226d8d15960281a81b45cbea2faf15` |
| 03B | Duplicate detection, derived sheets, safe aggregation | #9 | `18fb3d4a228c91e36c2d13cea09d4a84239fd1ef` |
| 04A | Output-format routing and Word template architecture | #10 | `4741a9842fbc84ad4c30023a787dfce7e4036e53` |
| 04B | DOCX report writer and Persian RTL rendering | #11 | `8f77c25e0405b0367daad85ba0e3f82f1d4ce4a6` |
| 05A | Quality gate and data provenance | #12 | `96f1e1a32e61ee846a1dcc305a8cc24dd499ac62` |
| 05B | End-to-end acceptance and false-success prevention | #13 | `9784d31d3f2256964a268828cfd29181d59cb14f` |
| Phase 03 | Document ingestion and structured extraction | — | merged |
| Phase 04 | Multi-source intelligence and domain reasoning | #17 | `cae8c32` |
| Phase 05 | Professional reporting and document generation | #18 | `e129bc5` |
| Phase 06 | Quality gates, regression and end-to-end acceptance | #19 | `b33e9a0` |

The release-stabilization stage adds documentation corrections, a safer deployment
script, the release builder and its tests. It changes no analysis, calculation, report
or UI behaviour. Phase 05 adds the shared `ReportContent` renderers, native Word/Excel
charts, RTL font resolution, structural template rewrite, the single-file and
folder/multi-source analytical XLSX profiles, folder DOCX delivery and an explicit
`--report-date`; see `docs/PHASE_05_PROFESSIONAL_REPORTING.md`.

## Phase 07 (current)

Branch `phase-07-hardware-ux-stable-release` (PR #20, draft) implements real Ollama
`/api/ps` runtime status, honest GPU offload assessment, LibreHardwareMonitor state,
visible AI phases, Word report preview, a read-only `--hardware-status` report and
deploy/manifest fixes.
Status is **NOT APPROVED — OWNER WINDOWS ACCEPTANCE REQUIRED**; real RX 580, LHM,
Ollama/Qwen and desktop checks are owner-side. Read `docs/PHASE_07_HARDWARE_UX_RELEASE.md`.

## 2. Architecture in one screen

```text
input documents
  -> multi-format ingestion            src/local_office_ai/ingestion/
  -> workbook reading                  excel/reader.py, excel/workbook_inspector.py
  -> sheet/block extraction            excel/table_detector.py, excel/extraction_model.py
  -> structure and period evidence     excel/structure_intelligence.py, excel/period_detection.py
  -> semantic classification           excel/semantic_classification.py, semantic_vocabulary.py
  -> data quality                      excel/data_quality.py
  -> period normalization / alignment  excel/period_alignment.py, excel/period_integration.py
  -> statistics                        excel/statistical_analysis.py, indicator_periods.py
  -> reconciliation                    excel/statistical_reconciliation.py
  -> source matching                   excel/semantic_matching.py
  -> duplicate / derived control       excel/duplicate_control.py
  -> safe aggregation decisions        excel/duplicate_control.py
  -> provenance ledger                 quality/provenance.py
  -> pre-production gate (1-11+request) quality/gate.py
  -> report specification              reporting/formats.py, reporting/specification.py
  -> chart model                       reporting/charts.py
  -> XLSX / DOCX writers               excel/report_writer.py, reporting/xlsx_report.py,
                                       reporting/docx_report_writer.py, reporting/docx_charts.py
  -> final gate (AI/output/integrity)  quality/gate.py, reporting/docx_validation.py
  -> end-to-end acceptance             quality/acceptance.py
```

The exact call order is in `app/workflow.py::_analyze` and `::run`, and
`app/folder_workflow.py::run`. Two deliberate facts:

- `StructuralExtractionModel` is a projection built after structure intelligence and
  matching, because it reuses their evidence; it does not re-detect.
- Statistical reconciliation runs after the period matrix, and semantic matching runs
  after sheet-level period evidence is finalized. Both are already-tested behaviours;
  do not "reorder for the diagram".

Single authorities (do not add a second implementation):

| Concern | Authority |
| :--- | :--- |
| Arithmetic | `Decimal` in `excel/calculations.py` and the statistical engines |
| Row roles | `excel/row_classification.py` |
| Identifier/temporal evidence | `excel/semantic_vocabulary.py` |
| Period parsing | `excel/period_alignment.py` |
| Source matching | `excel/semantic_matching.py` |
| Duplicate/aggregation safety | `excel/duplicate_control.py` |
| Provenance | `quality/provenance.py::build_provenance_ledger` |
| Quality stages | `quality/gate.py::QualityGate` |
| Request answers | `excel/data_qa.py::answer_request` |
| Report numbers | `reporting/specification.py::ReportContent` |
| Report charts | `reporting/charts.py::ReportChart` |
| DOCX chart parts | `reporting/docx_charts.py` |
| Word fonts | `reporting/fonts.py::resolve_docx_font` |
| Acceptance verdict | `quality/acceptance.py::AcceptanceRunner` |

## 3. Standard test command

```bash
python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
```

On Windows with the project venv:

```bat
venv\Scripts\python.exe -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
Run_Tests.bat
```

- The CI interpreter is CPython **3.14.7** (`windows-latest`), see
  `.github/workflows/python-ci.yml`.
- 38 tests need the owner's private workbook/environment and are marked
  `requires_sample`. They are deselected, not passed. `Run_Tests.bat --all` runs the full suite only when
  `data/input/Book2_AI_V4_2_Monitored.xlsx` really exists.
- Always quote the number from the run you actually executed. Do not reuse an older
  count.

## 4. Build and deploy

```bat
Build_Release.bat
Deploy_Update.bat F:\Local-Office-AI
Deploy_Update.bat F:\Local-Office-AI --test
```

`Build_Release.bat` writes `dist\Local-Office-AI_Integrated_Release_<commit>.zip` plus a
`.sha256` sidecar. The archive carries `RELEASE_MANIFEST.json`, `RELEASE_NOTES.md` and
`RELEASE_FILES.sha256`, uses a fixed member order and is re-opened, tested and extracted
before it is reported as built. The build refuses a dirty tree, a commit that is not
`HEAD`, and test evidence that belongs to another commit; without CI evidence it stops
unless `--allow-unverified-evidence` is given explicitly. Verify any archive with:

```bat
venv\Scripts\python.exe scripts\build_release.py --verify dist\<archive>.zip ^
    --expect-commit <full SHA> --require-ci-evidence
```

`RELEASE_MANIFEST.json` and `RELEASE_FILES.sha256` are generated, never committed; the
full contract is `docs/RELEASE_INTEGRITY.md`. `DEPLOY.md` is the single deployment policy:
stage -> backup -> copy -> verify -> report, with rollback on failure and no deletion.

## 5. Real limitations you must not paper over

1. The owner's real administrative workbooks and the old Word reference are not in the
   repository. Real-file acceptance is **NOT VERIFIED — OWNER WINDOWS TARGET ACCEPTANCE
   REQUIRED** (`docs/PROMPT_05B_ACCEPTANCE.md`).
2. The private reference workbook is not shipped; the 38 `requires_sample` tests never
   run in the public gate.
3. PDF output is recognised but not generated. Folder reports support XLSX and DOCX.
4. Windows-only surfaces (GPU counters, LibreHardwareMonitor, Tk window, PySide6
   rendering) are only exercised through their "unavailable" branches on Linux.
5. A recent run on Windows is available only as CI evidence for the source that was
   pushed; it is not evidence about the owner's installed environment.
6. Near-duplicate detection is fingerprint-based: an edited duplicate is `REVIEW`, not
   proof, and `comparable=True` never authorises aggregation by itself.
7. Microsoft Word rendering, B Nazanin/Tahoma availability and pixel-level RTL layout
   are owner-side Windows checks. The sandbox validates the OOXML properties Word reads.
   Fonts are referenced, not embedded. Charts exist only where real data exists.

## 6. What not to do again

- Do not re-implement, re-audit or re-merge stages 01A–05B, Phase 03, Phase 04, Phase 05
  or Phase 06.
- Do not repeat Phase 0 (`PHASE0_BASELINE_AUDIT.md` is the accepted baseline).
- Do not work on `main` directly, do not force-push and do not rewrite history.
- Do not create a new venv, install/upgrade Python, install packages automatically, or
  recreate the owner's Windows environment.
- Do not commit real input files, private reference material, logs, reports or secrets.
- Do not make a test pass by adding a fake skip/xfail, and do not report a deselected
  test as a success.
- Do not delete `Local-Office-AI_UI_UX_Refined.zip` from the repository without the
  owner's explicit permission; it is excluded from the release package, not from git.

## 7. Read next

- `AGENTS.md` — repository rules and module map.
- `docs/quality_evidence.md` — evidence ledger, separated by `[SBX]`, `[GHA-WIN]` and
  `[WIN-TARGET]`.
- `docs/PHASE_05_PROFESSIONAL_REPORTING.md` — shared content model, Word/Excel
  renderers, native charts, font fallback and template rewrite.
- `docs/PHASE_06_QUALITY_GATES.md` — seventeen-stage gate, delivery statuses, exit
  codes, request fulfillment, AI participation and owner acceptance.
- `docs/RELEASE_STABILIZATION_AUDIT.md` — the integration audit of this release.
- `MASTER_PROJECT_HANDOVER_PUBLIC.txt`, `PHASE0_BASELINE_AUDIT.md` — accepted baseline.
- `DEPLOY.md` — deployment policy and rollback.
