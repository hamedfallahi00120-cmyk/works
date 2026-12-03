# P3-03 — Final Windows and Real-Data Acceptance

## Purpose

The independent audit leaves the last acceptance gap open: the application has
never been executed on the owner's Windows installation with the real
administrative workbooks, the real Word template, real PDFs, real OCR, the real
Qwen model, the real desktop window and the real GPU. This stage adds one
reproducible acceptance register for those ten scenarios.

The register is evidence, not a claim. A scenario is `VERIFIED` only when the
required artifact exists and every check passes on the recorded host. A
synthetic workbook can never verify an owner-data scenario, and a missing GPU,
OCR engine or model is reported as `UNVERIFIED`, never as zero.

## What this stage adds

| File | Role |
| :--- | :--- |
| `src/local_office_ai/quality/windows_acceptance.py` | Ten-scenario catalogue, evidence evaluators, readiness decision, sanitized register |
| `scripts/p3_03_ui_probe.py` | Opens the real desktop window, records RTL/font/widgets/screenshot digest |
| `tests/test_p3_03_windows_acceptance.py` | 30 tests with real openpyxl workbooks, real DOCX and real PDFs |
| GitHub Actions Windows CI | 929 passed, 3 skipped, 38 deselected on `92c6c02` (run `47032036360`) |
| `ui/cli.py` | `--windows-acceptance`, `--windows-input`, `--windows-evidence`, `--windows-owner-data`, `--windows-live-ai`, `--windows-ai-input`, `--release-manifest` |

No calculation, report or AI path was changed. The register reuses the existing
workflow, DOCX writer, document reader, P3-02 runtime validation and hardware
status report.

## Scenario contract

| # | Key | Real input / evidence | What is checked |
| :--- | :--- | :--- | :--- |
| 1 | `accident_workbooks` | Five-month accident `.xlsx` | domain = accident, tables, ≥ 5 months, accident/casualty separation, gate not blocked, source unchanged |
| 2 | `violation_workbooks` | Five-month violation `.xlsx` | domain = violation, tables, ≥ 5 months, gate not blocked, source unchanged |
| 3 | `historical_word_template` | `.docx` template + `.xlsx` | reopened/valid DOCX, RTL sections, placeholders resolved, stale figures removed, template bytes unchanged |
| 4 | `text_pdf` | PDF with a text layer | extracted characters > 0, OCR not used |
| 5 | `scanned_pdf_ocr` | Real scanned PDF | OCR pages > 0 and measured confidence; an absent engine is `UNVERIFIED` with no zero |
| 6 | `mixed_format_workflow` | Folder with Excel + Word + PDF | workbooks analysed, documents read as support, sources unchanged, gate not blocked |
| 7 | `jalali_periods` | `.xlsx` with Jalali periods | periods and months detected, Jalali only (no Gregorian substitution) |
| 8 | `real_qwen` | P3-02 evidence JSON or live run | status `verified`, ≥ 3 scenarios, every answer grounded, Python authority intact, measured output tokens, model identity, Windows evidence host |
| 9 | `desktop_ui_rtl` | UI probe JSON | Qt available, `RightToLeft`, widgets > 0, Persian font, screenshot digest and non-uniform pixels, Windows host |
| 10 | `hardware_gpu` | `--hardware-status --json` or live | hardware report, CPU, Ollama state, GPU offload only with positive VRAM (`vram_bytes`/`size_vram`); a bare `offload_status=verified` without VRAM is `PARTIALLY VERIFIED`, never zero |

`owner_data` must be declared explicitly for scenarios 1–7. Without it the
scenario is at most `PARTIALLY VERIFIED`: the pipeline is proven, the owner's
file is not.

Each scenario record carries its purpose, required input, host environment,
recorded warning/error counts, evidence reference and limitations. For
evidence-based scenarios the environment also records the evidence host.
Analysis warnings are counted but their text is not copied, because warning
text can contain sheet labels and cell values.

## Exact owner commands (Windows PowerShell)

Run from `F:\Local-Office-AI` with the project virtual environment.

```powershell
# 1) Hardware evidence (read-only, never installs anything)
.\venv\Scripts\python.exe run_engine.py --hardware-status --json data\processed\p3_03_hardware.json

# 2) Desktop UI / RTL evidence (real window, screenshot digest)
.\venv\Scripts\python.exe scripts\p3_03_ui_probe.py --output data\processed\p3_03_ui.json

# 3) Real Qwen evidence (three scenarios)
.\venv\Scripts\python.exe scripts\p3_02_real_ollama_validation.py `
  --json data\processed\p3_02_real.json `
  --markdown data\processed\p3_02_real.md

# 4) Final register (repeat --windows-input for every real file)
.\venv\Scripts\python.exe run_engine.py --windows-acceptance `
  --windows-input "accident_workbooks=F:\work\accidents_5months.xlsx" `
  --windows-input "violation_workbooks=F:\work\violations_5months.xlsx" `
  --windows-input "historical_word_template=F:\work\old_report.docx" `
  --windows-input "historical_word_template=F:\work\current.xlsx" `
  --windows-input "text_pdf=F:\work\report.pdf" `
  --windows-input "scanned_pdf_ocr=F:\work\scan.pdf" `
  --windows-input "mixed_format_workflow=F:\work\mixed_folder" `
  --windows-input "jalali_periods=F:\work\monthly_jalali.xlsx" `
  --windows-evidence "real_qwen=data\processed\p3_02_real.json" `
  --windows-evidence "desktop_ui_rtl=data\processed\p3_03_ui.json" `
  --windows-evidence "hardware_gpu=data\processed\p3_03_hardware.json" `
  --windows-owner-data "accident_workbooks,violation_workbooks,historical_word_template,text_pdf,scanned_pdf_ocr,mixed_format_workflow,jalali_periods" `
  --release-manifest RELEASE_MANIFEST.json `
  --acceptance-dir data\processed\p3_03_register
```

If a P3-02 evidence file is not available, run live Qwen on a real owner
workbook or folder. The input is read in place and never copied:

```powershell
.\venv\Scripts\python.exe run_engine.py --windows-acceptance `
  --windows-input "accident_workbooks=F:\work\accidents_5months.xlsx" `
  --windows-live-ai --windows-ai-input "F:\work\accidents_5months.xlsx" `
  --windows-owner-data "accident_workbooks" `
  --release-manifest RELEASE_MANIFEST.json `
  --acceptance-dir data\processed\p3_03_register
```

The register is written to
`data\processed\p3_03_register\p3_03_acceptance_register.json` and `.md`.

## Release identity

`verify_release_identity` checks three things:

1. `RELEASE_MANIFEST.json` exists and records a full 40-character
   `source_commit` equal to the current `HEAD`.
2. `application_version` equals `core.version.__version__`.
3. `RELEASE_FILES.sha256` exists, its own SHA-256 equals the manifest's
   `sha256.value`, and every listed file exists at the release root with the
   recorded digest.

A missing manifest or listing is `UNVERIFIED`; a mismatch or a tampered file is
`FAIL`. This proves the installed files match the release manifest, not merely
that a manifest exists.

## Status and exit codes

| Readiness | Meaning | Exit |
| :--- | :--- | :--- |
| `ready_for_administrative_use` | All ten scenarios `VERIFIED` and the release identity matches | 0 |
| `conditionally_ready` | No failure, but some scenario is `PARTIALLY VERIFIED`, or the release manifest is absent/mismatched | 3 |
| `not_ready` | At least one scenario `FAILED` | 4 |
| `unverified` | At least one scenario `UNVERIFIED` (missing evidence) | 5 |

Scenario statuses are `VERIFIED`, `PARTIALLY VERIFIED`, `UNVERIFIED` and
`FAILED`. An unknown status is never success.

## Evidence sanitization

- Only the file name, kind, size (or folder file count) and SHA-256 digest of an
  input are recorded. A folder digest covers relative names and bytes, so the
  names themselves are not stored.
- Cell values, document text, absolute owner paths and screenshots are never
  copied into the register.
- Analysis warnings are recorded as a count, not as text.
- The register references the evidence file by name and digest.
- External JSON evidence is owner-supplied; the register validates its
  structure and claims, not a cryptographic signature.

## Baseline and audit conflict

The audited baseline is `35021540b3fedba268ef3f049f500f13f208141d`. At the
start of this stage `main` was `cf072c2` (57 commits ahead, 127 files), with
the P0/P1 corrections and P3-02 merged. No `P3-03` finding existed in the
inspected audit documents, so the scenario list comes from the task
specification. No conflict was found between the audit and the current code
for this task. The release manifest is a generated, git-ignored artifact and is
absent from the checkout, so release identity is `UNVERIFIED` until the owner
builds and verifies a package from this commit.

## Readiness in this sandbox — honest statement

The harness and its 30 tests run on Linux. The sandbox has no owner Windows
installation, no owner workbooks, no real scanned PDF, no Tesseract engine, no
running Ollama/Qwen, no usable Qt runtime and no GPU. Therefore the committed
sandbox register is `unverified`: the historical P3-02 Qwen evidence was
produced on Linux, so its `real_qwen` scenario is `PARTIALLY VERIFIED` rather
than Windows-verified, and the owner-side acceptance remains
**UNVERIFIED / BLOCKED** until the commands above are executed on the Windows
target.

A synthetic workbook only proves wiring and arithmetic. It is not acceptance of
the owner's real files. The Windows rendering, real Qwen quality, OCR accuracy
and GPU placement remain owner-side checks.

## Known limits

- A workspace with no `RELEASE_MANIFEST.json` or `RELEASE_FILES.sha256` cannot
  prove that the installed files belong to the validated commit; readiness is
  then `conditionally_ready` at best.
- Without Git metadata (for example a bare extracted package), the exact commit
  cannot be independently confirmed; the release identity stays `UNVERIFIED`
  even when the manifest and listing are internally consistent.
- The register checks the structure of external evidence. It cannot detect a
  deliberately fabricated evidence file.
- The UI probe records a screenshot digest and pixel variance, not a semantic
  visual review. A human must still look at the screenshot.
- OCR requires Tesseract with `fas.traineddata`; without it the scenario stays
  `UNVERIFIED` by design.
- GPU offload is confirmed only by `size_vram > 0`; a bare `verified` status
  without VRAM is `PARTIALLY VERIFIED`, and `not_observed` is not a negative
  proof about the hardware.
- Folder/mixed-format runs remain Excel-report outputs; documents are context,
  never pooled into numeric totals.
