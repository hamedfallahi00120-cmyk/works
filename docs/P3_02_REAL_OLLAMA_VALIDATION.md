# P3-02 — Real Ollama/Qwen Runtime Validation

## Purpose

The audit records the AI integration as partly code-only: Qwen appears in the
code and in controlled tests, but real `qwen3.5:9b` participation was not
demonstrated. This stage adds one reproducible harness that either produces
three real-model execution records or reports `unverified`.

It does not replace the analyzer, the client, the service or the quality gate.
It drives the existing paths and records what actually happened.

## Added files

| File | Role |
| :--- | :--- |
| `src/local_office_ai/ai/runtime_validation.py` | Probe, three scenarios, evidence model, honest status |
| `scripts/p3_02_real_ollama_validation.py` | Owner-facing command and exit codes |
| `tests/test_p3_02_runtime_validation.py` | Harness contract and failure-mode tests on a real in-process HTTP server |
| `tests/test_p3_02_real_ollama.py` | Opt-in real-model test (skips without Ollama/Qwen) |

The harness reuses `AIChatService`, `AIAnalyzer`, `OllamaClient`,
`build_facts`, `allowed_numbers`, `offline_summary` and `FolderWorkflow`.
No new AI path and no second calculation engine were introduced.

## Runtime probe

`probe_runtime()` reads:

- `GET /api/version` — Ollama version.
- `GET /api/tags` — installed models.
- `POST /api/show` — family, parameter size, quantization, format,
  capabilities and a digest of `model_info`.
- `GET /api/ps` — whether the selected model is loaded, its `size`,
  `size_vram`, context length and expiry.

If the service cannot be reached the probe returns `unavailable`. If no Qwen
model is installed it returns `no_qwen`. If an explicitly requested model is
missing it returns `model_missing`. If an explicit model is present but is not
Qwen, it returns `not_qwen`. In those cases the harness returns `unverified`
and executes no scenario.

## Three scenarios

| Key | Operation | Path |
| :--- | :--- | :--- |
| `short_admin_question` | `quick_question` | `AIAnalyzer.analyze` with a Persian question |
| `complex_analytical_interpretation` | `specialist_analysis` | `AIAnalyzer.analyze` with an interpretation request |
| `multi_file_analysis` | `folder_analysis` | `FolderWorkflow.run` with `use_ai=True` |

When `--file` or `--folder` is omitted, the harness creates clearly labelled
synthetic Persian indicator workbooks in a temporary directory. Synthetic input
exercises the pipeline; it is not acceptance of the owner's real files.

## Evidence recorded per scenario

- model identifier and selected model
- request id and conversation id
- prompt, output and total token counts (`Unavailable` when Ollama omits them)
- load, prompt-evaluation, inference and total durations
- thinking configuration (`enabled` / `disabled`)
- completion state and AI status
- validation result (`is_grounded`, unsupported numbers, contradictions,
  warnings, parsed-as-JSON)
- Python facts supplied (fact keys, calculation sample, allowed-number count,
  facts digest, context size, trim reasons)
- actual AI contribution (verdict, content size, findings, recommendations,
  Python values referenced, difference from the offline summary, whether the
  narrative was admitted to the report, and — for the folder scenario —
  whether the model summary is physically present in the delivered workbook)
- Python authority (checked values, changed values, numbers outside Python)

## Status vocabulary

| Status | Meaning | Exit |
| :--- | :--- | :--- |
| `verified` | All three scenarios ran on the real Qwen model, every answer was `AI_ANALYSIS_COMPLETED` and grounded, output tokens were measured, identity was read and Python values did not change | 0 |
| `partial` | At least one scenario verified, but not all three, or the model identity could not be read | 3 |
| `failed` | Ollama/Qwen was reachable, but no scenario produced a grounded measured contribution, or an authoritative value changed | 4 |
| `unverified` | Ollama or Qwen was unavailable; no real-model execution happened | 2 |

`unverified` is never presented as success. A missing token count stays
`Unavailable`; it is never estimated. `verified` also requires
`AI_ANALYSIS_COMPLETED`, a real Qwen identity from `/api/show`, and — for the
folder scenario — the model summary found in the generated workbook.

## Python remains the numerical authority

Before and after each scenario the harness snapshots the calculated values
(calculations, declared-total audits, statistical reconciliation and
indicator comparisons). `python_authority.intact` is true only when the
snapshot is unchanged and a baseline existed.

The model answer is admitted only when every quoted number is in
`allowed_numbers(analysis)`. An ungrounded answer is recorded as
`ungrounded_model_narrative` and `narrative_admitted_to_report=false`; the
report is not allowed to present it as a verified result.

## Module inspection (P3-02 scope)

The existing AI path was read before running the harness; no parallel AI path
was added.

| Module | Inspected behaviour | Real-run evidence |
| :--- | :--- | :--- |
| `ai/service.py` | only model entry point; empty-content handling, one thinking-only retry, explicit failure statuses | all three scenarios returned `AI_ANALYSIS_COMPLETED`; no empty content |
| `ai/ollama_client.py` | `/api/chat` and `/api/generate`, `think`, `keep_alive`, `num_ctx`, `num_predict`, error classes | Ollama 0.40.19; `/api/version`, `/api/tags`, `/api/show`, `/api/ps` all read; one real HTTP 500 was retried |
| `ai/analyzer.py` | prompt fitting, trimming, operation policy, outcome metadata | facts digest, allowed numbers, trim reasons and `done_reason=stop` recorded |
| `ai/context_builder.py` | Python facts and the numeric allow-list | 29 approved numbers per scenario; facts digest and context size recorded |
| `ai/response_validator.py` | JSON schema, numeric grounding, contradiction detection | all three answers parsed as JSON and grounded with zero unsupported numbers |
| `ai/telemetry.py` | request/conversation id, tokens, durations, thinking mode, completion | request ids, measured token counts and durations present in all three records |
| `ai/policies.py` + reliability tests | thinking/timeout/`num_predict` policy and retry classification | focused tests pass; the sandbox run used `--think false`, 1800 s timeout and 1024 output tokens |

One validator false positive was found and fixed: Qwen reports a verified match
as «اختلاف صفر» or «مغایرتی وجود ندارد», and the old bare keyword check marked
that as a fabricated discrepancy. `_claims_mismatch` now ignores negated and
zero-difference wording while still rejecting «اختلاف ۵ واحدی وجود دارد» and
«مغایرت جدی وجود دارد».

## Verified real-model evidence (sandbox, 2026-12-02)

The sandbox did have a real Ollama service and a real Qwen model. The run
below is actual evidence, not a fake server and not a skip.

- Ollama: `0.40.19` at `http://127.0.0.1:11434`.
- Model: `qwen3.5:9b`, family `qwen35`, 9.0B, `Q4_K_M`, `size_vram=0`
  (CPU-only sandbox).
- Command:

```bash
python scripts/p3_02_real_ollama_validation.py \
  --model qwen3.5:9b \
  --timeout-seconds 1800 \
  --num-predict 1024 \
  --think false \
  --json data/processed/p3_02_runtime_validation.json \
  --markdown data/processed/p3_02_runtime_validation.md
```

`--think false` is an explicit CPU-only choice. The model advertises the
`thinking` capability; the owner should run the default `auto` policy on the
Windows target. The evidence records the configuration actually used.

| Scenario | Request id | Prompt / output tokens | Duration (s) | Thinking | Status | Grounded | Findings / recommendations |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| short administrative question | `8fe144df4209` | 2493 / 457 | 208.74 | disabled | `AI_ANALYSIS_COMPLETED` | yes | 5 / 3 |
| complex analytical interpretation | `25cf853e3ec1` | 2530 / 490 | 215.35 | disabled | `AI_ANALYSIS_COMPLETED` | yes | 6 / 4 |
| multi-file analysis | `34bea6b434ef` | 1050 / 404 | 68.25 | disabled | `AI_ANALYSIS_COMPLETED` | yes | 8 / 4 |

All three records have `parsed_as_json=true`, `unsupported_numbers=[]`,
`contradictions=[]`, `python_authority.intact=true`, 21 checked Python values,
zero changed values and zero model numbers outside Python. The folder
scenario's model summary was found in the delivered workbook
(`delivered_in_report=true`). The folder call needed one retry after Ollama
returned HTTP 500 `prediction aborted, token repeat limit reached`; the
retried call completed (`retry_count=1`, `attempts=2`, `done_reason=stop`).

Model excerpts (full text and all facts are in
`docs/evidence/P3_02_REAL_RUN_2026-12-02.json`):

- **Short question:** «کل تعداد ثبت‌شده در ستون «تعداد» برابر با ۵۴۰ است. این
  جمع با مجموع اجزای تفصیلی مطابقت دارد (تطبیق موفق)... شاخص‌های حیاتی
  تصادفات ... گمشده هستند.»
- **Complex interpretation:** «ساختار فایل پایدار است ... سطح اعتماد به ساختار
  کلی پایین (۳۸٪) ... جمع تفصیلی ستون «تعداد» با مقدار کل مطابقت دارد (۵۴۰
  مورد) ... داده‌های حیاتی مانند تعداد فوتی‌ها ... وجود ندارند.»
- **Multi-file:** «تعداد وام‌ها، مجموع اصل، اقساط و تعهدات صفر هستند ...
  تحلیل دوره‌ای ... وجود ندارد ... دوره ماهانه شناسایی نشد.»

The model added interpretation and prioritised recommendations; it did not
introduce a single number that Python had not approved.

### Second real run (opt-in pytest, after the grounding fix)

The opt-in pytest test was run with `P3_02_REAL_OLLAMA=1`,
`P3_02_TIMEOUT_SECONDS=1800` and `P3_02_THINK=false`:

```text
1 passed in 528.25s
```

| Scenario | Request id | Prompt / output tokens | Duration (s) | Status | Grounded | Retry |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| short administrative question | `10e4603ba26c` | 2499 / 337 | 186.94 | `AI_ANALYSIS_COMPLETED` | yes | 0 |
| complex analytical interpretation | `8892cee5cb1b` | 2524 / 423 | 204.64 | `AI_ANALYSIS_COMPLETED` | yes | 0 |
| multi-file analysis | `f1cc43e3e466` | 1059 / 482 | 135.16 | `AI_ANALYSIS_COMPLETED` | yes | 0 |

Evidence: `docs/evidence/P3_02_REAL_RUN_PYTEST_2026-12-02.json` and `.md`.

This run found a real grounding false negative. The model quoted the Python
structure confidence as `0.38`; Python had computed `0.38`, but
`allowed_numbers` only contained the percent form `38`. `allowed_numbers` now
includes both the ratio and percent forms of the workbook and per-sheet
structure/period confidence, so the real Python fact is accepted. A regression
test (`test_allowed_numbers_include_structure_confidence`) guards it. The first
run also found the retry path: one real HTTP 500 (`prediction aborted, token
repeat limit reached`) was retried and completed.

### Honest status

- This is real Qwen execution in the sandbox with synthetic workbooks:
  **PASS for the P3-02 runtime-validation acceptance**.
- It is **not** acceptance of the owner's real administrative workbooks,
  Windows font rendering, GPU placement or the owner's default thinking
  policy. Those remain owner-side checks.
- The evidence files contain synthetic workbook facts and model text only;
  no owner workbook is included.

## Earlier sandbox result (before Ollama was installed)

- `which ollama` → no binary.
- `curl -s -m 3 http://127.0.0.1:11434/api/version` → connection refused
  (curl exit 7).
- `python scripts/p3_02_real_ollama_validation.py --json ... --markdown ...`
  → `status: unverified`, exit code 2, zero scenarios, zero token counts.

This is retained only to show that the harness reports `unverified` honestly
when the service is absent. It is superseded by the verified run above.

## Audit mapping

The audit register on `origin/audit/final-independent-audit` lists **P3-2**
(«آزمون واقعی Qwen روی سه سناریو و ثبت شواهد») as this task. Its **D-14** is a
different finding (multiple parallel report writers, P3-1). This evidence
closes P3-2; it does **not** mark D-14 resolved. The audit register is not
present on this feature branch, so the evidence is recorded here and in
`docs/quality_evidence.md` for the audit owner.

## Owner command (Windows)

```bat
F:\Local-Office-AI\venv\Scripts\python.exe scripts\p3_02_real_ollama_validation.py ^
  --model qwen3.5:9b ^
  --timeout-seconds 1800 ^
  --num-predict 1024 ^
  --json data\processed\p3_02_runtime_validation.json ^
  --markdown data\processed\p3_02_runtime_validation.md
```

The CLI default `--think` is `auto`: quick questions disable thinking and
specialist/folder analysis enable it. Add `--think false` only on a CPU-only
machine where thinking is too slow.

Optional real inputs:

```bat
... --file F:\work\sample.xlsx --folder F:\work\monthly
```

Opt-in pytest evidence (the public gate skips this test unless the opt-in
variable is set):

```bat
set P3_02_REAL_OLLAMA=1
set P3_02_TIMEOUT_SECONDS=1800
set P3_02_EVIDENCE_JSON=data\processed\p3_02_runtime_validation.json
F:\Local-Office-AI\venv\Scripts\python.exe -m pytest tests\test_p3_02_real_ollama.py -o addopts="" -q -s
```

On a CPU-only machine add `set P3_02_THINK=false`. A skip means the opt-in
variable was not set or Ollama/Qwen was not available; it is not success.

## Failure-mode verification

| Requirement | Executable test |
| :--- | :--- |
| Timeout | `test_p3_02_runtime_validation.py::test_timeout_falls_back_offline_and_never_claims_success`; `test_ollama_reliability.py::test_timeout_is_classified_and_not_retried` |
| Cancellation | `test_p3_02_runtime_validation.py::test_cancellation_stops_before_the_model_is_called`; `test_ollama_reliability.py::test_late_result_after_cancellation_is_rejected` |
| Empty response | `test_p3_02_runtime_validation.py::test_empty_model_answer_falls_back_offline`; `test_ollama_reliability.py::test_analyzer_reports_completed_and_partial` |
| Retry policy | `test_p3_02_runtime_validation.py::test_short_question_retry_policy_and_cancellation`; `test_ollama_reliability.py::test_http_500_is_retried_then_fails`; `test_http_400_is_classified_and_not_retried` |
| Offline fallback | `test_timeout_falls_back_offline_and_never_claims_success`; `test_empty_model_answer_falls_back_offline`; `test_ollama_reliability.py::test_analyzer_no_ai_is_labelled_rule_based` |
| No fabricated telemetry | `test_p3_02_runtime_validation.py::test_telemetry_tokens_never_invent_a_count`; `test_unavailable_service_is_unverified_and_has_no_scenarios` |
| Ungrounded number rejected | `test_p3_02_runtime_validation.py::test_harness_marks_a_fabricated_number_as_not_verified` |
| Identity required for `verified` | `test_p3_02_runtime_validation.py::test_harness_does_not_verify_without_model_identity` |

These tests use the shared in-process HTTP server, not a real model. They prove
the harness contract and the service contracts. Real-model evidence comes from
the verified run above and `docs/evidence/P3_02_REAL_RUN_2026-12-02.json`; it
does not come from these unit tests.

## Limitations

- Real Qwen execution and real token counts were verified in this sandbox on
  2026-12-02. They remain owner-side for the owner's Windows target, real
  administrative workbooks and default `auto` thinking policy.
- Synthetic workbooks are used by default; owner files remain owner-side.
- One model identifier is tested at a time.
- Windows rendering, GPU placement and model quality are owner-side checks.
- The sandbox model ran on CPU (`size_vram=0`); GPU offload was not observed
  and is not claimed.
- The harness records evidence; it does not improve model quality.
