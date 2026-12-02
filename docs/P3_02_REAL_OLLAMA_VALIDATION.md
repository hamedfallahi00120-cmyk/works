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

## Sandbox result (this environment)

- `which ollama` → no binary.
- `curl -s -m 3 http://127.0.0.1:11434/api/version` → connection refused
  (curl exit 7).
- `python scripts/p3_02_real_ollama_validation.py --json ... --markdown ...`
  → `status: unverified`, exit code 2, zero scenarios, zero token counts.

No real-model execution record is claimed in this sandbox. The three records
must be produced on the owner's Windows target.

## Owner command (Windows)

```bat
F:\Local-Office-AI\venv\Scripts\python.exe scripts\p3_02_real_ollama_validation.py ^
  --model qwen3.5:9b ^
  --json data\processed\p3_02_runtime_validation.json ^
  --markdown data\processed\p3_02_runtime_validation.md
```

Optional real inputs:

```bat
... --file F:\work\sample.xlsx --folder F:\work\monthly
```

Opt-in pytest evidence:

```bat
set P3_02_EVIDENCE_JSON=data\processed\p3_02_runtime_validation.json
F:\Local-Office-AI\venv\Scripts\python.exe -m pytest tests\test_p3_02_real_ollama.py -o addopts="" -q -s
```

A skip means Ollama/Qwen was not available; it is not success.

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
the harness contract and the service contracts; they are not evidence of real
Qwen participation.

## Limitations

- Real Qwen execution and real token counts remain **UNVERIFIED** in this
  sandbox because no Ollama service or model exists here.
- Synthetic workbooks are used by default; owner files remain owner-side.
- One model identifier is tested at a time.
- Windows rendering, GPU placement and model quality are owner-side checks.
- The harness records evidence; it does not improve model quality.
