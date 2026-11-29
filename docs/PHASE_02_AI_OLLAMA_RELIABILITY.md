# Phase 02 — Qwen AI core and Ollama reliability

Branch: `fix/phase-02-ai-ollama-reliability`
Baseline: `main` @ `66124f550242dca4ae1b954f630b9dff2ea65a4c`
Scope: AI/Ollama communication only. No analysis, calculation, report layout or UI
behaviour was redesigned.

## 1. Root causes found

1. `OllamaClient.chat()` sent only `model`, `stream`, `messages` and `options`; it did not
   send `think`, `keep_alive` or a per-operation `num_predict`. Thinking therefore
   depended on the model default and could not be controlled.
2. `thinking` was parsed into `ChatResult` but not separated from the answer at the
   service boundary. A thinking-only reply looked like an empty reply.
3. An empty `content` was raised as a generic `AIServiceError`. There was no record of
   whether thinking existed, no bounded retry and no independent status.
4. HTTP 400 was classified with all other failures. The analyzer had no explicit
   context-shrink-and-retry step and no record of why text was shortened.
5. `DocumentSetWorkflow._ask_model()` and the desktop multi-source chat called
   `OllamaClient.chat()` directly, bypassing analyzer validation, operation policy and
   telemetry.
6. The generic offline narrative started with loan language even when the workbook had
   no loan figures (AI-04).
7. The UI rendered `mode` as "مدل محلی" or "قواعد قطعی Python". A failed model call and a
   deliberate offline run were visually similar.

## 2. New modules and responsibilities

| Module | Responsibility |
| :--- | :--- |
| `ai/policies.py` | operation type, thinking mode, timeout, `num_predict`, stream and budget resolution |
| `ai/budget.py` | token window split: reserved output + input budget, conservative char estimates |
| `ai/telemetry.py` | status constants, per-call record, request/conversation IDs, `Unavailable` |
| `ai/service.py` | one entry point: policy, client call, empty handling, validation, telemetry |
| `ai/ollama_client.py` | chat/generate, streaming/non-streaming, explicit options, error kinds, cancellation |
| `ai/analyzer.py` | chunking, context/prompt fitting, 400 recovery, status aggregation, offline label |
| `ai/response_validator.py` | text and JSON grounding, unsupported-number reporting |
| `ai/context_builder.py` | progressive trim with recorded reasons |
| `ai/prompt_manager.py` | neutral offline path and compact system prompt |

## 3. Thinking policy

| Operation | Default thinking | Output budget |
| :--- | :--- | :--- |
| `quick_question` | disabled | short |
| `single_file_analysis` | disabled | `ollama_num_predict` |
| `multi_source_analysis` | enabled | `ollama_num_predict_thinking` |
| `specialist_analysis` | enabled | `ollama_num_predict_thinking` |
| `report_generation` | enabled | `ollama_num_predict_thinking` |
| `image_prompt` | disabled | `ollama_num_predict` |

`settings.ollama_think` accepts `auto`, `true` or `false`. `auto` uses the table;
`true`/`false` forces the value; an explicit `think=` argument wins over both and is
recorded as `think_source="caller"`.

Thinking text is stored in `ChatResult.thinking` and telemetry (`thinking_chars`). It is
never concatenated into the user-facing answer and never shown as a final response.

## 4. Empty-answer policy

For each `AIChatService.ask()` call:

1. `content` is stripped. Empty content is never returned as success.
2. If `thinking` is non-empty, the record is `final_response_usage="thinking_only"`;
   otherwise `"empty"`.
3. One bounded retry is allowed (`ai_empty_response_retries`, default 1). The retry
   disables thinking; it does **not** switch to another model.
4. If the retry is still empty, `AIResponseError(kind="empty", status="AI_ANALYSIS_FAILED")`
   is raised with every telemetry record attached.
5. The analyzer then produces a rule-based offline result labelled
   `AI_ANALYSIS_FAILED` and states that the narrative is Python, not Qwen.

## 5. Context and token budget

`resolve_budget()` computes:

```
reserved_output_tokens = max(256, num_predict)
max_input_tokens       = num_ctx - reserved_output_tokens
char_capacity          = max_input_tokens * 1.5 * 0.90
max_context_chars      = min(settings.max_ai_context_chars, char_capacity)
max_prompt_chars       = min(settings.max_ai_prompt_chars, char_capacity)
```

The 1.5 chars/token ratio is deliberately conservative for Persian text. `AIAnalyzer`
then:

1. splits the workbook into logical chunks (`max_ai_sheets_per_chunk`);
2. trims rows, anomalies, generic profiles and optional sections progressively;
3. re-checks the full prompt, including the system prompt and question;
4. if still over budget, rebuilds with a compact system prompt and a minimal fact set;
5. records `trim_reasons`, `prompt_trim_reasons`, estimated tokens and the budget in the
   stage metadata and the audit workbook.

On HTTP 400 the analyzer shrinks the context by `ai_chunk_retry_ratio` (default 0.55),
re-fits the prompt, records `http_400_context_shrink` and retries once. A second 400 is
reported as a failure, never silently ignored.

## 6. Timeouts, retries and cancellation

| Failure | Retried by client | Notes |
| :--- | :--- | :--- |
| connection / 5xx | yes, `ollama_retries` | bounded backoff 2s, 4s, 6s |
| HTTP 400 | no | analyzer shrinks context once |
| timeout | no | reported as `kind="timeout"` |
| cancelled | no | `kind="cancelled"` |
| empty answer | no at client | service retries once without thinking |
| invalid JSON | no | reported as `kind="invalid_json"` |

Timeouts are per operation (`quick`, `single_file`, `multi_file`, `specialist`,
`report`). `ollama_stream_idle_timeout_seconds` bounds each streamed read. Every call
records `started_at`, `finished_at` and durations. `cancel_event` is checked before the
request, between stream chunks and after a late response; a late answer is rejected.
Desktop `ChatWorker.cancel()` sets this event, so cancellation is not limited to the
coordinator abort flag.

## 7. Telemetry

Each model call records:

`request_id`, `conversation_id`, `model_name`, `operation_type`, `thinking_mode`,
`stream`, `started_at`, `finished_at`, `prompt_tokens`, `output_tokens`, `total_tokens`,
`load_duration_seconds`, `prompt_evaluation_duration_seconds`,
`inference_duration_seconds`, `total_duration_seconds`, `completion_status`,
`retry_count`, `attempts`, `error`, `final_response_usage`, `done`, `done_reason`,
`thinking_chars`, `context_chars`, `prompt_chars`, `estimated_prompt_tokens`.

Missing measurements are the string `Unavailable`, never zero and never a guess. The
audit profile writes a per-call «ردیابی واقعی فراخوانی مدل (Telemetry)» table.

## 8. Independent status model

| Status | Meaning |
| :--- | :--- |
| `AI_ANALYSIS_COMPLETED` | at least one model chunk answered completely and validation passed |
| `AI_ANALYSIS_PARTIAL` | some chunks failed, the answer was truncated, or numbers were not fully grounded |
| `AI_ANALYSIS_FAILED` | the model was attempted but no usable answer was produced |
| `OFFLINE_RULE_BASED_ANALYSIS` | the model was intentionally not called |

The status is shown in the desktop result badge, chat badge, Excel AI sheet, mixed-source
report and console summary. `AI_ANALYSIS_FAILED` uses the danger tone; `PARTIAL` uses
warning; `OFFLINE_RULE_BASED_ANALYSIS` is never described as Qwen analysis.

## 9. Path coverage

| Path | AI entry point | Validation/telemetry |
| :--- | :--- | :--- |
| single-file workflow | `AIAnalyzer.analyze()` → `AIChatService` | yes |
| document-set workflow | `AIChatService.ask()` | yes |
| desktop chat follow-up | `AIAnalyzer.analyze()` → `AIChatService` | yes |
| desktop multi-source follow-up | `AIChatService.ask()` | yes |
| image prompt improvement | `AIChatService.ask()` | yes |
| report generation without AI | `AIAnalyzer.analyze(use_ai=False)` | labelled offline |
| folder workflow | no model call (Python/Decimal report) | not applicable |

The folder workflow does not invoke Qwen, so there is no unvalidated model answer to fix.
Its `use_ai` flag remains part of the public signature for compatibility but the folder
report is deterministic by design.

## 10. AI-04 correction

`offline_summary()` now selects one of three paths:

1. **loan** — only when loan institutions exist or a loan figure is non-zero;
2. **generic dataset** — when a table profile exists and no real loan figures exist;
3. **neutral** — when no valid dataset profile exists.

The neutral path talks about the file, extracted tables, structural confidence and
verification, and never mentions loans, institutions or official registration offices.
Domain detection beyond this separation is left to Phase 04.

## 11. Required tests

`tests/test_ollama_reliability.py` (25 tests) covers:

- `think=True`, `think=False`, explicit `keep_alive`, `num_predict`, `num_ctx`;
- system prompt and multi-turn message history;
- `/api/generate`;
- streaming and non-streaming, with thinking separated from content;
- thinking-only, content-valid, both-empty, truncated answer (`done_reason=length`);
- HTTP 400 (not retried), HTTP 500 (bounded retry), timeout, disconnection;
- cancellation before send and rejection of a late result;
- context budget arithmetic, 400 shrink reason, prompt fitted below budget;
- measured token counts, `Unavailable` for missing counts;
- analyzer completed/failed/offline labels;
- neutral offline summary without loan language;
- document-set workflow using the shared service;
- operation policy defaults and explicit override.

`tests/test_real_ollama_phase02.py` is opt-in (`requires_ollama`) and must be run by the
owner on the Windows target. A skip is not success.

## 12. Verification in this sandbox

```bash
python -m pytest tests/test_ollama_reliability.py -o addopts="" -q -m "not requires_sample"
-> 25 passed in 13.64s

python -m pytest tests -o addopts="" -q -m "not requires_sample"
-> 427 passed, 3 skipped, 36 deselected in 72.52s
```

## 13. Remaining defects and limits

1. **Real Qwen execution is unverified in this sandbox.** There is no Ollama binary,
   service or Qwen model here. The acceptance condition is not met until the owner runs
   the real test/script on the target.
2. Folder reports remain Python-only; no Qwen narrative is added to folder Excel output.
3. Streaming is implemented and tested against the fake server, but Windows Ollama
   streaming latency was not measured here.
4. Token counts depend on Ollama returning `prompt_eval_count`/`eval_count`. If the
   service omits them, the report says `Unavailable` rather than estimating.
5. `num_ctx` is not increased automatically. Raising it requires a RAM/VRAM review on the
   target; this phase deliberately keeps the configured value.
6. A model that returns syntactically valid JSON with semantically weak content is still
   only checked for grounding, not for domain correctness.
7. Prompt trimming is deterministic and records reasons, but the choice of which rows to
   drop is heuristic; important data can be shortened under a very small budget.

## 14. Rollback

No installed file was changed. To roll back the branch:

```bash
git switch main
git branch -D fix/phase-02-ai-ollama-reliability
```

To roll back only the runtime behaviour while keeping the new tests:

```bash
git checkout main -- \
  src/local_office_ai/ai/ollama_client.py \
  src/local_office_ai/ai/analyzer.py \
  src/local_office_ai/ai/context_builder.py \
  src/local_office_ai/ai/prompt_manager.py \
  src/local_office_ai/ai/response_validator.py \
  src/local_office_ai/app/workflow.py \
  src/local_office_ai/app/document_set_workflow.py \
  src/local_office_ai/ui/desktop/workers.py \
  src/local_office_ai/ui/desktop/results.py \
  src/local_office_ai/ui/desktop/pages/chat.py \
  src/local_office_ai/excel/report_writer.py \
  src/local_office_ai/excel/mixed_report_writer.py
```

The new modules (`policies.py`, `budget.py`, `telemetry.py`, `service.py`) and tests can
remain unused during a partial rollback.

## 15. Owner acceptance command

```bat
F:\Local-Office-AI\venv\Scripts\python.exe -m pytest tests\test_real_ollama_phase02.py -o addopts="" -q
F:\Local-Office-AI\venv\Scripts\python.exe scripts\phase02_real_ollama_check.py --model qwen3.5:9b --output phase02_evidence.json
```

The first command must not skip. The second must exit 0 and its JSON must contain
`measured_output_tokens: true`, a non-empty `content`, and telemetry with real
`output_tokens`.
