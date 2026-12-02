# P3-02 Real Ollama/Qwen Runtime Validation (opt-in pytest run)

- Status: **verified**
- Ollama: `http://127.0.0.1:11434` (0.40.19)
- Model: `qwen3.5:9b`
- Generated: 2026-12-02T18:37:26
- Reason: هر سه سناریو با مدل واقعی، پاسخ منطبق و ارقام Python اجرا شد.

| Scenario | Request id | Prompt tokens | Output tokens | Duration (s) | Status | Grounded | Retry |
| --- | --- | --- | --- | --- | --- | --- | --- |
| short_admin_question | `10e4603ba26c` | 2499 | 337 | 186.94 | AI_ANALYSIS_COMPLETED | True | 0 |
| complex_analytical_interpretation | `8892cee5cb1b` | 2524 | 423 | 204.64 | AI_ANALYSIS_COMPLETED | True | 0 |
| multi_file_analysis | `f1cc43e3e466` | 1059 | 482 | 135.16 | AI_ANALYSIS_COMPLETED | True | 0 |

## Claims

- `real_ollama_connected`: True
- `model_identity_verified`: True
- `model_is_qwen`: True
- `model_identifier`: qwen3.5:9b
- `scenarios_executed`: 3
- `scenarios_with_verified_contribution`: 3
- `numerical_authority_python`: True
- `token_counts_measured`: True
- `model_text_delivered_in_report`: True
- `offline_fallback_observed`: False

## Limitations

- A synthetic or sanitized workbook only exercises the pipeline; it is not acceptance of the owner's real files.
- Windows rendering, GPU placement and real Qwen quality remain owner-side checks.
- An `Unavailable` token count means Ollama did not return it; it is never replaced by an estimate.
- A model narrative is admitted only when every quoted number is in the Python allow-list.
