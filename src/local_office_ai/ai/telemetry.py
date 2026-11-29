"""Per-call AI telemetry.

Every value that cannot be measured is recorded as ``Unavailable``.  No
participation percentage is guessed: only measured chunk counts and real token
counts are reported.
"""

from __future__ import annotations

import uuid
from typing import Any

UNAVAILABLE = "Unavailable"

AI_ANALYSIS_COMPLETED = "AI_ANALYSIS_COMPLETED"
AI_ANALYSIS_PARTIAL = "AI_ANALYSIS_PARTIAL"
AI_ANALYSIS_FAILED = "AI_ANALYSIS_FAILED"
OFFLINE_RULE_BASED_ANALYSIS = "OFFLINE_RULE_BASED_ANALYSIS"

AI_STATUS_LABELS_FA: dict[str, str] = {
    AI_ANALYSIS_COMPLETED: "تحلیل هوش مصنوعی تکمیل شد",
    AI_ANALYSIS_PARTIAL: "تحلیل هوش مصنوعی جزئی",
    AI_ANALYSIS_FAILED: "تحلیل هوش مصنوعی ناموفق",
    OFFLINE_RULE_BASED_ANALYSIS: "تحلیل قاعده‌محور آفلاین (بدون مدل)",
}


def ai_status_label(status: str | None) -> str:
    return AI_STATUS_LABELS_FA.get(str(status or ""), "وضعیت تحلیل هوش مصنوعی نامشخص")


def new_request_id() -> str:
    return uuid.uuid4().hex[:12]


def new_conversation_id() -> str:
    return uuid.uuid4().hex[:16]


def value_or_unavailable(value: Any) -> Any:
    return UNAVAILABLE if value is None or value == "" else value


def build_telemetry(
    *,
    request_id: str,
    conversation_id: str,
    model: str,
    operation: str,
    thinking_mode: str,
    stream: bool,
    result: Any | None = None,
    attempts: int = 0,
    retry_count: int = 0,
    completion_status: str = AI_ANALYSIS_FAILED,
    error: str = "",
    context: dict[str, Any] | None = None,
    prompt_chars: int | None = None,
    estimated_prompt_tokens: int | None = None,
    final_response_usage: str = UNAVAILABLE,
) -> dict[str, Any]:
    timings = dict(getattr(result, "timings", {}) or {}) if result is not None else {}
    prompt_tokens = timings.get("prompt_tokens")
    output_tokens = timings.get("output_tokens")
    total_tokens = None
    if isinstance(prompt_tokens, (int, float)) and isinstance(output_tokens, (int, float)):
        total_tokens = int(prompt_tokens) + int(output_tokens)
    context = dict(context or {})
    return {
        "request_id": request_id,
        "conversation_id": conversation_id,
        "model_name": value_or_unavailable(model),
        "operation_type": operation,
        "thinking_mode": thinking_mode,
        "stream": stream,
        "started_at": value_or_unavailable(getattr(result, "started_at", None)),
        "finished_at": value_or_unavailable(getattr(result, "finished_at", None)),
        "prompt_tokens": value_or_unavailable(prompt_tokens),
        "output_tokens": value_or_unavailable(output_tokens),
        "total_tokens": value_or_unavailable(total_tokens),
        "load_duration_seconds": value_or_unavailable(timings.get("load_duration_seconds")),
        "prompt_evaluation_duration_seconds": value_or_unavailable(
            timings.get("prompt_eval_duration_seconds")
        ),
        "inference_duration_seconds": value_or_unavailable(timings.get("eval_duration_seconds")),
        "total_duration_seconds": value_or_unavailable(timings.get("total_duration_seconds")),
        "completion_status": completion_status,
        "retry_count": retry_count,
        "error": error or UNAVAILABLE,
        "final_response_usage": final_response_usage,
        "attempts": attempts,
        "done": value_or_unavailable(getattr(result, "done", None)),
        "done_reason": value_or_unavailable(getattr(result, "done_reason", None)),
        "thinking_chars": value_or_unavailable(
            len(getattr(result, "thinking", "") or "") if result is not None else None
        ),
        "content_chars": value_or_unavailable(
            len(getattr(result, "content", "") or "") if result is not None else None
        ),
        "prompt_chars": value_or_unavailable(prompt_chars),
        "estimated_prompt_tokens": value_or_unavailable(estimated_prompt_tokens),
        "context_chars": value_or_unavailable(context.get("chars")),
        "context_trim_reasons": list(context.get("trim_reasons") or []),
        "context_degraded": bool(context.get("degraded")),
    }
