"""Explicit per-operation AI policies.

Thinking, output budget, timeout and streaming are never left to the model's
unknown default.  Every operation resolves to a concrete value before a request
is sent.
"""

from __future__ import annotations

from dataclasses import dataclass
from enum import Enum
from typing import Any

from local_office_ai.core.settings import Settings


class AIOperation(str, Enum):
    QUICK_QUESTION = "quick_question"
    SINGLE_FILE_ANALYSIS = "single_file_analysis"
    FOLDER_ANALYSIS = "folder_analysis"
    MULTI_SOURCE_ANALYSIS = "multi_source_analysis"
    SPECIALIST_ANALYSIS = "specialist_analysis"
    REPORT_GENERATION = "report_generation"
    IMAGE_PROMPT = "image_prompt"


OPERATION_LABELS_FA: dict[str, str] = {
    AIOperation.QUICK_QUESTION.value: "پرسش کوتاه",
    AIOperation.SINGLE_FILE_ANALYSIS.value: "تحلیل تک‌فایل",
    AIOperation.FOLDER_ANALYSIS.value: "تحلیل پوشه",
    AIOperation.MULTI_SOURCE_ANALYSIS.value: "تحلیل چندمنبعی",
    AIOperation.SPECIALIST_ANALYSIS.value: "تحلیل تخصصی",
    AIOperation.REPORT_GENERATION.value: "تولید متن گزارش",
    AIOperation.IMAGE_PROMPT.value: "بهبود پرامپت تصویر",
}

# Tasks that need reasoning over several sources, periods or categories.
_THINKING_OPERATIONS = {
    AIOperation.FOLDER_ANALYSIS,
    AIOperation.MULTI_SOURCE_ANALYSIS,
    AIOperation.SPECIALIST_ANALYSIS,
}

_TASK_OPERATIONS: dict[str, AIOperation] = {
    "executive_summary": AIOperation.REPORT_GENERATION,
    "column_meaning": AIOperation.QUICK_QUESTION,
    "explain_discrepancies": AIOperation.SPECIALIST_ANALYSIS,
    "correlation_analysis": AIOperation.SPECIALIST_ANALYSIS,
    "data_quality": AIOperation.SINGLE_FILE_ANALYSIS,
    "trend_analysis": AIOperation.SINGLE_FILE_ANALYSIS,
    "group_comparison": AIOperation.SINGLE_FILE_ANALYSIS,
    "management_analysis": AIOperation.SINGLE_FILE_ANALYSIS,
    "general_analysis": AIOperation.SINGLE_FILE_ANALYSIS,
}

_TIMEOUT_FIELDS = {
    AIOperation.QUICK_QUESTION: "ollama_timeout_short_seconds",
    AIOperation.SINGLE_FILE_ANALYSIS: "ollama_timeout_single_file_seconds",
    AIOperation.FOLDER_ANALYSIS: "ollama_timeout_multi_file_seconds",
    AIOperation.MULTI_SOURCE_ANALYSIS: "ollama_timeout_multi_file_seconds",
    AIOperation.SPECIALIST_ANALYSIS: "ollama_timeout_specialist_seconds",
    AIOperation.REPORT_GENERATION: "ollama_timeout_report_seconds",
    AIOperation.IMAGE_PROMPT: "ollama_timeout_short_seconds",
}


def operation_for_task(task: str, *, multi_source: bool = False) -> AIOperation:
    if multi_source:
        return AIOperation.MULTI_SOURCE_ANALYSIS
    return _TASK_OPERATIONS.get(str(task or ""), AIOperation.SINGLE_FILE_ANALYSIS)


def _parse_bool(value: Any) -> bool | None:
    if isinstance(value, bool):
        return value
    text = str(value or "").strip().lower()
    if text in {"1", "true", "yes", "on", "enabled"}:
        return True
    if text in {"0", "false", "no", "off", "disabled"}:
        return False
    return None


@dataclass(frozen=True)
class OperationPolicy:
    operation: AIOperation
    think: bool
    timeout_seconds: float
    num_predict: int
    num_ctx: int
    retries: int
    stream: bool
    keep_alive: str | int
    max_context_chars: int
    max_prompt_chars: int
    empty_response_retries: int
    think_source: str = "operation_default"

    @property
    def thinking_mode(self) -> str:
        return "enabled" if self.think else "disabled"

    def to_dict(self) -> dict[str, Any]:
        return {
            "operation": self.operation.value,
            "operation_label": OPERATION_LABELS_FA.get(self.operation.value, self.operation.value),
            "think": self.think,
            "thinking_mode": self.thinking_mode,
            "think_source": self.think_source,
            "timeout_seconds": self.timeout_seconds,
            "num_predict": self.num_predict,
            "num_ctx": self.num_ctx,
            "retries": self.retries,
            "stream": self.stream,
            "keep_alive": self.keep_alive,
            "max_context_chars": self.max_context_chars,
            "max_prompt_chars": self.max_prompt_chars,
            "empty_response_retries": self.empty_response_retries,
        }


def resolve_operation_policy(
    settings: Settings,
    operation: AIOperation | str,
    *,
    think: bool | None = None,
    timeout: float | None = None,
    num_predict: int | None = None,
    stream: bool | None = None,
) -> OperationPolicy:
    operation = AIOperation(operation)
    configured_think = _parse_bool(getattr(settings, "ollama_think", "auto"))
    if configured_think is not None:
        base_think = configured_think
        think_source = "settings.ollama_think"
    else:
        base_think = operation in _THINKING_OPERATIONS
        think_source = "operation_default"
    if think is not None:
        base_think = bool(think)
        think_source = "caller"

    configured_timeout = float(getattr(settings, _TIMEOUT_FIELDS[operation], 0.0) or 0.0)
    effective_timeout = (
        float(timeout)
        if timeout is not None
        else (configured_timeout if configured_timeout > 0 else float(settings.ollama_timeout_seconds))
    )

    if num_predict is not None:
        effective_num_predict = int(num_predict)
    elif base_think:
        effective_num_predict = int(getattr(settings, "ollama_num_predict_thinking", 2048))
    else:
        effective_num_predict = int(getattr(settings, "ollama_num_predict", 1024))

    effective_stream = bool(settings.ollama_stream) if stream is None else bool(stream)
    return OperationPolicy(
        operation=operation,
        think=base_think,
        timeout_seconds=max(1.0, effective_timeout),
        num_predict=max(64, effective_num_predict),
        num_ctx=max(512, int(settings.ollama_num_ctx)),
        retries=max(0, int(settings.ollama_retries)),
        stream=effective_stream,
        keep_alive=getattr(settings, "ollama_keep_alive", "10m"),
        max_context_chars=max(500, int(settings.max_ai_context_chars)),
        max_prompt_chars=max(500, int(settings.max_ai_prompt_chars)),
        empty_response_retries=max(0, int(getattr(settings, "ai_empty_response_retries", 1))),
        think_source=think_source,
    )
