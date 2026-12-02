"""Shared AI invocation service used by every chat/report path.

It owns the operation policy, empty-response handling, bounded retry,
telemetry and grounding validation so a direct ``OllamaClient.chat`` call
cannot bypass them.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Iterable

from local_office_ai.ai.ollama_client import ChatResult, OllamaClient
from local_office_ai.ai.policies import AIOperation, OperationPolicy, resolve_operation_policy
from local_office_ai.ai.response_validator import (
    ValidatedResponse,
    validate_response,
    validate_text_response,
)
from local_office_ai.ai.telemetry import (
    AI_ANALYSIS_COMPLETED,
    AI_ANALYSIS_FAILED,
    AI_ANALYSIS_PARTIAL,
    UNAVAILABLE,
    build_telemetry,
    new_conversation_id,
    new_request_id,
)
from local_office_ai.core.exceptions import AIResponseError, AIServiceError, ProcessingAborted
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.settings import Settings

LOGGER = get_logger(__name__)


@dataclass
class ChatOutcome:
    content: str
    thinking: str = ""
    status: str = AI_ANALYSIS_COMPLETED
    response: ValidatedResponse | None = None
    telemetry: list[dict[str, Any]] = field(default_factory=list)
    error: str = ""
    attempts: int = 0
    retry_count: int = 0
    policy: OperationPolicy | None = None
    result: ChatResult | None = None
    empty_recovered: bool = False
    trust: dict[str, Any] = field(default_factory=dict)
    trust_violations: list[str] = field(default_factory=list)

    @property
    def is_grounded(self) -> bool:
        return bool(self.response and self.response.is_grounded)

    def to_dict(self) -> dict[str, Any]:
        return {
            "content": self.content,
            "thinking": self.thinking,
            "status": self.status,
            "error": self.error,
            "attempts": self.attempts,
            "retry_count": self.retry_count,
            "policy": self.policy.to_dict() if self.policy else None,
            "telemetry": list(self.telemetry),
            "empty_recovered": self.empty_recovered,
            "grounded": self.is_grounded,
            "trust": dict(self.trust),
            "trust_violations": list(self.trust_violations),
        }


class AIChatService:
    def __init__(self, settings: Settings, client: OllamaClient | None = None) -> None:
        self.settings = settings
        self.client = client or OllamaClient(settings)

    def ask(
        self,
        *,
        operation: AIOperation | str,
        messages: list[dict[str, str]],
        model: str,
        json_format: bool = False,
        allowed_numbers: Iterable[str] = (),
        extra_allowed: Iterable[str] = (),
        mismatch_exists: bool = True,
        think: bool | None = None,
        stream: bool | None = None,
        timeout: float | None = None,
        num_predict: int | None = None,
        cancel_event: Any = None,
        conversation_id: str | None = None,
        request_id: str | None = None,
        context: dict[str, Any] | None = None,
        prompt_chars: int | None = None,
        estimated_prompt_tokens: int | None = None,
        strict_grounding: bool = False,
    ) -> ChatOutcome:
        policy = resolve_operation_policy(
            self.settings,
            operation,
            think=think,
            timeout=timeout,
            num_predict=num_predict,
            stream=stream,
        )
        request_id = request_id or new_request_id()
        conversation_id = conversation_id or new_conversation_id()
        records: list[dict[str, Any]] = []
        total_attempts = 0
        total_retries = 0
        think_for_call = policy.think
        empty_recovered = False
        max_empty_attempts = policy.empty_response_retries + 1

        for empty_attempt in range(max_empty_attempts):
            if cancel_event is not None and cancel_event.is_set():
                raise ProcessingAborted("درخواست مدل پیش از ارسال لغو شد.")
            try:
                result = self.client.chat(
                    model,
                    messages,
                    json_format=json_format,
                    num_ctx=policy.num_ctx,
                    num_predict=policy.num_predict,
                    timeout=policy.timeout_seconds,
                    keep_alive=policy.keep_alive,
                    think=think_for_call,
                    stream=policy.stream,
                    cancel_event=cancel_event,
                    operation=policy.operation.value,
                    request_id=request_id,
                    conversation_id=conversation_id,
                )
            except AIServiceError as exc:
                total_attempts += 1
                records.append(
                    build_telemetry(
                        request_id=request_id,
                        conversation_id=conversation_id,
                        model=model,
                        operation=policy.operation.value,
                        thinking_mode="enabled" if think_for_call else "disabled",
                        stream=policy.stream,
                        attempts=total_attempts,
                        retry_count=total_retries,
                        completion_status=AI_ANALYSIS_FAILED,
                        error=str(exc),
                        context=context,
                        prompt_chars=prompt_chars,
                        estimated_prompt_tokens=estimated_prompt_tokens,
                    )
                )
                exc.telemetry = records  # type: ignore[attr-defined]
                if exc.kind == "cancelled":
                    raise ProcessingAborted("درخواست مدل لغو شد.") from exc
                raise

            total_attempts += result.attempts
            total_retries += max(0, result.attempts - 1)
            content = (result.content or "").strip()
            thinking = (result.thinking or "").strip()

            if content:
                completion = (
                    AI_ANALYSIS_COMPLETED if result.is_complete else AI_ANALYSIS_PARTIAL
                )
                validated = self._validate(
                    content,
                    json_format=json_format,
                    allowed_numbers=allowed_numbers,
                    extra_allowed=extra_allowed,
                    mismatch_exists=mismatch_exists,
                    strict=strict_grounding,
                )
                if validated is not None and not validated.is_grounded:
                    completion = AI_ANALYSIS_PARTIAL
                records.append(
                    build_telemetry(
                        request_id=request_id,
                        conversation_id=conversation_id,
                        model=model,
                        operation=policy.operation.value,
                        thinking_mode="enabled" if think_for_call else "disabled",
                        stream=policy.stream,
                        result=result,
                        attempts=total_attempts,
                        retry_count=total_retries,
                        completion_status=completion,
                        error="",
                        context=context,
                        prompt_chars=prompt_chars,
                        estimated_prompt_tokens=estimated_prompt_tokens,
                        final_response_usage="content",
                    )
                )
                return ChatOutcome(
                    content=content,
                    thinking=thinking,
                    status=completion,
                    response=validated,
                    telemetry=records,
                    attempts=total_attempts,
                    retry_count=total_retries,
                    policy=policy,
                    result=result,
                    empty_recovered=empty_recovered,
                )

            reason = "thinking_only" if thinking else "empty_content"
            records.append(
                build_telemetry(
                    request_id=request_id,
                    conversation_id=conversation_id,
                    model=model,
                    operation=policy.operation.value,
                    thinking_mode="enabled" if think_for_call else "disabled",
                    stream=policy.stream,
                    result=result,
                    attempts=total_attempts,
                    retry_count=total_retries,
                    completion_status=AI_ANALYSIS_FAILED,
                    error=reason,
                    context=context,
                    prompt_chars=prompt_chars,
                    estimated_prompt_tokens=estimated_prompt_tokens,
                    final_response_usage="thinking_only" if thinking else "empty",
                )
            )
            LOGGER.warning(
                "ollama empty answer model=%s operation=%s reason=%s attempt=%d",
                model,
                policy.operation.value,
                reason,
                empty_attempt + 1,
            )
            if empty_attempt + 1 >= max_empty_attempts:
                break
            if thinking:
                # A thinking-only answer is not success.  Retry once without
                # thinking; never silently substitute another model.
                think_for_call = False
                empty_recovered = True
                continue
            think_for_call = False
            empty_recovered = True

        error = AIResponseError(
            "پاسخ مدل خالی بود؛ پاسخ به‌عنوان تحلیل موفق ثبت نشد.",
            kind="empty",
        )
        error.telemetry = records  # type: ignore[attr-defined]
        error.status = AI_ANALYSIS_FAILED  # type: ignore[attr-defined]
        raise error

    def _validate(
        self,
        content: str,
        *,
        json_format: bool,
        allowed_numbers: Iterable[str],
        extra_allowed: Iterable[str],
        mismatch_exists: bool,
        strict: bool = False,
    ) -> ValidatedResponse | None:
        if json_format:
            return validate_response(
                content,
                allowed_numbers=allowed_numbers,
                extra_allowed=extra_allowed,
                mismatch_exists=mismatch_exists,
                strict=strict,
            )
        if allowed_numbers or extra_allowed:
            return validate_text_response(
                content,
                allowed_numbers=allowed_numbers,
                extra_allowed=extra_allowed,
                mismatch_exists=mismatch_exists,
                strict=strict,
            )
        return ValidatedResponse(summary=content, parsed_as_json=False, is_grounded=True)


def unavailable(value: Any) -> Any:
    return UNAVAILABLE if value is None else value
