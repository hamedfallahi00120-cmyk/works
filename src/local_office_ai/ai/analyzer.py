"""AI orchestration: choose a model, send verified facts, validate the answer.

The analyzer never blocks the pipeline.  If Ollama is missing or the model
fails, it produces a deterministic Persian summary from the Python facts and
records exactly why the model was not used.  An empty model answer is never
reported as success.
"""

from __future__ import annotations

import time
from dataclasses import dataclass, field
from typing import Any, Callable

from local_office_ai.ai.budget import TokenBudget, estimate_tokens_from_chars, resolve_budget
from local_office_ai.ai.context_builder import (
    allowed_numbers,
    build_fact_chunks,
    build_facts,
    trim_facts,
)
from local_office_ai.ai.ollama_client import ModelInfo, OllamaClient
from local_office_ai.ai.progress import (
    AIProgressPhase,
    AIProgressReporter,
    THINKING_NOTE,
)
from local_office_ai.ai.policies import (
    AIOperation,
    OPERATION_LABELS_FA,
    OperationPolicy,
    operation_for_task,
    resolve_operation_policy,
)
from local_office_ai.ai.prompt_manager import (
    SYSTEM_PROMPT_MINIMAL,
    build_prompt,
    offline_summary,
)
from local_office_ai.ai.response_validator import ValidatedResponse
from local_office_ai.ai.trust_boundary import (
    check_response_trust,
    closing_marker,
    merge_trust_metadata,
    new_nonce,
    python_missing_notes,
    trust_report_from_metadata,
    trust_warning_fa,
)
from local_office_ai.ai.service import AIChatService, ChatOutcome
from local_office_ai.ai.telemetry import (
    AI_ANALYSIS_COMPLETED,
    AI_ANALYSIS_FAILED,
    AI_ANALYSIS_PARTIAL,
    OFFLINE_RULE_BASED_ANALYSIS,
    ai_status_label,
    new_conversation_id,
)
from local_office_ai.core.exceptions import AIResponseError, AIServiceError, ProcessingAborted
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.models import AnalysisResult, AuditStatus, MatchStatus
from local_office_ai.core.settings import Settings

LOGGER = get_logger(__name__)


@dataclass
class AIOutcome:
    mode: str  # "model" | "offline"
    response: ValidatedResponse
    model: str = ""
    metadata: dict[str, Any] = field(default_factory=dict)
    error: str = ""
    status: str = OFFLINE_RULE_BASED_ANALYSIS
    telemetry: list[dict[str, Any]] = field(default_factory=list)

    @property
    def status_label(self) -> str:
        return ai_status_label(self.status)

    def to_dict(self) -> dict[str, Any]:
        return {
            "mode": self.mode,
            "model": self.model,
            "status": self.status,
            "status_label": self.status_label,
            "response": self.response.to_dict(),
            "metadata": dict(self.metadata),
            "error": self.error,
            "telemetry": list(self.telemetry),
        }


class AIAnalyzer:
    def __init__(self, settings: Settings, client: OllamaClient | None = None) -> None:
        self.settings = settings
        self.client = client or OllamaClient(settings)
        self.service = AIChatService(settings, self.client)

    def available_models(self) -> list[ModelInfo]:
        return self.client.preferred_models()

    def analyze(
        self,
        analysis: AnalysisResult,
        *,
        model: str | None = None,
        task: str = "general_analysis",
        question: str | None = None,
        use_ai: bool = True,
        operation: AIOperation | str | None = None,
        cancel_event: Any = None,
        conversation_id: str | None = None,
        stream: bool | None = None,
        progress: Callable[[str], None] | None = None,
    ) -> AIOutcome:
        reporter = AIProgressReporter(progress)

        def finish(outcome: AIOutcome) -> AIOutcome:
            reporter.finish(outcome.status)
            return outcome

        with reporter.stage(AIProgressPhase.PROCESSING, "ساخت زمینه از ارقام تأییدشده Python"):
            facts, meta = build_facts(analysis, self.settings)
        mismatch_exists = any(audit.status is AuditStatus.MISMATCH for audit in analysis.audits) or any(
            item.status in {MatchStatus.PROBABLE, MatchStatus.OUTSIDE_LOAN_TABLE}
            for item in analysis.reconciliation
        )
        if analysis.intelligence is not None:
            mismatch_exists = mismatch_exists or any(
                item.status is AuditStatus.MISMATCH for item in analysis.intelligence.all_audits
            )
        statistical = getattr(analysis, "statistical_reconciliation", None)
        if statistical is not None:
            mismatch_exists = mismatch_exists or statistical.status.value == "FAIL"

        if not use_ai:
            return finish(
                self._offline(
                    facts,
                    meta,
                    reason="تحلیل مدل به‌درخواست کاربر غیرفعال شد.",
                    status=OFFLINE_RULE_BASED_ANALYSIS,
                )
            )

        policy = resolve_operation_policy(
            self.settings,
            operation or operation_for_task(task),
            stream=stream,
        )
        budget = resolve_budget(self.settings, policy)
        conversation_id = conversation_id or new_conversation_id()
        try:
            selected = model or self._select_model()
            if not selected:
                return finish(
                    self._offline(
                        facts,
                        meta,
                        reason="هیچ مدل سازگاری در Ollama نصب نیست.",
                        status=AI_ANALYSIS_FAILED,
                        policy=policy,
                    )
                )

            with reporter.stage(AIProgressPhase.PROCESSING, "آماده‌سازی بخش‌های زمینه"):
                chunks = build_fact_chunks(analysis, self.settings)
            allowed = allowed_numbers(analysis)
            responses: list[tuple[str, ValidatedResponse]] = []
            stages: list[dict[str, Any]] = []
            telemetry: list[dict[str, Any]] = []
            errors: list[str] = []
            aggregate = {
                "context_chars": 0,
                "prompt_chars": 0,
                "max_context_chars": 0,
                "max_prompt_chars": 0,
                "max_estimated_prompt_tokens": 0,
                "trimmed_rows": 0,
                "trimmed_anomalies": 0,
                "trimmed_generic": 0,
                "attempts": 0,
                "output_tokens": 0,
                "prompt_tokens": 0,
                "eval_duration_seconds": 0.0,
                "total_duration_seconds": 0.0,
                "client_elapsed_seconds": 0.0,
                "degraded": False,
                "partial_chunks": 0,
                "saw_output_tokens": False,
                "saw_prompt_tokens": False,
            }
            for label, payload in chunks:
                if cancel_event is not None and cancel_event.is_set():
                    raise ProcessingAborted("تحلیل مدل لغو شد.")
                try:
                    reporter.note(
                        AIProgressPhase.CALLING_QWEN,
                        f"مدل {selected} • بخش {label} • Thinking: {'فعال' if policy.think else 'غیرفعال'}",
                    )
                    with reporter.stage(AIProgressPhase.CALLING_QWEN):
                        if policy.think:
                            reporter.note(AIProgressPhase.MODEL_THINKING, THINKING_NOTE)
                        outcome, stage_meta = self._request_chunk(
                            selected,
                            payload,
                            task,
                            question,
                            label,
                            allowed,
                            mismatch_exists,
                            policy,
                            budget,
                            cancel_event,
                            conversation_id,
                        )
                    reporter.mark_done(
                        AIProgressPhase.RECEIVING_RESPONSE,
                        f"{len(outcome.content or '')} نویسه دریافت شد.",
                    )
                    reporter.mark_done(
                        AIProgressPhase.VALIDATING,
                        "پاسخ با ارقام تأییدشده Python مقایسه شد."
                        if outcome.response is not None
                        else "اعتبارسنجی ساختاری انجام شد.",
                    )
                except ProcessingAborted:
                    raise
                except (AIResponseError, AIServiceError) as exc:
                    LOGGER.warning("AI chunk failed (%s): %s", label, exc)
                    stage_telemetry = list(getattr(exc, "telemetry", []) or [])
                    telemetry.extend(stage_telemetry)
                    stages.append(
                        {
                            "label": label,
                            "status": "failed",
                            "error": str(exc),
                            "error_kind": getattr(exc, "kind", "unknown"),
                            "telemetry": stage_telemetry,
                        }
                    )
                    errors.append(f"{label}: {exc}")
                    continue
                responses.append((label, outcome.response or ValidatedResponse()))
                telemetry.extend(outcome.telemetry)
                stage_status = outcome.status
                stages.append(
                    {
                        "label": label,
                        "status": "ok",
                        "ai_status": stage_status,
                        "thinking_mode": stage_meta.get("thinking_mode"),
                        "telemetry": outcome.telemetry,
                        **stage_meta,
                    }
                )
                aggregate["max_context_chars"] = max(
                    aggregate["max_context_chars"], int(stage_meta.get("context_chars") or 0)
                )
                aggregate["max_prompt_chars"] = max(
                    aggregate["max_prompt_chars"], int(stage_meta.get("prompt_chars") or 0)
                )
                aggregate["max_estimated_prompt_tokens"] = max(
                    aggregate["max_estimated_prompt_tokens"],
                    int(stage_meta.get("estimated_prompt_tokens") or 0),
                )
                for key in (
                    "context_chars",
                    "prompt_chars",
                    "trimmed_rows",
                    "trimmed_anomalies",
                    "trimmed_generic",
                    "attempts",
                    "output_tokens",
                    "prompt_tokens",
                ):
                    aggregate[key] += int(stage_meta.get(key) or 0)
                for key in (
                    "eval_duration_seconds",
                    "total_duration_seconds",
                    "client_elapsed_seconds",
                ):
                    aggregate[key] += float(stage_meta.get(key) or 0.0)
                aggregate["degraded"] = aggregate["degraded"] or bool(stage_meta.get("degraded"))
                aggregate["partial_chunks"] += int(stage_status != AI_ANALYSIS_COMPLETED)
                if stage_meta.get("output_tokens") is not None:
                    aggregate["saw_output_tokens"] = True
                if stage_meta.get("prompt_tokens") is not None:
                    aggregate["saw_prompt_tokens"] = True

            if not responses:
                reason = "; ".join(errors) or "هیچ بخشی از درخواست مدل موفق نشد."
                outcome = self._offline(
                    facts,
                    meta,
                    reason=reason,
                    status=AI_ANALYSIS_FAILED,
                    policy=policy,
                    telemetry=telemetry,
                )
                outcome.metadata.update(
                    {
                        "chunk_count": len(chunks),
                        "failed_chunks": len(errors),
                        "chunks": stages,
                        "max_ai_context_chars": self.settings.max_ai_context_chars,
                        "max_ai_prompt_chars": self.settings.max_ai_prompt_chars,
                        "context_budget": budget.to_dict(),
                        "operation": policy.operation.value,
                        "operation_label": OPERATION_LABELS_FA.get(policy.operation.value, ""),
                        "thinking_mode": policy.thinking_mode,
                        "policy": policy.to_dict(),
                    }
                )
                return finish(outcome)

            with reporter.stage(AIProgressPhase.REPORTING, "ترکیب پاسخ بخش‌ها"):
                merged = self._merge_responses([response for _, response in responses])
            trust_meta = merge_trust_metadata(
                [stage.get("trust") or {} for stage in stages]
            )
            trust_report = trust_report_from_metadata(trust_meta)
            trust_violations = check_response_trust(
                merged,
                trust_report=trust_report,
                python_missing=python_missing_notes(facts),
                strict_numbers=bool(trust_meta.get("has_signals")),
            )
            if trust_meta.get("has_signals"):
                warning = trust_warning_fa(trust_report)
                if warning not in merged.warnings:
                    merged.warnings.append(warning)
            if not aggregate["saw_output_tokens"]:
                aggregate["output_tokens"] = None
            if not aggregate["saw_prompt_tokens"]:
                aggregate["prompt_tokens"] = None
            aggregate.pop("saw_output_tokens", None)
            aggregate.pop("saw_prompt_tokens", None)
            if aggregate["eval_duration_seconds"] and aggregate["output_tokens"] is not None:
                aggregate["tokens_per_second"] = round(
                    aggregate["output_tokens"] / aggregate["eval_duration_seconds"],
                    2,
                )
            else:
                aggregate["tokens_per_second"] = None
            ai_status = (
                AI_ANALYSIS_PARTIAL
                if errors or aggregate["partial_chunks"]
                else AI_ANALYSIS_COMPLETED
            )
            metadata = {
                "mode": "model",
                "model": selected,
                "ai_status": ai_status,
                "status": ai_status,
                "status_label": ai_status_label(ai_status),
                "operation": policy.operation.value,
                "operation_label": OPERATION_LABELS_FA.get(policy.operation.value, ""),
                "thinking_mode": policy.thinking_mode,
                "policy": policy.to_dict(),
                "context_budget": budget.to_dict(),
                "telemetry": telemetry,
                "conversation_id": conversation_id,
                **aggregate,
                "chunk_count": len(chunks),
                "successful_chunks": len(responses),
                "failed_chunks": len(errors),
                "chunks": stages,
                "max_ai_context_chars": self.settings.max_ai_context_chars,
                "max_ai_prompt_chars": self.settings.max_ai_prompt_chars,
                "trust": trust_meta,
                "trust_violations": trust_violations,
                "provenance": {
                    "python_analysis": "executed",
                    "model_analysis": "executed" if responses else "failed",
                    "rule_based_fallback": "not_used" if not errors else "partial",
                },
            }
            return finish(
                AIOutcome(
                    mode="model",
                    response=merged,
                    model=selected,
                    metadata=metadata,
                    error="; ".join(errors) if errors else "",
                    status=ai_status,
                    telemetry=telemetry,
                )
            )
        except ProcessingAborted:
            raise
        except AIServiceError as exc:
            LOGGER.warning("AI unavailable, falling back to offline summary: %s", exc)
            return finish(
                self._offline(
                    facts,
                    meta,
                    reason=str(exc),
                    status=AI_ANALYSIS_FAILED,
                    policy=policy,
                    telemetry=list(getattr(exc, "telemetry", []) or []),
                )
            )
        except Exception as exc:  # noqa: BLE001 - AI must never break the pipeline; boundary: external-service
            LOGGER.exception("unexpected AI failure")
            return finish(
                self._offline(
                    facts,
                    meta,
                    reason=f"خطای غیرمنتظره در تحلیل مدل: {exc}",
                    status=AI_ANALYSIS_FAILED,
                    policy=policy,
                )
            )

    # ------------------------------------------------------------------ #
    def _request_chunk(
        self,
        model: str,
        payload: dict[str, Any],
        task: str,
        question: str | None,
        label: str,
        allowed: set[str],
        mismatch_exists: bool,
        policy: OperationPolicy,
        budget: TokenBudget,
        cancel_event: Any,
        conversation_id: str,
    ) -> tuple[ChatOutcome, dict[str, Any]]:
        facts, context_meta = trim_facts(payload, budget.max_context_chars)
        strict = bool((facts.get("trust_boundary") or {}).get("has_signals"))
        nonce = new_nonce()
        messages, prompt_chars, estimated_tokens, context_meta = self._fit_prompt(
            facts, context_meta, task, question, label, budget, nonce=nonce
        )
        last_error: Exception | None = None
        prior_telemetry: list[dict[str, Any]] = []
        for attempt in range(2):
            try:
                outcome = self.service.ask(
                    operation=policy.operation,
                    messages=messages,
                    model=model,
                    json_format=True,
                    allowed_numbers=allowed,
                    mismatch_exists=mismatch_exists,
                    think=policy.think,
                    stream=policy.stream,
                    timeout=policy.timeout_seconds,
                    num_predict=policy.num_predict,
                    cancel_event=cancel_event,
                    conversation_id=conversation_id,
                    context=context_meta,
                    prompt_chars=prompt_chars,
                    estimated_prompt_tokens=estimated_tokens,
                    strict_grounding=strict,
                )
                if prior_telemetry:
                    outcome.telemetry = prior_telemetry + list(outcome.telemetry)
                timings = outcome.result.timings if outcome.result else {}
                return outcome, {
                    "attempts": outcome.attempts + len(prior_telemetry),
                    "retry_count": outcome.retry_count + len(prior_telemetry),
                    "context_chars": context_meta.get("chars") or 0,
                    "prompt_chars": prompt_chars,
                    "estimated_prompt_tokens": estimated_tokens,
                    "context_budget": budget.to_dict(),
                    "trimmed_rows": context_meta.get("trimmed_rows") or 0,
                    "trimmed_anomalies": context_meta.get("trimmed_anomalies") or 0,
                    "trimmed_generic": context_meta.get("trimmed_generic") or 0,
                    "trim_reasons": list(context_meta.get("trim_reasons") or []),
                    "prompt_trim_reasons": list(context_meta.get("prompt_trim_reasons") or []),
                    "degraded": bool(context_meta.get("degraded")),
                    "thinking_mode": outcome.policy.thinking_mode if outcome.policy else policy.thinking_mode,
                    "done_reason": outcome.result.done_reason if outcome.result else "",
                    "output_tokens": timings.get("output_tokens"),
                    "prompt_tokens": timings.get("prompt_tokens"),
                    "eval_duration_seconds": timings.get("eval_duration_seconds") or 0.0,
                    "total_duration_seconds": timings.get("total_duration_seconds") or 0.0,
                    "client_elapsed_seconds": (
                        outcome.result.client_elapsed_seconds if outcome.result else 0.0
                    ),
                    "trust": dict(context_meta.get("trust") or {}),
                    "prompt_nonce": context_meta.get("prompt_nonce"),
                    "strict_grounding": strict,
                }
            except AIResponseError as exc:
                last_error = exc
                if prior_telemetry:
                    exc.telemetry = prior_telemetry + list(getattr(exc, "telemetry", []) or [])
                raise
            except AIServiceError as exc:
                last_error = exc
                prior_telemetry.extend(list(getattr(exc, "telemetry", []) or []))
                if attempt == 0 and exc.kind == "http_400":
                    safe_budget = max(
                        800,
                        int((context_meta.get("chars") or 2000) * self.settings.ai_chunk_retry_ratio),
                    )
                    facts, context_meta = trim_facts(facts, safe_budget)
                    context_meta["degraded"] = True
                    reasons = list(context_meta.get("trim_reasons") or [])
                    reasons.append("http_400_context_shrink")
                    context_meta["trim_reasons"] = reasons
                    preserved = list(reasons)
                    messages, prompt_chars, estimated_tokens, context_meta = self._fit_prompt(
                        facts, context_meta, task, question, label, budget, nonce=nonce
                    )
                    merged = list(context_meta.get("trim_reasons") or [])
                    for reason in preserved:
                        if reason not in merged:
                            merged.append(reason)
                    context_meta["trim_reasons"] = merged
                    continue
                raise
        raise AIServiceError(f"درخواست مدل اجرا نشد: {last_error}", kind="failed")

    def _fit_prompt(
        self,
        facts: dict[str, Any],
        context_meta: dict[str, Any],
        task: str,
        question: str | None,
        label: str,
        budget: TokenBudget,
        *,
        nonce: str | None = None,
    ) -> tuple[list[dict[str, str]], int, int, dict[str, Any]]:
        budget_chars = budget.max_context_chars
        fence_nonce = nonce or new_nonce()
        package = build_prompt(
            facts, task=task, question=question, chunk_label=label, nonce=fence_nonce
        )
        messages = package.messages
        prompt_chars = sum(len(message["content"]) for message in messages)
        prompt_tokens = estimate_tokens_from_chars(prompt_chars)
        reasons = list(context_meta.get("prompt_trim_reasons") or [])
        guard = 0
        while (
            prompt_chars > budget.max_prompt_chars or prompt_tokens > budget.max_input_tokens
        ) and guard < 6:
            budget_chars = max(800, int(budget_chars * 0.6))
            facts, context_meta = trim_facts(facts, budget_chars)
            context_meta["degraded"] = True
            package = build_prompt(
                facts, task=task, question=question, chunk_label=label, nonce=fence_nonce
            )
            messages = package.messages
            prompt_chars = sum(len(message["content"]) for message in messages)
            prompt_tokens = estimate_tokens_from_chars(prompt_chars)
            reasons.append("prompt_over_budget")
            guard += 1
        if prompt_chars > budget.max_prompt_chars:
            facts = self._minimal_facts(facts)
            package = build_prompt(
                facts,
                task=task,
                question=question,
                chunk_label=label,
                compact=True,
                nonce=fence_nonce,
            )
            messages = package.messages
            prompt_chars = sum(len(message["content"]) for message in messages)
            prompt_tokens = estimate_tokens_from_chars(prompt_chars)
            reasons.append("compact_prompt_last_resort")
            context_meta["degraded"] = True
        if prompt_chars > budget.max_prompt_chars:
            suffix = "\n... [متن به سقف Context بریده شد؛ جزئیات در گزارش Excel است]"
            # The instruction block must survive truncation; use the minimal
            # system prompt so the data part still fits.
            messages[0]["content"] = SYSTEM_PROMPT_MINIMAL
            closing = "\n" + closing_marker("DATA_PACKAGE", fence_nonce)
            keep = max(
                40,
                budget.max_prompt_chars
                - len(messages[0]["content"])
                - len(suffix)
                - len(closing),
            )
            # A truncated prompt must still close the fence so the model cannot
            # read the remaining text as an instruction.
            messages[1]["content"] = messages[1]["content"][:keep] + suffix + closing
            prompt_chars = sum(len(message["content"]) for message in messages)
            prompt_tokens = estimate_tokens_from_chars(prompt_chars)
            reasons.append("prompt_hard_truncated")
            context_meta["degraded"] = True
        context_meta["prompt_tokens_estimated"] = prompt_tokens
        context_meta["prompt_trim_reasons"] = list(dict.fromkeys(reasons))
        context_meta["trust"] = package.trust.to_dict()
        context_meta["prompt_nonce"] = fence_nonce
        return messages, prompt_chars, prompt_tokens, context_meta

    @staticmethod
    def _minimal_facts(facts: dict[str, Any]) -> dict[str, Any]:
        calculations = facts.get("verified_calculations_from_python") or {}
        compact_calculations = {
            key: {"label": value.get("label"), "value": value.get("value")}
            for key, value in calculations.items()
            if isinstance(value, dict)
        }
        dataset = facts.get("dataset_profile") or {}
        compact_dataset = None
        if dataset:
            compact_dataset = {
                "table": dataset.get("table"),
                "quality": dataset.get("quality"),
            }
        period = facts.get("period_analysis") or {}
        compact_period = None
        if period:
            compact_period = {
                "months": period.get("months"),
                "periods": period.get("periods"),
                "main_period": period.get("main_period"),
                "comparison": (period.get("comparison") or [])[:3],
            }
        domain = facts.get("domain") or {}
        compact_domain = None
        if domain:
            compact_domain = {
                "key": domain.get("key"),
                "label": domain.get("label"),
                "loan_allowed": domain.get("loan_allowed"),
                "prompt_hint": domain.get("prompt_hint"),
            }
        indicators = facts.get("indicator_periods") or {}
        compact_indicators = None
        if indicators:
            compact_indicators = {
                "periods": indicators.get("periods"),
                "comparisons": (indicators.get("comparisons") or [])[:6],
            }
        accident = facts.get("accident_semantics") or {}
        compact_accident = None
        if accident:
            compact_accident = {
                "status": accident.get("status"),
                "metrics": (accident.get("metrics") or [])[:8],
                "missing": (accident.get("missing") or [])[:6],
            }
        multi = facts.get("multi_source") or {}
        compact_multi = None
        if multi:
            compact_multi = {
                "status": multi.get("status"),
                "sources": (multi.get("sources") or [])[:6],
                "conflicts": (multi.get("conflicts") or [])[:4],
                "coverage_gaps": (multi.get("coverage_gaps") or [])[:4],
            }
        return {
            "file": facts.get("file") or {},
            "domain": compact_domain,
            "verified_calculations_from_python": compact_calculations,
            "dataset_profile": compact_dataset,
            "period_analysis": compact_period,
            "indicator_periods": compact_indicators,
            "accident_semantics": compact_accident,
            "multi_source": compact_multi,
            "request_answers": (facts.get("request_answers") or [])[:3],
            "request_text": facts.get("request_text"),
            "trust_boundary": facts.get("trust_boundary") or {},
            "note": "بسته داده برای رعایت سقف Context به حداقل تأییدشده خلاصه شد.",
        }

    @staticmethod
    def _estimate_tokens(chars: int) -> int:
        return estimate_tokens_from_chars(chars)

    @staticmethod
    def _merge_responses(responses: list[ValidatedResponse]) -> ValidatedResponse:
        def unique(values: list[str]) -> list[str]:
            seen: set[str] = set()
            result: list[str] = []
            for value in values:
                if value and value not in seen:
                    seen.add(value)
                    result.append(value)
            return result

        summaries = unique([item.summary for item in responses])
        findings = unique([value for item in responses for value in item.findings])
        missing = unique([value for item in responses for value in item.missing_data])
        recommendations = unique([value for item in responses for value in item.recommendations])
        warnings = unique([value for item in responses for value in item.warnings])
        unsupported = unique([value for item in responses for value in item.unsupported_numbers])
        contradictions = unique([value for item in responses for value in item.contradictions])
        rank = {"low": 0, "medium": 1, "high": 2}
        risk = max(
            (item.risk_level for item in responses),
            key=lambda value: rank.get(value, -1),
        )
        return ValidatedResponse(
            summary=" ".join(summaries)[:2000],
            findings=findings[:12],
            missing_data=missing[:10],
            recommendations=recommendations[:10],
            risk_level=risk,
            unsupported_numbers=unsupported,
            contradictions=contradictions,
            warnings=warnings,
            is_grounded=all(item.is_grounded for item in responses),
            parsed_as_json=all(item.parsed_as_json for item in responses),
        )

    # ------------------------------------------------------------------ #
    def _select_model(self) -> str | None:
        models = self.client.preferred_models()
        if not models:
            return None
        for model in models:
            if model.name.endswith(":9b"):
                return model.name
        return models[0].name

    def _offline(
        self,
        facts: dict[str, Any],
        meta: dict[str, Any],
        reason: str,
        *,
        status: str = OFFLINE_RULE_BASED_ANALYSIS,
        policy: OperationPolicy | None = None,
        telemetry: list[dict[str, Any]] | None = None,
    ) -> AIOutcome:
        payload = offline_summary(facts)
        response = ValidatedResponse(
            summary=payload["summary"],
            findings=payload["findings"],
            missing_data=payload["missing_data"],
            recommendations=payload["recommendations"],
            risk_level=payload["risk_level"],
            warnings=[f"تحلیل مدل انجام نشد: {reason}", "این گزارش با قواعد قطعی Python تولید شده است."],
            is_grounded=True,
            parsed_as_json=True,
        )
        metadata = {
            "mode": "offline",
            "ai_status": status,
            "status": status,
            "status_label": ai_status_label(status),
            "operation": policy.operation.value if policy else None,
            "thinking_mode": policy.thinking_mode if policy else None,
            "policy": policy.to_dict() if policy else None,
            "telemetry": list(telemetry or []),
            "context_chars": meta.get("chars"),
            "prompt_chars": 0,
            "trimmed_rows": meta.get("trimmed_rows"),
            "trimmed_anomalies": meta.get("trimmed_anomalies"),
            "trim_reasons": list(meta.get("trim_reasons") or []),
            "chunk_count": None,
            "successful_chunks": None,
            "failed_chunks": None,
            "reason": reason,
            "provenance": {
                "python_analysis": "executed",
                "model_analysis": "not_executed",
                "rule_based_fallback": "executed",
            },
        }
        return AIOutcome(
            mode="offline",
            response=response,
            model="",
            metadata=metadata,
            error=reason,
            status=status,
            telemetry=list(telemetry or []),
        )
