"""Delivery status and CLI exit codes.

The quality gate answers a technical question (PASS/WARNING/FAIL per stage).
This module answers the delivery question: may the run be described as a
completed report, a qualified report, a partial delivery or a failure?  A
critical failure or a blocked gate can never become ``COMPLETED``.
"""

from __future__ import annotations

from enum import Enum, IntEnum
from typing import Any, Iterable

from local_office_ai.quality.models import GateStage, GateStatus


class RunStatus(str, Enum):
    """The independent delivery states of one run."""

    COMPLETED = "completed"
    COMPLETED_WITH_WARNINGS = "completed_with_warnings"
    PARTIALLY_COMPLETED = "partially_completed"
    FAILED = "failed"
    BLOCKED = "blocked"


RUN_STATUS_FA = {
    RunStatus.COMPLETED: "تکمیل شد",
    RunStatus.COMPLETED_WITH_WARNINGS: "با هشدار تکمیل شد",
    RunStatus.PARTIALLY_COMPLETED: "جزئی — تکمیل کامل نیست",
    RunStatus.FAILED: "ناموفق — گزارش معتبر نیست",
    RunStatus.BLOCKED: "مسدود — گزارش معتبر تولید نشد",
}

RUN_STATUS_EN = {
    RunStatus.COMPLETED: "COMPLETED",
    RunStatus.COMPLETED_WITH_WARNINGS: "COMPLETED_WITH_WARNINGS",
    RunStatus.PARTIALLY_COMPLETED: "PARTIALLY_COMPLETED",
    RunStatus.FAILED: "FAILED",
    RunStatus.BLOCKED: "BLOCKED",
}


class ExitCode(IntEnum):
    """One CLI contract shared by file, folder and acceptance runs.

    ``COMPLETED`` and ``COMPLETED_WITH_WARNINGS`` both deliver a valid report,
    so both return 0.  A partial delivery, a failure and a blocked gate are
    never reported as success.  ``USAGE`` is the existing argument/abort code.
    """

    COMPLETED = 0
    COMPLETED_WITH_WARNINGS = 0
    USAGE = 2
    PARTIALLY_COMPLETED = 3
    FAILED = 4
    BLOCKED = 5


EXIT_CODE_FA = {
    ExitCode.COMPLETED: "موفق",
    ExitCode.USAGE: "خطای ورودی یا توقف کاربر",
    ExitCode.PARTIALLY_COMPLETED: "تکمیل جزئی",
    ExitCode.FAILED: "ناموفق",
    ExitCode.BLOCKED: "مسدود",
}

# Acceptance statuses are a separate contract but share the same numeric codes.
ACCEPTANCE_EXIT_CODES = {
    "accepted": ExitCode.COMPLETED,
    "partial": ExitCode.PARTIALLY_COMPLETED,
    "failed": ExitCode.FAILED,
    "unverified": ExitCode.BLOCKED,
}


def run_status_from_value(value: Any) -> RunStatus | None:
    if value is None:
        return None
    if isinstance(value, RunStatus):
        return value
    text = str(getattr(value, "value", value)).strip().lower()
    for status in RunStatus:
        if status.value == text:
            return status
    return None


def exit_code_for_run_status(value: Any) -> int:
    status = run_status_from_value(value)
    if status is None:
        # An unknown state is never success.
        return int(ExitCode.FAILED)
    if status is RunStatus.COMPLETED:
        return int(ExitCode.COMPLETED)
    if status is RunStatus.COMPLETED_WITH_WARNINGS:
        return int(ExitCode.COMPLETED_WITH_WARNINGS)
    if status is RunStatus.PARTIALLY_COMPLETED:
        return int(ExitCode.PARTIALLY_COMPLETED)
    if status is RunStatus.BLOCKED:
        return int(ExitCode.BLOCKED)
    return int(ExitCode.FAILED)


def _stage_failure(stage: Any) -> bool:
    return getattr(stage, "status", None) is GateStatus.FAIL


def _stage_evidence_flag(stage: Any, key: str) -> bool:
    evidence = getattr(stage, "evidence", None) or {}
    return bool(evidence.get(key))


def _partial_reason(report: Any) -> str:
    """A non-blocking failure that still means the delivery is incomplete."""

    for stage in getattr(report, "stages", []) or []:
        name = getattr(stage, "stage", None)
        if name is GateStage.AI_PARTICIPATION and _stage_failure(stage):
            if _stage_evidence_flag(stage, "required"):
                return "ai_required_failed"
        if name is GateStage.REQUEST_FULFILLMENT and _stage_failure(stage):
            return "request_not_fulfilled"
    return ""


def run_status_from_gate(
    report: Any,
    *,
    errors: Iterable[str] = (),
    input_unchanged: bool = True,
    output_present: bool = True,
    partial: bool = False,
) -> RunStatus:
    """Derive one delivery status from the gate and the run facts.

    * A blocked gate or a missing final document is ``BLOCKED``.
    * A readable file with no usable analytical dataset is ``FAILED``: opening a
      file and extracting its structure is not a completed analysis.
    * A required-AI failure, an unfulfilled request, a failed source file or a
      missing requested output is ``PARTIALLY_COMPLETED``.
    * An ordinary non-blocking ``FAIL`` or a ``WARNING`` is
      ``COMPLETED_WITH_WARNINGS``: the report exists and is qualified.
    * Only a clean gate with unchanged input is ``COMPLETED``.
    """

    if report is None:
        return RunStatus.FAILED
    if getattr(report, "blocked", False):
        return RunStatus.BLOCKED
    if not input_unchanged:
        return RunStatus.FAILED
    validity = getattr(report, "validity", None)
    if validity is not None and not validity.usable_dataset:
        # A file-structure-only artifact is a diagnostic, never a valid
        # statistical report, even when a workbook was written.
        return RunStatus.FAILED
    if not output_present:
        return RunStatus.PARTIALLY_COMPLETED
    reason = _partial_reason(report)
    if reason or partial:
        return RunStatus.PARTIALLY_COMPLETED
    if errors:
        return RunStatus.PARTIALLY_COMPLETED
    status = getattr(report, "status", None)
    if status is GateStatus.FAIL:
        return RunStatus.COMPLETED_WITH_WARNINGS
    if status is GateStatus.WARNING:
        return RunStatus.COMPLETED_WITH_WARNINGS
    if status is GateStatus.PASS:
        return RunStatus.COMPLETED
    return RunStatus.FAILED


def status_label_fa(value: Any) -> str:
    status = run_status_from_value(value)
    if status is None:
        return str(value or "")
    return RUN_STATUS_FA[status]


# --------------------------------------------------------------------------- #
# AI participation vocabulary
# --------------------------------------------------------------------------- #
AI_NOT_REQUESTED = "AI_NOT_REQUESTED"
AI_COMPLETED = "AI_COMPLETED"
AI_PARTIAL = "AI_PARTIAL"
AI_FAILED = "AI_FAILED"
AI_OFFLINE_ONLY = "AI_OFFLINE_ONLY"

AI_STATUS_EN = {
    AI_NOT_REQUESTED: "AI Not Requested",
    AI_COMPLETED: "AI Completed",
    AI_PARTIAL: "AI Partial",
    AI_FAILED: "AI Failed",
    AI_OFFLINE_ONLY: "Offline Only",
}

AI_STATUS_FA = {
    AI_NOT_REQUESTED: "مدل درخواست نشد",
    AI_COMPLETED: "تحلیل هوش مصنوعی تکمیل شد",
    AI_PARTIAL: "تحلیل هوش مصنوعی جزئی",
    AI_FAILED: "تحلیل هوش مصنوعی ناموفق",
    AI_OFFLINE_ONLY: "فقط قاعده‌محور/آفلاین",
}

_AI_REQUIRED_MARKERS = (
    "هوش مصنوعی",
    "تحلیل هوشمند",
    "مدل زبانی",
    "qwen",
    "کوئن",
    "ollama",
    "ai analysis",
)

_AI_NEGATED_MARKERS = (
    "بدون هوش مصنوعی",
    "بدون ai",
    "بدون qwen",
    "بدون کوئن",
    "هوش مصنوعی نمی",
    "هوش مصنوعی را خاموش",
    "از هوش مصنوعی استفاده نکن",
    "no ai",
    "without ai",
)


def request_requires_ai(text: str | None) -> bool:
    """An explicit model request makes a model failure a real failure."""

    normalized = (text or "").strip().lower()
    if any(marker in normalized for marker in _AI_NEGATED_MARKERS):
        return False
    return any(marker in normalized for marker in _AI_REQUIRED_MARKERS)


def resolve_ai_status(
    status_value: Any,
    *,
    requested: bool | None,
    mode: str = "",
) -> str:
    """Map an analyzer/telemetry status to the five gate states."""

    if requested is False:
        return AI_NOT_REQUESTED
    text = str(getattr(status_value, "value", status_value) or "").strip().upper()
    if not text:
        if requested:
            return AI_FAILED if mode == "offline" else AI_OFFLINE_ONLY
        return AI_NOT_REQUESTED
    if text == "AI_ANALYSIS_COMPLETED":
        return AI_COMPLETED
    if text == "AI_ANALYSIS_PARTIAL":
        return AI_PARTIAL
    if text == "AI_ANALYSIS_FAILED":
        return AI_FAILED
    if text == "OFFLINE_RULE_BASED_ANALYSIS":
        return AI_OFFLINE_ONLY if requested else AI_NOT_REQUESTED
    if mode == "offline":
        return AI_FAILED if requested else AI_NOT_REQUESTED
    return AI_OFFLINE_ONLY if requested else AI_NOT_REQUESTED


def ai_status_label(value: str) -> str:
    return AI_STATUS_FA.get(value, value)

