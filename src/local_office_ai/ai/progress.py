"""Visible AI progress states.

The UI must be able to say *what the product is doing* without exposing the
model's private reasoning.  ``Thinking`` therefore means «the model is
processing in thinking mode», never «here is the chain of thought».

The reporter reuses the workflow's existing Persian progress messages
(``شروع مرحله:`` / ``پایان مرحله:``), so the desktop step list and the console
show the same truthful sequence.
"""

from __future__ import annotations

import time
from contextlib import contextmanager
from dataclasses import dataclass
from enum import Enum
from typing import Callable, Iterator


class AIProgressPhase(str, Enum):
    WAITING = "waiting"
    EXTRACTING = "extracting"
    PROCESSING = "processing"
    CALLING_QWEN = "calling_qwen"
    MODEL_THINKING = "model_thinking"
    RECEIVING_RESPONSE = "receiving_response"
    VALIDATING = "validating"
    REPORTING = "reporting"
    COMPLETED = "completed"
    PARTIAL = "partial"
    FAILED = "failed"
    OFFLINE = "offline"


PHASE_LABELS_FA: dict[AIProgressPhase, str] = {
    AIProgressPhase.WAITING: "در انتظار شروع",
    AIProgressPhase.EXTRACTING: "استخراج داده",
    AIProgressPhase.PROCESSING: "پردازش و آماده‌سازی زمینه",
    AIProgressPhase.CALLING_QWEN: "فراخوانی Qwen",
    AIProgressPhase.MODEL_THINKING: "استدلال مدل (Thinking)",
    AIProgressPhase.RECEIVING_RESPONSE: "دریافت پاسخ نهایی",
    AIProgressPhase.VALIDATING: "اعتبارسنجی پاسخ",
    AIProgressPhase.REPORTING: "ثبت و تفسیر نتایج",
    AIProgressPhase.COMPLETED: "تکمیل شد",
    AIProgressPhase.PARTIAL: "جزئی",
    AIProgressPhase.FAILED: "ناموفق",
    AIProgressPhase.OFFLINE: "تحلیل قاعده‌محور (بدون Qwen)",
}

THINKING_NOTE = (
    "مدل در حالت استدلال (Thinking) پردازش می‌کند؛ محتوای زنجیره استدلال نمایش داده نمی‌شود."
)


@dataclass
class AIProgressEvent:
    phase: AIProgressPhase
    label: str
    detail: str = ""
    seconds: float = 0.0
    state: str = "running"


class AIProgressReporter:
    """Emit real phase transitions through a plain progress callback."""

    def __init__(self, callback: Callable[[str], None] | None = None) -> None:
        self.callback = callback
        self.events: list[AIProgressEvent] = []

    def _emit(self, message: str) -> None:
        if self.callback is not None:
            try:
                self.callback(message)
            except Exception:  # noqa: BLE001 - progress must never break analysis; boundary: optional-fallback
                pass

    def note(self, phase: AIProgressPhase, detail: str = "") -> None:
        event = AIProgressEvent(phase=phase, label=PHASE_LABELS_FA[phase], detail=detail)
        self.events.append(event)
        if detail:
            self._emit(f"{event.label}: {detail}")

    @contextmanager
    def stage(self, phase: AIProgressPhase, detail: str = "") -> Iterator[None]:
        label = PHASE_LABELS_FA[phase]
        started = time.perf_counter()
        self.events.append(AIProgressEvent(phase=phase, label=label, detail=detail))
        self._emit(f"شروع مرحله: {label}")
        if detail:
            self._emit(detail)
        try:
            yield
        except Exception as exc:  # noqa: BLE001 - re-raised for the caller; boundary: cleanup
            elapsed = time.perf_counter() - started
            self.events.append(
                AIProgressEvent(phase=phase, label=label, detail=str(exc), seconds=elapsed, state="failed")
            )
            self._emit(f"خطا در مرحله: {label} — {str(exc)[:200]}")
            raise
        else:
            elapsed = time.perf_counter() - started
            self.events.append(
                AIProgressEvent(phase=phase, label=label, detail=detail, seconds=elapsed, state="done")
            )
            self._emit(f"پایان مرحله: {label} ({elapsed:.2f} ثانیه)")

    def mark_done(self, phase: AIProgressPhase, detail: str = "") -> None:
        label = PHASE_LABELS_FA[phase]
        self.events.append(AIProgressEvent(phase=phase, label=label, detail=detail, state="done"))
        self._emit(f"شروع مرحله: {label}")
        if detail:
            self._emit(detail)
        self._emit(f"پایان مرحله: {label} (0.00 ثانیه)")

    def finish(self, status: str) -> None:
        phase = {
            "AI_ANALYSIS_COMPLETED": AIProgressPhase.COMPLETED,
            "AI_ANALYSIS_PARTIAL": AIProgressPhase.PARTIAL,
            "AI_ANALYSIS_FAILED": AIProgressPhase.FAILED,
            "OFFLINE_RULE_BASED_ANALYSIS": AIProgressPhase.OFFLINE,
        }.get(status, AIProgressPhase.FAILED)
        self.events.append(AIProgressEvent(phase=phase, label=PHASE_LABELS_FA[phase], state="done"))
        self._emit(f"وضعیت هوش مصنوعی: {PHASE_LABELS_FA[phase]}")
