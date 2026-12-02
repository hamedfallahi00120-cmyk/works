"""Qt threads that drive the existing engine without blocking the window.

Worker threads never touch widgets: they emit Qt signals and the main thread
renders them.  The engine callbacks only forward progress text, exactly like
the CLI does.
"""

from __future__ import annotations

import logging
import re
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from PySide6.QtCore import QThread, Signal

from local_office_ai.core.error_boundary import FailureCategory, record_failure
from local_office_ai.core.exceptions import AIServiceError, EngineError, ProcessingAborted
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.settings import Settings

LOGGER = get_logger(__name__)

_STAGE_START = re.compile(r"^شروع مرحله:\s*(.+?)\s*$")
_STAGE_END = re.compile(r"^پایان مرحله:\s*(.+?)\s*\((\d+(?:\.\d+)?)\s*ثانیه\)\s*$")
_STAGE_FAIL = re.compile(r"^خطا در مرحله:\s*(.+?)\s*—\s*(.*)$")


def _log_worker_failure(
    worker: Any,
    exc: BaseException,
    *,
    category: FailureCategory = FailureCategory.UI_BOUNDARY,
    level: int = logging.WARNING,
) -> None:
    """Record a UI worker failure; the operator still receives ``failed``."""
    record_failure(
        LOGGER,
        category,
        "desktop.worker",
        type(worker).__name__,
        exc,
        level=level,
    )


@dataclass
class StageEvent:
    name: str
    state: str  # running | done | failed
    seconds: float = 0.0
    error: str = ""


@dataclass
class ChatReply:
    analysis: Any
    answers: list[Any] = field(default_factory=list)
    ai: dict[str, Any] = field(default_factory=dict)
    source: str = ""
    output_path: str = ""
    followup: bool = True
    error: str = ""
    result: Any = None


def friendly_error(exc: BaseException) -> str:
    if isinstance(exc, ProcessingAborted):
        return f"پردازش متوقف شد: {exc}"
    if isinstance(exc, (EngineError, AIServiceError)):
        return str(exc)
    if isinstance(exc, PermissionError):
        return "دسترسی به فایل یا پوشه ممکن نشد. مسیر و مجوز دسترسی را بررسی کنید."
    if isinstance(exc, FileNotFoundError):
        return f"فایل یا پوشه پیدا نشد: {exc.filename or exc}"
    return f"خطای غیرمنتظره ({type(exc).__name__}): {exc}"


class _StageMixin:
    stage = Signal(object)
    progress = Signal(str)

    def _emit_stage(self, name: str, state: str, seconds: float = 0.0, error: str = "") -> None:
        self.stage.emit(StageEvent(name=name, state=state, seconds=seconds, error=error))

    def _on_message(self, message: str) -> None:
        self.progress.emit(str(message))
        text = str(message).strip()
        start = _STAGE_START.match(text)
        if start:
            self._emit_stage(start.group(1).strip(), "running")
            return
        end = _STAGE_END.match(text)
        if end:
            self._emit_stage(end.group(1).strip(), "done", float(end.group(2)))
            return
        failure = _STAGE_FAIL.match(text)
        if failure:
            self._emit_stage(failure.group(1).strip(), "failed", error=failure.group(2).strip())


class AnalysisWorker(_StageMixin, QThread):
    completed = Signal(object)
    failed = Signal(str)
    confirm_needed = Signal(object)

    def __init__(
        self,
        settings: Settings,
        source: Path,
        *,
        request: str = "",
        model: str | None = None,
        use_ai: bool = True,
        require_ai: bool = False,
        task: str = "general_analysis",
        output_format: str | None = None,
        template: Path | None = None,
        keep_template_figures: bool = False,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.settings = settings
        self.source = Path(source)
        self.request = request
        self.model = model
        self.use_ai = use_ai
        self.require_ai = bool(require_ai)
        self.task = task
        self.output_format = output_format
        self.template = Path(template) if template else None
        self.keep_template_figures = bool(keep_template_figures)
        self._coordinator: Any = None
        self._cancel_requested = False
        self._confirm_event: threading.Event | None = None
        self._confirm_value = False

    # ------------------------------------------------------------------ #
    def run(self) -> None:  # noqa: D102 - QThread entry point
        try:
            from local_office_ai.app.coordinator import Coordinator

            coordinator = Coordinator(self.settings, progress=self._on_message, console=False)
            self._coordinator = coordinator
            if self._cancel_requested:
                coordinator.abort()
            result = coordinator.run(
                self.source,
                model=self.model,
                use_ai=self.use_ai,
                require_ai=self.require_ai,
                task=self.task,
                request=self.request or None,
                output_format=self.output_format,
                template=self.template,
                keep_template_figures=self.keep_template_figures,
                confirm_structure=self._confirm,
            )
            self.completed.emit(result)
        except Exception as exc:  # noqa: BLE001 - the operator must see the reason; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.failed.emit(friendly_error(exc))
        finally:
            self._coordinator = None

    def _confirm(self, analysis: Any) -> bool:
        if analysis.primary_table is None or analysis.structure_confidence >= 0.6:
            return True
        self._confirm_event = threading.Event()
        self._confirm_value = False
        self.confirm_needed.emit(analysis)
        self._confirm_event.wait(120)
        return self._confirm_value

    def resolve_confirm(self, value: bool) -> None:
        self._confirm_value = bool(value)
        if self._confirm_event is not None:
            self._confirm_event.set()

    def cancel(self) -> None:
        self._cancel_requested = True
        coordinator = self._coordinator
        if coordinator is not None:
            coordinator.abort()


class FolderWorker(_StageMixin, QThread):
    completed = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        settings: Settings,
        folder: Path,
        *,
        request: str = "",
        model: str | None = None,
        use_ai: bool = True,
        require_ai: bool = False,
        output_format: str | None = None,
        template: Path | None = None,
        keep_template_figures: bool = False,
        selected_files: list[Path] | None = None,
        recursive: bool = True,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.settings = settings
        self.folder = Path(folder)
        self.request = request
        self.model = model
        self.use_ai = use_ai
        self.require_ai = bool(require_ai)
        self.output_format = output_format
        self.template = Path(template) if template else None
        self.keep_template_figures = bool(keep_template_figures)
        self.selected_files = list(selected_files) if selected_files is not None else None
        self.recursive = bool(recursive)
        self._abort_event = threading.Event()

    def run(self) -> None:  # noqa: D102 - QThread entry point
        try:
            from local_office_ai.app.document_set_workflow import DocumentSetWorkflow
            from local_office_ai.ingestion.reader import EXCEL_SUFFIXES

            selected = self.selected_files
            if selected is None:
                selected = DocumentSetWorkflow.scan(self.folder, recursive=self.recursive)
            if selected and any(Path(item).suffix.lower() not in EXCEL_SUFFIXES for item in selected):
                workflow = DocumentSetWorkflow(self.settings, progress=self._on_message, abort_event=self._abort_event)
                result = workflow.run(
                    paths=selected, folder=self.folder, recursive=self.recursive,
                    request=self.request or None, model=self.model, use_ai=self.use_ai,
                    require_ai=self.require_ai, output_format=self.output_format,
                )
            else:
                from local_office_ai.app.folder_workflow import FolderWorkflow
                workflow = FolderWorkflow(
                    self.settings, progress=self._on_message, abort_event=self._abort_event,
                )
                result = workflow.run(
                    self.folder, request=self.request or None, model=self.model,
                    use_ai=self.use_ai, require_ai=self.require_ai,
                    output_format=self.output_format, template=self.template,
                    keep_template_figures=self.keep_template_figures,
                    selected=selected,
                )
            self.completed.emit(result)
        except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.failed.emit(friendly_error(exc))

    def cancel(self) -> None:
        self._abort_event.set()


class FolderScanWorker(QThread):
    completed = Signal(object)
    failed = Signal(str)

    def __init__(self, settings: Settings, folder: Path, *, recursive: bool = True, parent: Any = None) -> None:
        super().__init__(parent)
        self.settings = settings
        self.folder = Path(folder)
        self.recursive = bool(recursive)

    def run(self) -> None:  # noqa: D102
        try:
            from local_office_ai.app.document_set_workflow import DocumentSetWorkflow

            files = DocumentSetWorkflow.scan(self.folder, recursive=self.recursive)
            self.completed.emit(
                [
                    {
                        "path": str(path),
                        "name": path.name,
                        "size": path.stat().st_size if path.exists() else 0,
                    }
                    for path in files
                ]
            )
        except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.failed.emit(friendly_error(exc))


class OllamaWorker(QThread):
    completed = Signal(bool, object, str, object)

    def __init__(self, settings: Settings, *, model: str = "", parent: Any = None) -> None:
        super().__init__(parent)
        self.settings = settings
        self.model = model

    def run(self) -> None:  # noqa: D102
        try:
            from local_office_ai.ai.model_status import collect_ollama_status
            from local_office_ai.ai.ollama_client import OllamaClient

            client = OllamaClient(self.settings)
            models = client.list_models()
            payload = [
                {
                    "name": model.name,
                    "size_gb": model.size_gb,
                    "family": model.family,
                    "parameter_size": model.parameter_size,
                }
                for model in models
            ]
            runtime = collect_ollama_status(
                self.settings,
                selected_model=self.model,
                timeout=self.settings.ollama_connect_timeout_seconds,
            )
            self.completed.emit(True, payload, "", runtime)
        except AIServiceError as exc:
            self.completed.emit(False, [], str(exc), None)
        except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.completed.emit(False, [], friendly_error(exc), None)


class ChatWorker(_StageMixin, QThread):
    completed = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        settings: Settings,
        question: str,
        *,
        analysis: Any = None,
        source: Path | None = None,
        document_set_result: Any = None,
        model: str | None = None,
        use_ai: bool = True,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.settings = settings
        self.question = question
        self.analysis = analysis
        self.source = Path(source) if source else None
        self.document_set_result = document_set_result
        self.model = model
        self.use_ai = use_ai
        self._coordinator: Any = None
        self._abort_event = threading.Event()

    def run(self) -> None:  # noqa: D102
        try:
            if self.document_set_result is not None:
                reply = self._ask_document_set_followup()
            else:
                reply = self._ask_without_data() if self.analysis is None else self._ask_followup()
            self.completed.emit(reply)
        except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.failed.emit(friendly_error(exc))
        finally:
            self._coordinator = None

    # ------------------------------------------------------------------ #
    def _ask_without_data(self) -> ChatReply:
        if self.source is None:
            raise EngineError("برای گفت‌وگو ابتدا یک فایل Excel انتخاب و تحلیل کنید.")
        self._emit_stage("دریافت فایل", "running")
        from local_office_ai.app.coordinator import Coordinator

        coordinator = Coordinator(self.settings, progress=self._on_message, console=False)
        self._coordinator = coordinator
        result = coordinator.run(
            self.source,
            model=self.model,
            use_ai=self.use_ai,
            request=self.question,
        )
        analysis = result.analysis
        return ChatReply(
            analysis=analysis,
            answers=list(getattr(analysis, "request_answers", []) or []),
            ai=dict(getattr(analysis, "ai", {}) or {}),
            source=str(self.source),
            output_path=str(result.output_path),
            followup=False,
            result=result,
        )

    def _ask_document_set_followup(self) -> ChatReply:
        """Answer from an already-computed mixed-format result; never recalculate in the LLM."""
        from local_office_ai.ai.ollama_client import OllamaClient

        result = self.document_set_result
        if not self.use_ai or not self.model:
            raise AIServiceError("برای پرسش تکمیلی روی چند منبع، اتصال مدل محلی باید فعال باشد.")
        files = list(getattr(result, "files", []) or [])
        from local_office_ai.ai.budget import resolve_budget
        from local_office_ai.ai.policies import AIOperation, resolve_operation_policy
        from local_office_ai.ai.service import AIChatService
        from local_office_ai.ai.telemetry import AI_ANALYSIS_PARTIAL
        from local_office_ai.ai.trust_boundary import (
            TRUST_NOTICE_FA,
            TRUST_POLICY_FA,
            TRUST_RULES_FA,
            build_trust_report,
            build_untrusted_block,
            fit_untrusted_blocks,
            new_nonce,
            render_verified_facts,
            sanitize_untrusted_text,
        )
        from local_office_ai.excel.normalization import canonical_number

        policy = resolve_operation_policy(self.settings, AIOperation.MULTI_SOURCE_ANALYSIS)
        budget = resolve_budget(self.settings, policy)
        nonce = new_nonce()
        verified_lines = ["شاخص‌های محاسبه‌شده توسط Python:"]
        for item in list(getattr(result, "statistics", []) or [])[:60]:
            label = sanitize_untrusted_text(
                f"{item.get('source', '')} / {item.get('table', '')} / {item.get('column', '')}",
                max_chars=120,
            )[0]
            verified_lines.append(
                f"- {label}: n={item.get('n')}, mean={item.get('mean')}, median={item.get('median')}, "
                f"min={item.get('min')}, max={item.get('max')}, sum={item.get('sum')}"
            )
        verified_text = "\n".join(verified_lines)
        # A previous answer the validator rejected must not seed the next one:
        # it may contain a fabricated figure or a false "no gaps" claim.
        prior_summary = (
            getattr(result, "ai_summary", "")
            if getattr(result, "ai_grounded", True)
            else ""
        )
        untrusted_lines = [
            f"درخواست اولیه: {getattr(result, 'request', '') or 'تحلیل عمومی منابع'}",
            f"خلاصه قبلی: {prior_summary or getattr(result, 'fallback_summary', '')}",
        ]
        if not prior_summary and getattr(result, "ai_summary", ""):
            untrusted_lines.append(
                "خلاصه مدل قبلی به دلیل عدد بدون منبع یا ادعای تأییدنشده رد شد و استفاده نشد."
            )
        untrusted_lines.append("منابع:")
        for item in files[:40]:
            untrusted_lines.append(
                f"- {getattr(item, 'name', '')}: {getattr(item, 'status', '')}; "
                f"{getattr(item, 'summary', '')}; خطا/هشدار: {getattr(item, 'error', '')}"
            )
        warnings = list(getattr(result, "warnings", []) or [])
        if warnings:
            untrusted_lines.append("محدودیت‌ها و هشدارها:")
            untrusted_lines.extend(f"- {item}" for item in warnings[:12])
        for source, location, text in list(getattr(result, "extracted_text", []) or [])[:20]:
            snippet = str(text)[:700]
            if snippet:
                untrusted_lines.append(f"گزیده {source} / {location}: {snippet}")
        block = build_untrusted_block(
            "\n".join(untrusted_lines),
            kind="document",
            label="منابع تحلیل چندمنبعی",
            block_id="followup-context",
            nonce=nonce,
        )
        fenced_verified = render_verified_facts(verified_text, nonce)
        blocks, _ = fit_untrusted_blocks(
            [block],
            max(500, budget.max_context_chars - len(fenced_verified) - 300),
            nonce=nonce,
        )
        context = (
            fenced_verified
            + "\n\n"
            + TRUST_NOTICE_FA.format(nonce=nonce)
            + "\n"
            + "\n".join(item.render(nonce) for item in blocks)
        )
        trust_report = build_trust_report(blocks)
        allowed: set[str] = set()
        for item in list(getattr(result, "statistics", []) or []):
            for key in ("n", "mean", "median", "min", "max", "sum"):
                value = item.get(key)
                if value is None or value == "":
                    continue
                try:
                    allowed.add(canonical_number(value))
                except (TypeError, ValueError, ArithmeticError):
                    continue
        self._emit_stage("پرسش از نتایج چندمنبعی", "running")
        outcome = AIChatService(self.settings).ask(
            operation=policy.operation,
            messages=[
                {
                    "role": "system",
                    "content": (
                        "تو دستیار اداری و آماری فارسی هستی. فقط بر اساس متن و ارقام موجود در زمینه پاسخ بده. "
                        "اعداد محاسبه‌شده توسط Python را تغییر نده و عدد تازه نساز. واقعیت، محاسبه و برداشت احتمالی را جدا کن. "
                        "اگر اطلاعات برای پاسخ کافی نیست، صریح بگو. پاسخ کوتاه، روشن و مستند باشد.\n"
                        + TRUST_POLICY_FA
                        + "\n"
                        + "\n".join(f"- {rule}" for rule in TRUST_RULES_FA)
                    ),
                },
                {
                    "role": "user",
                    "content": f"زمینه تحلیل چندمنبعی قبلی:\n{context}\n\nپرسش تکمیلی کاربر:\n{self.question}",
                },
            ],
            model=self.model,
            json_format=False,
            allowed_numbers=allowed,
            mismatch_exists=True,
            think=policy.think,
            timeout=policy.timeout_seconds,
            num_predict=policy.num_predict,
            cancel_event=self._abort_event,
            strict_grounding=trust_report.has_signals,
            context={
                "chars": len(context),
                "trust": trust_report.to_dict(),
                "prompt_nonce": nonce,
            },
        )
        outcome.trust = trust_report.to_dict()
        self._emit_stage("پرسش از نتایج چندمنبعی", "done")
        warnings = list(outcome.response.warnings) if outcome.response else []
        return ChatReply(
            analysis=None,
            ai={
                "mode": "model",
                "status": outcome.status,
                "status_label": "تحلیل هوش مصنوعی جزئی"
                if outcome.status == AI_ANALYSIS_PARTIAL
                else "تحلیل هوش مصنوعی تکمیل شد",
                "telemetry": list(outcome.telemetry),
                "response": {
                    "summary": outcome.content,
                    "is_grounded": outcome.is_grounded,
                    "warnings": warnings,
                },
            },
            source=str(getattr(result, "folder", "منابع انتخاب‌شده")),
            output_path=str(getattr(result, "output_path", "")),
            followup=True,
        )

    def _ask_followup(self) -> ChatReply:
        from local_office_ai.ai.analyzer import AIAnalyzer
        from local_office_ai.ai.request_analyzer import RequestAnalyzer
        from local_office_ai.excel.data_qa import answer_request

        analysis = self.analysis
        integration = getattr(analysis, "integration", None)
        metric_names: list[str] = []
        if integration is not None:
            metric_names.extend(getattr(integration, "metric_names", []) or [])
        metric_names.extend(
            profile.header for profile in (getattr(analysis, "column_profiles", []) or [])
        )

        self._emit_stage("تفسیر درخواست", "running")
        intent = RequestAnalyzer().parse(
            self.question,
            available_metrics=list(dict.fromkeys(metric_names)),
        )
        self._emit_stage("تفسیر درخواست", "done")

        self._emit_stage("پاسخ از داده‌های محاسبه‌شده", "running")
        answers = answer_request(intent, analysis, integration)
        self._emit_stage("پاسخ از داده‌های محاسبه‌شده", "done")

        self._emit_stage("تحلیل مدل", "running")
        outcome = AIAnalyzer(self.settings).analyze(
            analysis,
            model=self.model if self.use_ai else None,
            question=self.question,
            use_ai=self.use_ai,
            cancel_event=self._abort_event,
            progress=self._on_message,
        )
        self._emit_stage("تحلیل مدل", "done")
        return ChatReply(
            analysis=analysis,
            answers=list(answers),
            ai=outcome.to_dict(),
            source=str(getattr(analysis.meta, "path", "") or ""),
            followup=True,
        )

    def cancel(self) -> None:
        self._abort_event.set()
        coordinator = self._coordinator
        if coordinator is not None:
            coordinator.abort()


class DocumentSetWorker(_StageMixin, QThread):
    """Analyze one or more mixed-format sources in a single bounded workflow."""

    completed = Signal(object)
    failed = Signal(str)

    def __init__(
        self, settings: Settings, *, paths: list[Path] | None = None, folder: Path | None = None,
        recursive: bool = True, request: str = "", model: str | None = None, use_ai: bool = True,
        require_ai: bool = False, output_format: str | None = None, parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.settings = settings
        self.paths = list(paths) if paths is not None else None
        self.folder = Path(folder) if folder else None
        self.recursive = bool(recursive)
        self.request = request
        self.model = model
        self.use_ai = use_ai
        self.require_ai = bool(require_ai)
        self.output_format = output_format
        self._abort_event = threading.Event()

    def run(self) -> None:
        try:
            from local_office_ai.app.document_set_workflow import DocumentSetWorkflow
            workflow = DocumentSetWorkflow(self.settings, progress=self._on_message, abort_event=self._abort_event)
            result = workflow.run(
                paths=self.paths, folder=self.folder, recursive=self.recursive, request=self.request or None,
                model=self.model, use_ai=self.use_ai, require_ai=self.require_ai,
                output_format=self.output_format,
            )
            self.completed.emit(result)
        except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.failed.emit(friendly_error(exc))

    def cancel(self) -> None:
        self._abort_event.set()


class HardwareWorker(QThread):
    snapshot = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        *,
        enable_gpu: bool = True,
        interval: float = 2.0,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.enable_gpu = enable_gpu
        self.interval = max(1.0, float(interval))
        self._stop_event = threading.Event()

    def run(self) -> None:  # noqa: D102
        try:
            from local_office_ai.ui.desktop.hardware import HardwareMonitor

            monitor = HardwareMonitor(enable_gpu=self.enable_gpu)
            self._stop_event.wait(0.25)
            while not self._stop_event.is_set():
                started = __import__("time").monotonic()
                try:
                    self.snapshot.emit(monitor.sample())
                except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
                    # A failing sample repeats every interval; keep it at debug.
                    _log_worker_failure(
                        self,
                        exc,
                        category=FailureCategory.EXTERNAL_SERVICE,
                        level=logging.DEBUG,
                    )
                    self.failed.emit(friendly_error(exc))
                elapsed = __import__("time").monotonic() - started
                self._stop_event.wait(max(0.2, self.interval - elapsed))
        except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.failed.emit(friendly_error(exc))

    def stop(self) -> None:
        self._stop_event.set()


class OllamaRuntimeWorker(QThread):
    """Read the loaded-model state from /api/ps and /api/show while visible."""

    status = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        settings: Settings,
        *,
        model: str = "",
        interval: float = 3.0,
        parent: Any = None,
    ) -> None:
        super().__init__(parent)
        self.settings = settings
        self.model = model
        self.interval = max(1.0, float(interval))
        self._stop_event = threading.Event()

    def run(self) -> None:  # noqa: D102
        import time

        from local_office_ai.ai.model_status import collect_ollama_status

        while not self._stop_event.is_set():
            started = time.monotonic()
            try:
                self.status.emit(
                    collect_ollama_status(
                        self.settings,
                        selected_model=self.model,
                        timeout=2.0,
                    )
                )
            except Exception as exc:  # noqa: BLE001 - monitor must not crash the UI; boundary: ui-boundary
                _log_worker_failure(
                    self,
                    exc,
                    category=FailureCategory.EXTERNAL_SERVICE,
                    level=logging.DEBUG,
                )
                self.failed.emit(friendly_error(exc))
            elapsed = time.monotonic() - started
            self._stop_event.wait(max(0.5, self.interval - elapsed))

    def stop(self) -> None:
        self._stop_event.set()


class PreviewWorker(QThread):
    completed = Signal(object)
    failed = Signal(str)

    def __init__(self, path: Path, *, max_rows: int = 60, max_cols: int = 14, parent: Any = None) -> None:
        super().__init__(parent)
        self.path = Path(path)
        self.max_rows = max_rows
        self.max_cols = max_cols

    def run(self) -> None:  # noqa: D102
        try:
            from local_office_ai.ui.desktop.preview import read_workbook_preview

            self.completed.emit(
                read_workbook_preview(self.path, max_rows=self.max_rows, max_cols=self.max_cols)
            )
        except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.failed.emit(friendly_error(exc))


class ReportsScanWorker(QThread):
    completed = Signal(object)
    failed = Signal(str)

    def __init__(self, output_dir: Path, parent: Any = None) -> None:
        super().__init__(parent)
        self.output_dir = Path(output_dir)

    def run(self) -> None:  # noqa: D102
        try:
            entries = []
            if self.output_dir.is_dir():
                for path in self.output_dir.iterdir():
                    if path.suffix.lower() not in {".xlsx", ".xlsm", ".docx"} or not path.is_file():
                        continue
                    try:
                        stat = path.stat()
                    except OSError:
                        continue
                    entries.append(
                        {
                            "path": str(path),
                            "name": path.name,
                            "suffix": path.suffix.lower(),
                            "modified": stat.st_mtime,
                            "size": stat.st_size,
                        }
                    )
            entries.sort(key=lambda item: item["modified"], reverse=True)
            self.completed.emit(entries)
        except Exception as exc:  # noqa: BLE001; boundary: ui-boundary
            _log_worker_failure(self, exc)
            self.failed.emit(friendly_error(exc))
