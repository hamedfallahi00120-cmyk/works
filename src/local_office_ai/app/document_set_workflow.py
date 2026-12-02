"""Analyze a selected set of mixed administrative files in one workflow.

Excel files use the existing Structural Intelligence engine. CSV, DOCX, PPTX,
PDF and images use bounded readers and deterministic table statistics. A single
local Ollama request interprets the combined evidence; Python remains the
source of every computed statistic.
"""

from __future__ import annotations

import hashlib
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Sequence

from local_office_ai.ai.budget import resolve_budget
from local_office_ai.ai.policies import AIOperation, resolve_operation_policy
from local_office_ai.ai.prompt_manager import build_multi_source_messages
from local_office_ai.ai.service import AIChatService, ChatOutcome
from local_office_ai.ai.trust_boundary import (
    build_untrusted_block,
    check_response_trust,
    fit_untrusted_blocks,
    new_nonce,
    sanitize_untrusted_text,
    trust_report_from_metadata,
    trust_warning_fa,
)
from local_office_ai.ai.telemetry import (
    AI_ANALYSIS_FAILED,
    OFFLINE_RULE_BASED_ANALYSIS,
)
from local_office_ai.core.exceptions import AIResponseError, AIServiceError, EngineError, ProcessingAborted
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.path_safety import conflicting_source, normalize_path
from local_office_ai.core.settings import Settings
from local_office_ai.excel.normalization import canonical_number
from local_office_ai.ingestion.models import ExtractedDocument, ExtractedTable
from local_office_ai.ingestion.reader import DocumentReader, EXCEL_SUFFIXES, SUPPORTED_DOCUMENT_SUFFIXES
from local_office_ai.ingestion.statistics import profile_excel_analysis, profile_table
from local_office_ai.ingestion.records import (
    ExtractionReport,
    build_document_report,
    build_excel_report,
    write_extraction_reports,
)
from local_office_ai.reporting.formats import ensure_xlsx_delivery, OutputFormat
from local_office_ai.reporting.publication import (
    publication_staging_path,
    publish_artifact,
    rebind_gate_paths,
)
from local_office_ai.reporting.specification import (
    ReportGenerationResult,
    ReportSpecification,
)
from local_office_ai.quality import (
    QualityGate,
    RunStatus,
    request_requires_ai,
    run_status_from_gate,
)

LOGGER = get_logger(__name__)
_SKIP_DIRS = {".git", ".venv", "venv", "__pycache__", "output", "outputs", "processed", "temp", "tmp", "logs", "reports", "reference", "legacy", "tools"}


@dataclass
class SourceEvidence:
    """One source split into Python-computed statistics and untrusted text."""

    name: str
    kind: str
    verified: list[str] = field(default_factory=list)
    untrusted_text: str = ""
    label: str = ""


@dataclass
class SourceOutcome:
    path: str
    name: str
    file_type: str
    sheets: int = 0
    rows: int = 0
    columns: int = 0
    numeric_columns: int = 0
    metrics: int = 0
    months: str = ""
    periods: str = ""
    missing_ratio: str = ""
    issues: int = 0
    status: str = ""
    error: str = ""
    summary: str = ""
    analysis: Any = None


@dataclass
class DocumentSetResult:
    folder: str
    request: str = ""
    output_path: str = ""
    files: list[SourceOutcome] = field(default_factory=list)
    metrics: list[str] = field(default_factory=list)
    period: str = ""
    warnings: list[str] = field(default_factory=list)
    status: str = "completed"
    ai_summary: str = ""
    fallback_summary: str = ""
    ai_mode: str = "offline"
    ai_status: str = OFFLINE_RULE_BASED_ANALYSIS
    ai_telemetry: list[dict[str, Any]] = field(default_factory=list)
    ai_thinking_mode: str = ""
    statistics: list[dict[str, Any]] = field(default_factory=list)
    extracted_tables: list[ExtractedTable] = field(default_factory=list)
    extracted_text: list[tuple[str, str, str]] = field(default_factory=list)
    extraction_reports: list[ExtractionReport] = field(default_factory=list)
    extraction_report_paths: dict[str, str] = field(default_factory=dict)
    quality_gate: Any = None
    ai_requested: bool = False
    ai_required: bool = False
    input_unchanged: bool = True
    ai_trust: dict[str, Any] = field(default_factory=dict)
    trust_violations: list[str] = field(default_factory=list)
    ai_grounded: bool = True

    def to_dict(self) -> dict[str, Any]:
        return {
            "folder": self.folder,
            "request": self.request,
            "output_path": self.output_path,
            "files": [item.__dict__.copy() | {"analysis": None} for item in self.files],
            "metrics": list(self.metrics),
            "period": self.period,
            "warnings": list(self.warnings),
            "status": self.status,
            "ai_summary": self.ai_summary,
            "ai_mode": self.ai_mode,
            "ai_status": self.ai_status,
            "ai_telemetry": list(self.ai_telemetry),
            "ai_thinking_mode": self.ai_thinking_mode,
            "statistics": list(self.statistics),
            "extraction_reports": [report.to_dict() for report in self.extraction_reports],
            "extraction_report_paths": dict(self.extraction_report_paths),
            "ai_requested": self.ai_requested,
            "ai_required": self.ai_required,
            "input_unchanged": self.input_unchanged,
            "ai_trust": dict(self.ai_trust),
            "trust_violations": list(self.trust_violations),
            "ai_grounded": self.ai_grounded,
            "quality_gate": (
                self.quality_gate.to_dict()
                if hasattr(self.quality_gate, "to_dict")
                else self.quality_gate
            ),
        }


class DocumentSetWorkflow:
    def __init__(
        self,
        settings: Settings,
        *,
        progress: Callable[[str], None] | None = None,
        abort_event: Any = None,
    ) -> None:
        self.settings = settings
        self.progress = progress or (lambda message: LOGGER.info(message))
        self.abort_event = abort_event
        self.reader = DocumentReader(settings)

    @staticmethod
    def scan(folder: Path | str, *, recursive: bool = True) -> list[Path]:
        root = Path(folder).expanduser().resolve()
        if not root.is_dir():
            raise EngineError(f"پوشه پیدا نشد: {root}")
        iterator = root.rglob("*") if recursive else root.iterdir()
        found: list[Path] = []
        for path in iterator:
            try:
                if path.is_symlink() or not path.is_file():
                    continue
                relative = path.relative_to(root)
                if any(part.lower() in _SKIP_DIRS for part in relative.parts[:-1]):
                    continue
                if path.name.startswith(("~$", ".")):
                    continue
                if path.suffix.lower() in SUPPORTED_DOCUMENT_SUFFIXES:
                    found.append(path.resolve())
            except (OSError, ValueError):
                continue
        return sorted(found, key=lambda item: str(item).casefold())

    def run(
        self,
        paths: Sequence[Path | str] | None = None,
        *,
        folder: Path | str | None = None,
        recursive: bool = True,
        request: str | None = None,
        model: str | None = None,
        use_ai: bool = True,
        require_ai: bool = False,
        output: Path | str | None = None,
        output_format: str | None = None,
        label: str | None = None,
    ) -> DocumentSetResult:
        if paths is None:
            if folder is None:
                raise EngineError("فایل یا پوشه‌ای برای تحلیل مشخص نشده است.")
            source_paths = self.scan(folder, recursive=recursive)
            source_label = str(Path(folder).resolve())
        else:
            source_paths = [Path(item).expanduser().resolve() for item in paths]
            source_label = label or (str(Path(folder).resolve()) if folder else "منابع انتخاب‌شده")
        unique: list[Path] = []
        seen: set[str] = set()
        for path in source_paths:
            key = str(path).casefold()
            if key not in seen:
                unique.append(path)
                seen.add(key)
        if not unique:
            return DocumentSetResult(folder=source_label, request=request or "", status="no_files", warnings=["فایل پشتیبانی‌شده‌ای برای تحلیل پیدا نشد."])
        if len(unique) > 100:
            raise EngineError("در هر نوبت حداکثر ۱۰۰ فایل قابل پردازش است. فایل‌ها را در چند دسته جدا کنید.")

        # Preflight: refuse an output that names a source before any source is
        # read or analyzed.  The target is reused by the writer later.
        requested_output_path = normalize_path(
            ensure_xlsx_delivery(
                output_path=output,
                default_output_path=self._default_output(),
                explicit_format=output_format,
                request_text=request or "",
                context="گزارش چندمنبعی",
            )
        )
        conflict = conflicting_source(requested_output_path, unique)
        if conflict is not None:
            raise EngineError(
                "مسیر خروجی با یکی از فایل‌های ورودی یکسان است؛ "
                f"خروجی در مسیر دیگری ذخیره شود: {conflict}"
            )

        result = DocumentSetResult(folder=source_label, request=(request or "").strip())
        ai_required = bool(require_ai or request_requires_ai(request))
        result.ai_requested = bool(use_ai)
        result.ai_required = ai_required
        contexts: list[SourceEvidence] = []
        content_hashes: dict[str, str] = {}
        source_hashes: dict[str, str] = {}
        excel_workflow = None
        start = time.perf_counter()
        for index, path in enumerate(unique, start=1):
            self._check_abort()
            self.progress(f"شروع مرحله: دریافت منبع {index} از {len(unique)}")
            outcome = SourceOutcome(path=str(path), name=path.name, file_type=path.suffix.lower().lstrip(".").upper())
            try:
                self._validate_source(path)
                digest = self._sha256(path)
                source_hashes[str(path)] = digest
                prior = content_hashes.get(digest)
                if prior:
                    outcome.status = "تکراری - نادیده گرفته شد"
                    outcome.error = f"محتوای این فایل با «{prior}» یکسان است؛ برای جلوگیری از دوباره‌شماری وارد تحلیل نشد."
                    result.warnings.append(f"{path.name}: {outcome.error}")
                    result.files.append(outcome)
                    continue
                content_hashes[digest] = path.name
                self.progress(f"خواندن فایل: {path.name}")
                if path.suffix.lower() in EXCEL_SUFFIXES:
                    if excel_workflow is None:
                        from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
                        excel_workflow = ExcelIntelligenceWorkflow(self.settings, progress=self.progress, abort_event=self.abort_event)
                    analysis = excel_workflow.analyze_only(path, request=result.request or None)
                    outcome.analysis = analysis
                    outcome.sheets = len(getattr(analysis.meta, "sheets", []) or [])
                    generic = getattr(analysis, "generic", None)
                    if generic is not None:
                        outcome.rows = int(getattr(generic, "row_count", 0) or 0)
                        outcome.columns = int(getattr(generic, "column_count", 0) or 0)
                        numeric = [column for column in getattr(generic, "columns", []) or [] if getattr(column, "is_numeric", False) and not getattr(column, "is_identifier", False) and not getattr(column, "is_temporal_key", False)]
                        outcome.numeric_columns = len(numeric)
                        outcome.metrics = len(numeric)
                        quality = getattr(generic, "quality", None)
                        if quality is not None:
                            outcome.missing_ratio = f"{quality.missing_ratio:.1%}"
                    integration = getattr(analysis, "integration", None)
                    if integration is not None:
                        outcome.metrics = max(outcome.metrics, len(getattr(integration, "series", []) or []))
                        outcome.months = "، ".join(getattr(integration, "months", []) or [])
                        outcome.periods = "، ".join(getattr(integration, "periods", []) or [])
                    outcome.issues = sum(1 for issue in getattr(analysis, "anomalies", []) or [] if getattr(getattr(issue, "severity", None), "value", "") in {"critical", "warning"})
                    outcome.status = "تحلیل شد"
                    numeric_profiles = profile_excel_analysis(path.name, analysis)
                    result.statistics.extend(numeric_profiles)
                    report = build_excel_report(analysis, source_hash=digest)
                    result.extraction_reports.append(report)
                    if report.failed:
                        outcome.status = "استخراج ناقص"
                        result.warnings.append(
                            f"{path.name}: استخراج ناقص است؛ گزارش استخراج را بررسی کنید."
                        )
                    contexts.append(self._excel_context(path, analysis, numeric_profiles))
                    result.metrics.extend(item["column"] for item in numeric_profiles if item.get("column"))
                    outcome.summary = f"{outcome.sheets} برگه، {outcome.rows} ردیف در جدول اصلی، {outcome.numeric_columns} ستون عددی معنادار"
                else:
                    document = self.reader.read(path)
                    report = build_document_report(document, source_hash=digest)
                    result.extraction_reports.append(report)
                    if report.failed:
                        outcome.status = "استخراج ناقص"
                        result.warnings.append(
                            f"{path.name}: استخراج ناقص است؛ گزارش استخراج را بررسی کنید."
                        )
                    outcome.sheets = document.page_count or document.slide_count or len(document.tables)
                    outcome.rows = sum(table.row_count for table in document.tables)
                    outcome.columns = max((table.column_count for table in document.tables), default=0)
                    table_profiles: list[dict[str, Any]] = []
                    for table in document.tables:
                        result.extracted_tables.append(table)
                        table_profiles.extend(profile_table(path.name, table.location, table.title, table.headers, table.rows))
                    result.statistics.extend(table_profiles)
                    outcome.numeric_columns = len({(item["table"], item["column"]) for item in table_profiles})
                    outcome.metrics = outcome.numeric_columns
                    outcome.issues = len(document.warnings) + sum(1 for table in document.tables for _ in table.warnings)
                    outcome.status = "تحلیل شد"
                    outcome.summary = self._document_summary(document, table_profiles)
                    for location, text in document.text_blocks:
                        if text.strip():
                            result.extracted_text.append((path.name, location, text[:20_000]))
                    contexts.append(self._document_context(document, table_profiles))
                    result.warnings.extend(f"{path.name}: {warning}" for warning in document.warnings)
                self.progress(f"پایان مرحله: دریافت منبع {index} ({0.0:.1f} ثانیه)")
            except Exception as exc:  # noqa: BLE001 - one unreadable file must not stop the set; boundary: data-processing
                outcome.status = "خطا"
                outcome.error = f"{type(exc).__name__}: {exc}"
                result.warnings.append(f"{path.name}: {outcome.error}")
                LOGGER.warning("document ingestion failed: %s (%s)", path, exc)
            result.files.append(outcome)

        successful = [item for item in result.files if item.status in {"تحلیل شد", "استخراج ناقص"}]
        result.metrics = list(dict.fromkeys(result.metrics))
        result.fallback_summary = self._fallback_summary(result)
        if use_ai and successful:
            self.progress("شروع مرحله: تفسیر چندمنبعی با هوش مصنوعی")
            try:
                outcome = self._ask_model(
                    request=result.request,
                    contexts=contexts,
                    model=model,
                    statistics=result.statistics,
                    missing_notes=self._missing_notes(result),
                )
                result.ai_summary = outcome.content
                result.ai_mode = "model"
                result.ai_status = outcome.status
                result.ai_telemetry = list(outcome.telemetry)
                result.ai_thinking_mode = (
                    outcome.policy.thinking_mode if outcome.policy else ""
                )
                result.ai_trust = dict(outcome.trust)
                result.trust_violations = list(outcome.trust_violations)
                result.ai_grounded = bool(outcome.is_grounded)
                if outcome.response is not None:
                    if not outcome.response.is_grounded:
                        for item in [
                            *outcome.response.warnings,
                            *outcome.response.contradictions,
                        ]:
                            if item not in result.warnings:
                                result.warnings.append(item)
                    if outcome.trust.get("has_signals"):
                        report = trust_report_from_metadata(outcome.trust)
                        warning = trust_warning_fa(report)
                        if warning not in result.warnings:
                            result.warnings.append(warning)
                self.progress("پایان مرحله: تفسیر چندمنبعی با هوش مصنوعی (0.0 ثانیه)")
            except ProcessingAborted:
                raise
            except (AIResponseError, AIServiceError) as exc:
                result.ai_mode = "offline"
                result.ai_status = AI_ANALYSIS_FAILED
                result.ai_telemetry = list(getattr(exc, "telemetry", []) or [])
                result.warnings.append(f"تحلیل زبانی Qwen انجام نشد؛ خروجی محاسباتی حفظ شد: {exc}")
                LOGGER.warning("multi-source AI failed: %s", exc)
        elif not use_ai:
            result.ai_mode = "offline"
            result.ai_status = OFFLINE_RULE_BASED_ANALYSIS

        # Pre-production gate: a blocked gate stops the run before any report is
        # written.  No valid report is delivered from blocked evidence.
        input_unchanged = all(
            self._unchanged(Path(path), digest)
            for path, digest in source_hashes.items()
        )
        result.input_unchanged = input_unchanged
        if not input_unchanged:
            result.warnings.append(
                "فایل منبع پس از شروع پردازش تغییر کرده است؛ گزارش نهایی معتبر نیست."
            )
        pre_gate = QualityGate().evaluate_folder(
            result,
            ai_status=result.ai_status,
            ai_mode=result.ai_mode,
            ai_requested=use_ai,
            ai_required=ai_required,
            request=result.request,
            source_integrity=input_unchanged,
        )
        result.quality_gate = pre_gate
        if pre_gate.blocked:
            result.status = RunStatus.BLOCKED.value
            result.warnings.append(
                "دروازه پیش‌تولید مجموعه اسناد مسدود است؛ گزارش معتبر تولید نشد. مراحل مسدودکننده: "
                + "، ".join(item.stage.label_fa for item in pre_gate.blocking_failures)
            )
            return result

        staging_output_path = publication_staging_path(requested_output_path)
        from local_office_ai.excel.mixed_report_writer import MixedReportWriter

        result.output_path = str(MixedReportWriter().build(result, staging_output_path))
        specification = ReportSpecification(
            output_format=OutputFormat.XLSX,
            output_path=Path(result.output_path),
            profile="clean",
            request=result.request,
        )
        generation = ReportGenerationResult(
            output_path=Path(result.output_path),
            output_format=OutputFormat.XLSX,
            writer="",
        )
        if getattr(self.settings, "keep_intermediate_json", True):
            for report in result.extraction_reports:
                try:
                    paths = write_extraction_reports(report, self.settings.processed_dir)
                    result.extraction_report_paths[report.source_file] = paths["markdown"]
                except OSError as exc:  # noqa: BLE001 - reporting must not lose the analysis
                    result.warnings.append(f"نوشتن گزارش استخراج {report.source_file} ناموفق بود: {exc}")
        quality_gate = QualityGate().evaluate_folder(
            result,
            specification=specification,
            generation=generation,
            ai_status=result.ai_status,
            ai_mode=result.ai_mode,
            ai_requested=use_ai,
            ai_required=ai_required,
            request=result.request,
            pre_production=pre_gate,
            source_integrity=input_unchanged,
        )
        result.quality_gate = quality_gate
        failed_files = [
            item
            for item in result.files
            if item.status not in {"تحلیل شد", "خوانده شد"}
        ]
        status = run_status_from_gate(
            quality_gate,
            input_unchanged=input_unchanged,
            output_present=bool(result.output_path) and Path(result.output_path).is_file(),
            partial=bool(failed_files) or not successful,
        )
        quality_gate.run_status = status.value
        result.status = status.value
        if quality_gate.blocked:
            result.warnings.append(
                "دروازه کیفیت: گزارش مجموعه اسناد معتبر نیست؛ مراحل مسدودکننده: "
                + "، ".join(item.stage.label_fa for item in quality_gate.blocking_failures)
            )
        elif status is RunStatus.PARTIALLY_COMPLETED:
            result.warnings.append(
                "اجرای مجموعه اسناد جزئی است؛ گزارش معتبر کامل نیست."
            )

        publication = publish_artifact(
            result.output_path,
            requested_output_path,
            status,
            reasons=result.warnings,
        )
        if publication.published_path is None:
            result.output_path = ""
            generation.output_path = requested_output_path
            generation.published = False
            generation.publication_note = publication.note
            result.warnings.append(
                "گزارش مجموعه اسناد منتشر نشد؛ وضعیت اجرا نامعتبر است و هیچ سند نهایی "
                "تحویل داده نشد."
            )
            self.progress("گزارش منتشر نشد: وضعیت اجرا نامعتبر است.")
        else:
            result.output_path = str(publication.published_path)
            generation.output_path = Path(publication.published_path)
            generation.published = True
            generation.marked_incomplete = publication.marked_incomplete
            generation.publication_note = publication.note
            if publication.marked_incomplete:
                result.warnings.append(publication.note)
                self.progress(
                    f"گزارش ناقص با هشدار «غیرقابل انتشار» ذخیره شد: {result.output_path}"
                )
            else:
                self.progress(f"خروجی ساخته شد: {result.output_path}")
        quality_gate.metadata["publication"] = {
            "kind": publication.decision.kind,
            "requested_path": str(publication.requested_path),
            "published_path": (
                str(publication.published_path)
                if publication.published_path is not None
                else ""
            ),
            "marked_incomplete": publication.marked_incomplete,
            "preserved_existing": publication.preserved_existing,
            "note": publication.note,
        }
        rebind_gate_paths(
            quality_gate,
            staging_output_path,
            publication.published_path,
            generation=generation,
        )
        LOGGER.info("document-set run completed files=%d successful=%d elapsed=%.2fs", len(result.files), len(successful), time.perf_counter() - start)
        return result

    def _validate_source(self, path: Path) -> None:
        if not path.is_file():
            raise EngineError(f"فایل پیدا نشد: {path}")
        if path.suffix.lower() not in SUPPORTED_DOCUMENT_SUFFIXES:
            raise EngineError(f"قالب فایل پشتیبانی نمی‌شود: {path.suffix}")
        if path.stat().st_size > self.settings.max_file_mb * 1024 * 1024:
            raise EngineError(f"حجم فایل {path.name} از سقف مجاز بیشتر است.")

    @staticmethod
    def _sha256(path: Path) -> str:
        digest = hashlib.sha256()
        with path.open("rb") as handle:
            for chunk in iter(lambda: handle.read(1024 * 1024), b""):
                digest.update(chunk)
        return digest.hexdigest()

    @classmethod
    def _unchanged(cls, path: Path, digest: str) -> bool:
        try:
            return cls._sha256(path) == digest
        except OSError:
            return False

    @staticmethod
    def _document_summary(document: ExtractedDocument, profiles: list[dict[str, Any]]) -> str:
        parts = [f"نوع: {document.kind}"]
        if document.page_count:
            parts.append(f"صفحه: {document.page_count}")
        if document.slide_count:
            parts.append(f"اسلاید: {document.slide_count}")
        parts.append(f"جدول: {len(document.tables)}")
        parts.append(f"ردیف استخراج‌شده: {document.extracted_rows}")
        parts.append(f"شاخص عددی معتبر: {len(profiles)}")
        return "؛ ".join(parts)

    @staticmethod
    def _excel_context(path: Path, analysis: Any, profiles: list[dict[str, Any]]) -> SourceEvidence:
        verified = []
        labels = []
        for sheet in (getattr(analysis.meta, "sheets", []) or [])[:20]:
            verified.append(f"برگه: ابعاد {sheet.max_row}×{sheet.max_col}")
            labels.append(f"نام برگه: {sheet.title}")
        generic = getattr(analysis, "generic", None)
        if generic is not None:
            verified.append(
                f"جدول اصلی: {generic.table_sheet}!{generic.table_address}، "
                f"ردیف: {generic.row_count}، ستون: {generic.column_count}"
            )
        for profile in profiles[:20]:
            header = sanitize_untrusted_text(str(profile["column"]), max_chars=80)[0]
            verified.append(
                f"شاخص «{header}»: n={profile['n']}، میانگین={profile['mean']}، "
                f"میانه={profile['median']}، حداقل={profile['min']}، حداکثر={profile['max']}، مجموع={profile['sum']}"
            )
            labels.append(f"سرستون: {profile['column']}")
        untrusted = [
            f"منبع Excel: {path.name}",
            *labels,
            *[f"هشدار منبع: {warning}" for warning in (getattr(analysis, "warnings", []) or [])[:6]],
        ]
        return SourceEvidence(
            name=path.name,
            kind="xlsx",
            verified=verified,
            untrusted_text="\n".join(untrusted),
            label=path.name,
        )

    @staticmethod
    def _document_context(document: ExtractedDocument, profiles: list[dict[str, Any]]) -> SourceEvidence:
        verified = []
        if document.page_count:
            verified.append(f"تعداد صفحات: {document.page_count}")
        if document.slide_count:
            verified.append(f"تعداد اسلایدها: {document.slide_count}")
        verified.append(f"جدول‌های استخراج‌شده: {len(document.tables)}")
        verified.append(f"ردیف استخراج‌شده: {document.extracted_rows}")
        for profile in profiles[:20]:
            verified.append(
                f"{profile['table']} / {profile['column']}: تعداد={profile['n']}، میانگین={profile['mean']}، "
                f"میانه={profile['median']}، حداقل={profile['min']}، حداکثر={profile['max']}، مجموع={profile['sum']}"
            )
        untrusted = [
            f"منبع {document.kind}: {document.source.name}",
            f"عنوان: {document.title}",
        ]
        for table in document.tables[:10]:
            untrusted.append(f"جدول {table.location}: {table.title}")
            untrusted.append("سرستون‌ها: " + " | ".join(str(item) for item in table.headers[:12]))
        text = document.compact_text(1800)
        if text:
            untrusted.append("گزیده محتوای منبع:\n" + text)
        if document.warnings:
            untrusted.append("محدودیت استخراج: " + "؛ ".join(document.warnings[:5]))
        return SourceEvidence(
            name=document.source.name,
            kind=document.kind,
            verified=verified,
            untrusted_text="\n".join(untrusted),
            label=document.source.name,
        )

    def _ask_model(
        self,
        *,
        request: str,
        contexts: list[SourceEvidence],
        model: str | None,
        statistics: list[dict[str, Any]] | None = None,
        missing_notes: list[str] | None = None,
    ) -> ChatOutcome:
        selected_model = model
        if not selected_model:
            from local_office_ai.ai.analyzer import AIAnalyzer
            selected = AIAnalyzer(self.settings).available_models()
            selected_model = selected[0].name if selected else ""
        if not selected_model:
            raise AIServiceError("مدل سازگار Ollama پیدا نشد.", kind="no_model")

        policy = resolve_operation_policy(self.settings, AIOperation.MULTI_SOURCE_ANALYSIS)
        budget = resolve_budget(self.settings, policy)
        allowed = self._allowed_statistic_numbers(statistics or [])
        nonce = new_nonce()
        verified_text = "\n".join(
            f"منبع «{item.name}»:\n" + "\n".join(item.verified) for item in contexts if item.verified
        )
        blocks = [
            build_untrusted_block(
                item.untrusted_text,
                kind=item.kind,
                label=item.label or item.name,
                block_id=f"src-{index}",
                nonce=nonce,
            )
            for index, item in enumerate(contexts, start=1)
            if item.untrusted_text.strip()
        ]
        block_budget = max(500, budget.max_context_chars - len(verified_text))
        blocks, truncated = fit_untrusted_blocks(blocks, block_budget, nonce=nonce)
        package = build_multi_source_messages(
            request=request,
            verified_text=verified_text,
            untrusted=blocks,
            truncated=truncated,
            nonce=nonce,
        )
        messages = package.messages
        service = AIChatService(self.settings)
        prompt_chars = sum(len(item["content"]) for item in messages)
        context_meta = {
            "chars": len(verified_text) + sum(len(block.text) for block in blocks),
            "trim_reasons": ["context_truncated"] if truncated else [],
            "trust": package.trust.to_dict(),
            "prompt_nonce": nonce,
        }
        for attempt in range(2):
            try:
                outcome = service.ask(
                    operation=policy.operation,
                    messages=messages,
                    model=selected_model,
                    json_format=False,
                    allowed_numbers=allowed,
                    mismatch_exists=True,
                    think=policy.think,
                    timeout=policy.timeout_seconds,
                    num_predict=policy.num_predict,
                    cancel_event=self.abort_event,
                    context=context_meta,
                    prompt_chars=prompt_chars,
                    strict_grounding=package.trust.has_signals,
                )
                violations = check_response_trust(
                    outcome.response,
                    trust_report=package.trust,
                    python_missing=missing_notes or (),
                    strict_numbers=package.trust.has_signals,
                )
                outcome.trust = package.trust.to_dict()
                outcome.trust_violations = violations
                return outcome
            except AIResponseError:
                raise
            except AIServiceError as exc:
                if attempt == 0 and exc.kind == "http_400":
                    smaller = max(800, int(context_meta["chars"] * self.settings.ai_chunk_retry_ratio))
                    blocks, truncated = fit_untrusted_blocks(blocks, smaller, nonce=nonce)
                    package = build_multi_source_messages(
                        request=request,
                        verified_text=verified_text,
                        untrusted=blocks,
                        truncated=True,
                        nonce=nonce,
                    )
                    messages = package.messages
                    prompt_chars = sum(len(item["content"]) for item in messages)
                    context_meta["trim_reasons"] = ["context_truncated", "http_400_context_shrink"]
                    continue
                raise
        raise AIServiceError("درخواست مدل اجرا نشد.", kind="failed")

    @staticmethod
    def _missing_notes(result: DocumentSetResult) -> list[str]:
        """Missing/incomplete evidence Python already recorded for this set."""
        notes: list[str] = []
        for item in result.files:
            if item.status == "استخراج ناقص":
                notes.append(f"{item.name}: استخراج ناقص است")
            elif item.status == "خطا":
                notes.append(f"{item.name}: خوانده نشد")
            analysis = getattr(item, "analysis", None)
            generic = getattr(analysis, "generic", None)
            quality = getattr(generic, "quality", None)
            ratio = getattr(quality, "missing_ratio", None) if quality is not None else None
            if ratio:
                notes.append(f"{item.name}: نسبت داده گمشده = {ratio}")
            for warning in getattr(analysis, "warnings", []) or []:
                if any(word in warning for word in ("گمشده", "خالی", "ناقص", "invalid")):
                    notes.append(f"{item.name}: {warning}")
        for warning in result.warnings:
            if "ناقص" in warning or "خطا" in warning:
                notes.append(warning)
        return list(dict.fromkeys(notes))[:8]

    @staticmethod
    def _allowed_statistic_numbers(statistics: list[dict[str, Any]]) -> set[str]:
        allowed: set[str] = set()
        for item in statistics:
            for key in ("n", "mean", "median", "min", "max", "sum"):
                value = item.get(key)
                if value is None or value == "":
                    continue
                try:
                    allowed.add(canonical_number(value))
                except (TypeError, ValueError, ArithmeticError):
                    continue
        return allowed

    @staticmethod
    def _fallback_summary(result: DocumentSetResult) -> str:
        successful = [item for item in result.files if item.status in {"تحلیل شد", "استخراج ناقص"}]
        types: dict[str, int] = {}
        for item in successful:
            types[item.file_type] = types.get(item.file_type, 0) + 1
        type_text = "، ".join(f"{name}: {count}" for name, count in sorted(types.items())) or "—"
        return (
            f"از {len(result.files)} منبع، {len(successful)} منبع با موفقیت خوانده شد. "
            f"ترکیب منابع: {type_text}. تعداد جدول‌های استخراج‌شده {len(result.extracted_tables)} و "
            f"تعداد شاخص‌های عددی قابل محاسبه {len(result.statistics)} است. "
            "این جمع‌بندی با قواعد قطعی Python تولید شده است و تحلیل زبانی Qwen نیست."
        )

    def _default_output(self) -> Path:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        target = self.settings.output_dir / f"گزارش_چندمنبعی_{stamp}.xlsx"
        counter = 1
        while target.exists():
            target = self.settings.output_dir / f"گزارش_چندمنبعی_{stamp}_{counter}.xlsx"
            counter += 1
        return target

    def _check_abort(self) -> None:
        if self.abort_event is not None and self.abort_event.is_set():
            raise ProcessingAborted("پردازش منابع متوقف شد.")
