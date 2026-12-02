"""Analyse every workbook of a folder and integrate what they share.

The folder path is the "many sources" case: each file is analysed with the same
engine, then the metric totals of all files are put next to each other.  Months
that appear in more than one file are never silently merged; the report says
which file covers which month.
"""

from __future__ import annotations

import hashlib
import os
import zipfile
from dataclasses import dataclass, field
from decimal import Decimal
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from local_office_ai.ai.analyzer import AIAnalyzer
from local_office_ai.ai.context_builder import allowed_numbers
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.core.exceptions import EngineError
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.models import to_excel_number
from local_office_ai.core.path_safety import conflicting_source, normalize_path
from local_office_ai.core.settings import Settings
from local_office_ai.excel.accident_semantics import (
    build_accident_semantics,
    combine_accident_semantics,
)
from local_office_ai.excel.duplicate_control import (
    AGGREGATION_STATUS_FA,
    AggregationStatus,
    DuplicateControlAnalyzer,
)
from local_office_ai.excel.indicator_periods import (
    build_indicator_periods,
    combine_indicator_periods,
)
from local_office_ai.excel.multi_source_engine import analyze_multi_source
from local_office_ai.excel.component_set import combine_component_sets
from local_office_ai.excel.period_alignment import TEMPORAL_FA, parse_period
from local_office_ai.excel.period_integration import PeriodIntegration
from local_office_ai.excel.ranking_answers import build_rankings
from local_office_ai.excel.report_writer import ExcelReportWriter
from local_office_ai.excel.semantic_matching import match_across_sources
from local_office_ai.ingestion.reader import (
    EXCEL_SUFFIXES,
    SUPPORTED_DOCUMENT_SUFFIXES,
    DocumentReader,
)
from local_office_ai.quality import (
    QualityGate,
    RunStatus,
    request_requires_ai,
    run_status_from_gate,
)
from local_office_ai.quality.evidence import EvidenceBuilder
from local_office_ai.reasoning.pipeline import ReasoningPipeline
from local_office_ai.reporting.formats import (
    OutputFormat,
    ReportFormatError,
    ensure_extension_matches,
    ensure_xlsx_delivery,
    resolve_output_intent,
)
from local_office_ai.reporting.generator import ReportGenerator
from local_office_ai.reporting.multi_source import build_folder_content
from local_office_ai.reporting.publication import (
    publication_staging_path,
    publish_artifact,
    rebind_gate_paths,
)
from local_office_ai.reporting.specification import (
    ReportGenerationResult,
    ReportSpecification,
)
from local_office_ai.reporting.xlsx_report import XlsxReportWriter

LOGGER = get_logger(__name__)


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _unchanged(path: Path, digest: str) -> bool:
    try:
        return _sha256_file(path) == digest
    except OSError:
        return False


def _indicator_key(value: Any) -> str:
    return " ".join(str(value or "").split()).casefold()


def _series_has_total(series: Any) -> bool:
    return any(
        getattr(cell, "total", None) is not None
        for cell in getattr(series, "cells", None) or []
    )


def _numeric_indicator_names(result: FolderResult) -> list[str]:
    """Distinct numeric indicator labels across every analyzed source.

    Monthly series names and row-oriented indicator labels are the primary
    evidence.  An ordinary numeric measure column is added too, but a column
    whose header is a reporting period (``1403``) is a period, not an
    indicator.
    """

    names: list[str] = []
    seen: set[str] = set()

    def add(value: Any) -> None:
        label = str(value or "").strip()
        key = _indicator_key(label)
        if label and key not in seen:
            seen.add(key)
            names.append(label)

    for item in result.files:
        analysis = getattr(item, "analysis", None)
        if analysis is None:
            continue
        integration = getattr(analysis, "integration", None)
        for series in getattr(integration, "series", None) or []:
            metric = str(getattr(series, "metric", "") or "")
            # A period-specific column (``تعداد 1403``) belongs to the period
            # series, not to the indicator list.  A text column that reached
            # the matrix has no computed total and is not numeric either.
            if not metric or parse_period(metric) is not None:
                continue
            if _series_has_total(series):
                add(metric)
        indicators = getattr(analysis, "indicator_periods", None)
        for name in getattr(indicators, "metric_names", None) or []:
            add(name)
        generic = getattr(analysis, "generic", None)
        for column in getattr(generic, "columns", None) or []:
            if not getattr(column, "is_numeric", False):
                continue
            if getattr(column, "is_identifier", False):
                continue
            if getattr(column, "is_temporal_key", False):
                continue
            header = str(getattr(column, "header", "") or "")
            if not header or parse_period(header) is not None:
                continue
            add(header)
    return names


def _descriptive_statistic_columns(result: FolderResult) -> int:
    """Numeric measure columns for which Python computed descriptive statistics."""

    fields = (
        "total",
        "mean",
        "median",
        "minimum",
        "maximum",
        "std_sample",
        "q1",
        "q3",
    )
    count = 0
    for item in result.files:
        generic = getattr(getattr(item, "analysis", None), "generic", None)
        for column in getattr(generic, "columns", None) or []:
            if not getattr(column, "is_numeric", False):
                continue
            if getattr(column, "is_identifier", False) or getattr(
                column, "is_temporal_key", False
            ):
                continue
            if any(getattr(column, field, None) is not None for field in fields):
                count += 1
    return count


def _indicator_comparison_count(result: FolderResult) -> int:
    multi = getattr(result, "multi_source", None)
    multi_count = (
        len(getattr(multi, "comparisons", None) or []) if multi is not None else 0
    )
    row_count = len(
        getattr(getattr(result, "indicator_periods", None), "comparisons", None) or []
    )
    return max(multi_count, row_count)


def _source_conflict_count(result: FolderResult) -> int:
    multi = getattr(result, "multi_source", None)
    return len(getattr(multi, "conflicts", None) or []) if multi is not None else 0


def _period_series_count(result: FolderResult, merged: PeriodIntegration | None) -> int:
    if merged is not None:
        return sum(
            1
            for series in getattr(merged, "series", None) or []
            if _series_has_total(series)
        )
    return sum(
        1
        for item in result.files
        if item.integration is not None
        for series in getattr(item.integration, "series", None) or []
        if _series_has_total(series)
    )


FONT_NAME = "Tahoma"
DARK = "1F1F1F"
GREEN = "E2EFDA"
RED = "FCE4D6"
YELLOW = "FFF2CC"
GREY = "F2F2F2"
COUNT_FORMAT = "#,##0;[Red]-#,##0"
# Share/percent values are stored in percentage points (60 means 60%), so a
# literal-percent format is used; Excel's "%" format would multiply by 100.
PERCENT_POINTS_FORMAT = '0.00"%"'

_SKIP_DIRS = {"output", "temp", "processed", "logs"}


@dataclass
class FileOutcome:
    path: str
    name: str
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
    analysis: Any = None
    integration: Any = None
    document: Any = None
    role: str = ""
    role_label: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "path": self.path,
            "name": self.name,
            "sheets": self.sheets,
            "rows": self.rows,
            "columns": self.columns,
            "numeric_columns": self.numeric_columns,
            "metrics": self.metrics,
            "months": self.months,
            "periods": self.periods,
            "missing_ratio": self.missing_ratio,
            "issues": self.issues,
            "status": self.status,
            "error": self.error,
            "file_type": getattr(self.document, "kind", "") if self.document is not None else "xlsx",
            "role": self.role,
            "role_label": self.role_label,
        }


@dataclass
class FolderResult:
    folder: str
    request: str = ""
    output_path: str = ""
    files: list[FileOutcome] = field(default_factory=list)
    metrics: list[str] = field(default_factory=list)
    period: str = ""
    matching: Any = None
    component_set: Any = None
    duplicate_control: Any = None
    indicator_periods: Any = None
    accident_semantics: Any = None
    quality_gate: Any = None
    multi_source: Any = None
    # Deterministic ranking over comparable cross-source values; a request that
    # cannot be ranked keeps an explicit failure status here.
    ranking: Any = None
    evidence: Any = None
    reasoning: Any = None
    ai: dict[str, Any] = field(default_factory=dict)
    ai_requested: bool = False
    ai_required: bool = False
    input_unchanged: bool = True
    report: Any = None
    # Files found in an opted-in mixed folder that this application cannot read.
    unsupported: list[dict[str, str]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    status: str = "completed"

    def to_dict(self) -> dict[str, Any]:
        return {
            "folder": self.folder,
            "request": self.request,
            "output_path": self.output_path,
            "period": self.period,
            "metrics": list(self.metrics),
            "matching": (
                self.matching.to_dict()
                if hasattr(self.matching, "to_dict")
                else self.matching
            ),
            "component_set": (
                self.component_set.to_dict()
                if hasattr(self.component_set, "to_dict")
                else self.component_set
            ),
            "duplicate_control": (
                self.duplicate_control.to_dict()
                if hasattr(self.duplicate_control, "to_dict")
                else self.duplicate_control
            ),
            "indicator_periods": (
                self.indicator_periods.to_dict()
                if hasattr(self.indicator_periods, "to_dict")
                else self.indicator_periods
            ),
            "accident_semantics": (
                self.accident_semantics.to_dict()
                if hasattr(self.accident_semantics, "to_dict")
                else self.accident_semantics
            ),
            "quality_gate": (
                self.quality_gate.to_dict()
                if hasattr(self.quality_gate, "to_dict")
                else self.quality_gate
            ),
            "multi_source": (
                self.multi_source.to_dict()
                if hasattr(self.multi_source, "to_dict")
                else self.multi_source
            ),
            "ranking": (
                self.ranking.to_dict()
                if hasattr(self.ranking, "to_dict")
                else self.ranking
            ),
            "evidence": (
                self.evidence.to_dict()
                if hasattr(self.evidence, "to_dict")
                else self.evidence
            ),
            "reasoning": (
                self.reasoning.to_dict()
                if hasattr(self.reasoning, "to_dict")
                else self.reasoning
            ),
            "ai": dict(self.ai),
            "ai_requested": self.ai_requested,
            "ai_required": self.ai_required,
            "input_unchanged": self.input_unchanged,
            "report": (
                self.report.to_dict()
                if hasattr(self.report, "to_dict")
                else self.report
            ),
            "files": [item.to_dict() for item in self.files],
            "unsupported": [dict(item) for item in self.unsupported],
            "warnings": list(self.warnings),
            "status": self.status,
        }


class FolderWorkflow:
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

    # ------------------------------------------------------------------ #
    def run(
        self,
        folder: Path | str,
        *,
        request: str | None = None,
        model: str | None = None,
        use_ai: bool = True,
        require_ai: bool = False,
        output: Path | str | None = None,
        output_format: str | None = None,
        profile: str = "clean",
        selected: Sequence[Path | str] | None = None,
        sources: Sequence[Path | str] | None = None,
        documents: Sequence[Path | str] | None = None,
        include_documents: bool = False,
        template: Path | str | None = None,
        keep_template_figures: bool = False,
        report_date: date | None = None,
    ) -> FolderResult:
        source = Path(folder).expanduser().resolve()
        unsupported_paths: list[tuple[Path, str]] = []
        if sources is not None:
            files = [Path(item).expanduser().resolve() for item in sources]
            missing = [path for path in files if not path.is_file()]
            if missing:
                raise EngineError(
                    "فایل منبع پیدا نشد: " + "، ".join(str(path) for path in missing)
                )
            if not files:
                raise EngineError("هیچ فایل منبعی انتخاب نشد.")
            if not source.is_dir():
                source = Path(os.path.commonpath([str(path.parent) for path in files]))
        else:
            if not source.is_dir():
                raise EngineError(f"پوشه پیدا نشد: {source}")
            files = self.scan(source, include_documents=include_documents)
            unsupported_paths = self.scan_unsupported(
                source, include_documents=include_documents
            )
        if selected is not None:
            allowed = {Path(item).expanduser().resolve() for item in selected}
            files = [path for path in files if path.resolve() in allowed]
            unsupported_paths = [
                (path, reason)
                for path, reason in unsupported_paths
                if path.resolve() in allowed
            ]
        documents_paths = [Path(item).expanduser().resolve() for item in (documents or [])]
        seen_documents = {str(path).casefold() for path in documents_paths}
        # A selected source list may contain Word/PDF/PPTX alongside workbooks:
        # those are read as supporting/pattern documents, never as Excel data.
        for path in list(files):
            if path.suffix.lower() not in EXCEL_SUFFIXES:
                if str(path).casefold() not in seen_documents:
                    documents_paths.append(path)
                    seen_documents.add(str(path).casefold())
                files.remove(path)
        intent = resolve_output_intent(
            explicit_format=output_format,
            output_path=output,
            request_text=request,
            default=self._default_output_format(),
        )
        if template and intent.output_format is not OutputFormat.DOCX:
            raise ReportFormatError(
                "قالب Word فقط با خروجی Word (docx) پذیرفته می‌شود؛ "
                "قالب با قالب خروجی انتخاب‌شده هم‌خوان نیست."
            )
        # Preflight before any workbook is analyzed: resolve one target and
        # refuse a target that would overwrite a selected source or template.
        if intent.output_format is OutputFormat.DOCX:
            requested_output_path = normalize_path(self._docx_output(source, output))
            template_path = self._resolve_template(template)
        else:
            requested_output_path = normalize_path(
                ensure_xlsx_delivery(
                    output_path=output,
                    default_output_path=self._default_output(source),
                    explicit_format=output_format,
                    request_text=request,
                    context="گزارش پوشه",
                )
            )
            template_path = None
        protected = [*files, *documents_paths]
        if template_path is not None:
            protected.append(template_path)
        conflict = conflicting_source(requested_output_path, protected)
        if conflict is not None:
            raise EngineError(
                "مسیر خروجی با یکی از فایل‌های ورودی یکسان است؛ "
                f"خروجی در مسیر دیگری ذخیره شود: {conflict}"
            )
        result = FolderResult(folder=str(source), request=(request or "").strip())
        for path, reason in unsupported_paths:
            result.unsupported.append(
                {
                    "name": path.name,
                    "path": str(path),
                    "suffix": path.suffix.lower(),
                    "reason": reason,
                }
            )
            result.warnings.append(f"{path.name}: {reason}")
        ai_required = bool(require_ai or request_requires_ai(request))
        result.ai_requested = bool(use_ai)
        result.ai_required = ai_required
        source_hashes = {
            str(path): _sha256_file(path)
            for path in [*files, *documents_paths]
            if path.is_file()
        }
        if not files and not documents_paths:
            result.status = "no_files"
            result.warnings.append("در این پوشه فایل Excel یا سند قابل پردازش پیدا نشد.")
            return result

        workflows = ExcelIntelligenceWorkflow(
            self.settings, progress=self.progress, abort_event=self.abort_event
        )
        for path in files:
            if self.abort_event is not None and self.abort_event.is_set():
                break
            self.progress(f"تحلیل فایل: {path.name}")
            outcome = FileOutcome(path=str(path), name=path.name)
            try:
                analysis = workflows.analyze_only(path, request=request)
                outcome.analysis = analysis
                outcome.integration = getattr(analysis, "integration", None)
                outcome.sheets = len(analysis.meta.sheets)
                generic = getattr(analysis, "generic", None)
                if generic is not None:
                    outcome.rows = generic.row_count
                    outcome.columns = generic.column_count
                    outcome.numeric_columns = sum(
                        1
                        for column in generic.columns
                        if column.is_numeric
                        and not column.is_identifier
                        and not column.is_temporal_key
                    )
                    if generic.quality is not None:
                        outcome.missing_ratio = f"{generic.quality.missing_ratio:.1%}"
                if outcome.integration is not None:
                    outcome.metrics = len(outcome.integration.series)
                    outcome.months = "، ".join(outcome.integration.months)
                    outcome.periods = "، ".join(outcome.integration.periods)
                outcome.issues = sum(
                    1
                    for item in analysis.anomalies
                    if item.severity.value in {"critical", "warning"}
                )
                outcome.status = "تحلیل شد"
            except Exception as exc:  # noqa: BLE001 - one bad file must not stop the folder; boundary: data-processing
                outcome.status = "خطا"
                outcome.error = f"{type(exc).__name__}: {exc}"
                result.warnings.append(f"{path.name}: {outcome.error}")
                LOGGER.warning("folder file failed: %s (%s)", path, exc)
            result.files.append(outcome)

        if documents_paths:
            reader = DocumentReader(self.settings)
            for path in documents_paths:
                if self.abort_event is not None and self.abort_event.is_set():
                    break
                self.progress(f"خواندن سند: {path.name}")
                outcome = FileOutcome(path=str(path), name=path.name)
                try:
                    document = reader.read(path)
                    outcome.document = document
                    outcome.sheets = 1 if document.kind in {"pdf", "image"} else max(document.page_count, document.slide_count, 1)
                    outcome.rows = document.extracted_rows
                    outcome.columns = max((len(table.headers) for table in document.tables), default=0)
                    outcome.status = "خوانده شد"
                except Exception as exc:  # noqa: BLE001; boundary: data-processing
                    outcome.status = "خطا"
                    outcome.error = f"{type(exc).__name__}: {exc}"
                    result.warnings.append(f"{path.name}: {outcome.error}")
                    LOGGER.warning("folder document failed: %s (%s)", path, exc)
                result.files.append(outcome)

        usable = [item for item in result.files if item.integration is not None]
        merged = self._merge(usable)
        result.metrics = merged.metric_names if merged is not None else []
        result.period = merged.main_period() if merged is not None else ""
        result.matching = match_across_sources(
            self.settings,
            [
                (item.name, item.analysis)
                for item in result.files
                if item.analysis is not None
            ],
        )
        result.component_set = combine_component_sets(
            item.analysis.component_set
            for item in result.files
            if item.analysis is not None
        )
        for warning in result.component_set.warnings:
            if warning not in result.warnings:
                result.warnings.append(warning)
        result.duplicate_control = DuplicateControlAnalyzer(self.settings).analyze_sources(
            [
                (item.name, item.analysis)
                for item in result.files
                if item.analysis is not None
            ],
            matching=result.matching,
        )
        result.indicator_periods = combine_indicator_periods(
            build_indicator_periods(item.analysis, source=item.name)
            for item in result.files
            if item.analysis is not None
        )
        result.accident_semantics = combine_accident_semantics(
            build_accident_semantics(item.analysis, source=item.name)
            for item in result.files
            if item.analysis is not None
        )
        analyzed = [
            (item.name, item.analysis)
            for item in result.files
            if item.analysis is not None
        ]
        result.multi_source = analyze_multi_source(
            analyzed,
            settings=self.settings,
            documents=[
                item.document for item in result.files if item.document is not None
            ],
            matching=result.matching,
            duplicate_control=result.duplicate_control,
            indicator_periods=result.indicator_periods,
            accident_semantics=result.accident_semantics,
        )
        role_by_name = {
            role.source: role for role in getattr(result.multi_source, "roles", []) or []
        }
        for item in result.files:
            role = role_by_name.get(item.name)
            if role is not None:
                item.role = role.role
                item.role_label = role.label_fa
        primary_outcome = max(
            (item for item in result.files if item.analysis is not None),
            key=lambda item: (item.metrics, item.rows),
            default=None,
        )
        if primary_outcome is not None:
            primary_outcome.analysis.multi_source = result.multi_source
        request_intent = next(
            (
                item.analysis.request_intent
                for item in result.files
                if item.analysis is not None
                and getattr(item.analysis, "request_intent", None) is not None
            ),
            None,
        )
        result.ranking = build_rankings(
            request_intent, multi_source=result.multi_source
        )

        # The AI switch must really control model execution.  With ``use_ai``
        # false no model is called; evidence and reasoning stay deterministic.
        ai = None
        builder = EvidenceBuilder()
        builder.from_multi_source(result.multi_source, source_name=source.name)
        if primary_outcome is not None:
            builder.from_analysis(primary_outcome.analysis)
        if use_ai and primary_outcome is not None:
            self.progress("تحلیل مدل برای مجموعه منابع")
            ai = AIAnalyzer(self.settings).analyze(
                primary_outcome.analysis,
                model=model,
                question=request or "",
                use_ai=True,
                cancel_event=self.abort_event,
                progress=self.progress,
            )
            result.ai = ai.to_dict()
            if ai.error:
                result.warnings.append(f"تحلیل مدل انجام نشد: {ai.error}")
            if ai.response is not None:
                builder.add_narrative(
                    ai.response,
                    request_id=str(
                        next(
                            (
                                item.get("request_id") or item.get("conversation_id")
                                for item in ai.telemetry
                                if isinstance(item, dict)
                                and (item.get("request_id") or item.get("conversation_id"))
                            ),
                            "",
                        )
                    ),
                    allowed_numbers=allowed_numbers(primary_outcome.analysis),
                    source_ids=[
                        item.source_id for item in builder.package.sources[:12]
                    ],
                )
        elif not use_ai:
            result.warnings.append(
                "تحلیل مدل خاموش است؛ خروجی فقط بر پایه محاسبات و قواعد Python است."
            )
        elif primary_outcome is None:
            result.warnings.append(
                "تحلیل مدل اجرا نشد: هیچ فایل Excel با جدول قابل تحلیل در منابع نبود؛ "
                "اسناد بدون جدول عددی منبع آمار نیستند."
            )
        result.evidence = builder.finalize()
        result.reasoning = ReasoningPipeline(self.settings).build(
            analysis=primary_outcome.analysis if primary_outcome is not None else None,
            evidence=result.evidence,
            multi_source=result.multi_source,
            ai_outcome=ai,
            request=request or "",
        )
        if result.reasoning.causal_request:
            result.warnings.append(result.reasoning.causal_answer)

        # Pre-production gate: stages 1-13 over every analyzed file.  A blocked
        # gate stops the run before any report is written.
        input_unchanged = all(
            _unchanged(Path(path), digest) for path, digest in source_hashes.items()
        )
        result.input_unchanged = input_unchanged
        if not input_unchanged:
            result.warnings.append(
                "فایل منبع پس از شروع پردازش تغییر کرده است؛ گزارش نهایی معتبر نیست."
            )
        pre_gate = QualityGate().evaluate_folder(
            result,
            ai=ai,
            ai_requested=use_ai,
            ai_required=ai_required,
            request=request or "",
            source_integrity=input_unchanged,
        )
        result.quality_gate = pre_gate
        if pre_gate.blocked:
            result.status = RunStatus.BLOCKED.value
            result.warnings.append(
                "دروازه پیش‌تولید پوشه مسدود است؛ گزارش معتبر تولید نشد. مراحل مسدودکننده: "
                + "، ".join(item.stage.label_fa for item in pre_gate.blocking_failures)
            )
            return result

        specification = None
        generation = None
        if intent.output_format is OutputFormat.DOCX:
            staging_output_path = publication_staging_path(requested_output_path)
            specification = ReportSpecification(
                output_format=OutputFormat.DOCX,
                output_path=staging_output_path,
                profile=profile,
                template_path=template_path,
                preserve_template_figures=keep_template_figures,
                request=request or "",
                evidence=intent.evidence,
                generated_at=report_date,
            )
            specification.validate()
            content = build_folder_content(
                result,
                request=request or "",
                generated_at=report_date or datetime.now(),
            )
            content.ensure_valid()
            generation = ReportGenerator(self.settings).generate(
                specification, content=content
            )
            result.report = generation
            result.output_path = str(generation.output_path)
        else:
            staging_output_path = publication_staging_path(requested_output_path)
            if profile == "analytical":
                specification = ReportSpecification(
                    output_format=OutputFormat.XLSX,
                    output_path=staging_output_path,
                    profile=profile,
                    request=request or "",
                    evidence=intent.evidence,
                    generated_at=report_date,
                )
                specification.validate()
                content = build_folder_content(
                    result,
                    request=request or "",
                    generated_at=report_date or datetime.now(),
                )
                content.ensure_valid()
                xlsx = XlsxReportWriter(
                    font_family=self.settings.docx_font or None,
                    fallback_font=self.settings.docx_fallback_font or None,
                ).build(content, specification.output_path)
                generation = ReportGenerationResult(
                    output_path=xlsx.output_path,
                    output_format=OutputFormat.XLSX,
                    writer="XlsxReportWriter",
                    warnings=list(xlsx.warnings),
                    content_validated=True,
                    evidence=intent.evidence,
                    mode="analytical",
                    sections_written=xlsx.sheets_written,
                    tables_written=len(content.tables),
                    charts_written=xlsx.charts_written,
                    font=xlsx.font,
                )
                result.report = generation
                result.output_path = str(generation.output_path)
            else:
                writer = FolderReportWriter(self.settings)
                result.output_path = str(
                    writer.build_folder(result, merged, staging_output_path)
                )
        # The classic clean/audit workbook has no ReportGenerator contract.  A
        # minimal specification and generation summary still let the final gate
        # check the real suffix and reopen the real XLSX package.
        if specification is None:
            specification = ReportSpecification(
                output_format=OutputFormat.XLSX,
                output_path=Path(result.output_path),
                profile=profile,
                request=request or "",
                evidence=intent.evidence,
                generated_at=report_date,
            )
        if generation is None:
            generation = ReportGenerationResult(
                output_path=Path(result.output_path),
                output_format=OutputFormat.XLSX,
                writer="",
            )
        quality_gate = QualityGate().evaluate_folder(
            result,
            specification=specification,
            generation=generation,
            ai=ai,
            ai_requested=use_ai,
            ai_required=ai_required,
            request=request or "",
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
            partial=bool(failed_files),
        )
        quality_gate.run_status = status.value
        result.status = status.value
        if quality_gate.blocked:
            result.warnings.append(
                "دروازه کیفیت: گزارش پوشه معتبر نیست؛ مراحل مسدودکننده: "
                + "، ".join(item.stage.label_fa for item in quality_gate.blocking_failures)
            )
        elif status is RunStatus.COMPLETED_WITH_WARNINGS:
            result.warnings.append(
                "دروازه کیفیت پوشه هشدار دارد؛ موفقیت کامل گزارش نمی‌شود."
            )
        elif status is RunStatus.PARTIALLY_COMPLETED:
            result.warnings.append(
                "اجرای پوشه جزئی است؛ گزارش معتبر کامل نیست."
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
                "گزارش پوشه منتشر نشد؛ وضعیت اجرا نامعتبر است و هیچ سند نهایی تحویل داده نشد."
            )
        else:
            result.output_path = str(publication.published_path)
            generation.output_path = Path(publication.published_path)
            generation.published = True
            generation.marked_incomplete = publication.marked_incomplete
            generation.publication_note = publication.note
            if publication.marked_incomplete:
                result.warnings.append(publication.note)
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
        return result

    # ------------------------------------------------------------------ #
    def scan(
        self,
        folder: Path,
        *,
        recursive: bool = True,
        include_documents: bool = False,
    ) -> list[Path]:
        allowed = set(EXCEL_SUFFIXES)
        if include_documents:
            allowed |= SUPPORTED_DOCUMENT_SUFFIXES
        found: list[Path] = []
        for path in self._iter_files(folder, recursive=recursive):
            suffix = path.suffix.lower()
            if suffix not in allowed:
                continue
            if suffix in EXCEL_SUFFIXES and not self._is_workbook(path):
                continue
            found.append(path)
        return sorted(found, key=lambda item: str(item).casefold())

    def scan_unsupported(
        self,
        folder: Path,
        *,
        recursive: bool = True,
        include_documents: bool = False,
    ) -> list[tuple[Path, str]]:
        """List files a run cannot read, with the reason.

        A corrupt ``.xlsx`` is always reported: silently dropping it would turn
        an unreadable workbook into "no files found". Other formats are listed
        only when the run also accepts documents.
        """

        found: list[tuple[Path, str]] = []
        for path in self._iter_files(folder, recursive=recursive):
            suffix = path.suffix.lower()
            if suffix in EXCEL_SUFFIXES:
                if not self._is_workbook(path):
                    found.append((path, "فایل Excel معتبر یا قابل خواندن نیست."))
                continue
            if not include_documents:
                continue
            if suffix in {".xls", ".doc", ".ppt"}:
                found.append(
                    (path, "قالب قدیمی است؛ ابتدا به xlsx، docx یا pptx تبدیل شود.")
                )
            elif suffix not in SUPPORTED_DOCUMENT_SUFFIXES:
                found.append((path, f"قالب «{suffix or 'بدون پسوند'}» پشتیبانی نمی‌شود."))
        return sorted(found, key=lambda item: str(item[0]).casefold())

    @staticmethod
    def _iter_files(folder: Path, *, recursive: bool = True):
        root = Path(folder).resolve()
        iterator = root.rglob("*") if recursive else root.iterdir()
        for path in iterator:
            try:
                if path.is_symlink() or not path.is_file():
                    continue
                relative = path.relative_to(root)
                if any(part.lower() in _SKIP_DIRS for part in relative.parts[:-1]):
                    continue
                if path.name.startswith(("~$", ".")):
                    continue
            except (OSError, ValueError):
                continue
            yield path

    @staticmethod
    def _is_workbook(path: Path) -> bool:
        try:
            with zipfile.ZipFile(path) as archive:
                return "xl/workbook.xml" in archive.namelist()
        except (zipfile.BadZipFile, OSError):
            return False

    def _default_output_format(self) -> OutputFormat:
        return OutputFormat.from_token(self.settings.report_format) or OutputFormat.XLSX

    def _default_output(self, folder: Path) -> Path:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        target = self.settings.output_dir / f"{folder.name}_Folder_Analysis_{stamp}.xlsx"
        return target

    def _docx_output(self, folder: Path, output: Path | str | None) -> Path:
        if output is not None:
            return Path(output).expanduser().resolve()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return (
            self.settings.output_dir
            / f"{folder.name}_MultiSource_{stamp}.docx"
        ).resolve()

    def _resolve_template(self, value: Path | str | None) -> Path | None:
        candidate = value or self.settings.docx_template or None
        if candidate in (None, ""):
            return None
        path = Path(candidate).expanduser()
        if not path.is_absolute():
            path = (self.settings.project_root / path).resolve()
        return path

    @staticmethod
    def _merge(outcomes: list[FileOutcome]) -> PeriodIntegration | None:
        """Rename the source of every cell to ``file::sheet`` before merging."""

        from local_office_ai.excel.period_integration import (
            JALALI_MONTHS,
            MetricSeries,
            PeriodIntegration,
            PeriodTotal,
            _ordered_periods,
        )

        if not outcomes:
            return None
        merged = PeriodIntegration(source_kind="folder")
        buckets: dict[str, MetricSeries] = {}
        months: set[str] = set()
        periods: set[str] = set()
        month_owner: dict[str, str] = {}
        duplicates: list[str] = []
        for outcome in outcomes:
            integration = outcome.integration
            if integration is None:
                continue
            prefix = outcome.name
            for bucket in integration.series:
                target = buckets.setdefault(bucket.metric, MetricSeries(metric=bucket.metric))
                for cell in bucket.cells:
                    target.cells.append(
                        PeriodTotal(
                            metric=cell.metric,
                            period=cell.period,
                            month=cell.month,
                            month_index=cell.month_index,
                            source=f"{prefix}::{cell.source}",
                            total=cell.total,
                            observations=cell.observations,
                            complete=cell.complete,
                            total_address=cell.total_address,
                            declared_total=cell.declared_total,
                            verification=cell.verification,
                            note=cell.note,
                        )
                    )
                months.update(bucket.months())
                periods.update(bucket.periods())
            for month in integration.months:
                owner = month_owner.get(month)
                if owner is not None:
                    duplicates.append(f"{month} در «{owner}» و «{prefix}»")
                else:
                    month_owner[month] = prefix
            merged.excluded_sources.extend(
                f"{prefix}::{name}" for name in integration.excluded_sources
            )
            merged.verified_cells += integration.verified_cells
            merged.mismatched_cells += integration.mismatched_cells
            for warning in integration.warnings:
                if warning not in merged.warnings:
                    merged.warnings.append(warning)
        if duplicates:
            merged.warnings.append(
                "ماه تکراری بین فایل‌ها پیدا شد و در ماتریس ماهانه با هم جمع نشد: "
                + "؛ ".join(duplicates[:10])
            )
        merged.series = list(buckets.values())
        merged.months = [name for name in JALALI_MONTHS if name in months]
        merged.periods = _ordered_periods(periods)
        merged.sources = [outcome.name for outcome in outcomes]
        return merged if merged.series else None


class FolderReportWriter(ExcelReportWriter):
    """Folder-level delivery: one clean workbook for many files."""

    # ------------------------------------------------------------------ #
    def build_folder(
        self,
        result: FolderResult,
        merged: PeriodIntegration | None,
        output_path: Path,
    ) -> Path:
        workbook = Workbook()
        workbook.remove(workbook.active)
        gate = getattr(result, "quality_gate", None)
        validity = getattr(gate, "validity", None) if gate is not None else None
        diagnostic = validity is not None and not validity.usable_dataset
        if diagnostic:
            self._non_analytical_banner(workbook, validity)
        self._folder_summary(workbook, result, merged)
        self._file_list(workbook, result)
        if merged is not None:
            self._file_comparison(workbook, result, merged)
        self._cross_source_matching(workbook, result)
        self._component_set(workbook, result)
        self._duplicate_control(workbook, result)
        self._multi_source_intelligence(workbook, result)
        self._folder_issues(workbook, result)
        if diagnostic:
            workbook.properties.title = (
                "Local Office AI - گزارش تشخیصی غیرتحلیلی پوشه (غیرقابل انتشار)"
            )
        else:
            workbook.properties.title = "Local Office AI - تحلیل پوشه"
        workbook.properties.creator = "Local Office AI Engine"
        workbook.calculation.fullCalcOnLoad = True

        output = ensure_extension_matches(Path(output_path), OutputFormat.XLSX)
        output.parent.mkdir(parents=True, exist_ok=True)
        temp = output.with_suffix(".tmp.xlsx")
        try:
            workbook.save(temp)
            self._verify(temp)
            os.replace(temp, output)
        except Exception:  # noqa: BLE001 - boundary: cleanup
            if temp.exists():
                temp.unlink(missing_ok=True)
            raise
        return output

    # ------------------------------------------------------------------ #
    def _folder_summary(
        self,
        wb: Workbook,
        result: FolderResult,
        merged: PeriodIntegration | None = None,
    ) -> None:
        ws = wb.create_sheet("خلاصه پوشه")
        self._rtl(ws)
        self._title(ws, "خلاصه تحلیل پوشه", 4)
        row = 3
        self._header(ws, row, ["موضوع", "مقدار"])
        row += 1
        analyzed = sum(1 for item in result.files if item.analysis is not None)
        documents = sum(
            1
            for item in result.files
            if item.document is not None and item.status == "خوانده شد"
        )
        failed = len(result.files) - analyzed - documents
        unsupported = len(result.unsupported)
        info = [
            ("پوشه", result.folder),
            ("تعداد فایل", len(result.files)),
            ("فایل‌های Excel تحلیل‌شده", analyzed),
            ("اسناد پشتیبان/الگو خوانده‌شده (بدون جمع عددی)", documents),
            ("فایل‌های ناموفق", failed),
            ("فایل‌های پشتیبانی‌نشده", unsupported),
            ("شاخص‌های عددی شناسایی‌شده", len(_numeric_indicator_names(result))),
            ("تطبیق معنایی بین منابع", self._matching_summary(result)),
            ("دوره تحلیل", result.period or "—"),
            ("وضعیت", "کامل" if failed == 0 and unsupported == 0 else "با هشدار"),
            ("درخواست کاربر", result.request or "—"),
            ("تفسیر درخواست", self._request_reading(result) or "—"),
            ("پاسخ درخواست", self._folder_answer(result, merged) or "—"),
            ("وضعیت تحلیل هوش مصنوعی", self._ai_status(result)),
            ("حالت اجرای مدل", self._ai_mode(result)),
            ("سری‌های دوره‌ای (ماهانه)", _period_series_count(result, merged)),
            ("مقایسه‌های شاخص", _indicator_comparison_count(result)),
            ("تعارض منابع", _source_conflict_count(result)),
            ("ستون‌های دارای آمار توصیفی", _descriptive_statistic_columns(result)),
            ("شاخص‌های مشترک سری ماهانه", len(result.metrics)),
        ]
        for label, value in info:
            self._value_cell(ws, row, 1, label)
            self._value_cell(ws, row, 2, value)
            row += 1
        self._body(ws, 4, row - 1, 1, 2)
        ranking = getattr(result, "ranking", None)
        ranking_results = [
            item for item in getattr(ranking, "results", []) or [] if item.ok
        ]
        for item in ranking_results[:5]:
            row += 2
            self._section(ws, row, f"رتبه‌بندی {item.dimension_label} | {item.metric}", 7)
            row += 1
            self._header(
                ws,
                row,
                ["رتبه", "برچسب", "مقدار", "دوره", "واحد", "منبع", "توضیح"],
            )
            header_row = row
            row += 1
            for entry in item.entries[:25]:
                self._value_cell(ws, row, 1, entry.rank)
                self._value_cell(ws, row, 2, entry.label)
                value_cell = ws.cell(row, 3, to_excel_number(entry.value))
                value_cell.number_format = COUNT_FORMAT
                self._value_cell(ws, row, 4, entry.period or item.period or "—")
                self._value_cell(ws, row, 5, entry.unit or item.unit or "—")
                self._value_cell(ws, row, 6, entry.source or "—")
                self._value_cell(
                    ws,
                    row,
                    7,
                    "رتبه برابر با مقدار مساوی" if entry.tied else item.basis,
                )
                row += 1
            self._body(ws, header_row + 1, max(header_row + 1, row - 1), 1, 7)
            for index in range(header_row + 1, row):
                ws.row_dimensions[index].height = 30
        if result.warnings:
            row += 2
            self._section(ws, row, "هشدارها", 4)
            for warning in result.warnings[:20]:
                row += 1
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
                ws.cell(row, 1, "• " + warning).alignment = Alignment(horizontal="right", wrap_text=True)
        self._widths(ws, {"A": 34, "B": 90, "C": 24, "D": 24})
        self._print_setup(ws)

    @staticmethod
    def _ai_status(result: FolderResult) -> str:
        ai = getattr(result, "ai", {}) or {}
        label = ai.get("status_label") or ai.get("status")
        if label:
            return str(label)
        gate = getattr(result, "quality_gate", None)
        for stage in getattr(gate, "stages", []) or []:
            if getattr(getattr(stage, "stage", None), "value", "") == "ai_participation":
                evidence = getattr(stage, "evidence", {}) or {}
                resolved = str(evidence.get("ai_status") or "")
                if resolved in {"AI_NOT_REQUESTED", "AI_OFFLINE_ONLY"}:
                    return "درخواست نشد — خروجی قاعده‌محور و آفلاین"
                return str(
                    evidence.get("ai_status_label")
                    or evidence.get("ai_status")
                    or stage.summary
                )
        if not getattr(result, "ai_requested", False):
            return "درخواست نشد — خروجی قاعده‌محور و آفلاین"
        return "در دسترس نبود"

    @staticmethod
    def _ai_mode(result: FolderResult) -> str:
        ai = getattr(result, "ai", {}) or {}
        mode = str(ai.get("mode") or "")
        if mode == "model":
            return "مدل محلی Qwen"
        if getattr(result, "ai_requested", False):
            return "آفلاین / قاعده‌محور (مدل پاسخ نداد)"
        return "قاعده‌محور Python (مدل درخواست نشد)"

    @staticmethod
    def _matching_summary(result: FolderResult) -> str:
        report = result.matching
        if report is None:
            return "—"
        counts = report.counts()
        return (
            f"فیلد {counts.get('fields', 0)} — تطبیق قطعی {counts.get('matched', 0)} — "
            f"احتمالی {counts.get('probable', 0)} — مبهم {counts.get('ambiguous', 0)} — "
            f"رد‌شده {counts.get('rejected', 0)}"
        )

    @staticmethod
    def _request_reading(result: FolderResult) -> str:
        for item in result.files:
            intent = getattr(getattr(item, "analysis", None), "request_intent", None)
            if intent is None:
                continue
            parts = []
            labels = getattr(intent, "scope_labels", None) or []
            if labels:
                parts.append("نوع تحلیل: " + "، ".join(labels))
            metrics = list(getattr(intent, "matched_metrics", None) or [])
            if not metrics:
                metrics = list(getattr(intent, "requested_metrics", None) or [])
            parts.append("شاخص‌ها: " + ("، ".join(metrics[:6]) if metrics else "همه شاخص‌های عددی"))
            years = list(getattr(intent, "years", None) or [])
            if years:
                parts.append("سال‌ها: " + "، ".join(years))
            return "؛ ".join(parts) + "."
        return ""

    @staticmethod
    def _folder_answer(result: FolderResult, merged: PeriodIntegration | None) -> str:
        if merged is None:
            return ""
        usable = [item for item in result.files if item.integration is not None]
        if len(usable) < 2:
            return ""
        period = merged.main_period()
        for series in merged.series:
            totals: dict[str, Decimal] = {}
            for cell in series.cells:
                if cell.period != period or cell.total is None or not cell.complete:
                    continue
                name = cell.source.split("::", 1)[0]
                totals[name] = (totals.get(name) or Decimal(0)) + cell.total
            if len(totals) < 2:
                continue
            top = max(totals, key=lambda key: totals[key])
            low = min(totals, key=lambda key: totals[key])
            report = result.duplicate_control
            status = (
                report.cross_source_status(series.metric, totals)
                if report is not None and len(totals) > 1
                else None
            )
            if len(totals) > 1 and status is not AggregationStatus.ALLOWED:
                return (
                    f"شاخص «{series.metric}» در دوره {period}: فایل «{top}» با {totals[top]:,.0f} "
                    f"بیشترین و فایل «{low}» با {totals[low]:,.0f} کمترین مقدار را دارد؛ "
                    "جمع بین فایل‌ها به دلیل احتمال شمارش دوباره ارائه نشد."
                )
            total = sum(totals.values(), Decimal(0))
            if not total:
                continue
            share = totals[top] / total * 100
            return (
                f"شاخص «{series.metric}» در دوره {period}: فایل «{top}» با {totals[top]:,.0f} "
                f"بیشترین و فایل «{low}» با {totals[low]:,.0f} کمترین مقدار را دارد؛ "
                f"سهم فایل بزرگ {share:.2f}٪ از جمع پوشه ({total:,.0f})."
            )
        return ""

    def _multi_source_intelligence(self, wb: Workbook, result: FolderResult) -> None:
        report = getattr(result, "multi_source", None)
        evidence = getattr(result, "evidence", None)
        reasoning = getattr(result, "reasoning", None)
        if report is None and evidence is None and reasoning is None:
            return
        ws = wb.create_sheet("هوشمندی چندمنبعی")
        self._rtl(ws)
        self._title(ws, "هوشمندی چندمنبعی — دامنه، تطبیق، تعارض و استدلال", 8)
        row = 3
        self._header(ws, row, ["موضوع", "مقدار"])
        row += 1
        info = [
            ("وضعیت موتور چندمنبعی", getattr(report, "status", "") if report is not None else "—"),
            ("تعداد منبع", len(getattr(report, "sources", []) or []) if report is not None else 0),
            ("تعداد تطبیق", len(getattr(report, "matches", []) or []) if report is not None else 0),
            ("تعارض منابع", len(getattr(report, "conflicts", []) or []) if report is not None else 0),
            ("شکاف پوشش", len(getattr(report, "coverage_gaps", []) or []) if report is not None else 0),
            ("تعداد ادعا", len(getattr(evidence, "claims", []) or []) if evidence is not None else 0),
            ("وضعیت شواهد", getattr(evidence, "status", "") if evidence is not None else "—"),
            (
                "تعداد پیشنهاد مدیریتی",
                len(getattr(reasoning, "recommendations", []) or []) if reasoning is not None else 0,
            ),
        ]
        for label, value in info:
            self._value_cell(ws, row, 1, label)
            self._value_cell(ws, row, 2, value)
            row += 1
        self._body(ws, 4, row - 1, 1, 2)

        if report is not None and getattr(report, "sources", None):
            row += 2
            self._section(ws, row, "منابع و دامنه", 8)
            row += 1
            self._header(
                ws,
                row,
                ["منبع", "مسیر", "نوع فایل", "دامنه", "نقش", "شاخص", "دوره‌ها", "الگو"],
            )
            row += 1
            roles = {getattr(item, "source", ""): getattr(item, "label_fa", "") for item in getattr(report, "roles", []) or []}
            for source in report.sources:
                self._value_cell(ws, row, 1, getattr(source, "name", ""))
                self._value_cell(ws, row, 2, getattr(source, "path", "") or "—")
                self._value_cell(ws, row, 3, getattr(source, "file_type", "") or "—")
                self._value_cell(ws, row, 4, getattr(source, "domain_label", ""))
                self._value_cell(ws, row, 5, roles.get(getattr(source, "name", ""), ""))
                self._value_cell(ws, row, 6, len(getattr(source, "metrics", []) or []))
                self._value_cell(ws, row, 7, "، ".join(getattr(source, "periods", []) or []) or "—")
                self._value_cell(ws, row, 8, "بله" if getattr(source, "is_report_pattern", False) else "خیر")
                row += 1
            self._body(ws, row - len(report.sources), row - 1, 1, 8)

        if report is not None and getattr(report, "conflicts", None):
            row += 2
            self._section(ws, row, "تعارض‌های منابع", 8)
            row += 1
            self._header(ws, row, ["نوع", "منابع", "توضیح", "آدرس سلول", "تأیید انسانی"])
            row += 1
            conflict_kinds = {
                "value_conflict": "تعارض مقدار",
                "unit_conflict": "تعارض واحد",
                "metadata_conflict": "تعارض فراداده",
                "period_coverage_difference": "اختلاف پوشش دوره",
                "non_comparable": "غیرقابل مقایسه",
            }
            for conflict in report.conflicts:
                self._value_cell(
                    ws,
                    row,
                    1,
                    conflict_kinds.get(
                        getattr(conflict, "kind", ""), getattr(conflict, "kind", "")
                    ),
                )
                self._value_cell(ws, row, 2, "، ".join(getattr(conflict, "sources", []) or []))
                self._value_cell(ws, row, 3, getattr(conflict, "detail", ""))
                self._value_cell(
                    ws,
                    row,
                    4,
                    "، ".join(getattr(conflict, "addresses", []) or []) or "—",
                )
                self._value_cell(ws, row, 5, "بله" if getattr(conflict, "review_required", True) else "خیر")
                row += 1
            self._body(ws, row - len(report.conflicts), row - 1, 1, 5)

        if report is not None and getattr(report, "comparisons", None):
            row += 2
            self._section(ws, row, "مقایسه شاخص‌ها بین دوره‌ها و منابع", 16)
            row += 1
            self._header(
                ws,
                row,
                [
                    "نوع",
                    "شاخص",
                    "منبع اول",
                    "منبع دوم",
                    "دوره اول",
                    "دوره دوم",
                    "مقدار اول",
                    "مقدار دوم",
                    "اختلاف",
                    "درصد تغییر",
                    "رابطه دوره",
                    "قابل مقایسه",
                    "دلیل مقایسه",
                    "آدرس اول",
                    "آدرس دوم",
                    "وضعیت",
                ],
            )
            row += 1

            def cell_address(item: Any, side: str) -> str:
                sheet = str(getattr(item, f"sheet_{side}", "") or "")
                address = str(getattr(item, f"address_{side}", "") or "")
                if sheet and address:
                    return f"{sheet}!{address}"
                return address or "—"

            for item in report.comparisons:
                self._value_cell(ws, row, 1, getattr(item, "kind", ""))
                self._value_cell(ws, row, 2, getattr(item, "indicator", ""))
                self._value_cell(ws, row, 3, getattr(item, "source_a", ""))
                self._value_cell(ws, row, 4, getattr(item, "source_b", ""))
                self._value_cell(ws, row, 5, getattr(item, "period_a", ""))
                self._value_cell(ws, row, 6, getattr(item, "period_b", ""))
                self._value_cell(ws, row, 7, getattr(item, "value_a", None))
                self._value_cell(ws, row, 8, getattr(item, "value_b", None))
                self._value_cell(ws, row, 9, getattr(item, "difference", None))
                self._value_cell(ws, row, 10, getattr(item, "percent", None))
                self._value_cell(
                    ws,
                    row,
                    11,
                    TEMPORAL_FA.get(
                        getattr(item, "period_relation", ""),
                        getattr(item, "period_relation", "") or "—",
                    ),
                )
                self._value_cell(ws, row, 12, "بله" if getattr(item, "comparable", False) else "خیر")
                self._value_cell(
                    ws,
                    row,
                    13,
                    "؛ ".join(getattr(item, "reasons", []) or [])
                    or getattr(item, "note", "")
                    or "—",
                )
                self._value_cell(ws, row, 14, cell_address(item, "a"))
                self._value_cell(ws, row, 15, cell_address(item, "b"))
                self._value_cell(ws, row, 16, getattr(item, "status", ""))
                row += 1
            self._body(ws, row - len(report.comparisons), row - 1, 1, 16)

        if report is not None and getattr(report, "matches", None):
            row += 2
            self._section(ws, row, "تطبیق معنایی ستون‌ها بین منابع", 10)
            row += 1
            self._header(
                ws,
                row,
                ["وضعیت", "منبع اول", "ستون اول", "منبع دوم", "ستون دوم", "قابل مقایسه", "دلیل"],
            )
            row += 1
            for item in report.matches:
                self._value_cell(ws, row, 1, getattr(item, "decision", ""))
                self._value_cell(ws, row, 2, getattr(item, "source_a", ""))
                self._value_cell(ws, row, 3, getattr(item, "field_a", ""))
                self._value_cell(ws, row, 4, getattr(item, "source_b", ""))
                self._value_cell(ws, row, 5, getattr(item, "field_b", ""))
                self._value_cell(ws, row, 6, "بله" if getattr(item, "comparable", False) else "خیر")
                self._value_cell(ws, row, 7, "؛ ".join(getattr(item, "reasons", []) or []))
                row += 1
            self._body(ws, row - len(report.matches), row - 1, 1, 7)

        if report is not None and getattr(report, "coverage_gaps", None):
            row += 2
            self._section(ws, row, "شکاف پوشش شاخص‌ها", 10)
            row += 1
            self._header(ws, row, ["منبع فاقد شاخص", "شاخص غایب", "منابعی که شاخص را دارند", "توضیح"])
            row += 1
            for item in report.coverage_gaps:
                self._value_cell(ws, row, 1, getattr(item, "source", ""))
                self._value_cell(ws, row, 2, getattr(item, "indicator", ""))
                self._value_cell(ws, row, 3, "، ".join(getattr(item, "other_sources", []) or []))
                self._value_cell(ws, row, 4, getattr(item, "detail", ""))
                row += 1
            self._body(ws, row - len(report.coverage_gaps), row - 1, 1, 4)

        if report is not None and getattr(report, "duplicates", None):
            row += 2
            self._section(ws, row, "تکرار و روابط تجمیع", 10)
            row += 1
            self._header(ws, row, ["نوع", "منابع", "توضیح", "تجمیع مجاز"])
            row += 1
            for item in report.duplicates:
                self._value_cell(ws, row, 1, getattr(item, "kind", ""))
                self._value_cell(ws, row, 2, "، ".join(getattr(item, "sources", []) or []))
                self._value_cell(ws, row, 3, getattr(item, "detail", ""))
                self._value_cell(ws, row, 4, "بله" if getattr(item, "safe_to_aggregate", False) else "خیر")
                row += 1
            self._body(ws, row - len(report.duplicates), row - 1, 1, 4)

        if report is not None and getattr(report, "geography", None):
            row += 2
            self._section(ws, row, "تفاوت محدوده جغرافیایی", 10)
            row += 1
            self._header(ws, row, ["بعد", "منبع اول", "منبع دوم", "مشترک", "فقط اول", "فقط دوم"])
            row += 1
            for item in report.geography:
                self._value_cell(ws, row, 1, getattr(item, "dimension", ""))
                self._value_cell(ws, row, 2, getattr(item, "source_a", ""))
                self._value_cell(ws, row, 3, getattr(item, "source_b", ""))
                self._value_cell(ws, row, 4, "، ".join(getattr(item, "common", []) or []) or "—")
                self._value_cell(ws, row, 5, "، ".join(getattr(item, "only_a", []) or []) or "—")
                self._value_cell(ws, row, 6, "، ".join(getattr(item, "only_b", []) or []) or "—")
                row += 1
            self._body(ws, row - len(report.geography), row - 1, 1, 6)

        if reasoning is not None and getattr(reasoning, "qwen_roles", None):
            row += 2
            self._section(ws, row, "نقش Qwen و میزان استفاده از پاسخ", 10)
            row += 1
            self._header(ws, row, ["نقش", "برچسب", "درخواست", "استفاده", "وضعیت", "شناسه درخواست", "سهم"])
            row += 1
            for role in reasoning.qwen_roles:
                self._value_cell(ws, row, 1, getattr(role, "role", ""))
                self._value_cell(ws, row, 2, getattr(role, "label", ""))
                self._value_cell(ws, row, 3, "بله" if getattr(role, "requested", False) else "خیر")
                self._value_cell(ws, row, 4, "بله" if getattr(role, "used", False) else "خیر")
                self._value_cell(ws, row, 5, getattr(role, "status", ""))
                self._value_cell(ws, row, 6, "، ".join(getattr(role, "request_ids", []) or []) or "—")
                self._value_cell(ws, row, 7, getattr(role, "contribution", ""))
                row += 1
            self._body(ws, row - len(reasoning.qwen_roles), row - 1, 1, 7)

        if reasoning is not None and getattr(reasoning, "recommendations", None):
            row += 2
            self._section(ws, row, "پیشنهادهای مدیریتی", 8)
            row += 1
            self._header(
                ws,
                row,
                ["شناسه", "مسئله", "شواهد", "اقدام", "واحد مسئول", "شاخص سنجش", "پشتوانه"],
            )
            row += 1
            for item in reasoning.recommendations:
                self._value_cell(ws, row, 1, item.recommendation_id)
                self._value_cell(ws, row, 2, item.problem)
                self._value_cell(ws, row, 3, item.evidence)
                self._value_cell(ws, row, 4, item.action)
                self._value_cell(ws, row, 5, item.responsible_unit)
                self._value_cell(ws, row, 6, item.success_metric)
                self._value_cell(ws, row, 7, "دارد" if item.backed_by_data else "نیازمند داده")
                row += 1
            self._body(ws, row - len(reasoning.recommendations), row - 1, 1, 7)

        if evidence is not None and getattr(evidence, "claims", None):
            row += 2
            self._section(ws, row, "نمونه بسته شواهد", 8)
            row += 1
            self._header(ws, row, ["شناسه", "نوع", "متن", "اعتبار", "منبع", "شناسه درخواست Qwen"])
            row += 1
            for claim in evidence.claims[:80]:
                self._value_cell(ws, row, 1, claim.claim_id)
                self._value_cell(ws, row, 2, claim.type_label)
                self._value_cell(ws, row, 3, claim.claim_text)
                self._value_cell(ws, row, 4, claim.python_validation)
                self._value_cell(ws, row, 5, "، ".join(claim.source_ids) or "—")
                self._value_cell(ws, row, 6, claim.qwen_request_id or "—")
                row += 1
            self._body(ws, row - min(len(evidence.claims), 80), row - 1, 1, 6)

        if reasoning is not None and getattr(reasoning, "limitations", None):
            row += 2
            self._section(ws, row, "محدودیت‌های نتیجه‌گیری", 8)
            for item in reasoning.limitations[:20]:
                row += 1
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
                self._value_cell(ws, row, 1, "• " + item)
        self._widths(ws, {"A": 30, "B": 30, "C": 52, "D": 34, "E": 30, "F": 26, "G": 26, "H": 18})
        self._print_setup(ws)

    def _file_list(self, wb: Workbook, result: FolderResult) -> None:
        ws = wb.create_sheet("فهرست فایل‌ها")
        self._rtl(ws)
        self._title(ws, "فهرست فایل‌های پوشه و خلاصه هر فایل", 13)
        self._header(
            ws,
            3,
            ["فایل", "برگه", "ردیف", "ستون", "ستون عددی", "شاخص", "ماه‌ها", "دوره‌ها", "سلول خالی", "وضعیت", "نقش منبع", "مسیر", "یادداشت"],
        )
        row = 4
        for item in result.files:
            self._value_cell(ws, row, 1, item.name)
            self._value_cell(ws, row, 2, item.sheets)
            self._value_cell(ws, row, 3, item.rows)
            self._value_cell(ws, row, 4, item.columns)
            self._value_cell(ws, row, 5, item.numeric_columns)
            self._value_cell(ws, row, 6, item.metrics)
            self._value_cell(ws, row, 7, item.months or "—")
            self._value_cell(ws, row, 8, item.periods or "—")
            self._value_cell(ws, row, 9, item.missing_ratio or "—")
            self._value_cell(ws, row, 10, item.status)
            self._value_cell(ws, row, 11, item.role_label or "—")
            self._value_cell(ws, row, 12, item.path or "—")
            self._value_cell(ws, row, 13, item.error or "—")
            self._fill(
                ws.cell(row, 10),
                GREEN if item.status in {"تحلیل شد", "خوانده شد"} else RED,
            )
            row += 1
        for item in result.unsupported:
            self._value_cell(ws, row, 1, item.get("name", ""))
            self._value_cell(ws, row, 10, "پشتیبانی نمی‌شود")
            self._value_cell(ws, row, 11, "—")
            self._value_cell(ws, row, 12, item.get("path", "") or "—")
            self._value_cell(ws, row, 13, item.get("reason", ""))
            self._fill(ws.cell(row, 10), RED)
            row += 1
        self._body(ws, 4, row - 1, 1, 13)
        self._widths(ws, {"A": 40, "B": 8, "C": 10, "D": 10, "E": 12, "F": 10, "G": 50, "H": 20, "I": 12, "J": 16, "K": 30, "L": 60, "M": 50})
        ws.freeze_panes = "A4"
        self._print_setup(ws)

    def _file_comparison(self, wb: Workbook, result: FolderResult, merged: PeriodIntegration) -> None:
        ws = wb.create_sheet("مقایسه بین فایل‌ها")
        self._rtl(ws)
        self._title(ws, "مقایسه شاخص‌های مشترک بین فایل‌های پوشه", 9)
        period = merged.main_period()
        files = [item.name for item in result.files if item.integration is not None]
        row = 3
        self._section(ws, row, f"جمع ماه‌های کامل دوره {period} به تفکیک فایل", 8 + len(files))
        row += 1
        self._header(
            ws,
            row,
            ["شاخص"] + files + ["جمع فایل‌ها", "سهم بزرگ‌ترین فایل", "وضعیت تجمیع"],
        )
        header_row = row
        row += 1
        report = result.duplicate_control
        for series in merged.series:
            totals: dict[str, Any] = {}
            for cell in series.cells:
                if cell.period != period or cell.total is None or not cell.complete:
                    continue
                name = cell.source.split("::", 1)[0]
                totals[name] = (totals.get(name) or 0) + cell.total
            if not totals:
                continue
            self._value_cell(ws, row, 1, series.metric)
            for offset, name in enumerate(files, start=2):
                value = totals.get(name)
                cell = ws.cell(row, offset, to_excel_number(value))
                cell.number_format = COUNT_FORMAT
            contributors = [name for name in files if totals.get(name) is not None]
            status = (
                report.cross_source_status(series.metric, contributors)
                if report is not None and len(contributors) > 1
                else None
            )
            safe = len(contributors) <= 1 or status is AggregationStatus.ALLOWED
            if safe:
                total = sum(totals.values())
                self._value_cell(ws, row, 2 + len(files), total)
                top = max(totals.values())
                share = (top / total * 100) if total else None
                share_cell = ws.cell(row, 3 + len(files), to_excel_number(share))
                share_cell.number_format = PERCENT_POINTS_FORMAT
            else:
                self._value_cell(ws, row, 2 + len(files), "—")
                self._value_cell(ws, row, 3 + len(files), "—")
            status_cell = ws.cell(row, 4 + len(files))
            if safe:
                status_cell.value = "مجاز" if len(contributors) > 1 else "یک منبع"
                self._fill(status_cell, GREEN)
            else:
                status_cell.value = (
                    AGGREGATION_STATUS_FA.get(status, "نیازمند بررسی")
                    if status is not None
                    else "نیازمند بررسی"
                )
                self._fill(
                    status_cell,
                    RED if status is AggregationStatus.BLOCKED else YELLOW,
                )
            row += 1
        self._body(ws, header_row + 1, max(header_row + 1, row - 1), 1, 4 + len(files))
        self._widths(ws, {"A": 46, **{get_column_letter(index): 20 for index in range(2, 5 + len(files))}})
        ws.freeze_panes = "B5"
        self._print_setup(ws)

    def _cross_source_matching(self, wb: Workbook, result: FolderResult) -> None:
        """Explain which fields of which files were matched, and why not."""
        from local_office_ai.excel.semantic_matching import (
            PERIOD_STATUS_FA,
            RELATION_FA,
            STATUS_FA,
            UNIT_STATE_FA,
        )

        report = result.matching
        if report is None:
            return
        counts = report.counts()
        if not any(
            counts.get(key, 0)
            for key in ("matched", "probable", "ambiguous", "rejected")
        ):
            return

        ws = wb.create_sheet("تطبیق شاخص‌ها بین منابع")
        self._rtl(ws)
        self._title(ws, "تطبیق معنایی شاخص‌ها بین فایل‌های پوشه: شاهد و دلیل تصمیم", 10)
        row = 3
        self._value_cell(ws, row, 1, "خلاصه تصمیم‌ها")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        self._value_cell(ws, row, 2, self._matching_summary(result))
        row += 1
        self._value_cell(ws, row, 1, "اصل کار")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        self._value_cell(
            ws,
            row,
            2,
            "تطبیق فقط با شاهد نام نرمال‌شده، نقش معنایی، واحد و دوره گزارش‌دهی انجام شده است؛ "
            "این برگه هیچ مقداری را بین فایل‌ها جمع نمی‌کند.",
        )
        row += 2
        if report.warnings:
            self._section(ws, row, "هشدارهای تطبیق", 9)
            row += 1
            for warning in report.warnings:
                self._value_cell(ws, row, 1, "هشدار")
                ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
                self._value_cell(ws, row, 2, warning)
                self._fill(ws.cell(row, 1), YELLOW)
                row += 1
            row += 1

        colors = {"matched": GREEN, "probable": YELLOW, "ambiguous": YELLOW, "rejected": RED}

        def section(title: str, items: list[Any]) -> None:
            nonlocal row
            if not items:
                return
            self._section(ws, row, title, 10)
            row += 1
            self._header(ws, row, [
                "وضعیت", "نوع", "برچسب اصلی ← نرمال‌شده", "منبع/برگه/بلوک/عنوان",
                "رابطه دوره", "واحد", "قابل مقایسه", "اطمینان", "شاهد/دلیل", "توضیح دوره",
            ])
            header_row = row
            row += 1
            for item in items:
                members = "؛ ".join(member.display_label for member in item.members)
                original_labels = " / ".join(
                    dict.fromkeys(member.header for member in item.members)
                )
                display_label = (
                    f"{original_labels} ← {item.normalized_label}"
                    if item.normalized_label
                    else original_labels
                )
                values = [
                    STATUS_FA.get(item.status, item.status.value),
                    item.kind_label,
                    display_label or "—",
                    members,
                    f"{RELATION_FA.get(item.period_relation, item.period_relation or '—')} / "
                    f"{PERIOD_STATUS_FA.get(item.period_status, item.period_status or '—')}",
                    UNIT_STATE_FA.get(item.unit_state, item.unit_state or "—"),
                    "بله" if item.comparable else "خیر",
                    f"{item.confidence:.0%}",
                    (
                        "؛ ".join(item.evidence)
                        + (f" — {item.reason}" if item.reason else "")
                    )
                    or "—",
                    item.period_explanation or "—",
                ]
                for offset, value in enumerate(values, start=1):
                    self._value_cell(ws, row, offset, value)
                self._fill(ws.cell(row, 1), colors.get(item.status.value, GREY))
                row += 1
            self._body(ws, header_row + 1, row - 1, 1, 10)
            row += 1

        section("تطبیق قطعی بین فایل‌ها", report.matches)
        section("تطبیق احتمالی (برابری کامل اثبات نشد)", report.probable)

        if report.ambiguities:
            self._section(ws, row, "موارد مبهم: گزینه‌ها نگه داشته شده‌اند", 9)
            row += 1
            self._header(ws, row, [
                "فیلد مبنا", "منبع/برگه", "تعداد گزینه", "گزینه‌ها (منبع/برگه/عنوان)",
                "وضعیت گزینه", "امتیاز", "دلیل", "شاهد", "وضعیت دوره",
            ])
            header_row = row
            row += 1
            for item in report.ambiguities:
                anchor = item.members[0]
                candidates = "؛ ".join(
                    f"{candidate.field.source}/{candidate.field.sheet}/«{candidate.field.header}»"
                    f" ({candidate.score:.0%})"
                    for candidate in item.candidates
                )
                values = [
                    anchor.header,
                    f"{anchor.source}/{anchor.sheet}",
                    len(item.candidates),
                    candidates or "—",
                    "؛ ".join(
                        STATUS_FA.get(candidate.status, candidate.status.value)
                        for candidate in item.candidates
                    ) or "—",
                    f"{item.confidence:.0%}",
                    item.reason,
                    "؛ ".join(
                        text for candidate in item.candidates for text in candidate.evidence
                    ) or "—",
                    PERIOD_STATUS_FA.get(item.period_status, item.period_status or "—"),
                ]
                for offset, value in enumerate(values, start=1):
                    self._value_cell(ws, row, offset, value)
                self._fill(ws.cell(row, 1), YELLOW)
                row += 1
            self._body(ws, header_row + 1, row - 1, 1, 9)
            row += 1

        if report.rejections:
            self._section(ws, row, "موارد رد‌شده: چرا دو فیلد هم‌معنا نیستند", 9)
            row += 1
            self._header(ws, row, [
                "فیلد اول", "منبع/برگه اول", "فیلد دوم", "منبع/برگه دوم",
                "دلیل رد", "امتیاز برچسب", "رابطه دوره", "واحد", "وضعیت دوره",
            ])
            header_row = row
            row += 1
            for item in report.rejections:
                values = [
                    item.left.header,
                    f"{item.left.source}/{item.left.sheet}",
                    item.right.header,
                    f"{item.right.source}/{item.right.sheet}",
                    item.reason,
                    f"{item.label_score:.0%}",
                    RELATION_FA.get(item.period_relation, item.period_relation or "—"),
                    UNIT_STATE_FA.get(item.unit_state, item.unit_state or "—"),
                    PERIOD_STATUS_FA.get(item.period_status, item.period_status or "—"),
                ]
                for offset, value in enumerate(values, start=1):
                    self._value_cell(ws, row, offset, value)
                self._fill(ws.cell(row, 1), RED)
                row += 1
            self._body(ws, header_row + 1, row - 1, 1, 9)

        self._widths(ws, {
            "A": 22, "B": 20, "C": 26, "D": 48, "E": 16,
            "F": 14, "G": 16, "H": 11, "I": 62, "J": 48,
        })
        ws.freeze_panes = "A5"
        self._print_setup(ws)

    def _folder_issues(self, wb: Workbook, result: FolderResult) -> None:
        ws = wb.create_sheet("موارد نیازمند بررسی")
        self._rtl(ws)
        self._title(ws, "موارد نیازمند بررسی در فایل‌های پوشه", 5)
        self._header(ws, 3, ["فایل", "شدت", "دسته", "پیام", "محل"])
        row = 4
        for item in result.files:
            analysis = item.analysis
            if analysis is None:
                self._value_cell(ws, row, 1, item.name)
                self._value_cell(ws, row, 2, "بحرانی")
                self._value_cell(ws, row, 3, "file-error")
                self._value_cell(ws, row, 4, item.error)
                row += 1
                continue
            for anomaly in analysis.anomalies:
                if anomaly.severity.value == "info":
                    continue
                self._value_cell(ws, row, 1, item.name)
                self._value_cell(ws, row, 2, "بحرانی" if anomaly.severity.value == "critical" else "هشدار")
                self._value_cell(ws, row, 3, anomaly.category)
                self._value_cell(ws, row, 4, anomaly.message)
                self._value_cell(ws, row, 5, f"{anomaly.sheet}!{anomaly.address}" if anomaly.sheet else "—")
                self._fill(ws.cell(row, 2), RED if anomaly.severity.value == "critical" else YELLOW)
                row += 1
        if row == 4:
            ws.cell(4, 1, "مورد نیازمند بررسی ثبت نشد.")
            row += 1
        self._body(ws, 4, row - 1, 1, 5)
        self._widths(ws, {"A": 40, "B": 12, "C": 24, "D": 90, "E": 24})
        self._print_setup(ws)

    def _component_set(self, wb: Workbook, result: FolderResult) -> None:
        """Record the shared component decision for every file and measure."""
        from local_office_ai.excel.component_set import COMPONENT_STATUS_FA

        report = result.component_set
        if report is None:
            return
        ws = wb.create_sheet("مجموعه اجزای معتبر")
        self._rtl(ws)
        self._title(ws, "مجموعه اجزای معتبر در همه فایل‌ها: تصمیم واحد", 9)
        row = 3
        counts = report.counts()
        self._value_cell(ws, row, 1, "خلاصه")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        self._value_cell(
            ws,
            row,
            2,
            f"بلوک {counts['blocks']} — جمع‌پذیر {counts.get('additive', 0)} — "
            f"غیرجمع‌پذیر {counts.get('non_additive', 0)} — نامشخص "
            f"{counts.get('unresolved', 0)}",
        )
        row += 1
        self._value_cell(ws, row, 1, "اصل کار")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        self._value_cell(
            ws,
            row,
            2,
            "همین تصمیم در آمار توصیفی، پرت‌ها، سهم دسته‌ها، تطبیق آماری، معنای "
            "تصادفات و مقایسه چندمنبعی استفاده می‌شود. ردیف والد تأییدشده کنار "
            "می‌رود؛ رابطه احتمالی جمع را نامعتبر می‌کند و هیچ ردیفی حذف نمی‌شود.",
        )
        row += 2
        for warning in report.warnings:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
            self._value_cell(ws, row, 1, "• " + warning)
            self._fill(ws.cell(row, 1), YELLOW)
            row += 1
        if report.warnings:
            row += 1
        self._header(
            ws,
            row,
            [
                "فایل", "برگه", "بلوک", "ستون", "وضعیت", "جمع‌پذیر",
                "ردیف‌های معتبر", "والد تأییدشده", "والد احتمالی",
            ],
        )
        header_row = row
        row += 1
        for block in report.blocks:
            for decision in block.decisions:
                values = [
                    decision.source,
                    decision.sheet,
                    decision.block,
                    decision.measure_header,
                    COMPONENT_STATUS_FA.get(decision.status, decision.status.value),
                    "بله" if decision.authoritative else "خیر",
                    "، ".join(str(item) for item in decision.included_rows) or "—",
                    "، ".join(item.label for item in decision.excluded_rows) or "—",
                    "، ".join(item.label for item in decision.ambiguous_rows) or "—",
                ]
                for offset, value in enumerate(values, start=1):
                    self._value_cell(ws, row, offset, value)
                self._fill(
                    ws.cell(row, 5),
                    GREEN if decision.authoritative else YELLOW,
                )
                row += 1
        if row == header_row + 1:
            ws.cell(row, 1, "ستون جمع‌پذیری با والد/فرزند ثبت نشد.")
            row += 1
        self._body(ws, header_row + 1, row - 1, 1, 9)
        self._widths(
            ws,
            {"A": 32, "B": 18, "C": 18, "D": 24, "E": 30, "F": 10, "G": 22, "H": 22, "I": 22},
        )
        ws.freeze_panes = "A5"
        self._print_setup(ws)

    def _duplicate_control(self, wb: Workbook, result: FolderResult) -> None:
        """Record duplicates, derived sheets and blocked aggregation across files."""
        from local_office_ai.excel.duplicate_control import (
            AGGREGATION_STATUS_FA,
            CHECK_STATUS_FA,
            SHEET_ROLE_FA,
        )

        report = result.duplicate_control
        if report is None:
            return
        ws = wb.create_sheet("کنترل تکرار و تجمیع بین فایل‌ها")
        self._rtl(ws)
        self._title(ws, "کنترل تکرار، برگه مشتق و تجمیع ایمن بین فایل‌های پوشه", 10)
        row = 3
        counts = report.counts()
        roles = report.role_counts()
        self._value_cell(ws, row, 1, "خلاصه")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        self._value_cell(
            ws,
            row,
            2,
            f"فایل {counts['sources']} — برگه {counts['sheets']} — گروه محتوای تکراری "
            f"{counts['duplicate_groups']} — رکورد تکراری {counts['record_duplicates']} — "
            f"تصمیم تجمیع: مجاز {counts['allowed']} / نیازمند بررسی {counts['review']} / "
            f"مسدود {counts['blocked']} — کنارگذاشته {counts['exclusions']}",
        )
        row += 1
        self._value_cell(ws, row, 1, "طبقه‌بندی برگه‌ها")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        self._value_cell(
            ws,
            row,
            2,
            f"داده اولیه {roles.get('primary', 0)} / خلاصه {roles.get('summary', 0)} / "
            f"مشتق {roles.get('derived', 0)} / تکراری {roles.get('duplicate', 0)} / "
            f"نامشخص {roles.get('unknown', 0)}",
        )
        row += 1
        self._value_cell(ws, row, 1, "اصل کار")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        self._value_cell(
            ws,
            row,
            2,
            "هیچ رکورد یا فایلی حذف یا اصلاح نشد. جمع بین فایل‌ها فقط با تأیید شش شرط "
            "(هم‌ارزی شاخص، دوره، واحد، رابطه دسته، استقلال منبع و جدا بودن پوشش) مجاز است؛ "
            "موارد مبهم برای بررسی علامت خورده‌اند.",
        )
        row += 2
        if report.warnings:
            self._section(ws, row, "هشدارها", 9)
            row += 1
            for warning in report.warnings:
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
                self._value_cell(ws, row, 1, "• " + warning)
                self._fill(ws.cell(row, 1), YELLOW)
                row += 1
            row += 1

        if report.sheets:
            self._section(ws, row, "نقش برگه‌ها و شاهد طبقه‌بندی", 9)
            row += 1
            self._header(ws, row, ["فایل", "برگه", "نقش", "اطمینان", "فرمول/ارجاع", "تکراری از", "شاهد", "", ""])
            header_row = row
            row += 1
            colors = {"primary": GREEN, "summary": YELLOW, "derived": YELLOW, "duplicate": RED}
            for sheet in report.sheets:
                values = [
                    sheet.source,
                    sheet.sheet,
                    SHEET_ROLE_FA.get(sheet.role, sheet.role.value),
                    f"{sheet.confidence:.0%}",
                    f"{sheet.formula_cells}/{sheet.cross_sheet_formula_cells}",
                    "، ".join(sheet.duplicate_of) or "—",
                    "؛ ".join(sheet.evidence) or "—",
                    "",
                    "",
                ]
                for offset, value in enumerate(values, start=1):
                    self._value_cell(ws, row, offset, value)
                self._fill(ws.cell(row, 3), colors.get(sheet.role.value, GREY))
                row += 1
            self._body(ws, header_row + 1, row - 1, 1, 7)
            row += 1

        if report.duplicate_groups:
            self._section(ws, row, "گروه‌های محتوای تکراری (جمع آن‌ها مسدود است)", 9)
            row += 1
            self._header(ws, row, ["گروه", "نوع", "اعضا", "دلیل", "شاهد", "", "", "", ""])
            header_row = row
            row += 1
            for group in report.duplicate_groups:
                values = [
                    group.group_id,
                    "جمع تکراری" if group.kind == "summary" else "جدول تکراری",
                    "؛ ".join(member.label for member in group.members),
                    group.reason,
                    "؛ ".join(group.evidence),
                    "",
                    "",
                    "",
                    "",
                ]
                for offset, value in enumerate(values, start=1):
                    self._value_cell(ws, row, offset, value)
                self._fill(ws.cell(row, 2), RED if group.identical else YELLOW)
                row += 1
            self._body(ws, header_row + 1, row - 1, 1, 5)
            row += 1

        if report.decisions:
            self._section(ws, row, "تصمیم‌های تجمیع ایمن بین منابع", 12)
            row += 1
            self._header(ws, row, [
                "شناسه", "شاخص", "اعضا", "نتیجه", "شاخص", "دوره", "واحد",
                "دسته", "استقلال", "پوشش", "دلیل", "شاهد",
            ])
            header_row = row
            row += 1
            decision_colors = {"allowed": GREEN, "review": YELLOW, "blocked": RED}
            for decision in report.decisions[:200]:
                checks = {check.name: check for check in decision.checks}
                values = [
                    decision.decision_id,
                    decision.metric,
                    "؛ ".join(decision.members),
                    AGGREGATION_STATUS_FA.get(decision.status, decision.status.value),
                    CHECK_STATUS_FA.get(checks["indicator_equivalence"].status, "—"),
                    CHECK_STATUS_FA.get(checks["period_compatibility"].status, "—"),
                    CHECK_STATUS_FA.get(checks["unit_compatibility"].status, "—"),
                    CHECK_STATUS_FA.get(checks["category_relationship"].status, "—"),
                    CHECK_STATUS_FA.get(checks["source_independence"].status, "—"),
                    CHECK_STATUS_FA.get(checks["coverage_non_overlap"].status, "—"),
                    "؛ ".join(decision.reasons) or "—",
                    "؛ ".join(decision.evidence) or "—",
                ]
                for offset, value in enumerate(values, start=1):
                    self._value_cell(ws, row, offset, value)
                self._fill(ws.cell(row, 4), decision_colors.get(decision.status.value, GREY))
                row += 1
            if len(report.decisions) > 200:
                self._value_cell(ws, row, 1, f"… و {len(report.decisions) - 200} تصمیم دیگر")
                row += 1
            self._body(ws, header_row + 1, row - 1, 1, 12)
            row += 1

        if report.exclusions:
            self._section(ws, row, "کنارگذاشته‌ها و دلیل آن‌ها", 9)
            row += 1
            self._header(ws, row, ["نوع", "فایل", "برگه", "محل", "دلیل", "شاهد", "", "", ""])
            header_row = row
            row += 1
            for item in report.exclusions[:300]:
                values = [
                    item.kind,
                    item.source,
                    item.sheet,
                    item.address or "—",
                    item.reason,
                    "؛ ".join(item.evidence) or "—",
                    "",
                    "",
                    "",
                ]
                for offset, value in enumerate(values, start=1):
                    self._value_cell(ws, row, offset, value)
                row += 1
            if len(report.exclusions) > 300:
                self._value_cell(ws, row, 1, f"… و {len(report.exclusions) - 300} مورد دیگر")
                row += 1
            self._body(ws, header_row + 1, row - 1, 1, 6)

        self._widths(ws, {
            "A": 20, "B": 28, "C": 40, "D": 14, "E": 16, "F": 16,
            "G": 16, "H": 14, "I": 14, "J": 14, "K": 60, "L": 60,
        })
        ws.freeze_panes = "A5"
        self._print_setup(ws)
