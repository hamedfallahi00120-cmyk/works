"""Unified renderer adapters around the existing working writers.

Target architecture (P3-01, audit finding D-14)::

    ReportContent -> XlsxRenderer -> analytical XLSX
    ReportContent -> DocxRenderer -> DOCX

``ReportContent`` is the single validated content model for both formats.  The
classic clean/audit Excel workbook predates that model and stays available
behind :class:`ClassicXlsxRenderer`; it is an adapter, not a second content
model, and is kept until output parity is demonstrated by its own regression
tests.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Protocol, runtime_checkable

from local_office_ai.core.exceptions import ReportFormatError
from local_office_ai.reporting.docx_report_writer import DocxReportWriter
from local_office_ai.reporting.formats import OutputFormat
from local_office_ai.reporting.specification import ReportContent, ReportGenerationResult
from local_office_ai.reporting.template import inspect_docx_template
from local_office_ai.reporting.xlsx_report import XlsxReportWriter


@dataclass
class RenderResult:
    """What one renderer produced, independent of the writer it wrapped."""

    output_path: Path
    output_format: OutputFormat
    writer: str
    warnings: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    sections_written: tuple[str, ...] = ()
    tables_written: int = 0
    charts_written: int = 0
    font: dict[str, Any] = field(default_factory=dict)
    mode: str = ""
    template: Any = None
    placeholders_resolved: tuple[str, ...] = ()
    unresolved_placeholders: tuple[str, ...] = ()
    template_rewrite: Any = None
    validation: Any = None
    content: ReportContent | None = None
    uses_report_content: bool = True

    def to_generation_result(self, *, evidence: tuple[str, ...] = ()) -> ReportGenerationResult:
        return ReportGenerationResult(
            output_path=self.output_path,
            output_format=self.output_format,
            writer=self.writer,
            template=self.template,
            placeholders_resolved=self.placeholders_resolved,
            unresolved_placeholders=self.unresolved_placeholders,
            warnings=list(self.warnings),
            notes=list(self.notes),
            content_validated=True,
            evidence=evidence,
            mode=self.mode,
            sections_written=self.sections_written,
            tables_written=self.tables_written,
            charts_written=self.charts_written,
            font=dict(self.font),
            template_rewrite=self.template_rewrite,
            validation=self.validation,
        )


@runtime_checkable
class ReportRenderer(Protocol):
    """Contract every report renderer implements."""

    output_format: OutputFormat
    writer_name: str
    uses_report_content: bool

    def render(
        self,
        content: ReportContent | None,
        output_path: Path | str,
        **options: Any,
    ) -> RenderResult:
        ...


class XlsxRenderer:
    """Render validated :class:`ReportContent` as the analytical Excel workbook."""

    output_format = OutputFormat.XLSX
    writer_name = "XlsxReportWriter"
    uses_report_content = True

    def __init__(
        self,
        *,
        writer: XlsxReportWriter | None = None,
        font_family: str | None = None,
        fallback_font: str | None = None,
    ) -> None:
        self._writer = writer
        self._font_family = font_family
        self._fallback_font = fallback_font

    def render(
        self,
        content: ReportContent | None,
        output_path: Path | str,
        **_options: Any,
    ) -> RenderResult:
        if content is None:
            raise ReportFormatError("برای خروجی تحلیلی Excel، محتوای گزارش لازم است.")
        content.ensure_valid()
        writer = self._writer or XlsxReportWriter(
            font_family=self._font_family,
            fallback_font=self._fallback_font,
        )
        result = writer.build(content, output_path)
        return RenderResult(
            output_path=Path(result.output_path),
            output_format=self.output_format,
            writer=self.writer_name,
            warnings=list(result.warnings),
            notes=[
                f"{len(result.sheets_written)} برگه تحلیلی و "
                f"{result.charts_written} نمودار ساخته شد."
            ],
            sections_written=tuple(result.sheets_written),
            tables_written=sum(len(table.rows) for table in content.tables),
            charts_written=result.charts_written,
            font=dict(result.font),
            mode="analytical",
            content=content,
        )


class DocxRenderer:
    """Render validated :class:`ReportContent` as a Word report."""

    output_format = OutputFormat.DOCX
    writer_name = "DocxReportWriter"
    uses_report_content = True

    def __init__(
        self,
        *,
        writer: DocxReportWriter | None = None,
        font_family: str | None = None,
        fallback_font: str | None = None,
    ) -> None:
        self._writer = writer
        self._font_family = font_family
        self._fallback_font = fallback_font

    def render(
        self,
        content: ReportContent | None,
        output_path: Path | str,
        *,
        template_path: Path | None = None,
        strip_static_figures: bool = True,
        **_options: Any,
    ) -> RenderResult:
        if content is None:
            raise ReportFormatError("برای تولید گزارش Word، محتوای گزارش لازم است.")
        content.ensure_valid()
        writer = self._writer or DocxReportWriter(
            font_family=self._font_family,
            fallback_font=self._fallback_font,
        )
        result = writer.build(
            content,
            output_path,
            template_path=template_path,
            strip_static_figures=strip_static_figures,
        )
        template = inspect_docx_template(template_path) if template_path is not None else None
        return RenderResult(
            output_path=Path(result.output_path),
            output_format=self.output_format,
            writer=self.writer_name,
            warnings=list(result.warnings),
            notes=list(result.notes),
            sections_written=tuple(result.sections_written),
            tables_written=result.tables_written,
            charts_written=result.charts_written,
            font=dict(result.font),
            mode=result.mode,
            template=template,
            placeholders_resolved=tuple(result.placeholders_resolved),
            unresolved_placeholders=tuple(result.unresolved_placeholders),
            template_rewrite=result.template_rewrite,
            validation=result.validation,
            content=content,
        )


class ClassicXlsxRenderer:
    """Adapter for the pre-ReportContent clean/audit Excel workbook.

    This renderer reads :class:`AnalysisResult` directly, exactly as the
    existing writer always has.  It is intentionally marked
    ``uses_report_content = False`` so callers can tell which path produced an
    artifact; the classic workbook is not removed or rewritten here.
    """

    output_format = OutputFormat.XLSX
    writer_name = "ExcelReportWriter"
    uses_report_content = False

    def __init__(self, settings: Any, *, writer: Any = None) -> None:
        self._settings = settings
        self._writer = writer

    def render(
        self,
        content: ReportContent | None,
        output_path: Path | str,
        *,
        analysis: Any = None,
        ai: Any = None,
        performance: Any = None,
        monitor: Any = None,
        profile: str = "clean",
        **_options: Any,
    ) -> RenderResult:
        if analysis is None:
            raise ReportFormatError("برای خروجی کلاسیک Excel، نتیجه تحلیل لازم است.")
        from local_office_ai.excel.report_writer import ExcelReportWriter, ReportContext

        writer = self._writer or ExcelReportWriter(self._settings)
        output = writer.build(
            ReportContext(
                analysis=analysis,
                ai=ai,
                performance=performance,
                output_path=Path(output_path),
                monitor=monitor,
                profile=profile,
            )
        )
        return RenderResult(
            output_path=Path(output),
            output_format=self.output_format,
            writer=self.writer_name,
            mode=profile,
            content=content,
            uses_report_content=False,
        )


def renderer_for(
    output_format: OutputFormat,
    profile: str = "clean",
    *,
    settings: Any = None,
    font_family: str | None = None,
    fallback_font: str | None = None,
) -> ReportRenderer:
    """Return the one renderer that handles this format and profile."""

    if output_format is OutputFormat.XLSX:
        if profile == "analytical":
            return XlsxRenderer(font_family=font_family, fallback_font=fallback_font)
        if settings is None:
            raise ReportFormatError("برای خروجی Excel کلاسیک، تنظیمات برنامه لازم است.")
        return ClassicXlsxRenderer(settings)
    if output_format is OutputFormat.DOCX:
        return DocxRenderer(font_family=font_family, fallback_font=fallback_font)
    raise ReportFormatError(
        f"رندرکننده‌ای برای {output_format.label_fa} تعریف نشده است."
    )
