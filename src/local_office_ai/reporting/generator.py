"""Select and run the renderer that matches a validated report specification."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from local_office_ai.core.exceptions import ReportFormatError
from local_office_ai.core.settings import Settings
from local_office_ai.reporting.formats import OutputFormat
from local_office_ai.reporting.renderers import (
    ClassicXlsxRenderer,
    DocxRenderer,
    XlsxRenderer,
    renderer_for,
)
from local_office_ai.reporting.specification import (
    ReportContent,
    ReportGenerationResult,
    ReportSpecification,
)


@dataclass(frozen=True)
class ReportGenerationPlan:
    """The decision layer's output: which renderer will handle which file."""

    output_format: OutputFormat
    writer: str
    output_path: Path
    template_path: Path | None = None
    requires_template: bool = False
    renderer: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "output_format": self.output_format.value,
            "writer": self.writer,
            "output_path": str(self.output_path),
            "template_path": str(self.template_path) if self.template_path else None,
            "requires_template": self.requires_template,
            "renderer": self.renderer,
        }


class ReportGenerator:
    """Route a :class:`ReportSpecification` to exactly one renderer."""

    def __init__(self, settings: Settings) -> None:
        self.settings = settings

    def plan(self, specification: ReportSpecification) -> ReportGenerationPlan:
        specification.validate()
        renderer = renderer_for(
            specification.output_format,
            specification.profile,
            settings=self.settings,
            font_family=self.settings.docx_font or None,
            fallback_font=self.settings.docx_fallback_font or None,
        )
        return ReportGenerationPlan(
            output_format=specification.output_format,
            writer=renderer.writer_name,
            output_path=specification.output_path,
            template_path=specification.template_path,
            requires_template=specification.output_format.requires_template,
            renderer=type(renderer).__name__,
        )

    def generate(
        self,
        specification: ReportSpecification,
        *,
        analysis: Any = None,
        content: ReportContent | None = None,
        ai: Any = None,
        performance: Any = None,
        monitor: Any = None,
    ) -> ReportGenerationResult:
        plan = self.plan(specification)
        if plan.output_format is OutputFormat.XLSX:
            return self._generate_xlsx(
                specification,
                analysis=analysis,
                content=content,
                ai=ai,
                performance=performance,
                monitor=monitor,
            )
        if plan.output_format is OutputFormat.DOCX:
            return self._generate_docx(specification, analysis=analysis, content=content)
        raise ReportFormatError(
            f"نویسنده‌ای برای {plan.output_format.label_fa} تعریف نشده است."
        )

    def _generate_xlsx(
        self,
        specification: ReportSpecification,
        *,
        analysis: Any,
        content: ReportContent | None,
        ai: Any,
        performance: Any,
        monitor: Any,
    ) -> ReportGenerationResult:
        if specification.profile == "analytical":
            if content is None:
                if analysis is None:
                    raise ReportFormatError("برای خروجی Excel، نتیجه تحلیل معتبر لازم است.")
                content = ReportContent.from_analysis(
                    analysis,
                    request=specification.request,
                    generated_at=specification.generated_at,
                )
            renderer: XlsxRenderer = XlsxRenderer(
                font_family=self.settings.docx_font or None,
                fallback_font=self.settings.docx_fallback_font or None,
            )
            result = renderer.render(content, specification.output_path)
            return result.to_generation_result(evidence=specification.evidence)

        if analysis is None:
            raise ReportFormatError("برای خروجی Excel، نتیجه تحلیل معتبر لازم است.")
        if ai is None:
            from local_office_ai.ai.analyzer import AIAnalyzer

            ai = AIAnalyzer(self.settings).analyze(analysis, use_ai=False)
        renderer = ClassicXlsxRenderer(self.settings)
        result = renderer.render(
            content,
            specification.output_path,
            analysis=analysis,
            ai=ai,
            performance=performance,
            monitor=monitor,
            profile=specification.profile,
        )
        return result.to_generation_result(evidence=specification.evidence)

    def _generate_docx(
        self,
        specification: ReportSpecification,
        *,
        analysis: Any,
        content: ReportContent | None,
    ) -> ReportGenerationResult:
        if content is None:
            if analysis is None:
                raise ReportFormatError("برای تولید گزارش Word، نتیجه تحلیل معتبر لازم است.")
            content = ReportContent.from_analysis(
                analysis,
                request=specification.request,
                generated_at=specification.generated_at,
            )
        renderer: DocxRenderer = DocxRenderer(
            font_family=self.settings.docx_font or None,
            fallback_font=self.settings.docx_fallback_font or None,
        )
        result = renderer.render(
            content,
            specification.output_path,
            template_path=specification.template_path,
            strip_static_figures=not specification.preserve_template_figures,
        )
        return result.to_generation_result(evidence=specification.evidence)
