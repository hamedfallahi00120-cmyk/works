"""Output-format decision layer and DOCX report writers."""

from local_office_ai.reporting.charts import ChartSeries, ReportChart, build_report_charts
from local_office_ai.reporting.docx_report_writer import DocxReportResult, DocxReportWriter
from local_office_ai.reporting.docx_validation import (
    DocxValidation,
    ensure_valid_docx,
    validate_docx_output,
)
from local_office_ai.reporting.docx_writer import DocxTemplateRenderer, TemplateRenderResult
from local_office_ai.reporting.formats import (
    OutputFormat,
    OutputIntent,
    detect_requested_formats,
    ensure_extension_matches,
    ensure_xlsx_delivery,
    resolve_output_intent,
)
from local_office_ai.reporting.generator import (
    ReportGenerationPlan,
    ReportGenerator,
)
from local_office_ai.reporting.parity import (
    ReportParity,
    compare_deliverables,
    content_numeric_claims,
    extract_artifact_numbers,
    source_values_in_content,
)
from local_office_ai.reporting.renderers import (
    ClassicXlsxRenderer,
    DocxRenderer,
    RenderResult,
    ReportRenderer,
    XlsxRenderer,
    renderer_for,
)
from local_office_ai.reporting.fonts import FontResolution, resolve_docx_font
from local_office_ai.reporting.specification import (
    ReportContent,
    ReportDataset,
    ReportEvidence,
    ReportFinding,
    ReportGenerationResult,
    ReportOccasion,
    ReportRow,
    ReportSection,
    ReportSource,
    ReportSpecification,
    ReportTable,
    ReportValue,
)
from local_office_ai.reporting.template import (
    FontUsage,
    HeaderFooterInfo,
    NumberingInfo,
    PageLayout,
    ParagraphInfo,
    ParagraphStyleInfo,
    PlaceholderInfo,
    ReportTemplate,
    StaticNumericLiteral,
    TableInfo,
    inspect_docx_template,
)
from local_office_ai.reporting.template_rewrite import (
    TemplateRewritePlan,
    analyze_template_history,
    apply_template_rewrite,
)
from local_office_ai.reporting.xlsx_report import XlsxReportResult, XlsxReportWriter

__all__ = [
    "ChartSeries",
    "ClassicXlsxRenderer",
    "DocxRenderer",
    "DocxReportResult",
    "DocxReportWriter",
    "DocxTemplateRenderer",
    "DocxValidation",
    "FontResolution",
    "FontUsage",
    "HeaderFooterInfo",
    "NumberingInfo",
    "OutputFormat",
    "OutputIntent",
    "PageLayout",
    "ParagraphInfo",
    "ParagraphStyleInfo",
    "PlaceholderInfo",
    "ReportChart",
    "ReportContent",
    "ReportDataset",
    "ReportEvidence",
    "ReportFinding",
    "ReportGenerationPlan",
    "ReportGenerationResult",
    "ReportGenerator",
    "ReportOccasion",
    "ReportParity",
    "ReportRenderer",
    "ReportRow",
    "ReportSection",
    "ReportSource",
    "ReportSpecification",
    "ReportTable",
    "ReportTemplate",
    "ReportValue",
    "StaticNumericLiteral",
    "TableInfo",
    "TemplateRenderResult",
    "RenderResult",
    "TemplateRewritePlan",
    "XlsxRenderer",
    "XlsxReportResult",
    "XlsxReportWriter",
    "analyze_template_history",
    "apply_template_rewrite",
    "build_report_charts",
    "compare_deliverables",
    "content_numeric_claims",
    "detect_requested_formats",
    "ensure_extension_matches",
    "ensure_valid_docx",
    "ensure_xlsx_delivery",
    "inspect_docx_template",
    "resolve_docx_font",
    "resolve_output_intent",
    "renderer_for",
    "source_values_in_content",
    "extract_artifact_numbers",
    "validate_docx_output",
]
