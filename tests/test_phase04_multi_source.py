"""Phase 04: multi-source intelligence, domain evidence and reasoning honesty.

Every workbook and Word file is a real package created in the test.  The only
substitution is the Ollama call in the folder ``use_ai`` test: this sandbox has
no model server, so the test asserts the call contract with a real
``AIOutcome`` object instead of pretending a model responded.
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook

from local_office_ai.ai.analyzer import AIOutcome
from local_office_ai.ai.response_validator import ValidatedResponse
from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow, WorkflowOptions
from local_office_ai.excel.accident_semantics import build_accident_semantics, combine_accident_semantics
from local_office_ai.excel.duplicate_control import DuplicateControlAnalyzer
from local_office_ai.excel.indicator_periods import build_indicator_periods, combine_indicator_periods
from local_office_ai.excel.multi_source_engine import (
    ROLE_PATTERN,
    ROLE_PRIMARY,
    ROLE_SECONDARY,
    analyze_multi_source,
)
from local_office_ai.excel.semantic_matching import match_across_sources
from local_office_ai.ingestion.reader import DocumentReader
from local_office_ai.quality.evidence import (
    FACT_CALCULATED,
    INTERPRETATION,
    UNKNOWN,
    EvidenceBuilder,
)
from local_office_ai.reasoning.pipeline import ReasoningPipeline, build_reasoning


def _write(path: Path, sheets: dict[str, list[list]]) -> Path:
    workbook = Workbook()
    first = True
    for name, rows in sheets.items():
        sheet = workbook.active if first else workbook.create_sheet(name)
        if first:
            sheet.title = name
            first = False
        for row_index, row in enumerate(rows, start=1):
            for column_index, value in enumerate(row, start=1):
                if value is not None:
                    sheet.cell(row_index, column_index, value)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def _annual_accidents(path: Path, *, factor: int = 1) -> Path:
    return _write(
        path,
        {
            "تصادفات": [
                ["آمار تصادفات سالانه"],
                [],
                ["شاخص", "1404", "1405"],
                ["تعداد تصادفات", 1000 * factor, 1200 * factor],
                ["تصادفات فوتی", 100 * factor, 120 * factor],
                ["افراد فوت‌شده", 105 * factor, 130 * factor],
                ["تصادفات جرحی", 400 * factor, 450 * factor],
                ["جمع کل", 1500 * factor, 1770 * factor],
            ]
        },
    )


def _violations(path: Path) -> Path:
    return _write(
        path,
        {
            "تخلفات": [
                ["آمار تخلفات سالانه"],
                [],
                ["نوع تخلف", "1404", "1405"],
                ["سرعت غیرمجاز", 800, 900],
                ["سبقت غیرمجاز", 300, 320],
                ["جمع کل تخلفات", 1100, 1220],
            ]
        },
    )


def _analysis(settings, path: Path):
    return ExcelIntelligenceWorkflow(settings).analyze_only(path)


def test_single_file_attaches_evidence_and_reasoning(settings, tmp_path: Path) -> None:
    source = _annual_accidents(tmp_path / "accidents.xlsx")
    output = tmp_path / "out" / "report.xlsx"
    result = ExcelIntelligenceWorkflow(settings).run(
        WorkflowOptions(
            source=source,
            use_ai=False,
            output_path=output,
            report_profile="audit",
        )
    )
    analysis = result.analysis
    assert analysis.evidence is not None
    assert analysis.reasoning is not None
    claims = analysis.evidence.claims
    assert claims, "the evidence package must contain claims"
    assert all(claim.claim_id.startswith("CLM-") for claim in claims)
    for claim in claims:
        for source_id in claim.source_ids:
            assert analysis.evidence.source(source_id) is not None
    assert any(claim.claim_type == FACT_CALCULATED for claim in claims)
    assert len(analysis.reasoning.recommendations) >= 10
    for recommendation in analysis.reasoning.recommendations:
        assert recommendation.problem
        assert recommendation.evidence
        assert recommendation.analysis
        assert recommendation.action
        assert recommendation.responsible_unit
        assert recommendation.success_metric
    # Audit profile writes the evidence and reasoning sheets.
    from openpyxl import load_workbook

    workbook = load_workbook(result.output_path, read_only=True)
    try:
        assert "بسته شواهد" in workbook.sheetnames
        assert "استدلال و پیشنهادها" in workbook.sheetnames
    finally:
        workbook.close()


def test_annual_indicator_comparison_uses_two_period_columns(settings, tmp_path: Path) -> None:
    source = _annual_accidents(tmp_path / "annual.xlsx")
    analysis = _analysis(settings, source)
    report = analysis.indicator_periods
    assert "1404" in report.periods and "1405" in report.periods
    comparison = next(
        item for item in report.comparisons if item.indicator == "تعداد تصادفات"
    )
    assert comparison.previous == Decimal("1000")
    assert comparison.current == Decimal("1200")
    assert comparison.difference == Decimal("200")
    assert comparison.percent == Decimal("20")
    evidence = EvidenceBuilder().from_analysis(analysis)
    calculated = [claim for claim in evidence.claims if claim.claim_type == FACT_CALCULATED]
    assert any("مقایسه" in claim.claim_text for claim in calculated)


def test_zero_baseline_reports_no_percent_and_a_limitation(settings, tmp_path: Path) -> None:
    source = _write(
        tmp_path / "zero.xlsx",
        {
            "شاخص": [
                ["گزارش شاخص‌ها"],
                [],
                ["شاخص", "1404", "1405"],
                ["تعداد پرونده جدید", 0, 50],
                ["تعداد پرونده مختومه", 10, 20],
                ["تعداد پرونده جاری", 30, 40],
            ]
        },
    )
    analysis = _analysis(settings, source)
    comparison = next(
        item
        for item in analysis.indicator_periods.comparisons
        if item.indicator == "تعداد پرونده جدید"
    )
    assert comparison.percent is None
    assert comparison.status == "zero_baseline"
    evidence = EvidenceBuilder().from_analysis(analysis)
    claim = next(
        item
        for item in evidence.claims
        if "مقایسه" in item.claim_text and "تعداد پرونده جدید" in item.claim_text
    )
    assert claim.limitations
    assert "صفر" in " ".join(claim.limitations)
    assert "درصد" in " ".join(claim.limitations)


def test_causal_request_without_control_evidence_is_not_a_conclusion(settings, tmp_path: Path) -> None:
    source = _annual_accidents(tmp_path / "causal.xlsx")
    analysis = _analysis(settings, source)
    evidence = EvidenceBuilder().from_analysis(analysis)
    output = ReasoningPipeline().build(
        analysis=analysis,
        evidence=evidence,
        request="علت افزایش تصادفات در 1405 چیست؟",
    )
    assert output.causal_request is True
    assert "شواهد علّی" in output.causal_answer
    assert output.hypotheses
    assert any(item.statement_type == "hypothesis" for item in output.hypotheses)
    assert any("علت‌ومعلول" in item for item in output.limitations)


def test_unapproved_model_number_is_rejected_as_interpretation(settings, tmp_path: Path) -> None:
    source = _annual_accidents(tmp_path / "grounding.xlsx")
    analysis = _analysis(settings, source)
    builder = EvidenceBuilder()
    evidence = builder.from_analysis(analysis)
    builder.add_narrative(
        ValidatedResponse(
            summary="تعداد تصادفات 1200 است.",
            findings=["افزایش به 999999 رخ داده است."],
            recommendations=["بررسی میدانی انجام شود."],
        ),
        request_id="REQ-TEST",
        allowed_numbers={"1200"},
        related_claim_ids=[claim.claim_id for claim in evidence.claims[:2]],
    )
    package = builder.finalize()
    grounded = next(
        item for item in package.claims if item.qwen_request_id == "REQ-TEST" and "1200" in item.claim_text
    )
    rejected = next(item for item in package.claims if "999999" in item.claim_text)
    assert grounded.claim_type == INTERPRETATION
    assert grounded.python_validation == "PASS"
    assert rejected.claim_type == UNKNOWN
    assert rejected.python_validation == "FAIL"
    assert "999999" in rejected.validation_note


def test_multi_source_word_is_pattern_not_data(settings, tmp_path: Path) -> None:
    accidents = _annual_accidents(tmp_path / "accidents.xlsx")
    violations = _violations(tmp_path / "violations.xlsx")
    word_path = tmp_path / "old-report.docx"
    document = Document()
    document.add_heading("الگوی گزارش تصادفات و تخلفات", level=1)
    document.add_paragraph("این سند فقط ساختار گزارش قبلی است و آمار جاری ندارد.")
    document.add_paragraph("سال 1402 و رقم نمونه 2500 در آن ذکر شده است.")
    table = document.add_table(rows=3, cols=2)
    table.cell(0, 0).text = "شاخص"
    table.cell(0, 1).text = "مقدار"
    table.cell(1, 0).text = "تعداد تصادفات"
    table.cell(1, 1).text = "2500"
    table.cell(2, 0).text = "سال"
    table.cell(2, 1).text = "1402"
    document.save(word_path)

    analysis_a = _analysis(settings, accidents)
    analysis_b = _analysis(settings, violations)
    extracted = DocumentReader(settings).read(word_path)
    matching = match_across_sources(
        settings, [("accidents.xlsx", analysis_a), ("violations.xlsx", analysis_b)]
    )
    indicators = combine_indicator_periods(
        [
            build_indicator_periods(analysis_a, source="accidents.xlsx"),
            build_indicator_periods(analysis_b, source="violations.xlsx"),
        ]
    )
    accidents_semantics = combine_accident_semantics(
        [
            build_accident_semantics(analysis_a, source="accidents.xlsx"),
            build_accident_semantics(analysis_b, source="violations.xlsx"),
        ]
    )
    report = analyze_multi_source(
        [("accidents.xlsx", analysis_a), ("violations.xlsx", analysis_b)],
        settings=settings,
        documents=[extracted],
        matching=matching,
        indicator_periods=indicators,
        accident_semantics=accidents_semantics,
    )
    roles = {role.source: role.role for role in report.roles}
    assert roles["old-report.docx"] == ROLE_PATTERN
    assert roles["accidents.xlsx"] in {ROLE_PRIMARY, ROLE_SECONDARY}
    pattern = next(item for item in report.sources if item.name == "old-report.docx")
    assert pattern.is_report_pattern is True
    assert pattern.has_tables is True
    assert pattern.metrics == []
    assert "منبع آمار جاری نیست" in " ".join(pattern.notes)
    assert roles["accidents.xlsx"] != ROLE_PATTERN
    assert roles["violations.xlsx"] != ROLE_PATTERN
    assert report.coverage_gaps or report.matches or report.comparisons


def test_folder_reads_word_as_pattern_and_still_builds_a_report(
    settings, tmp_path: Path
) -> None:
    accidents = _annual_accidents(tmp_path / "accidents.xlsx")
    violations = _violations(tmp_path / "violations.xlsx")
    word_path = tmp_path / "old-report.docx"
    document = Document()
    document.add_heading("الگوی گزارش قبلی", level=1)
    document.add_paragraph("ساختار گزارش؛ بدون آمار جاری.")
    document.save(word_path)

    output = tmp_path / "out" / "folder-doc.xlsx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[accidents, violations, word_path],
        request="تصادفات و تخلفات را تحلیل کن",
        use_ai=False,
        output=output,
    )
    document_outcome = next(item for item in result.files if item.name == "old-report.docx")
    assert document_outcome.status == "خوانده شد"
    assert document_outcome.analysis is None
    assert document_outcome.document is not None
    assert result.multi_source is not None
    roles = {role.source: role.role for role in result.multi_source.roles}
    assert roles["old-report.docx"] == ROLE_PATTERN
    from openpyxl import load_workbook

    workbook = load_workbook(output, read_only=True)
    try:
        assert "هوشمندی چندمنبعی" in workbook.sheetnames
    finally:
        workbook.close()


def test_multi_source_different_units_are_a_conflict(settings, tmp_path: Path) -> None:
    first = _write(
        tmp_path / "unit-a.xlsx",
        {
            "خلاصه": [
                ["گزارش 1404"],
                [],
                ["شعبه", "مبلغ (تومان)"],
                ["الف", 1000],
                ["ب", 2000],
            ]
        },
    )
    second = _write(
        tmp_path / "unit-b.xlsx",
        {
            "خلاصه": [
                ["گزارش 1405"],
                [],
                ["شعبه", "مبلغ (ریال)"],
                ["الف", 10000],
                ["ب", 20000],
            ]
        },
    )
    analysis_a = _analysis(settings, first)
    analysis_b = _analysis(settings, second)
    matching = match_across_sources(
        settings, [("unit-a.xlsx", analysis_a), ("unit-b.xlsx", analysis_b)]
    )
    report = analyze_multi_source(
        [("unit-a.xlsx", analysis_a), ("unit-b.xlsx", analysis_b)],
        settings=settings,
        matching=matching,
    )
    assert any(item.kind == "unit_conflict" for item in report.conflicts)
    assert all(item.review_required for item in report.conflicts)


def test_duplicate_and_total_relations_block_aggregation(settings, tmp_path: Path) -> None:
    rows = {
        "جزئیات": [
            ["شاخص", "تعداد"],
            ["ناحیه شمال", 100],
            ["ناحیه جنوب", 200],
            ["جمع کل", 300],
        ]
    }
    first = _write(tmp_path / "totals-a.xlsx", rows)
    second = _write(tmp_path / "totals-b.xlsx", rows)
    analyses = [("totals-a.xlsx", _analysis(settings, first)), ("totals-b.xlsx", _analysis(settings, second))]
    control = DuplicateControlAnalyzer(settings).analyze_sources(analyses)
    report = analyze_multi_source(analyses, settings=settings, duplicate_control=control)
    assert control.duplicate_groups
    assert all(item.safe_to_aggregate is False for item in control.duplicate_groups)
    assert report.duplicates
    assert all(item.safe_to_aggregate is False for item in report.duplicates)


def test_folder_use_ai_off_never_calls_a_model(settings, tmp_path: Path) -> None:
    accidents = _annual_accidents(tmp_path / "a.xlsx")
    violations = _violations(tmp_path / "b.xlsx")
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[accidents, violations],
        request="تصادفات و تخلفات را مقایسه کن",
        use_ai=False,
        output=tmp_path / "out" / "folder.xlsx",
    )
    assert result.ai == {}
    assert result.evidence is not None
    assert result.evidence.model_calls == []
    assert result.reasoning is not None
    assert result.reasoning.model_calls == []
    assert all(role.used is False for role in result.reasoning.qwen_roles)
    assert "خاموش" in " ".join(result.warnings)


def test_folder_use_ai_on_really_invokes_the_analyzer(
    settings, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """The model server is unavailable here, so the call contract is asserted."""

    accidents = _annual_accidents(tmp_path / "a.xlsx")
    violations = _violations(tmp_path / "b.xlsx")
    calls: list[str] = []

    def fake_analyze(self, analysis, **kwargs):
        calls.append(str(kwargs.get("question") or ""))
        return AIOutcome(
            mode="model",
            response=ValidatedResponse(
                summary="شاخص‌های سالانه محاسبه‌شده است.",
                findings=["مقایسه بر پایه مقادیر Python است."],
                recommendations=["تعریف شاخص مشترک تصویب شود."],
            ),
            model="qwen-test",
            status="AI_ANALYSIS_COMPLETED",
            telemetry=[{"request_id": "REQ-04", "used_in_output": True, "model": "qwen-test"}],
        )

    monkeypatch.setattr(
        "local_office_ai.app.folder_workflow.AIAnalyzer.analyze", fake_analyze
    )
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[accidents, violations],
        request="تصادفات و تخلفات را مقایسه کن",
        use_ai=True,
        output=tmp_path / "out" / "folder-ai.xlsx",
    )
    assert calls == ["تصادفات و تخلفات را مقایسه کن"]
    assert result.ai["mode"] == "model"
    assert result.evidence.model_calls
    assert any(call.get("request_id") == "REQ-04" for call in result.evidence.model_calls)
    assert any(
        claim.qwen_request_id == "REQ-04" for claim in result.evidence.claims
    )
    assert any(call.get("request_id") == "REQ-04" for call in result.reasoning.model_calls)
    assert any(role.used for role in result.reasoning.qwen_roles)
    roles = {role.role: role for role in result.reasoning.qwen_roles}
    for expected in (
        "understand_request",
        "pattern_analysis",
        "hypothesis_drafting",
        "conflict_detection",
        "professional_summary",
    ):
        assert roles[expected].used is True
    qwen_claims = [
        claim for claim in result.evidence.claims if claim.qwen_request_id == "REQ-04"
    ]
    assert qwen_claims
    texts = [claim.claim_text for claim in qwen_claims]
    assert len(texts) == len(set(texts)), "the model narrative was admitted twice"


def test_reasoning_separates_every_output_type(settings, tmp_path: Path) -> None:
    source = _annual_accidents(tmp_path / "types.xlsx")
    analysis = _analysis(settings, source)
    evidence = EvidenceBuilder().from_analysis(analysis)
    output = build_reasoning(
        analysis=analysis,
        evidence=evidence,
        request="علت افزایش را بررسی کن",
    )
    assert output.observed_facts or output.calculated_facts
    assert output.supported_interpretations
    assert output.hypotheses
    assert output.unknowns or output.limitations
    assert output.recommendations
    types = {item.statement_type for item in output.statements}
    assert types <= {
        "observed_fact",
        "calculated_fact",
        "supported_interpretation",
        "hypothesis",
        "recommendation",
        "unknown",
    }


def test_shared_indicator_across_sources_is_compared_with_addresses(
    settings, tmp_path: Path
) -> None:
    first = _annual_accidents(tmp_path / "first.xlsx", factor=1)
    second = _annual_accidents(tmp_path / "second.xlsx", factor=2)
    analysis_a = _analysis(settings, first)
    analysis_b = _analysis(settings, second)
    indicators = combine_indicator_periods(
        [
            build_indicator_periods(analysis_a, source="first.xlsx"),
            build_indicator_periods(analysis_b, source="second.xlsx"),
        ]
    )
    report = analyze_multi_source(
        [("first.xlsx", analysis_a), ("second.xlsx", analysis_b)],
        settings=settings,
        indicator_periods=indicators,
    )
    shared = [
        item
        for item in report.comparisons
        if item.kind == "shared_indicator" and item.indicator == "تعداد تصادفات"
    ]
    assert shared
    assert {item.source_a for item in shared} == {"first.xlsx"}
    assert {item.source_b for item in shared} == {"second.xlsx"}
    assert any(
        item.period_a == "1404" and item.value_a == Decimal("1000") and item.value_b == Decimal("2000")
        for item in shared
    )
    conflict = next(item for item in report.conflicts if item.kind == "value_conflict")
    assert len(conflict.addresses) == 2 and all(conflict.addresses)
    evidence = EvidenceBuilder().from_multi_source(report)
    claim = next(
        item
        for item in evidence.claims
        if item.claim_type == FACT_CALCULATED and "first.xlsx ↔ second.xlsx" in item.source_file
    )
    assert len(claim.source_ids) == 2
    assert {evidence.source(source_id).filename for source_id in claim.source_ids} == {
        "first.xlsx",
        "second.xlsx",
    }


def test_engine_surfaces_record_duplicates_and_grand_total_relation(
    settings, tmp_path: Path
) -> None:
    records = _write(
        tmp_path / "records.xlsx",
        {
            "پرونده‌ها": [
                ["گزارش تیر 1403"],
                [],
                ["شعبه", "تعداد پرونده"],
                ["الف", 10],
                ["الف", 10],
                ["ب", 20],
            ]
        },
    )
    totals = _write(
        tmp_path / "totals.xlsx",
        {
            "جزئیات": [
                ["گزارش تیر 1403"],
                [],
                ["شاخص", "تعداد"],
                ["ناحیه شمال", 100],
                ["ناحیه جنوب", 200],
                ["جمع کل", 300],
            ]
        },
    )
    analyses = [("records.xlsx", _analysis(settings, records)), ("totals.xlsx", _analysis(settings, totals))]
    control = DuplicateControlAnalyzer(settings).analyze_sources(analyses)
    report = analyze_multi_source(analyses, settings=settings, duplicate_control=control)
    assert any(item.kind == "record_identical" for item in report.duplicates)
    assert any(
        item["kind"] == "grand_total_of" and item["parent"] == "جمع کل"
        for item in report.aggregation_relations
    )
    assert all(not item.safe_to_aggregate for item in report.duplicates)


def test_engine_carries_configured_different_column_names_into_matches(
    settings, tmp_path: Path
) -> None:
    settings.synonyms = {"دسته بزه": "نوع جرم"}
    first = _write(
        tmp_path / "first.xlsx",
        {"گزارش": [["گزارش تیر 1403"], [], ["نوع جرم", "تعداد"], ["سرقت", 10], ["ضرب", 20]]},
    )
    second = _write(
        tmp_path / "second.xlsx",
        {"گزارش": [["گزارش تیر 1403"], [], ["دسته بزه", "تعداد"], ["سرقت", 12], ["ضرب", 22]]},
    )
    analysis_a = _analysis(settings, first)
    analysis_b = _analysis(settings, second)
    matching = match_across_sources(
        settings, [("first.xlsx", analysis_a), ("second.xlsx", analysis_b)]
    )
    report = analyze_multi_source(
        [("first.xlsx", analysis_a), ("second.xlsx", analysis_b)],
        settings=settings,
        matching=matching,
    )
    pairs = [
        item
        for item in report.matches
        if {item.field_a, item.field_b} == {"نوع جرم", "دسته بزه"}
        and item.source_a != item.source_b
    ]
    assert pairs, "configured synonym mapping did not reach the multi-source report"
    assert pairs[0].decision == "matched"
    assert pairs[0].comparable is True


def test_missing_period_side_is_recorded_as_missing_not_zero(
    settings, tmp_path: Path
) -> None:
    source = _write(
        tmp_path / "missing.xlsx",
        {
            "شاخص": [
                ["گزارش شاخص‌ها"],
                [],
                ["شاخص", "1404", "1405"],
                ["تعداد پرونده", None, 50],
                ["تعداد پرونده مختومه", 10, 20],
            ]
        },
    )
    analysis = _analysis(settings, source)
    comparison = next(
        item for item in analysis.indicator_periods.comparisons if item.indicator == "تعداد پرونده"
    )
    assert comparison.previous is None
    assert comparison.current == Decimal("50")
    assert comparison.percent is None
    assert comparison.status == "previous_missing"
    report = analyze_multi_source(
        [("missing.xlsx", analysis)],
        settings=settings,
        indicator_periods=analysis.indicator_periods,
    )
    period_change = next(
        item for item in report.comparisons if item.indicator == "تعداد پرونده"
    )
    assert period_change.kind == "period_change"
    assert period_change.value_a is None
    assert period_change.percent is None


def test_document_domain_comes_from_word_evidence(settings, tmp_path: Path) -> None:
    word_path = tmp_path / "pattern.docx"
    document = Document()
    document.add_heading("الگوی گزارش تصادفات", level=1)
    document.add_paragraph("ساختار گزارش قبلی؛ داده جاری در این سند نیست.")
    document.save(word_path)
    extracted = DocumentReader(settings).read(word_path)
    report = analyze_multi_source([], settings=settings, documents=[extracted])
    source = report.sources[0]
    assert source.is_report_pattern is True
    assert source.domain == "accident"
    assert source.domain_label == "تصادفات"


def test_accident_and_violation_folder_report_is_grounded(
    settings, tmp_path: Path
) -> None:
    accidents = _annual_accidents(tmp_path / "accidents.xlsx")
    violations = _violations(tmp_path / "violations.xlsx")
    word_path = tmp_path / "old.docx"
    document = Document()
    document.add_heading("الگوی گزارش تصادفات و تخلفات", level=1)
    document.add_paragraph("این سند الگوی ساختار است و آمار جاری ندارد.")
    document.save(word_path)
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[accidents, violations, word_path],
        request="وضعیت تصادفات و تخلفات، تفاوت‌ها و ارتباط احتمالی را تحلیل کن",
        use_ai=False,
        output=tmp_path / "out" / "accidents.docx",
    )
    assert result.status in {"completed", "completed_with_warnings"}
    assert result.multi_source is not None
    domains = {source.name: source.domain for source in result.multi_source.sources}
    assert domains["accidents.xlsx"] == "accident"
    assert domains["violations.xlsx"] == "violation"
    assert domains["old.docx"] == "accident"
    assert result.accident_semantics is not None and result.accident_semantics.tables
    assert len(result.reasoning.recommendations) >= 10
    assert all(
        item.problem and item.evidence and item.analysis and item.action
        and item.responsible_unit and item.success_metric
        for item in result.reasoning.recommendations
    )
    assert any("علت‌ومعلول" in item for item in result.reasoning.limitations)
    assert any(item.statement_type == "hypothesis" for item in result.reasoning.hypotheses)
    assert any("هم‌بستگی" in item.text or "هم‌زمان" in item.text for item in result.reasoning.hypotheses)
    from docx import Document as ReopenDocument

    reopened = ReopenDocument(result.output_path)
    text = "\n".join(paragraph.text for paragraph in reopened.paragraphs)
    assert "پیشنهادهای مدیریتی" in text or "پیشنهاد" in text


def test_domain_loan_isolation_from_accident_and_finance(
    settings, tmp_path: Path
) -> None:
    loan = _write(
        tmp_path / "loan.xlsx",
        {
            "وام": [
                ["گزارش وام"],
                [],
                ["شعبه", "مبلغ وام", "قسط"],
                ["الف", 1000, 100],
                ["ب", 2000, 200],
            ]
        },
    )
    finance = _write(
        tmp_path / "finance.xlsx",
        {
            "مالی": [
                ["گزارش مالی"],
                [],
                ["شعبه", "هزینه"],
                ["الف", 1000],
                ["ب", 2000],
            ]
        },
    )
    accident = _annual_accidents(tmp_path / "accident.xlsx")
    loan_domain = _analysis(settings, loan).domain
    finance_domain = _analysis(settings, finance).domain
    accident_domain = _analysis(settings, accident).domain
    assert loan_domain.primary == "loan"
    assert loan_domain.loan_allowed is True
    assert finance_domain.primary == "finance"
    assert finance_domain.loan_allowed is False
    assert accident_domain.primary == "accident"
    assert accident_domain.loan_allowed is False
    assert "واژگان وام" in accident_domain.prompt_hint()
