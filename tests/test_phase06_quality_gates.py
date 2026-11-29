"""Phase 06: one quality-gate and delivery-status contract.

Every test uses real openpyxl workbooks and the real workflows.  Faults are
injected only by removing an already-built piece of evidence, so the gate path
itself stays the production path.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook, load_workbook

from local_office_ai.ai.analyzer import AIOutcome
from local_office_ai.ai.response_validator import ValidatedResponse
from local_office_ai.ai.telemetry import (
    AI_ANALYSIS_COMPLETED,
    AI_ANALYSIS_FAILED,
    AI_ANALYSIS_PARTIAL,
    OFFLINE_RULE_BASED_ANALYSIS,
)
from local_office_ai.app.coordinator import Coordinator
from local_office_ai.app.document_set_workflow import DocumentSetWorkflow
from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow, WorkflowOptions
from local_office_ai.core.models import AnalysisResult
from local_office_ai.quality import (
    GateStage,
    GateStatus,
    QualityGate,
    RunStatus,
    exit_code_for_run_status,
    request_requires_ai,
    run_status_from_gate,
)
from local_office_ai.quality.status import (
    AI_COMPLETED,
    AI_FAILED,
    AI_NOT_REQUESTED,
    AI_OFFLINE_ONLY,
    AI_PARTIAL,
    ExitCode,
    resolve_ai_status,
)
from local_office_ai.ui.cli import main


def _workbook(path: Path, *, two_years: bool = False) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "آمار"
    sheet.append(["گزارش عملکرد 1404"])
    if two_years:
        sheet.append(["شاخص", "تعداد 1403", "تعداد 1404"])
        sheet.append(["تصادفات", 120, 150])
        sheet.append(["تخلفات", 80, 95])
    else:
        sheet.append(["شاخص", "تعداد"])
        sheet.append(["تصادفات", 150])
        sheet.append(["تخلفات", 95])
    workbook.save(path)
    return path


def _analysis(settings, path: Path) -> AnalysisResult:
    return ExcelIntelligenceWorkflow(settings).analyze_only(path, request="گزارش مدیریتی")


def _indicator_workbook(path: Path, rows: list[tuple[str, int, int]]) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "آمار"
    sheet.append(["گزارش شاخص‌ها"])
    sheet.append(["شاخص", "تعداد 1403", "تعداد 1404"])
    for indicator, old, current in rows:
        sheet.append([indicator, old, current])
    workbook.save(path)
    return path


# ---------------------------------------------------------------------- #
# Delivery vocabulary
# ---------------------------------------------------------------------- #
def test_run_status_vocabulary_and_exit_codes() -> None:
    assert {status.value for status in RunStatus} == {
        "completed",
        "completed_with_warnings",
        "partially_completed",
        "failed",
        "blocked",
    }
    assert exit_code_for_run_status(RunStatus.COMPLETED) == 0
    assert exit_code_for_run_status(RunStatus.COMPLETED_WITH_WARNINGS) == 0
    assert exit_code_for_run_status(RunStatus.PARTIALLY_COMPLETED) == 3
    assert exit_code_for_run_status(RunStatus.FAILED) == 4
    assert exit_code_for_run_status(RunStatus.BLOCKED) == 5
    assert exit_code_for_run_status("unknown") == int(ExitCode.FAILED)
    assert int(ExitCode.USAGE) == 2


def test_run_status_never_claims_success_for_a_bad_gate() -> None:
    from local_office_ai.quality import GateFinding, GateStageResult, QualityGateReport

    def report(status: GateStatus = GateStatus.PASS) -> QualityGateReport:
        return QualityGateReport(
            stages=[
                GateStageResult(stage=stage, status=status, summary="")
                for stage in GateStage
            ]
        )

    def set_status(report, stage: GateStage, status: GateStatus) -> None:
        next(item for item in report.stages if item.stage is stage).status = status

    clean = report()
    assert run_status_from_gate(clean) is RunStatus.COMPLETED

    warning = report()
    set_status(warning, GateStage.STATISTICAL_VALIDITY, GateStatus.WARNING)
    assert run_status_from_gate(warning) is RunStatus.COMPLETED_WITH_WARNINGS

    failed = report()
    set_status(failed, GateStage.STATISTICAL_VALIDITY, GateStatus.FAIL)
    assert run_status_from_gate(failed) is RunStatus.COMPLETED_WITH_WARNINGS

    blocked = report()
    set_status(blocked, GateStage.SOURCE_AVAILABILITY, GateStatus.FAIL)
    blocked.stages[0].checks.append(
        GateFinding(code="critical", status=GateStatus.FAIL, message="", blocking=True)
    )
    assert blocked.blocked is True
    assert run_status_from_gate(blocked) is RunStatus.BLOCKED

    assert run_status_from_gate(clean, output_present=False) is RunStatus.PARTIALLY_COMPLETED
    assert run_status_from_gate(clean, input_unchanged=False) is RunStatus.FAILED
    assert run_status_from_gate(None) is RunStatus.FAILED


# ---------------------------------------------------------------------- #
# QG-02: AI participation
# ---------------------------------------------------------------------- #
def test_ai_status_vocabulary_maps_every_state() -> None:
    assert resolve_ai_status(None, requested=False) == AI_NOT_REQUESTED
    assert resolve_ai_status(AI_ANALYSIS_COMPLETED, requested=True) == AI_COMPLETED
    assert resolve_ai_status(AI_ANALYSIS_PARTIAL, requested=True) == AI_PARTIAL
    assert resolve_ai_status(AI_ANALYSIS_FAILED, requested=True) == AI_FAILED
    assert resolve_ai_status(OFFLINE_RULE_BASED_ANALYSIS, requested=True) == AI_OFFLINE_ONLY
    assert resolve_ai_status(OFFLINE_RULE_BASED_ANALYSIS, requested=False) == AI_NOT_REQUESTED


def test_gate_records_ai_participation_and_required_failure_is_partial(
    settings, tmp_path: Path
) -> None:
    analysis = _analysis(settings, _workbook(tmp_path / "data.xlsx"))
    gate = QualityGate().evaluate(
        analysis,
        source_path=analysis.meta.path,
        ai_status=AI_ANALYSIS_FAILED,
        ai_requested=True,
        ai_required=False,
        request="گزارش مدیریتی",
    )
    stage = gate.stage(GateStage.AI_PARTICIPATION)
    assert stage is not None
    assert stage.status is GateStatus.FAIL
    assert stage.evidence["ai_status"] == AI_FAILED
    assert stage.evidence["required"] is False
    assert run_status_from_gate(gate) is RunStatus.COMPLETED_WITH_WARNINGS

    required = QualityGate().evaluate(
        analysis,
        source_path=analysis.meta.path,
        ai_status=AI_ANALYSIS_FAILED,
        ai_requested=True,
        ai_required=True,
        request="با هوش مصنوعی تحلیل کن",
    )
    assert required.stage(GateStage.AI_PARTICIPATION).status is GateStatus.FAIL
    assert run_status_from_gate(required) is RunStatus.PARTIALLY_COMPLETED

    offline = QualityGate().evaluate(
        analysis,
        source_path=analysis.meta.path,
        ai_status=OFFLINE_RULE_BASED_ANALYSIS,
        ai_requested=True,
        request="گزارش مدیریتی",
    )
    assert offline.stage(GateStage.AI_PARTICIPATION).status is GateStatus.WARNING

    required_offline = QualityGate().evaluate(
        analysis,
        source_path=analysis.meta.path,
        ai_status=OFFLINE_RULE_BASED_ANALYSIS,
        ai_requested=True,
        ai_required=True,
        request="گزارش مدیریتی",
    )
    assert required_offline.stage(GateStage.AI_PARTICIPATION).status is GateStatus.FAIL
    assert run_status_from_gate(required_offline) is RunStatus.PARTIALLY_COMPLETED

    required_but_off = QualityGate().evaluate(
        analysis,
        source_path=analysis.meta.path,
        ai_requested=False,
        ai_required=True,
        request="گزارش مدیریتی",
    )
    assert required_but_off.stage(GateStage.AI_PARTICIPATION).status is GateStatus.FAIL
    assert run_status_from_gate(required_but_off) is RunStatus.PARTIALLY_COMPLETED


def test_request_requires_ai_only_for_explicit_model_requests() -> None:
    assert request_requires_ai("با هوش مصنوعی این گزارش را تحلیل کن")
    assert request_requires_ai("Qwen را در تحلیل دخالت بده")
    assert not request_requires_ai("گزارش مدیریتی تخلفات")
    assert not request_requires_ai("بدون هوش مصنوعی گزارش را بساز")
    assert not request_requires_ai("")


# ---------------------------------------------------------------------- #
# QG-03: request fulfillment
# ---------------------------------------------------------------------- #
def test_unfulfilled_comparison_is_partial_not_success(settings, tmp_path: Path) -> None:
    source = _workbook(tmp_path / "one-year.xlsx")
    result = Coordinator(settings).run(
        source,
        use_ai=False,
        request="مقایسه 1404 با 1403",
        output=tmp_path / "report.xlsx",
    )
    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert exit_code_for_run_status(result.status) == 3
    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage is not None
    assert stage.status is GateStatus.FAIL
    assert result.quality_gate.blocked is False
    assert Path(result.output_path).is_file()


def test_two_year_comparison_request_is_fulfilled(settings, tmp_path: Path) -> None:
    source = _workbook(tmp_path / "two-years.xlsx", two_years=True)
    result = Coordinator(settings).run(
        source,
        use_ai=False,
        request="مقایسه 1404 با 1403",
        output=tmp_path / "report.xlsx",
    )
    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage is not None
    assert stage.status is GateStatus.PASS
    assert result.status in {
        RunStatus.COMPLETED.value,
        RunStatus.COMPLETED_WITH_WARNINGS.value,
    }


# ---------------------------------------------------------------------- #
# QG-01: pre-production gate and final gate
# ---------------------------------------------------------------------- #
def test_output_and_integrity_are_not_evaluated_before_generation(
    settings, tmp_path: Path
) -> None:
    analysis = _analysis(settings, _workbook(tmp_path / "data.xlsx"))
    pre = QualityGate().evaluate(
        analysis,
        source_path=analysis.meta.path,
        request="گزارش مدیریتی",
    )
    assert pre.finalized is False
    assert pre.stage(GateStage.OUTPUT_FORMAT) is None
    assert pre.stage(GateStage.DOCUMENT_INTEGRITY) is None
    assert GateStage.OUTPUT_FORMAT in pre.missing_stages
    assert GateStage.DOCUMENT_INTEGRITY in pre.missing_stages
    assert pre.stage(GateStage.AI_PARTICIPATION) is None
    assert pre.stage(GateStage.REQUEST_FULFILLMENT) is not None


def test_pre_production_block_stops_report_generation(settings, tmp_path: Path) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    output = tmp_path / "blocked.xlsx"

    class MissingExtraction(ExcelIntelligenceWorkflow):
        def _analyze(self, *args, **kwargs):
            analysis = super()._analyze(*args, **kwargs)
            analysis.extraction = None
            analysis.quality_gate = QualityGate().evaluate(
                analysis,
                source_path=analysis.meta.path,
                provenance=analysis.provenance,
                request="گزارش مدیریتی",
            )
            return analysis

    result = MissingExtraction(settings).run(
        WorkflowOptions(source=source, use_ai=False, output_path=output)
    )
    assert result.status == RunStatus.BLOCKED.value
    assert result.output_path == ""
    assert result.report is None
    assert not output.exists()
    assert result.quality_gate.blocked is True
    assert result.quality_gate.stage(GateStage.EXTRACTION_COMPLETENESS).status is GateStatus.FAIL


def test_final_gate_contains_all_stages_and_keeps_the_pre_gate(
    settings, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    result = Coordinator(settings).run(
        source, use_ai=False, output=tmp_path / "report.xlsx"
    )
    gate = result.quality_gate
    names = {stage.stage for stage in gate.stages}
    assert names == set(GateStage)
    assert gate.finalized is True
    assert gate.pre_production is not None
    assert gate.run_status == result.status
    assert gate.stage(GateStage.OUTPUT_FORMAT).status is GateStatus.PASS
    assert gate.stage(GateStage.DOCUMENT_INTEGRITY).status is GateStatus.PASS
    completeness = gate.stage(GateStage.REPORT_COMPLETENESS)
    assert completeness is not None
    assert completeness.status is GateStatus.PASS
    assert completeness.evidence["content_validated"] is True
    assert completeness.evidence["sheets"]
    assert gate.stage(GateStage.AI_PARTICIPATION).evidence["ai_status"] == AI_NOT_REQUESTED


# ---------------------------------------------------------------------- #
# Document-set path uses the same gate
# ---------------------------------------------------------------------- #
def test_document_set_uses_shared_gate_and_offline_is_explicit(
    settings, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    result = DocumentSetWorkflow(settings).run(
        paths=[source],
        request="منابع را خلاصه کن",
        use_ai=False,
        output=tmp_path / "mixed.xlsx",
    )
    gate = result.quality_gate
    assert gate is not None
    assert {stage.stage for stage in gate.stages} == set(GateStage)
    assert gate.finalized is True
    assert gate.stage(GateStage.AI_PARTICIPATION).evidence["ai_status"] == AI_NOT_REQUESTED
    assert gate.stage(GateStage.OUTPUT_FORMAT).status is GateStatus.PASS
    assert gate.stage(GateStage.DOCUMENT_INTEGRITY).status is GateStatus.PASS
    assert gate.run_status == result.status
    assert result.status in {
        RunStatus.COMPLETED.value,
        RunStatus.COMPLETED_WITH_WARNINGS.value,
    }
    assert Path(result.output_path).is_file()


def test_folder_final_gate_includes_output_and_document_integrity(
    settings, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    output = tmp_path / "folder-report.xlsx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[source],
        output=output,
        use_ai=False,
    )
    gate = result.quality_gate
    assert gate is not None
    assert {stage.stage for stage in gate.stages} == set(GateStage)
    assert gate.finalized is True
    assert gate.stage(GateStage.OUTPUT_FORMAT).status is GateStatus.PASS
    assert gate.stage(GateStage.DOCUMENT_INTEGRITY).status is GateStatus.PASS
    assert gate.stage(GateStage.DOCUMENT_INTEGRITY).evidence["output_format"] == "xlsx"
    assert gate.run_status == result.status
    assert output.is_file()


def test_source_integrity_failure_is_traceable(settings, tmp_path: Path) -> None:
    analysis = _analysis(settings, _workbook(tmp_path / "data.xlsx"))
    gate = QualityGate().evaluate(
        analysis,
        source_path=analysis.meta.path,
        request="گزارش مدیریتی",
        source_integrity=False,
    )
    stage = gate.stage(GateStage.SOURCE_INTEGRITY)
    assert stage is not None
    assert stage.status is GateStatus.FAIL
    assert stage.evidence["input_unchanged"] is False
    assert stage.evidence["source_integrity"] == "FAIL"
    assert gate.blocked is False
    assert run_status_from_gate(gate, input_unchanged=False) is RunStatus.FAILED


def test_folder_report_states_offline_ai_explicitly(
    settings, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[source],
        output=tmp_path / "folder-report.xlsx",
        use_ai=False,
    )
    assert result.input_unchanged is True
    assert result.quality_gate.stage(GateStage.SOURCE_INTEGRITY).evidence[
        "input_unchanged"
    ] is True
    workbook = load_workbook(result.output_path, read_only=True)
    try:
        sheet = workbook["خلاصه پوشه"]
        rows = {
            str(row[0].value or ""): str(row[1].value or "")
            for row in sheet.iter_rows(min_row=1, max_col=2)
        }
    finally:
        workbook.close()
    assert "قاعده‌محور" in rows["وضعیت تحلیل هوش مصنوعی"]
    assert "مدل درخواست نشد" in rows["حالت اجرای مدل"]


def test_folder_docx_states_offline_ai_explicitly(
    settings, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    output = tmp_path / "folder-report.docx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[source],
        output=output,
        use_ai=False,
    )
    assert output.is_file()
    document = Document(output)
    text = "\n".join(
        [paragraph.text for paragraph in document.paragraphs]
        + [
            cell.text
            for table in document.tables
            for row in table.rows
            for cell in row.cells
        ]
    )
    assert "وضعیت تحلیل هوش مصنوعی" in text
    assert "قاعده‌محور" in text
    assert result.quality_gate.stage(GateStage.AI_PARTICIPATION).status is GateStatus.PASS


# ---------------------------------------------------------------------- #
# End-to-end three-source acceptance
# ---------------------------------------------------------------------- #
def test_three_source_folder_produces_word_and_analytical_excel(
    settings, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    accidents = _indicator_workbook(
        tmp_path / "accidents.xlsx",
        [("تصادفات", 120, 150), ("تلفات", 12, 15)],
    )
    violations = _indicator_workbook(
        tmp_path / "violations.xlsx",
        [("تخلفات", 80, 95), ("جرایم", 40, 55)],
    )
    old_report = tmp_path / "old-report.docx"
    document = Document()
    document.add_heading("الگوی گزارش قبلی", level=1)
    document.add_paragraph("ساختار گزارش قبلی؛ آمار 1402 و 1401 تاریخی است.")
    document.save(old_report)

    calls: list[str] = []

    def fake_analyze(self, analysis, **kwargs):
        calls.append(str(kwargs.get("question") or ""))
        return AIOutcome(
            mode="model",
            response=ValidatedResponse(
                summary="شاخص‌های دو منبع با مقادیر Python مقایسه شد.",
                findings=["مقایسه تصادفات و تخلفات در دو دوره ثبت شد."],
                recommendations=["شاخص مشترک برای گزارش بعدی تصویب شود."],
            ),
            model="qwen-test",
            status=AI_ANALYSIS_COMPLETED,
            telemetry=[
                {
                    "request_id": "REQ-06",
                    "used_in_output": True,
                    "model": "qwen-test",
                }
            ],
        )

    monkeypatch.setattr(
        "local_office_ai.app.folder_workflow.AIAnalyzer.analyze", fake_analyze
    )
    word_output = tmp_path / "out" / "multi-source.docx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[accidents, violations, old_report],
        request="تصادفات و تخلفات را در دو سال مقایسه کن",
        use_ai=True,
        output=word_output,
    )
    assert calls
    assert word_output.is_file()
    gate = result.quality_gate
    assert gate is not None and gate.finalized is True
    assert {stage.stage for stage in gate.stages} == set(GateStage)
    assert gate.stage(GateStage.AI_PARTICIPATION).evidence["ai_status"] == AI_COMPLETED
    assert gate.stage(GateStage.OUTPUT_FORMAT).status is GateStatus.PASS
    assert gate.stage(GateStage.DOCUMENT_INTEGRITY).status is GateStatus.PASS
    assert gate.stage(GateStage.REPORT_COMPLETENESS).status is GateStatus.PASS
    assert gate.stage(GateStage.REQUEST_FULFILLMENT).status is GateStatus.PASS
    assert gate.run_status == result.status
    statuses = {item.name: item.status for item in result.files}
    assert statuses["accidents.xlsx"] == "تحلیل شد"
    assert statuses["violations.xlsx"] == "تحلیل شد"
    assert statuses["old-report.docx"] == "خوانده شد"
    assert result.multi_source is not None
    assert result.multi_source.roles
    assert gate.provenance is not None
    assert result.evidence is not None and result.evidence.claims
    text = "\n".join(
        [paragraph.text for paragraph in Document(word_output).paragraphs]
        + [
            cell.text
            for table in Document(word_output).tables
            for row in table.rows
            for cell in row.cells
        ]
    )
    assert "accidents.xlsx" in text
    assert "violations.xlsx" in text
    assert "وضعیت تحلیل هوش مصنوعی" in text

    analytical_output = tmp_path / "out" / "multi-source.xlsx"
    excel_result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[accidents, violations, old_report],
        request="تصادفات و تخلفات را در دو سال مقایسه کن",
        use_ai=False,
        output=analytical_output,
        profile="analytical",
    )
    assert excel_result.quality_gate is not None
    assert excel_result.quality_gate.finalized is True
    assert excel_result.quality_gate.stage(
        GateStage.OUTPUT_FORMAT
    ).evidence["output_format"] == "xlsx"
    workbook = load_workbook(analytical_output, read_only=True)
    try:
        assert {"مقایسه چندمنبعی", "اعتبارسنجی و هشدارها", "ثبت شواهد"} <= set(
            workbook.sheetnames
        )
    finally:
        workbook.close()


# ---------------------------------------------------------------------- #
# CLI contract
# ---------------------------------------------------------------------- #
def test_cli_clean_run_returns_zero(project_root, tmp_path: Path) -> None:
    source = _workbook(tmp_path / "clean.xlsx")
    code = main(
        [
            "--root",
            str(project_root),
            "--file",
            str(source),
            "--no-ai",
            "--yes",
            "--quiet",
            "--output",
            str(tmp_path / "clean-report.xlsx"),
        ]
    )
    assert code == int(ExitCode.COMPLETED)


def test_cli_unfulfilled_request_returns_partial(project_root, tmp_path: Path) -> None:
    source = _workbook(tmp_path / "one-year.xlsx")
    output = tmp_path / "partial-report.xlsx"
    code = main(
        [
            "--root",
            str(project_root),
            "--file",
            str(source),
            "--no-ai",
            "--yes",
            "--quiet",
            "--request",
            "مقایسه 1404 با 1403",
            "--output",
            str(output),
        ]
    )
    assert code == int(ExitCode.PARTIALLY_COMPLETED)
    assert output.is_file()


# ---------------------------------------------------------------------- #
# CLI parser accepts the explicit requirement switch
# ---------------------------------------------------------------------- #
def test_cli_accepts_require_ai_switch() -> None:
    from local_office_ai.ui.cli import build_parser

    args = build_parser().parse_args(["--file", "data.xlsx", "--require-ai", "--no-ai", "--yes"])
    assert args.require_ai is True
