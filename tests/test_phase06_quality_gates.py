"""Phase 06: one quality-gate and delivery-status contract.

Every test uses real openpyxl workbooks and the real workflows.  Faults are
injected only by removing an already-built piece of evidence, so the gate path
itself stays the production path.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook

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


# ---------------------------------------------------------------------- #
# CLI exit-code contract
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
