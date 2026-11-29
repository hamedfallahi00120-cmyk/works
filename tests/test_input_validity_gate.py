"""P0-02: an empty or non-analysable input is not a valid report.

The tests use real openpyxl workbooks and the production workflow.  They prove
the delivery-state contract, not just one boolean: a readable file with no
usable data table gets a diagnostic artifact, ``FAILED`` status, exit code 4 and
``can_claim_valid_report == False``; a real dataset keeps exit code 0.
"""

from __future__ import annotations

import openpyxl
from docx import Document

from local_office_ai.app.coordinator import Coordinator
from local_office_ai.app.document_set_workflow import DocumentSetWorkflow
from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.quality import (
    AnalysisValidity,
    DatasetState,
    GateStage,
    GateStageResult,
    GateStatus,
    QualityGateReport,
    RunStatus,
    exit_code_for_run_status,
    run_status_from_gate,
)
from local_office_ai.ui.cli import main

BANNER_SHEET = "هشدار — گزارش غیرتحلیلی"


def _run(settings, source, output):
    return Coordinator(settings, console=False).run(
        source, use_ai=False, output=output
    )


def _gate_rows(workbook):
    sheet = workbook["دروازه کیفیت"]
    return {
        str(row[0].value): row[1].value
        for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=2)
        if row[0].value is not None
    }


# --------------------------------------------------------------------------- #
# 1. Text-only input: readable file, no usable dataset
# --------------------------------------------------------------------------- #
def test_textonly_workbook_is_not_a_valid_report(settings, make_workbook, tmp_path):
    source = make_workbook(
        "textonly.xlsx",
        {
            "Sheet1": [
                ["گزارش وضعیت"],
                [],
                ["این فایل فقط متن توضیحی دارد و هیچ جدول داده‌ای ندارد."],
                ["تهیه‌کننده: واحد اداری"],
                ["تاریخ: 1404/01/01"],
            ]
        },
    )

    result = _run(settings, source, tmp_path / "textonly_out.xlsx")

    gate = result.quality_gate
    assert gate is not None
    assert result.status == "failed"
    assert exit_code_for_run_status(result.status) == 4
    assert gate.can_claim_valid_report is False
    assert gate.is_publishable is False
    assert gate.is_diagnostic_only is True
    assert gate.validity is not None
    assert gate.validity.file_opened is True
    assert gate.validity.data_extracted is False
    assert gate.validity.usable_dataset is False
    assert gate.validity.usable_blocks == 0
    assert gate.validity.usable_records == 0
    assert gate.validity.numerical_analysis is False
    assert gate.validity.request_fulfilled is True
    assert gate.validity.output_generated is True
    assert gate.validity.state is DatasetState.NO_EXTRACTION

    # The diagnostic artifact exists but is clearly labelled non-analytical.
    assert result.output_path
    workbook = openpyxl.load_workbook(result.output_path)
    assert BANNER_SHEET in workbook.sheetnames
    assert workbook.sheetnames[0] == BANNER_SHEET
    assert "غیرقابل انتشار" in workbook.properties.title
    assert "غیرتحلیلی" in workbook.properties.title
    banner = workbook[BANNER_SHEET]
    assert "گزارش تحلیلی معتبر نیست" in str(banner["A1"].value)
    assert "قابل انتشار" in str(banner["A2"].value)
    gate_rows = _gate_rows(workbook)
    assert gate_rows["ادعای گزارش معتبر"] == "خیر"
    assert gate_rows["قابل انتشار"] == "خیر"
    assert gate_rows["وضعیت مجموعه داده"] == "داده‌ای استخراج نشد"
    workbook.close()


def test_textonly_analysis_reports_diagnostic_only(settings, make_workbook):
    source = make_workbook(
        "textonly_analysis.xlsx",
        {"Sheet1": [["فقط یک یادداشت"]]},
    )

    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(source)

    assert analysis.primary_table is None
    gate = analysis.quality_gate
    assert gate is not None
    assert gate.can_claim_valid_report is False
    assert gate.is_diagnostic_only is True
    assert gate.validity.file_opened is True
    assert gate.validity.data_extracted is False
    assert gate.validity.usable_dataset is False
    assert gate.validity.numerical_analysis is False
    assert gate.validity.output_generated is False


# --------------------------------------------------------------------------- #
# 2. A detected block with no usable record
# --------------------------------------------------------------------------- #
def test_block_without_usable_record_is_not_a_dataset(settings, make_workbook, tmp_path):
    # The engine detects a block here, but the only non-header row is not
    # classified as a data record, so no usable dataset exists.
    source = make_workbook(
        "header_only.xlsx",
        {"داده": [["شرح", "مبلغ"], ["اجاره", 100]]},
    )

    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(source)
    gate = analysis.quality_gate
    assert gate.validity.data_extracted is True
    assert gate.validity.usable_dataset is False
    assert gate.validity.usable_records == 0
    assert gate.validity.state is DatasetState.EMPTY

    result = _run(settings, source, tmp_path / "header_only_out.xlsx")
    assert result.status == "failed"
    assert exit_code_for_run_status(result.status) == 4
    assert result.quality_gate.can_claim_valid_report is False


def test_totals_only_workbook_is_not_a_dataset(settings, make_workbook, tmp_path):
    source = make_workbook(
        "totals_only.xlsx",
        {"داده": [["شرح", "مبلغ"], ["جمع کل", 0]]},
    )

    result = _run(settings, source, tmp_path / "totals_only_out.xlsx")

    assert result.status == "failed"
    assert exit_code_for_run_status(result.status) == 4
    assert result.quality_gate.validity.usable_dataset is False
    assert result.quality_gate.can_claim_valid_report is False


# --------------------------------------------------------------------------- #
# 3. A valid workbook keeps its successful behaviour
# --------------------------------------------------------------------------- #
def test_valid_workbook_keeps_success(settings, make_workbook, tmp_path):
    source = make_workbook(
        "valid.xlsx",
        {
            "هزینه‌ها": [
                ["شرح", "مبلغ"],
                ["اجاره", 100],
                ["برق", 200],
                ["آب", 300],
                ["جمع کل", 600],
            ]
        },
    )

    result = _run(settings, source, tmp_path / "valid_out.xlsx")

    gate = result.quality_gate
    assert result.status == "completed"
    assert exit_code_for_run_status(result.status) == 0
    assert gate.can_claim_valid_report is True
    assert gate.is_publishable is True
    assert gate.has_analytical_dataset is True
    assert gate.is_diagnostic_only is False
    assert gate.validity.usable_dataset is True
    assert gate.validity.usable_records >= 3
    assert gate.validity.numerical_analysis is True

    workbook = openpyxl.load_workbook(result.output_path)
    assert BANNER_SHEET not in workbook.sheetnames
    assert "غیرقابل انتشار" not in (workbook.properties.title or "")
    gate_rows = _gate_rows(workbook)
    assert gate_rows["ادعای گزارش معتبر"] == "بله"
    assert gate_rows["قابل انتشار"] == "در انتظار سند نهایی"
    assert gate_rows["وضعیت مجموعه داده"] == "مجموعه داده قابل تحلیل موجود است"
    workbook.close()


def test_recoverable_data_quality_warning_is_not_fatal(settings, make_workbook, tmp_path):
    # One negative value is a warning, not a missing dataset.
    source = make_workbook(
        "warning.xlsx",
        {
            "هزینه‌ها": [
                ["شرح", "مبلغ"],
                ["اجاره", 100],
                ["برق", -50],
                ["آب", 300],
            ]
        },
    )

    result = _run(settings, source, tmp_path / "warning_out.xlsx")

    assert result.status == "completed_with_warnings"
    assert exit_code_for_run_status(result.status) == 0
    assert result.quality_gate.validity.usable_dataset is True
    assert result.quality_gate.can_claim_valid_report is True
    assert result.quality_gate.is_complete_success is False


# --------------------------------------------------------------------------- #
# 4. The status contract distinguishes the two states
# --------------------------------------------------------------------------- #
def test_status_contract_fails_a_non_usable_dataset() -> None:
    def report(validity: AnalysisValidity | None) -> QualityGateReport:
        return QualityGateReport(
            stages=[
                GateStageResult(stage=stage, status=GateStatus.PASS, summary="")
                for stage in (
                    GateStage.SOURCE_AVAILABILITY,
                    GateStage.FILE_READABILITY,
                    GateStage.EXTRACTION_COMPLETENESS,
                    GateStage.BLOCK_DETECTION,
                )
            ],
            validity=validity,
        )

    empty = report(
        AnalysisValidity(
            file_opened=True,
            data_extracted=False,
            usable_dataset=False,
        )
    )
    assert empty.can_claim_valid_report is False
    assert empty.is_diagnostic_only is True
    assert empty.analysis_state is DatasetState.NO_EXTRACTION
    assert run_status_from_gate(empty) is RunStatus.FAILED
    assert exit_code_for_run_status(run_status_from_gate(empty)) == 4

    usable = report(
        AnalysisValidity(
            file_opened=True,
            data_extracted=True,
            usable_dataset=True,
            usable_records=3,
        )
    )
    assert usable.can_claim_valid_report is True
    assert run_status_from_gate(usable) is RunStatus.COMPLETED


# --------------------------------------------------------------------------- #
# 5. CLI exit code
# --------------------------------------------------------------------------- #
def test_cli_returns_failure_for_a_text_only_workbook(
    project_root, make_workbook, tmp_path
):
    source = make_workbook(
        "cli_textonly.xlsx",
        {"Sheet1": [["فقط یادداشت"], ["بدون جدول"]]},
    )
    output = tmp_path / "cli_textonly_out.xlsx"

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
            str(output),
        ]
    )

    assert code == 4
    assert output.exists()
    workbook = openpyxl.load_workbook(output)
    assert BANNER_SHEET in workbook.sheetnames
    workbook.close()


# --------------------------------------------------------------------------- #
# 6. Folder and document-set artifacts follow the same contract
# --------------------------------------------------------------------------- #
def _write_text_only(path) -> None:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "گزارش وضعیت"
    sheet["A3"] = "این فایل فقط متن توضیحی دارد."
    workbook.save(path)


def test_folder_with_only_text_only_workbook_is_not_valid(settings, tmp_path):
    folder = tmp_path / "folder"
    folder.mkdir()
    _write_text_only(folder / "textonly.xlsx")

    result = FolderWorkflow(settings).run(
        folder, use_ai=False, output=tmp_path / "folder_out.xlsx"
    )

    assert result.status == "failed"
    assert exit_code_for_run_status(result.status) == 4
    assert result.quality_gate.can_claim_valid_report is False
    assert result.quality_gate.validity.usable_dataset is False
    workbook = openpyxl.load_workbook(result.output_path)
    assert workbook.sheetnames[0] == BANNER_SHEET
    assert "غیرقابل انتشار" in workbook.properties.title
    workbook.close()


def test_document_set_with_only_text_only_workbook_is_not_valid(settings, make_workbook, tmp_path):
    source = make_workbook(
        "ds_textonly.xlsx",
        {"Sheet1": [["گزارش"], ["فقط متن"]]},
    )

    result = DocumentSetWorkflow(settings).run(
        paths=[source], use_ai=False, output=tmp_path / "ds_out.xlsx"
    )

    assert result.status == "failed"
    assert exit_code_for_run_status(result.status) == 4
    assert result.quality_gate.can_claim_valid_report is False
    workbook = openpyxl.load_workbook(result.output_path)
    assert workbook.sheetnames[0] == BANNER_SHEET
    assert "غیرقابل انتشار" in workbook.properties.title
    workbook.close()


def test_word_only_document_set_is_not_invalidated_by_excel_validity(settings, tmp_path):
    """A Word/PDF-only run has no Excel analysis; Excel validity must not apply."""

    document = Document()
    document.add_heading("گزارش فعالیت", level=1)
    document.add_paragraph("متن توضیحی درباره فعالیت اداری.")
    table = document.add_table(rows=3, cols=2)
    table.cell(0, 0).text = "شرح"
    table.cell(0, 1).text = "مبلغ"
    table.cell(1, 0).text = "اجاره"
    table.cell(1, 1).text = "100"
    table.cell(2, 0).text = "برق"
    table.cell(2, 1).text = "200"
    source = tmp_path / "word_only.docx"
    document.save(source)

    result = DocumentSetWorkflow(settings).run(
        paths=[source], use_ai=False, output=tmp_path / "word_out.xlsx"
    )

    assert result.quality_gate.validity is None
    assert result.status in {"completed", "completed_with_warnings"}
    assert exit_code_for_run_status(result.status) == 0
    assert result.quality_gate.can_claim_valid_report is True
    workbook = openpyxl.load_workbook(result.output_path)
    assert BANNER_SHEET not in workbook.sheetnames
    workbook.close()

