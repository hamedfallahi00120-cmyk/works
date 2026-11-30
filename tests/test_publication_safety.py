"""P0-04: a partial, failed or blocked analysis is never a normal report.

The tests read the delivered artifact itself.  A partial DOCX must carry the
front-page notice, a partial XLSX must carry a front status sheet, a blocked run
must not leave a final artifact behind, and a completed run must stay unchanged.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook, load_workbook

from local_office_ai.app.coordinator import Coordinator
from local_office_ai.app.document_set_workflow import DocumentSetWorkflow
from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.quality import GateStage, GateStatus
from local_office_ai.quality.gate import QualityGate
from local_office_ai.quality.models import GateFinding, GateStageResult
from local_office_ai.quality.status import RunStatus
from local_office_ai.reporting.publication import (
    INCOMPLETE_NOTICE_EN,
    STATUS_SHEET_NAME,
    publish_artifact,
)

REQUEST = "مقایسه 1404 با 1403"


def _year_columns(path: Path, years: tuple[int, ...] = (1403, 1404)) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "شاخص‌ها"
    sheet.append(["گزارش شاخص‌ها"])
    sheet.append(["شاخص", *years])
    for indicator, *values in (
        ("شاخص الف", 1200, 1350),
        ("شاخص ب", 800, 700),
    ):
        sheet.append([indicator, *values[: len(years)]])
    workbook.save(path)
    return path


def _notice_in_docx(path: Path) -> bool:
    document = Document(str(path))
    return any(paragraph.text.strip() == INCOMPLETE_NOTICE_EN for paragraph in document.paragraphs)


def _status_sheet(path: Path) -> str | None:
    workbook = load_workbook(path, read_only=True)
    try:
        return workbook.sheetnames[0] if workbook.sheetnames else None
    finally:
        workbook.close()


# --------------------------------------------------------------------------- #
# Partial delivery: single file
# --------------------------------------------------------------------------- #
def test_partial_docx_has_front_page_notice(settings, tmp_path: Path) -> None:
    source = _year_columns(tmp_path / "one-year.xlsx", years=(1403,))
    output = tmp_path / "partial.docx"

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert output.is_file()
    assert result.output_path == str(output)
    assert result.quality_gate.output_path == str(output)
    assert result.report.validation.path == str(output)
    integrity = next(
        stage
        for stage in result.quality_gate.stages
        if stage.stage is GateStage.DOCUMENT_INTEGRITY
    )
    assert integrity.evidence["path"] == str(output)
    assert integrity.evidence["validation"]["path"] == str(output)
    document = Document(str(output))
    assert document.paragraphs[0].text == INCOMPLETE_NOTICE_EN
    assert any("وضعیت اجرا" in paragraph.text for paragraph in document.paragraphs)
    # The numerical report is preserved behind the notice.
    assert any("شاخص" in paragraph.text for paragraph in document.paragraphs)


def test_partial_xlsx_has_front_status_sheet(settings, tmp_path: Path) -> None:
    source = _year_columns(tmp_path / "one-year.xlsx", years=(1403,))
    output = tmp_path / "partial.xlsx"

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert output.is_file()
    assert _status_sheet(output) == STATUS_SHEET_NAME
    workbook = load_workbook(output, read_only=True)
    try:
        assert workbook[STATUS_SHEET_NAME]["A1"].value == INCOMPLETE_NOTICE_EN
        # The evidence sheets are still present.
        assert len(workbook.sheetnames) > 2
    finally:
        workbook.close()


# --------------------------------------------------------------------------- #
# Partial delivery: folder and document set
# --------------------------------------------------------------------------- #
def test_partial_folder_docx_is_marked(settings, tmp_path: Path) -> None:
    source = _year_columns(tmp_path / "folder" / "one-year.xlsx", years=(1403,))
    output = tmp_path / "folder.docx"

    result = FolderWorkflow(settings).run(
        source.parent, request=REQUEST, use_ai=False, output=output
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert Path(result.output_path).is_file()
    assert _notice_in_docx(Path(result.output_path))
    assert result.report.validation.path == result.output_path
    assert result.quality_gate.metadata["publication"]["published_path"] == result.output_path


def test_partial_folder_xlsx_is_marked(settings, tmp_path: Path) -> None:
    source = _year_columns(tmp_path / "folder" / "one-year.xlsx", years=(1403,))
    output = tmp_path / "folder.xlsx"

    result = FolderWorkflow(settings).run(
        source.parent, request=REQUEST, use_ai=False, output=output
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert Path(result.output_path).is_file()
    assert _status_sheet(Path(result.output_path)) == STATUS_SHEET_NAME
    assert result.quality_gate.metadata["publication"]["published_path"] == result.output_path


def test_partial_analytical_xlsx_has_front_status_sheet(
    settings, tmp_path: Path
) -> None:
    source = _year_columns(tmp_path / "analytical-one-year.xlsx", years=(1403,))
    output = tmp_path / "analytical.xlsx"

    result = Coordinator(settings, console=False).run(
        source,
        use_ai=False,
        request=REQUEST,
        output=output,
        profile="analytical",
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert output.is_file()
    assert _status_sheet(output) == STATUS_SHEET_NAME
    workbook = load_workbook(output, read_only=True)
    try:
        assert len(workbook.sheetnames) > 2
    finally:
        workbook.close()


def test_partial_folder_analytical_xlsx_is_marked(
    settings, tmp_path: Path
) -> None:
    source = _year_columns(tmp_path / "analytical-folder" / "one-year.xlsx", years=(1403,))
    output = tmp_path / "folder-analytical.xlsx"

    result = FolderWorkflow(settings).run(
        source.parent,
        request=REQUEST,
        use_ai=False,
        output=output,
        profile="analytical",
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert Path(result.output_path).is_file()
    assert _status_sheet(Path(result.output_path)) == STATUS_SHEET_NAME


def test_non_analytical_xlsx_uses_its_existing_front_banner(
    settings, tmp_path: Path
) -> None:
    source = tmp_path / "text-only.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "گزارش وضعیت"
    sheet["A3"] = "این فایل فقط متن توضیحی دارد."
    workbook.save(source)
    output = tmp_path / "text-only-report.xlsx"

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, output=output
    )

    assert result.status == RunStatus.FAILED.value
    workbook = load_workbook(output)
    try:
        banner = workbook.sheetnames[0]
        assert "غیرتحلیلی" in banner
        assert INCOMPLETE_NOTICE_EN in str(workbook[banner]["A1"].value)
        assert STATUS_SHEET_NAME not in workbook.sheetnames
    finally:
        workbook.close()


def test_document_set_partial_xlsx_is_marked(settings, tmp_path: Path) -> None:
    settings.keep_intermediate_json = False
    good = _year_columns(tmp_path / "good.xlsx", years=(1403, 1404))
    broken = tmp_path / "broken.pdf"
    broken.write_text("not a real pdf", encoding="utf-8")
    output = tmp_path / "set.xlsx"

    result = DocumentSetWorkflow(settings).run(
        paths=[good, broken], use_ai=False, output=output
    )

    assert result.status in {
        RunStatus.PARTIALLY_COMPLETED.value,
        RunStatus.FAILED.value,
    }
    assert Path(result.output_path).is_file()
    assert _status_sheet(Path(result.output_path)) == STATUS_SHEET_NAME
    assert result.quality_gate.metadata["publication"]["published_path"] == result.output_path


# --------------------------------------------------------------------------- #
# Completed delivery stays unchanged
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize(("suffix", "notice"), [(".docx", _notice_in_docx)])
def test_completed_run_has_no_incomplete_notice(
    settings, tmp_path: Path, suffix: str, notice
) -> None:
    source = _year_columns(tmp_path / "two-years.xlsx", years=(1403, 1404))
    output = tmp_path / f"completed{suffix}"

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    assert result.status in {
        RunStatus.COMPLETED.value,
        RunStatus.COMPLETED_WITH_WARNINGS.value,
    }
    assert output.is_file()
    assert result.output_path == str(output)
    assert not notice(output)


def test_completed_xlsx_has_no_status_sheet(settings, tmp_path: Path) -> None:
    source = _year_columns(tmp_path / "two-years.xlsx", years=(1403, 1404))
    output = tmp_path / "completed.xlsx"

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    assert result.status in {
        RunStatus.COMPLETED.value,
        RunStatus.COMPLETED_WITH_WARNINGS.value,
    }
    assert _status_sheet(output) != STATUS_SHEET_NAME


# --------------------------------------------------------------------------- #
# Safe output policy
# --------------------------------------------------------------------------- #
def test_partial_docx_does_not_replace_an_existing_report(settings, tmp_path: Path) -> None:
    source = _year_columns(tmp_path / "one-year.xlsx", years=(1403,))
    output = tmp_path / "existing.docx"
    existing = Document()
    existing.add_paragraph("EXISTING VALID REPORT")
    existing.save(output)
    before = output.read_bytes()

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert output.read_bytes() == before
    assert result.output_path != str(output)
    diagnostic = Path(result.output_path)
    assert diagnostic.name.startswith("existing_INCOMPLETE_")
    assert _notice_in_docx(diagnostic)
    assert result.quality_gate.output_path == str(diagnostic)


def test_partial_xlsx_does_not_replace_an_existing_report(
    settings, tmp_path: Path
) -> None:
    source = _year_columns(tmp_path / "one-year.xlsx", years=(1403,))
    output = tmp_path / "existing.xlsx"
    existing = Workbook()
    existing.active["A1"] = "EXISTING VALID REPORT"
    existing.save(output)
    before = output.read_bytes()

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert output.read_bytes() == before
    assert result.output_path != str(output)
    diagnostic = Path(result.output_path)
    assert diagnostic.name.startswith("existing_INCOMPLETE_")
    assert _status_sheet(diagnostic) == STATUS_SHEET_NAME


def test_blocked_run_withholds_the_artifact(settings, tmp_path: Path, monkeypatch) -> None:
    source = _year_columns(tmp_path / "two-years.xlsx", years=(1403, 1404))
    output = tmp_path / "blocked.docx"
    original = QualityGate.evaluate
    calls = {"count": 0}

    def evaluate_with_final_block(self, *args, **kwargs):
        report = original(self, *args, **kwargs)
        calls["count"] += 1
        if calls["count"] >= 2:
            report.stages.append(
                GateStageResult(
                    stage=GateStage.DOCUMENT_INTEGRITY,
                    status=GateStatus.FAIL,
                    summary="forced final integrity failure",
                    checks=[
                        GateFinding(
                            code="forced-block",
                            status=GateStatus.FAIL,
                            message="forced final integrity failure",
                            blocking=True,
                        )
                    ],
                )
            )
        return report

    monkeypatch.setattr(QualityGate, "evaluate", evaluate_with_final_block)

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    assert result.status == RunStatus.BLOCKED.value
    assert result.output_path == ""
    assert result.quality_gate.output_path == ""
    assert not output.exists()
    # No hidden staging file survives either.
    assert not list(tmp_path.glob(".blocked.publish-*.docx"))


def test_publish_artifact_withholds_blocked_status(tmp_path: Path) -> None:
    staging = tmp_path / ".report.publish-abc.docx"
    staging.write_text("placeholder", encoding="utf-8")
    requested = tmp_path / "report.docx"

    outcome = publish_artifact(staging, requested, RunStatus.BLOCKED)

    assert outcome.withheld is True
    assert outcome.published_path is None
    assert not staging.exists()
    assert not requested.exists()


def test_unknown_status_withholds_the_artifact(tmp_path: Path) -> None:
    staging = tmp_path / ".report.publish-abc.docx"
    staging.write_text("placeholder", encoding="utf-8")
    requested = tmp_path / "report.docx"

    outcome = publish_artifact(staging, requested, "unknown-status")

    assert outcome.withheld is True
    assert outcome.published_path is None
    assert not staging.exists()
    assert not requested.exists()


def test_unmarked_partial_artifact_is_withheld(tmp_path: Path) -> None:
    # An unsupported suffix cannot carry the notice, so it must not be delivered
    # as if it were a final report.
    staging = tmp_path / ".report.publish-abc.txt"
    staging.write_text("partial", encoding="utf-8")
    requested = tmp_path / "report.txt"

    outcome = publish_artifact(
        staging, requested, RunStatus.PARTIALLY_COMPLETED
    )

    assert outcome.withheld is True
    assert outcome.published_path is None
    assert not staging.exists()
    assert not requested.exists()
