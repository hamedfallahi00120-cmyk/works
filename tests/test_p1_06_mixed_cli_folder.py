"""P1-06: the CLI folder workflow can include supported documents.

Every fixture is a real file created in the test (openpyxl, python-docx,
python-pptx, reportlab).  The mixed run must account for every supported file,
document each source role, and never add a document's figures to the folder's
numerical metrics.  Without the explicit flag the folder stays Excel-only.
"""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.ui.cli import main


def _xlsx(path: Path) -> Path:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "تخلفات"
    sheet.append(["گزارش تخلفات مناطق"])
    sheet.append([])
    sheet.append(["منطقه", "تعداد تخلف 1403", "تعداد تخلف 1404"])
    sheet.append(["منطقه یک", 120, 150])
    sheet.append(["منطقه دو", 80, 90])
    sheet.append(["جمع", 200, 240])
    workbook.save(path)
    return path


def _docx(path: Path) -> Path:
    from docx import Document

    document = Document()
    document.add_heading("گزارش تاریخی عملکرد", level=1)
    document.add_paragraph("این سند فقط الگوی گزارش است و داده جاری نیست.")
    table = document.add_table(rows=2, cols=2)
    table.rows[0].cells[0].text = "واحد"
    table.rows[0].cells[1].text = "مبلغ تاریخی"
    table.rows[1].cells[0].text = "قدیمی"
    table.rows[1].cells[1].text = "9999"
    document.save(path)
    return path


def _pdf(path: Path) -> Path:
    from reportlab.pdfgen import canvas

    pdf = canvas.Canvas(str(path))
    pdf.drawString(72, 750, "Administrative historical report - reference only")
    pdf.drawString(72, 730, "The figure 8888 is historical and not current data.")
    pdf.save()
    return path


def _pptx(path: Path) -> Path:
    from pptx import Presentation
    from pptx.util import Inches

    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[5])
    slide.shapes.title.text = "ارائه عملکرد"
    table = slide.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(5), Inches(1)).table
    table.cell(0, 0).text = "شاخص"
    table.cell(0, 1).text = "تعداد تاریخی"
    table.cell(1, 0).text = "نمونه"
    table.cell(1, 1).text = "7777"
    presentation.save(path)
    return path


def _mixed_folder(tmp_path: Path) -> Path:
    pytest.importorskip("docx")
    pytest.importorskip("pptx")
    pytest.importorskip("pdfplumber")
    pytest.importorskip("reportlab.pdfgen.canvas")
    folder = tmp_path / "input"
    folder.mkdir(parents=True, exist_ok=True)
    _xlsx(folder / "counts.xlsx")
    _docx(folder / "report.docx")
    _pdf(folder / "note.pdf")
    _pptx(folder / "brief.pptx")
    return folder


def _run(settings, folder: Path, output: Path, **kwargs):
    return FolderWorkflow(settings, progress=lambda message: None).run(
        folder,
        use_ai=False,
        output=output,
        output_format="xlsx",
        **kwargs,
    )


def test_folder_without_the_flag_keeps_excel_only_behaviour(settings, tmp_path):
    folder = _mixed_folder(tmp_path)
    result = _run(settings, folder, tmp_path / "out" / "excel_only.xlsx")

    assert [item.name for item in result.files] == ["counts.xlsx"]
    assert result.unsupported == []
    assert result.files[0].role == "primary"
    assert Path(result.output_path).is_file()


def test_include_documents_accounts_for_every_supported_file(settings, tmp_path):
    folder = _mixed_folder(tmp_path)
    result = _run(
        settings,
        folder,
        tmp_path / "out" / "mixed.xlsx",
        include_documents=True,
    )

    by_name = {item.name: item for item in result.files}
    assert set(by_name) == {"counts.xlsx", "report.docx", "note.pdf", "brief.pptx"}
    assert by_name["counts.xlsx"].status == "تحلیل شد"
    for name in ("report.docx", "note.pdf", "brief.pptx"):
        assert by_name[name].status == "خوانده شد"
        assert by_name[name].error == ""

    assert by_name["counts.xlsx"].role == "primary"
    assert by_name["counts.xlsx"].role_label == "منبع اصلی"
    # A Word document is a report pattern/template, never current data.
    assert by_name["report.docx"].role == "pattern_only"
    assert by_name["report.docx"].role_label == "الگوی گزارش (منبع آمار نیست)"
    for name in ("note.pdf", "brief.pptx"):
        assert by_name[name].role == "supporting_document"
        assert by_name[name].role_label == "سند پشتیبان"

    assert result.unsupported == []
    assert result.input_unchanged is True

    profiles = {source.name: source for source in result.multi_source.sources}
    for name in ("report.docx", "note.pdf", "brief.pptx"):
        assert Path(profiles[name].path) == (folder / name).resolve()
        assert profiles[name].file_type in {"word", "pdf", "powerpoint"}
        assert profiles[name].metrics == []

    evidence_sources = result.evidence.sources
    assert any(source.filename == "counts.xlsx" for source in evidence_sources)
    for name in ("report.docx", "note.pdf", "brief.pptx"):
        matches = [source for source in evidence_sources if source.filename == name]
        assert matches
        assert any(Path(source.path) == (folder / name).resolve() for source in matches)

    assert Path(result.output_path).is_file()
    workbook = openpyxl.load_workbook(result.output_path, data_only=True)
    values = {
        str(cell)
        for row in workbook["فهرست فایل‌ها"].iter_rows(values_only=True)
        for cell in row
        if cell is not None
    }
    assert {"نقش منبع", "مسیر"} <= values
    assert {
        "counts.xlsx",
        "report.docx",
        "note.pdf",
        "brief.pptx",
        "منبع اصلی",
        "سند پشتیبان",
        "الگوی گزارش (منبع آمار نیست)",
        str((folder / "report.docx").resolve()),
        str((folder / "note.pdf").resolve()),
        str((folder / "brief.pptx").resolve()),
    } <= values


def test_folder_docx_source_register_keeps_every_document_path(settings, tmp_path):
    from docx import Document

    folder = _mixed_folder(tmp_path)
    output = tmp_path / "out" / "mixed.docx"
    result = FolderWorkflow(settings, progress=lambda message: None).run(
        folder,
        use_ai=False,
        output=output,
        output_format="docx",
        include_documents=True,
    )

    assert Path(result.output_path).is_file()
    document = Document(result.output_path)
    header: list[str] | None = None
    rows: list[list[str]] = []
    for table in document.tables:
        cells = [cell.text for cell in table.rows[0].cells]
        if cells and cells[0] == "شناسه" and "نام منبع" in cells:
            header = cells
            rows = [[cell.text for cell in row.cells] for row in table.rows[1:]]
            break
    assert header == [
        "شناسه",
        "نام منبع",
        "مسیر",
        "نوع",
        "نقش",
        "دوره",
        "وضعیت",
        "تعداد ردیف",
        "شاخص‌ها",
    ]
    by_name = {row[1]: row for row in rows}
    for name in ("counts.xlsx", "report.docx", "note.pdf", "brief.pptx"):
        assert by_name[name][2] == str((folder / name).resolve())
    assert by_name["report.docx"][4] == "الگوی گزارش (منبع آمار نیست)"
    assert by_name["note.pdf"][4] == "سند پشتیبان"
    assert by_name["brief.pptx"][4] == "سند پشتیبان"


def test_second_workbook_is_a_secondary_numerical_source(settings, tmp_path):
    folder = _mixed_folder(tmp_path)
    _xlsx(folder / "counts_backup.xlsx")

    result = _run(
        settings,
        folder,
        tmp_path / "out" / "mixed_secondary.xlsx",
        include_documents=True,
    )

    roles = {item.name: item.role for item in result.files}
    assert roles["counts.xlsx"] == "primary"
    assert roles["counts_backup.xlsx"] == "secondary"
    for name in ("report.docx", "note.pdf", "brief.pptx"):
        assert roles[name] in {"pattern_only", "supporting_document"}


def test_document_figures_never_enter_folder_numerical_metrics(settings, tmp_path):
    folder = _mixed_folder(tmp_path)
    result = _run(
        settings,
        folder,
        tmp_path / "out" / "mixed_metrics.xlsx",
        include_documents=True,
    )

    by_name = {item.name: item for item in result.files}
    for name in ("report.docx", "note.pdf", "brief.pptx"):
        assert by_name[name].analysis is None
        assert by_name[name].integration is None
        assert by_name[name].metrics == 0

    # Only the Excel workbook contributes numerics to the merged/comparison layers.
    metrics = result.indicator_periods
    assert metrics is not None
    assert {item.source for item in metrics.observations} <= {"counts.xlsx"}
    assert {item.source for item in metrics.comparisons} <= {"counts.xlsx"}
    document_sources = {
        source.name
        for source in result.multi_source.sources
        if source.file_type != "xlsx"
    }
    assert document_sources == {"report.docx", "note.pdf", "brief.pptx"}
    for source in result.multi_source.sources:
        if source.name in document_sources:
            assert source.metrics == []
            assert source.is_report_pattern == (source.name == "report.docx")

    comparison_values = {
        str(value)
        for item in result.indicator_periods.comparisons
        for value in (item.previous, item.current)
        if value is not None
    }
    assert comparison_values
    assert not comparison_values & {"9999", "8888", "7777"}


def test_unsupported_files_are_reported_explicitly(settings, tmp_path):
    folder = _mixed_folder(tmp_path)
    (folder / "legacy.xls").write_bytes(b"not a real xls")
    (folder / "readme.md").write_text("notes", encoding="utf-8")

    result = _run(
        settings,
        folder,
        tmp_path / "out" / "mixed_unsupported.xlsx",
        include_documents=True,
    )

    unsupported = {item["name"]: item for item in result.unsupported}
    assert set(unsupported) == {"legacy.xls", "readme.md"}
    assert unsupported["legacy.xls"]["suffix"] == ".xls"
    assert "xlsx" in unsupported["legacy.xls"]["reason"]
    assert ".md" in unsupported["readme.md"]["reason"]
    assert any("legacy.xls" in warning for warning in result.warnings)
    assert any("readme.md" in warning for warning in result.warnings)

    workbook = openpyxl.load_workbook(result.output_path, data_only=True)
    values = {
        str(cell)
        for row in workbook["فهرست فایل‌ها"].iter_rows(values_only=True)
        for cell in row
        if cell is not None
    }
    assert {
        "legacy.xls",
        "readme.md",
        "پشتیبانی نمی‌شود",
        str((folder / "legacy.xls").resolve()),
    } <= values


def test_broken_supported_document_is_reported_as_failed(settings, tmp_path):
    folder = _mixed_folder(tmp_path)
    (folder / "broken.docx").write_bytes(b"this is not a docx package")

    result = _run(
        settings,
        folder,
        tmp_path / "out" / "mixed_broken.xlsx",
        include_documents=True,
    )

    broken = next(item for item in result.files if item.name == "broken.docx")
    assert broken.status == "خطا"
    assert "broken.docx" in broken.error or broken.error
    assert any("broken.docx" in warning for warning in result.warnings)

    workbook = openpyxl.load_workbook(result.output_path, data_only=True)
    rows = {
        str(row[0]): [str(cell) for cell in row]
        for row in workbook["فهرست فایل‌ها"].iter_rows(values_only=True)
        if row and row[0] is not None
    }
    assert rows["broken.docx"][9] == "خطا"
    assert rows["broken.docx"][12] == broken.error


def test_cli_include_documents_processes_the_mixed_folder(project_root, tmp_path, capsys):
    folder = _mixed_folder(tmp_path)
    output = tmp_path / "out" / "cli_mixed.xlsx"

    code = main(
        [
            "--root",
            str(project_root),
            "--folder",
            str(folder),
            "--include-documents",
            "--no-ai",
            "--yes",
            "--output",
            str(output),
        ]
    )

    captured = capsys.readouterr()
    assert code == 0, captured.err
    assert output.is_file()
    for name in ("counts.xlsx", "report.docx", "note.pdf", "brief.pptx"):
        assert name in captured.out
    assert "نقش: منبع اصلی" in captured.out
    assert "نقش: سند پشتیبان" in captured.out
    assert "نقش: الگوی گزارش (منبع آمار نیست)" in captured.out


def test_cli_explicit_document_option_adds_a_document(project_root, tmp_path):
    folder = tmp_path / "input"
    folder.mkdir(parents=True)
    _xlsx(folder / "counts.xlsx")
    outside = _docx(tmp_path / "outside_report.docx")
    output = tmp_path / "out" / "cli_document.xlsx"

    code = main(
        [
            "--root",
            str(project_root),
            "--folder",
            str(folder),
            "--document",
            str(outside),
            "--no-ai",
            "--yes",
            "--output",
            str(output),
        ]
    )

    assert code == 0
    assert output.is_file()
