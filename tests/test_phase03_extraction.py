"""Phase 03 acceptance tests for document ingestion and structured extraction.

Every fixture is created in-process (openpyxl, python-docx, python-pptx,
reportlab) so no private workbook or reference document is required.  The tests
exercise the real pipeline: WorkbookReader -> TableDetector -> ExtractionModel,
and the real Word/PDF/PPTX readers.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.core.exceptions import EngineError
from local_office_ai.excel.accident_semantics import build_accident_semantics
from local_office_ai.excel.row_roles import RowRole
from local_office_ai.ingestion.reader import DocumentReader
from local_office_ai.ingestion.records import (
    build_document_report,
    build_excel_report,
    write_extraction_reports,
)

pytestmark = pytest.mark.filterwarnings("ignore::DeprecationWarning")


def _analyze(settings, path: Path):
    return ExcelIntelligenceWorkflow(settings).analyze_only(path)


def _roles(analysis) -> dict[int, str]:
    roles: dict[int, str] = {}
    for sheet in analysis.extraction.sheets:
        for block in sheet.blocks:
            for item in block.standard_row_roles:
                roles[int(item["row"])] = item["role"]
    return roles


def _add_intro(path: Path, intro_rows: int) -> Path:
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "گزارش"
    sheet.cell(1, 1, "عنوان گزارش اداری")
    for row in range(2, intro_rows + 1):
        sheet.cell(row, 1, f"مقدمه و توضیح ردیف {row}")
    header = intro_rows + 1
    sheet.cell(header, 1, "شاخص")
    sheet.cell(header, 2, "تعداد")
    sheet.cell(header, 3, "مبلغ")
    for offset in range(6):
        sheet.cell(header + 1 + offset, 1, f"ردیف {offset + 1}")
        sheet.cell(header + 1 + offset, 2, 10 + offset)
        sheet.cell(header + 1 + offset, 3, 1000 + offset)
    workbook.save(path)
    return path


# --------------------------------------------------------------------------- #
# EXT-01 adaptive header search
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("intro_rows", [20, 30, 45])
def test_ext01_header_search_is_adaptive(settings, tmp_path: Path, intro_rows: int) -> None:
    path = _add_intro(tmp_path / f"intro_{intro_rows}.xlsx", intro_rows)
    analysis = _analyze(settings, path)
    assert len(analysis.tables) == 1
    table = analysis.tables[0]
    assert table.header_row == intro_rows + 1
    assert table.first_data_row == intro_rows + 2
    assert [column.header for column in table.columns] == ["شاخص", "تعداد", "مبلغ"]


# --------------------------------------------------------------------------- #
# EXT-02 merged headers are one table, not overlapping candidates
# --------------------------------------------------------------------------- #
def test_ext02_merged_header_is_one_table_with_parent_and_child(settings, make_workbook) -> None:
    def post(workbook) -> None:
        sheet = workbook["تصادفات"]
        sheet.merge_cells("A2:B2")
        sheet["A2"] = "فوتی"
        sheet.merge_cells("C2:D2")
        sheet["C2"] = "جرحی"

    path = make_workbook(
        "merged_header.xlsx",
        {
            "تصادفات": [
                ["گزارش تصادفات"],
                [None, None, None, None],
                ["راننده", "سرنشین", "راننده", "سرنشین"],
                [2, 1, 4, 3],
                [1, 0, 6, 2],
                [3, 2, 5, 1],
            ]
        },
        post,
    )
    analysis = _analyze(settings, path)
    assert len(analysis.tables) == 1
    table = analysis.tables[0]
    assert table.header_rows == [2, 3]
    assert len(table.columns) == 4
    assert [column.parent_header for column in table.columns] == ["فوتی", "فوتی", "جرحی", "جرحی"]
    assert [column.sub_header for column in table.columns] == ["راننده", "سرنشین", "راننده", "سرنشین"]


# --------------------------------------------------------------------------- #
# EXT-03 row roles, totals and identifier protection
# --------------------------------------------------------------------------- #
def test_ext03_row_roles_and_totals_are_not_recounted(settings, make_workbook) -> None:
    path = make_workbook(
        "roles.xlsx",
        {
            "داده": [
                ["پلاک", "تعداد", "درصد"],
                ["۱۲۳۴۵", 10, "۵۰٪"],
                ["۲۳۴۵۶", 20, "۵۰٪"],
                ["جمع میانی", None, None],
                ["۳۴۵۶۷", 30, "۱۰۰٪"],
                ["جمع کل", 60, "۱۰۰٪"],
                ["توضیح", "این ردیف فقط توضیح است", None],
            ]
        },
    )
    analysis = _analyze(settings, path)
    roles = _roles(analysis)
    assert roles[1] == RowRole.HEADER.value
    assert roles[2] == RowRole.DATA.value
    assert roles[3] == RowRole.DATA.value
    assert roles[4] == RowRole.SUBTOTAL.value
    assert roles[5] == RowRole.DATA.value
    assert roles[6] == RowRole.TOTAL.value
    assert roles[7] == RowRole.NOTE.value

    profile = {column.header: column for column in analysis.primary_table.columns}
    assert profile["پلاک"].statistical_role.value == "identifier"
    assert profile["تعداد"].statistical_role.value == "numeric_measure"

    generic = {column.header: column for column in analysis.generic.columns}
    # The declared total is 60; the three data rows sum to 60.  A total row that
    # was counted again would produce 120.
    assert generic["تعداد"].total == 60
    assert generic["تعداد"].count == 3
    assert generic["پلاک"].is_identifier is True
    assert generic["پلاک"].total is None
    assert generic["درصد"].is_percentage is True
    assert generic["درصد"].total is None


def test_ext03_identifier_is_not_a_measure_even_when_numeric(settings, make_workbook) -> None:
    path = make_workbook(
        "plates.xlsx",
        {
            "داده": [
                ["شماره پلاک", "مبلغ", "تعداد"],
                [1234567890, 1000, 2],
                [1234567891, 2000, 3],
                [1234567892, 3000, 4],
            ]
        },
    )
    analysis = _analyze(settings, path)
    generic = {column.header: column for column in analysis.generic.columns}
    assert generic["شماره پلاک"].is_identifier is True
    assert generic["شماره پلاک"].total is None
    labels = {item.label for item in analysis.calculations}
    assert "جمع شماره پلاک" not in labels


# --------------------------------------------------------------------------- #
# Multi-sheet, hidden sheet/row/column, formulas and Persian/Arabic digits
# --------------------------------------------------------------------------- #
def test_excel_multisheet_hidden_and_formula_are_extracted(settings, make_workbook) -> None:
    def post(workbook) -> None:
        workbook["پنهان"].sheet_state = "hidden"
        sheet = workbook["داده"]
        sheet.row_dimensions[2].hidden = True
        sheet.column_dimensions["B"].hidden = True

    path = make_workbook(
        "hidden.xlsx",
        {
            "داده": [
                ["شاخص", "مبلغ", "تعداد"],
                ["الف", "۱٬۲۰۰", 2],
                ["ب", "۲٬۳۰۰", 3],
                ["ج", "=SUM(B2:B3)", 4],
            ],
            "پنهان": [
                ["شاخص", "تعداد"],
                ["الف", 5],
                ["ب", 7],
            ],
        },
        post,
    )
    analysis = _analyze(settings, path)
    states = {sheet.title: sheet.state for sheet in analysis.meta.sheets}
    assert states["پنهان"] == "hidden"
    hidden = next(sheet for sheet in analysis.meta.sheets if sheet.title == "داده")
    assert hidden.hidden_rows == 1
    assert hidden.hidden_cols == 1
    # Both sheets reach the extraction model, including the hidden one.
    extracted = {sheet.name for sheet in analysis.extraction.sheets}
    assert {"داده", "پنهان"} <= extracted
    report = build_excel_report(analysis, source_hash="test-hash")
    formula_records = [record for record in report.records if "SUM" in " ".join(record.notes)]
    assert formula_records, "formula should be recorded next to the extracted cell"
    hidden_amount = [
        record for record in report.records
        if record.row_id == "R2" and record.column_id == "B"
    ]
    assert hidden_amount, "a hidden row/column cell must still be extracted"
    assert hidden_amount[0].original_value == "۱٬۲۰۰"
    assert hidden_amount[0].normalized_value == 1200


# --------------------------------------------------------------------------- #
# Five-month accident workbook (synthetic, anonymized)
# --------------------------------------------------------------------------- #
def _accident_workbook(path: Path) -> Path:
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "معابر"
    sheet["A1"] = "گزارش پنج‌ماهه تصادفات ۱۴۰۵/۰۱/۰۱ تا ۱۴۰۵/۰۵/۳۱"
    parents = [("A2", "B2", "مشخصات"), ("C2", "E2", "فوتی"), ("F2", "H2", "جرحی"),
               ("I2", "J2", "خسارتی"), ("K2", "Y2", "سایر شاخص‌ها")]
    for start, end, title in parents:
        sheet.merge_cells(f"{start}:{end}")
        sheet[start] = title
    headers = [
        "منطقه", "معبر",
        "راننده", "سرنشین", "عابر",
        "راننده", "سرنشین", "عابر",
        "تعداد", "مبلغ",
        "فوتی",
        "تعداد تصادف فوتی", "تعداد تصادف جرحی", "تعداد افراد مجروح",
        *[f"شاخص {index}" for index in range(4, 15)],
    ]
    assert len(headers) == 25
    for column, header in enumerate(headers, start=1):
        sheet.cell(3, column, header)
    rows = [
        ["منطقه ۱", "معبر الف", 1, 2, 0, 3, 4, 1, 2, 1000, 3, *range(1, 15)],
        ["منطقه ۱", "معبر ب", 0, 1, 1, 2, 3, 2, 1, 500, 2, *range(2, 16)],
        ["جمع منطقه ۱", None, 1, 3, 1, 5, 7, 3, 3, 1500, 5, *range(3, 17)],
        ["منطقه ۲", "معبر ج", 2, 0, 1, 1, 2, 0, 4, 2000, 4, *range(4, 18)],
        ["منطقه ۲", "معبر د", 1, 1, 0, 3, 1, 1, 2, 1200, 2, *range(5, 19)],
        ["جمع منطقه ۲", None, 3, 1, 1, 4, 3, 1, 6, 3200, 6, *range(6, 20)],
        ["جمع کل", None, 4, 4, 2, 9, 10, 4, 9, 4700, 11, *range(7, 21)],
        ["توضیح", "ارقام بر اساس گزارش اولیه است و نیاز به تأیید دارد.", None, None, None,
         None, None, None, None, None, None, *([None] * 14)],
    ]
    for row_index, row in enumerate(rows, start=4):
        for column_index, value in enumerate(row, start=1):
            if value is not None:
                sheet.cell(row_index, column_index, value)
    workbook.save(path)
    return path


def test_accident_five_month_workbook_is_structurally_extracted(settings, tmp_path: Path) -> None:
    path = _accident_workbook(tmp_path / "accidents_1405.xlsx")
    analysis = _analyze(settings, path)
    assert analysis.tables
    table = analysis.primary_table
    assert table is not None
    assert len(table.columns) == 25
    assert table.header_rows == [2, 3]
    assert table.first_data_row == 4
    assert table.subtotal_rows == [6, 9]
    assert table.grand_total_rows == [10]
    roles = _roles(analysis)
    assert roles[6] == RowRole.SUBTOTAL.value
    assert roles[9] == RowRole.SUBTOTAL.value
    assert roles[10] == RowRole.TOTAL.value
    assert roles[11] == RowRole.NOTE.value

    # Zone totals are not summed into the grand total.  Data rows are 4, 5, 7, 8.
    generic = {column.header: column for column in analysis.generic.columns}
    fatal = generic["فوتی | راننده"]
    assert fatal.total == 4
    assert fatal.count == 4

    semantics = build_accident_semantics(analysis, source=path.name)
    assert semantics.is_accident_source is True
    assert "fatality_count" in semantics.detected_kinds
    assert "injury_count" in semantics.detected_kinds
    assert "damage_accident_count" in semantics.detected_kinds
    assert "fatal_accident_count" in semantics.detected_kinds
    assert "injury_accident_count" in semantics.detected_kinds
    assert semantics.tables >= 1

    assert semantics.zones == ["منطقه ۱", "منطقه ۲"]
    assert "معبر الف" in semantics.passages and "معبر د" in semantics.passages
    assert any(
        finding.code == "geographic_scope_identified" for finding in semantics.findings
    )
    assert any(
        finding.code == "zone_subtotal_rows_excluded" for finding in semantics.findings
    )
    assert any(finding.code == "ambiguous_severity_label" for finding in semantics.findings)
    assert semantics.missing, "missing required casualty statistics must be named"

    report = build_excel_report(analysis, source_hash="accident-hash")
    assert report.table_count >= 1
    assert report.records
    assert any(record.row_role == RowRole.TOTAL.value for record in report.records)
    assert report.role_counts().get("subtotal", 0) >= 2


# --------------------------------------------------------------------------- #
# Word: body order, headings, tables, merged cells, header/footer, footnotes
# --------------------------------------------------------------------------- #
def _add_footnote_part(path: Path) -> None:
    namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:footnotes xmlns:w="{namespace}"><w:footnote w:id="1">'
        f'<w:p><w:r><w:t>پاورقی آزمایشی</w:t></w:r></w:p></w:footnote></w:footnotes>'
    )
    with zipfile.ZipFile(path, "a") as archive:
        archive.writestr("word/footnotes.xml", xml)


def test_word_extracts_body_order_headings_merged_tables_and_header_footer(settings, tmp_path: Path) -> None:
    docx = pytest.importorskip("docx")
    path = tmp_path / "report.docx"
    document = docx.Document()
    document.add_heading("گزارش اداری", level=1)
    document.add_paragraph("این بند پیش از جدول است.")
    table = document.add_table(rows=2, cols=3)
    table.cell(0, 0).merge(table.cell(0, 2))
    table.cell(0, 0).text = "عنوان ادغام‌شده"
    table.cell(1, 0).text = "الف"
    table.cell(1, 1).text = "۱۲"
    table.cell(1, 2).text = "۲۰"
    document.add_paragraph("این بند پس از جدول است.")
    section = document.sections[0]
    section.header.paragraphs[0].text = "سرصفحه گزارش"
    section.footer.paragraphs[0].text = "پاصفحه گزارش"
    document.save(path)
    _add_footnote_part(path)

    word = DocumentReader(settings).read(path)
    assert word.kind == "word"
    assert word.metadata["headings"] == ["گزارش اداری"]
    types = [item["type"] for item in word.block_sequence]
    assert types[0] == "heading"
    assert "paragraph" in types and "table" in types
    assert types.index("paragraph") < types.index("table")
    assert word.tables and word.tables[0].headers.count("عنوان ادغام‌شده") == 1
    assert word.tables[0].merged_cells
    header_text = " ".join(text for _, text in word.headers_footers)
    assert "سرصفحه گزارش" in header_text and "پاصفحه گزارش" in header_text
    assert any("پاورقی آزمایشی" in note for note in word.footnotes)
    report = build_document_report(word)
    assert report.table_count == 1
    assert report.records
    assert report.format_summary["header_footer_count"] >= 2


# --------------------------------------------------------------------------- #
# PDF text, scanned and mixed classification
# --------------------------------------------------------------------------- #
def _text_pdf(path: Path) -> Path:
    from reportlab.pdfgen import canvas

    pdf = canvas.Canvas(str(path))
    pdf.drawString(72, 750, "Administrative report 1405")
    pdf.drawString(72, 730, "Total cases: 42")
    pdf.save()
    return path


def _image_pdf(path: Path, image_path: Path) -> Path:
    from PIL import Image
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    Image.new("RGB", (900, 1200), "white").save(image_path)
    pdf = canvas.Canvas(str(path))
    pdf.drawImage(ImageReader(str(image_path)), 0, 0, width=595, height=842)
    pdf.save()
    return path


def test_pdf_text_classification_and_page_records(settings, tmp_path: Path) -> None:
    pytest.importorskip("pdfplumber")
    pytest.importorskip("reportlab.pdfgen.canvas")
    path = _text_pdf(tmp_path / "text.pdf")
    document = DocumentReader(settings).read(path)
    assert document.kind == "pdf"
    assert document.classification == "text_pdf"
    assert document.page_count == 1
    assert document.page_records[0]["kind"] == "text"
    assert document.page_records[0]["ocr_used"] is False
    assert document.confidence == 1.0
    assert "Administrative report" in document.compact_text()


def test_scanned_pdf_uses_ocr_only_when_needed(settings, tmp_path: Path, monkeypatch) -> None:
    pytest.importorskip("pdfplumber")
    pytest.importorskip("pypdfium2")
    pytest.importorskip("PIL")
    pytest.importorskip("reportlab.pdfgen.canvas")
    path = _image_pdf(tmp_path / "scan.pdf", tmp_path / "scan.png")
    reader = DocumentReader(settings)
    calls: list[int] = []

    def fake_ocr(image):
        calls.append(1)
        return "متن استخراج‌شده با OCR برای گزارش اسکن‌شده"

    monkeypatch.setattr(reader, "_ocr_pil_image", fake_ocr)
    document = reader.read(path)
    assert calls == [1]
    assert document.classification == "scanned_pdf"
    assert document.page_records[0]["ocr_used"] is True
    assert document.page_records[0]["ocr_confidence"] > 0
    assert any("OCR" in location for location, _ in document.text_blocks)


def test_text_pdf_never_calls_ocr(settings, tmp_path: Path, monkeypatch) -> None:
    pytest.importorskip("pdfplumber")
    pytest.importorskip("reportlab.pdfgen.canvas")
    path = _text_pdf(tmp_path / "plain.pdf")
    reader = DocumentReader(settings)

    def fail_ocr(image):
        raise AssertionError("OCR must not run on a page with a text layer")

    monkeypatch.setattr(reader, "_ocr_pil_image", fail_ocr)
    document = reader.read(path)
    assert document.classification == "text_pdf"


# --------------------------------------------------------------------------- #
# PowerPoint charts, notes and slide order
# --------------------------------------------------------------------------- #
def test_pptx_extracts_text_table_chart_and_notes(settings, tmp_path: Path) -> None:
    pptx = pytest.importorskip("pptx")
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches

    path = tmp_path / "brief.pptx"
    presentation = pptx.Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[5])
    slide.shapes.title.text = "گزارش عملکرد"
    box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(5), Inches(1))
    box.text = "توضیح اسلاید"
    table = slide.shapes.add_table(2, 2, Inches(1), Inches(3), Inches(5), Inches(1)).table
    table.cell(0, 0).text, table.cell(0, 1).text = "ماه", "تعداد"
    table.cell(1, 0).text, table.cell(1, 1).text = "فروردین", "۱۵"
    data = CategoryChartData()
    data.categories = ["فروردین", "اردیبهشت"]
    data.add_series("تعداد", (15, 20))
    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6), Inches(2), Inches(4), Inches(3), data
    )
    slide.notes_slide.notes_text_frame.text = "یادداشت سخنران"
    presentation.save(path)

    document = DocumentReader(settings).read(path)
    assert document.kind == "powerpoint"
    assert document.slide_count == 1
    assert document.tables and document.tables[0].rows[0][1] == "۱۵"
    assert document.charts
    chart = document.charts[0]
    assert chart["categories"] == ["فروردین", "اردیبهشت"]
    assert [float(value) for value in chart["series"][0]["values"]] == [15.0, 20.0]
    assert chart["data_link_status"] == "embedded_workbook"
    assert chart["embedded_workbook"].lower().endswith(".xlsx")
    assert any(
        reference.endswith("$B$2:$B$3")
        for reference in chart["series"][0]["references"]
    )
    types = [item["type"] for item in document.block_sequence]
    assert "title" in types and "table" in types and "chart" in types and "notes" in types
    assert types.index("title") < types.index("chart")
    report = build_document_report(document)
    assert report.format_summary["charts"] == 1


# --------------------------------------------------------------------------- #
# Broken and incomplete documents
# --------------------------------------------------------------------------- #
def test_broken_documents_fail_with_clear_errors(settings, tmp_path: Path) -> None:
    bad_docx = tmp_path / "broken.docx"
    bad_docx.write_bytes(b"this is not a zip package")
    bad_pdf = tmp_path / "broken.pdf"
    bad_pdf.write_bytes(b"not a pdf")
    reader = DocumentReader(settings)
    with pytest.raises(EngineError):
        reader.read(bad_docx)
    with pytest.raises(EngineError):
        reader.read(bad_pdf)


def test_incomplete_data_is_recorded_not_invented(settings, tmp_path: Path) -> None:
    source = tmp_path / "incomplete.csv"
    source.write_text(
        "شاخص,تعداد,مبلغ\nالف,,100\nب,abc,\nج,۱۲,۳۰۰\n",
        encoding="utf-8-sig",
    )
    document = DocumentReader(settings).read(source)
    report = build_document_report(document)
    assert report.records
    assert any(issue.kind in {"normalization_warning", "duplicate_rows"} for issue in report.issues)
    empty_records = [record for record in report.records if record.data_type == "empty"]
    assert empty_records and all(record.normalized_value is None for record in empty_records)
    assert report.coverage < 1.0
    assert not report.failed


# --------------------------------------------------------------------------- #
# Intermediate record standard and report files
# --------------------------------------------------------------------------- #
def test_intermediate_record_standard_has_every_required_field(settings, make_workbook, tmp_path: Path) -> None:
    path = make_workbook(
        "standard.xlsx",
        {
            "داده": [
                ["شاخص", "مبلغ"],
                ["الف", 100],
                ["ب", 200],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = build_excel_report(analysis, source_hash="fixed-hash")
    assert report.records
    required = {
        "source_file", "source_hash", "location_type", "location", "table_id",
        "row_id", "column_id", "cell_range", "original_value", "normalized_value",
        "data_type", "row_role", "unit", "extraction_method", "confidence",
        "validation_status",
    }
    assert required <= set(report.records[0].to_dict())
    assert all(record.source_hash == "fixed-hash" for record in report.records)
    assert all(record.extraction_method for record in report.records)
    assert report.role_counts().get("header", 0) >= 2
    paths = write_extraction_reports(report, tmp_path / "reports")
    assert Path(paths["json"]).is_file()
    assert Path(paths["markdown"]).is_file()
    assert "گزارش استخراج" in Path(paths["markdown"]).read_text(encoding="utf-8")


# --------------------------------------------------------------------------- #
# Repeated printed headers, blank space and units
# --------------------------------------------------------------------------- #
def test_repeated_header_rows_create_two_blocks(settings, make_workbook) -> None:
    path = make_workbook(
        "repeated_header.xlsx",
        {
            "داده": [
                ["گزارش اول"],
                ["شاخص", "تعداد"],
                ["الف", 10],
                ["ب", 20],
                [None, None],
                ["گزارش دوم"],
                ["شاخص", "تعداد"],
                ["ج", 30],
                ["د", 40],
            ]
        },
    )
    analysis = _analyze(settings, path)
    assert len(analysis.tables) == 2
    assert [table.header_row for table in analysis.tables] == [2, 7]
    assert [table.row_count for table in analysis.tables] == [2, 2]


def test_blank_cells_inside_table_do_not_truncate_the_block(settings, make_workbook) -> None:
    path = make_workbook(
        "blank_inside.xlsx",
        {
            "داده": [
                ["شاخص", "تعداد", "مبلغ"],
                ["الف", 10, None],
                ["ب", None, 200],
                ["ج", 30, 300],
            ]
        },
    )
    analysis = _analyze(settings, path)
    assert len(analysis.tables) == 1
    table = analysis.tables[0]
    assert table.first_data_row == 2
    assert table.last_data_row == 4
    assert analysis.generic.row_count == 3
    assert analysis.generic.quality.missing_cells >= 2


def test_units_and_percentages_are_read_from_headers(settings, make_workbook) -> None:
    path = make_workbook(
        "units.xlsx",
        {
            "داده": [
                ["مبلغ (تومان)", "تعداد (نفر)", "درصد"],
                [1000, 2, "۲۵٪"],
                [2000, 3, "۷۵٪"],
                [3000, 4, "۱۰۰٪"],
            ]
        },
    )
    analysis = _analyze(settings, path)
    columns = {column.header: column for column in analysis.primary_table.columns}
    assert columns["مبلغ (تومان)"].statistical_role.value == "numeric_measure"
    report = build_excel_report(analysis, source_hash="units")
    units = {record.header: record.unit for record in report.records if record.row_id == "header"}
    assert "تومان" in units["مبلغ (تومان)"]
    assert "نفر" in units["تعداد (نفر)"]
    generic = {column.header: column for column in analysis.generic.columns}
    assert generic["درصد"].is_percentage is True
    assert generic["درصد"].total is None
    assert generic["تعداد (نفر)"].unit.startswith("نفر")
    percent_records = [
        record for record in report.records
        if record.header == "درصد" and record.row_id != "header"
    ]
    assert percent_records[0].data_type == "number"
    assert float(percent_records[0].normalized_value) == 0.25
    assert not any(
        finding.code == "invalid_numeric" and finding.status.value == "FAIL"
        for finding in analysis.quality.findings
    )


def test_duplicate_rows_are_reported_not_deleted(settings, tmp_path: Path) -> None:
    source = tmp_path / "duplicates.csv"
    source.write_text("شاخص,تعداد\nالف,10\nالف,10\nب,20\n", encoding="utf-8-sig")
    document = DocumentReader(settings).read(source)
    report = build_document_report(document)
    assert report.duplicates
    assert any(group.row_numbers == [1, 2] for group in report.duplicates)
    assert any(issue.kind == "duplicate_rows" for issue in report.issues)
    assert document.tables[0].row_count == 3


# --------------------------------------------------------------------------- #
# Word dates / English text, PDF unreadable page
# --------------------------------------------------------------------------- #
def test_word_dates_and_english_text_are_preserved(settings, tmp_path: Path) -> None:
    docx = pytest.importorskip("docx")
    path = tmp_path / "dates.docx"
    document = docx.Document()
    document.add_paragraph("English paragraph with a date 1404/01/15")
    document.add_paragraph("تاریخ جلسه ۱۴۰۴/۰۲/۲۰")
    document.save(path)
    word = DocumentReader(settings).read(path)
    assert "1404/01/15" in word.metadata["dates"]
    assert "1404/02/20" in word.metadata["dates"]
    text = " ".join(value for _, value in word.text_blocks)
    assert "English paragraph" in text and "تاریخ جلسه" in text


def test_blank_pdf_page_is_unreadable_not_fabricated(settings, tmp_path: Path) -> None:
    pytest.importorskip("pdfplumber")
    pytest.importorskip("reportlab.pdfgen.canvas")
    from reportlab.pdfgen import canvas

    path = tmp_path / "blank.pdf"
    pdf = canvas.Canvas(str(path))
    pdf.showPage()
    pdf.save()
    document = DocumentReader(settings).read(path)
    assert document.classification == "empty_pdf"
    assert document.page_records[0]["unreadable"] is True
    assert document.text_blocks == []
    assert any("خوانا نبود" in warning for warning in document.warnings)
    report = build_document_report(document)
    assert report.failed
    assert any(issue.kind == "no_table" for issue in report.issues)


# --------------------------------------------------------------------------- #
# Mixed report includes extraction reports
# --------------------------------------------------------------------------- #
def test_mixed_report_carries_extraction_and_incomplete_sheets(settings, tmp_path: Path) -> None:
    from openpyxl import Workbook, load_workbook

    source = tmp_path / "ok.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "داده"
    sheet.append(["شاخص", "تعداد"])
    sheet.append(["الف", 10])
    sheet.append(["ب", 20])
    workbook.save(source)
    incomplete = tmp_path / "incomplete.csv"
    incomplete.write_text("شاخص,تعداد\nالف,\n", encoding="utf-8-sig")

    from local_office_ai.app.document_set_workflow import DocumentSetWorkflow

    result = DocumentSetWorkflow(settings).run(
        paths=[source, incomplete], request="منابع را بررسی کن", use_ai=False
    )
    assert result.extraction_reports
    output = load_workbook(result.output_path, read_only=True)
    names = set(output.sheetnames)
    output.close()
    assert "گزارش استخراج" in names
    assert "خطاها و داده ناقص" in names


def test_large_25_column_report_keeps_full_cell_traceability(settings, tmp_path: Path) -> None:
    """826 rows x 25 columns must not be silently truncated by the cell cap."""
    from openpyxl import Workbook

    path = tmp_path / "large_25_columns.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "گزارش بزرگ"
    headers = ["منطقه", "معبر"] + [f"شاخص {index}" for index in range(1, 24)]
    assert len(headers) == 25
    sheet.append(headers)
    total_first = 0
    for row in range(826):
        values = [f"منطقه {(row % 5) + 1}", f"معبر {row + 1}"]
        values.extend((row + index) % 17 for index in range(1, 24))
        total_first += (row + 1) % 17
        sheet.append(values)
    sheet.append(["جمع کل", None] + [0] * 23)
    workbook.save(path)

    analysis = _analyze(settings, path)
    assert analysis.primary_table is not None
    assert analysis.primary_table.row_count == 826
    assert len(analysis.primary_table.columns) == 25
    block = analysis.extraction.sheets[0].blocks[0]
    assert block.cells_truncated is False
    assert len(block.cells) >= 826 * 25

    report = build_excel_report(analysis, source_hash="large")
    assert report.record_count >= 826 * 25
    assert not any(issue.kind == "cells_truncated" for issue in report.issues)
    generic = {column.header: column for column in analysis.generic.columns}
    assert generic["شاخص 1"].total == total_first
    assert generic["شاخص 1"].count == 826
    assert len(analysis.normalized_rows) == 826
    assert all(row["row_role"] == "data" for row in analysis.normalized_rows)


# --------------------------------------------------------------------------- #
# Additional Phase 03 coverage: formulas, print layout, temporal keys,
# secondary summary labels, Arabic digits, text-in-measure and mixed PDF.
# --------------------------------------------------------------------------- #
def _inject_cached_formula_value(path: Path, cell: str, formula: str, value: str) -> None:
    """Add the cached value Excel would write next to a formula."""
    target = "xl/worksheets/sheet1.xml"
    with zipfile.ZipFile(path) as source:
        members = [(info, source.read(info.filename)) for info in source.infolist()]
    updated: list[tuple[zipfile.ZipInfo, bytes]] = []
    replaced = False
    for info, payload in members:
        if info.filename == target:
            text = payload.decode("utf-8")
            old = f'<c r="{cell}"><f>{formula}</f><v></v></c>'
            new = f'<c r="{cell}"><f>{formula}</f><v>{value}</v></c>'
            assert old in text, text
            payload = text.replace(old, new).encode("utf-8")
            replaced = True
        updated.append((info, payload))
    assert replaced
    temporary = path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, payload in updated:
            archive.writestr(info, payload)
    temporary.replace(path)


def test_formula_text_and_cached_calculated_value_are_both_kept(
    settings, make_workbook
) -> None:
    from decimal import Decimal

    path = make_workbook(
        "cached_formula.xlsx",
        {
            "داده": [
                ["شاخص", "مبلغ"],
                ["الف", 1000],
                ["ب", 2000],
                ["جمع", "=SUM(B2:B3)"],
            ]
        },
    )
    _inject_cached_formula_value(path, "B4", "SUM(B2:B3)", "3000")
    analysis = _analyze(settings, path)
    report = build_excel_report(analysis, source_hash="formula")
    record = next(
        item for item in report.records
        if item.row_id == "R4" and item.column_id == "B"
    )
    assert "SUM(B2:B3)" in " ".join(record.notes)
    assert Decimal(str(record.normalized_value)) == Decimal("3000")
    assert record.original_value in (3000, "3000")


def test_excel_print_area_page_breaks_and_print_titles_are_recorded(
    settings, make_workbook
) -> None:
    from openpyxl.worksheet.pagebreak import Break

    def post(workbook) -> None:
        sheet = workbook["داده"]
        sheet.print_area = "A1:B32"
        sheet.print_title_rows = "1:1"
        sheet.row_breaks.append(Break(id=16))

    path = make_workbook(
        "print_layout.xlsx",
        {
            "داده": [["شاخص", "تعداد"]]
            + [[f"ردیف {index}", index] for index in range(1, 31)]
        },
        post,
    )
    analysis = _analyze(settings, path)
    meta = next(sheet for sheet in analysis.meta.sheets if sheet.title == "داده")
    assert "$A$1:$B$32" in meta.print_area
    assert "$1:$1" in meta.print_titles
    assert meta.row_page_breaks == 1
    assert meta.column_page_breaks == 0
    assert analysis.primary_table is not None
    assert analysis.primary_table.row_count == 30


def test_temporal_key_column_is_never_averaged(settings, make_workbook) -> None:
    path = make_workbook(
        "years.xlsx",
        {
            "داده": [
                ["سال", "تعداد"],
                [1403, 10],
                [1404, 20],
                [1405, 30],
            ]
        },
    )
    analysis = _analyze(settings, path)
    generic = {column.header: column for column in analysis.generic.columns}
    assert generic["سال"].is_temporal_key is True
    assert generic["سال"].total is None
    assert generic["سال"].mean is None
    assert generic["تعداد"].mean == 20


def test_group_sum_ignores_subtotal_with_label_in_secondary_column(
    settings, make_workbook
) -> None:
    path = make_workbook(
        "secondary_subtotal.xlsx",
        {
            "داده": [
                ["منطقه", "شرح", "مبلغ"],
                ["منطقه ۱", "الف", 100],
                ["منطقه ۱", "ب", 200],
                ["منطقه ۱", "جمع", 300],
                ["منطقه ۲", "ج", 400],
                ["منطقه ۲", "د", 100],
                ["جمع کل", None, 800],
            ]
        },
    )
    analysis = _analyze(settings, path)
    generic = {column.header: column for column in analysis.generic.columns}
    assert generic["مبلغ"].total == 800
    assert generic["مبلغ"].count == 4
    group_sums = {
        item.label: item.value for item in analysis.calculations
        if item.name.startswith("group_sum::")
    }
    assert group_sums["جمع مبلغ برای «منطقه ۱»"] == 300
    assert group_sums["جمع مبلغ برای «منطقه ۲»"] == 500


def test_arabic_indic_digits_and_percent_are_normalized(settings, make_workbook) -> None:
    from decimal import Decimal

    path = make_workbook(
        "arabic_digits.xlsx",
        {
            "داده": [
                ["شاخص", "تعداد", "درصد"],
                ["الف", "١٢٣", "٥٠٪"],
                ["ب", "٢٤٦", "٥٠٪"],
            ]
        },
    )
    analysis = _analyze(settings, path)
    generic = {column.header: column for column in analysis.generic.columns}
    assert generic["تعداد"].total == 369
    report = build_excel_report(analysis, source_hash="arabic")
    percent_records = [
        record for record in report.records
        if record.header == "درصد" and record.row_id != "header"
    ]
    assert percent_records[0].normalized_value == Decimal("0.5")
    assert not any(
        finding.code == "invalid_numeric" and finding.status.value == "FAIL"
        for finding in analysis.quality.findings
    )


def test_text_inside_a_numeric_measure_is_flagged_not_silently_missing(
    settings, tmp_path: Path
) -> None:
    source = tmp_path / "text_in_measure.csv"
    source.write_text("شاخص,تعداد\nالف,abc\nب,۱۲\n", encoding="utf-8-sig")
    document = DocumentReader(settings).read(source)
    report = build_document_report(document)
    record = next(
        item for item in report.records
        if item.header == "تعداد" and item.row_id == "R1"
    )
    assert record.data_type == "text"
    assert record.normalized_value == "abc"
    assert record.validation_status == "WARNING"
    assert any(issue.kind == "normalization_warning" for issue in report.issues)


def test_mixed_pdf_records_text_and_image_without_running_ocr(
    settings, tmp_path: Path, monkeypatch
) -> None:
    pytest.importorskip("pdfplumber")
    pytest.importorskip("PIL")
    pytest.importorskip("reportlab.pdfgen.canvas")
    from PIL import Image
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    image_path = tmp_path / "part.png"
    Image.new("RGB", (300, 300), "white").save(image_path)
    path = tmp_path / "mixed.pdf"
    pdf = canvas.Canvas(str(path))
    pdf.drawString(72, 750, "Administrative report with an embedded image 1405")
    pdf.drawImage(ImageReader(str(image_path)), 72, 400, width=250, height=250)
    pdf.save()

    reader = DocumentReader(settings)

    def fail_ocr(image):
        raise AssertionError("a text layer means OCR is not needed")

    monkeypatch.setattr(reader, "_ocr_pil_image", fail_ocr)
    document = reader.read(path)
    assert document.classification == "mixed_pdf"
    assert document.page_records[0]["kind"] == "mixed"
    assert document.page_records[0]["ocr_used"] is False
    assert document.page_records[0]["image_quality"] in {"low", "high"}
    assert "Administrative report" in document.compact_text()


def test_text_pdf_tables_are_extracted_with_page_number(settings, tmp_path: Path) -> None:
    pytest.importorskip("pdfplumber")
    pytest.importorskip("reportlab")
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

    path = tmp_path / "table.pdf"
    document_builder = SimpleDocTemplate(str(path))
    table = Table(
        [["Indicator", "Count"], ["A", "10"], ["B", "20"]],
        colWidths=[120, 80],
    )
    table.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ]
        )
    )
    document_builder.build([table])
    document = DocumentReader(settings).read(path)
    assert document.tables
    assert document.tables[0].headers == ["Indicator", "Count"]
    assert document.tables[0].rows[1] == ["B", "20"]
    assert any(item["type"] == "table" and item["page"] == 1 for item in document.block_sequence)


def test_accident_multiple_sections_are_all_detected_and_scoped(
    settings, make_workbook
) -> None:
    path = make_workbook(
        "accident_sections.xlsx",
        {
            "معابر": [
                ["گزارش تصادفات - بخش اول"],
                ["منطقه", "معبر", "فوتی", "جرحی", "خسارتی"],
                ["منطقه ۱", "معبر الف", 1, 2, 3],
                ["منطقه ۱", "معبر ب", 0, 1, 1],
                ["جمع منطقه ۱", None, 1, 3, 4],
                [None, None, None, None, None],
                ["گزارش تصادفات - بخش دوم"],
                ["منطقه", "معبر", "فوتی", "جرحی", "خسارتی"],
                ["منطقه ۲", "معبر ج", 2, 1, 0],
                ["منطقه ۲", "معبر د", 1, 0, 2],
                ["جمع منطقه ۲", None, 3, 1, 2],
            ]
        },
    )
    analysis = _analyze(settings, path)
    assert len(analysis.tables) == 2
    assert all(len(table.columns) == 5 for table in analysis.tables)
    semantics = build_accident_semantics(analysis, source=path.name)
    assert semantics.tables == 2
    assert semantics.zones == ["منطقه ۱", "منطقه ۲"]
    assert {"معبر الف", "معبر ب", "معبر ج", "معبر د"} <= set(semantics.passages)
    assert any(
        finding.code == "zone_subtotal_rows_excluded" for finding in semantics.findings
    )


def test_word_vertical_merged_cell_text_is_not_repeated(settings, tmp_path: Path) -> None:
    docx = pytest.importorskip("docx")
    path = tmp_path / "vertical_merge.docx"
    document = docx.Document()
    table = document.add_table(rows=3, cols=2)
    table.cell(0, 0).merge(table.cell(1, 0))
    table.cell(0, 0).text = "منطقه"
    table.cell(0, 1).text = "تعداد"
    table.cell(1, 1).text = "۱۰"
    table.cell(2, 0).text = "ب"
    table.cell(2, 1).text = "۲۰"
    document.save(path)

    word = DocumentReader(settings).read(path)
    assert word.tables
    table_document = word.tables[0]
    flattened = list(table_document.headers) + [
        cell for row in table_document.rows for cell in row
    ]
    assert flattened.count("منطقه") == 1
    assert flattened.count("تعداد") == 1
    assert any("ادغام عمودی" in item for item in table_document.merged_cells)


def test_identifier_only_row_gets_identifier_role(settings, make_workbook) -> None:
    path = make_workbook(
        "identifier_row.xlsx",
        {
            "داده": [
                ["پلاک", "مبلغ"],
                [1234567890, 100],
                [1234567891, None],
                ["جمع", 100],
            ]
        },
    )
    analysis = _analyze(settings, path)
    roles = _roles(analysis)
    assert roles[3] == RowRole.IDENTIFIER.value
    assert roles[2] == RowRole.DATA.value


def test_excel_text_inside_measure_column_is_flagged(settings, make_workbook) -> None:
    path = make_workbook(
        "excel_text_measure.xlsx",
        {
            "داده": [
                ["شاخص", "تعداد", "مبلغ"],
                ["الف", 10, 100],
                ["ب", "abc", 200],
                ["ج", 30, 300],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = build_excel_report(analysis, source_hash="text-measure")
    record = next(
        item for item in report.records
        if item.row_id == "R3" and item.column_id == "B"
    )
    assert record.data_type == "text"
    assert record.normalized_value == "abc"
    assert record.validation_status == "WARNING"
    assert any(issue.kind == "normalization_warning" for issue in report.issues)
    assert any(
        finding.code == "unexpected_text" and finding.status.value != "PASS"
        for finding in analysis.quality.findings
    )


def test_excel_without_a_detectable_table_is_an_extraction_failure(
    settings, make_workbook
) -> None:
    path = make_workbook(
        "no_table.xlsx",
        {"توضیحات": [["این برگه فقط یک یادداشت است."]]},
    )
    analysis = _analyze(settings, path)
    assert not analysis.tables
    report = build_excel_report(analysis, source_hash="no-table")
    assert report.failed
    assert any(issue.kind == "no_table" for issue in report.issues)


def test_image_document_records_ocr_page_evidence(settings, tmp_path: Path, monkeypatch) -> None:
    pytest.importorskip("PIL")
    from PIL import Image

    path = tmp_path / "scan.png"
    Image.new("RGB", (900, 700), "white").save(path)
    reader = DocumentReader(settings)
    monkeypatch.setattr(reader, "_ocr_pil_image", lambda image: "متن تصویر اداری ۱۴۰۵ " * 30)
    document = reader.read(path)
    assert document.kind == "image_ocr"
    assert document.classification == "image"
    assert document.page_records[0]["ocr_used"] is True
    assert document.page_records[0]["ocr_confidence"] > 0
    assert document.page_records[0]["image_quality"] == "high"
    assert document.page_records[0]["unreadable"] is False
    assert "متن تصویر" in document.compact_text()


def test_image_with_no_ocr_text_is_unreadable_not_fabricated(
    settings, tmp_path: Path, monkeypatch
) -> None:
    pytest.importorskip("PIL")
    from PIL import Image

    path = tmp_path / "empty_scan.png"
    Image.new("RGB", (900, 700), "white").save(path)
    reader = DocumentReader(settings)
    monkeypatch.setattr(reader, "_ocr_pil_image", lambda image: "")
    document = reader.read(path)
    assert document.page_records[0]["unreadable"] is True
    assert document.page_records[0]["ocr_confidence"] is None
    assert document.text_blocks == []
    assert document.warnings
    report = build_document_report(document)
    assert report.failed
