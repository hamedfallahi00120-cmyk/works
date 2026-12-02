"""Read common administrative files into a shared, bounded document model.

Supported: XLSX/XLSM (handled by the existing Excel workflow), CSV, DOCX,
PPTX, PDF, TXT and common raster images via optional Tesseract OCR.
Old binary DOC/PPT formats are intentionally not accepted.
"""

from __future__ import annotations

import csv
import logging
import os
import shutil
import zipfile
from pathlib import Path
from typing import Any

from local_office_ai.core.error_boundary import FailureCategory, record_failure
from local_office_ai.core.exceptions import EngineError
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.settings import Settings
from local_office_ai.ingestion.models import ExtractedDocument, ExtractedTable

LOGGER = get_logger(__name__)

SUPPORTED_DOCUMENT_SUFFIXES = {
    ".xlsx", ".xlsm", ".csv", ".docx", ".pptx", ".pdf", ".txt",
    ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp",
}
EXCEL_SUFFIXES = {".xlsx", ".xlsm"}
IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}


class DocumentReader:
    def __init__(self, settings: Settings, *, max_rows_per_table: int = 1500, max_pages: int = 150) -> None:
        self.settings = settings
        self.max_rows_per_table = max(50, int(max_rows_per_table))
        self.max_pages = max(1, int(max_pages))

    def read(self, path: Path | str) -> ExtractedDocument:
        source = Path(path).expanduser().resolve()
        self._validate(source)
        suffix = source.suffix.lower()
        if suffix in EXCEL_SUFFIXES:
            raise EngineError("فایل Excel باید از موتور تخصصی Excel خوانده شود.")
        readers = {
            ".csv": self._read_csv,
            ".docx": self._read_docx,
            ".pptx": self._read_pptx,
            ".pdf": self._read_pdf,
            ".txt": self._read_text,
        }
        if suffix in IMAGE_SUFFIXES:
            return self._read_image(source)
        reader = readers.get(suffix)
        if reader is None:
            raise EngineError(f"این قالب پشتیبانی نمی‌شود: {suffix or 'بدون پسوند'}")
        return reader(source)

    def _validate(self, source: Path) -> None:
        if not source.exists() or not source.is_file():
            raise EngineError(f"فایل پیدا نشد یا فایل معمولی نیست: {source}")
        if source.suffix.lower() not in SUPPORTED_DOCUMENT_SUFFIXES:
            raise EngineError(f"قالب فایل پشتیبانی نمی‌شود: {source.suffix}")
        if source.name.startswith("~$"):
            raise EngineError("فایل موقت قفل‌شده Office قابل پردازش نیست.")
        if source.stat().st_size <= 0:
            raise EngineError("فایل خالی است.")
        if source.stat().st_size > self.settings.max_file_mb * 1024 * 1024:
            raise EngineError(f"حجم فایل از سقف {self.settings.max_file_mb} مگابایت بیشتر است.")

    @staticmethod
    def _decode_text(source: Path) -> tuple[str, str]:
        raw = source.read_bytes()
        for encoding in ("utf-8-sig", "utf-8", "cp1256", "utf-16", "cp1252"):
            try:
                return raw.decode(encoding), encoding
            except UnicodeDecodeError:
                continue
        return raw.decode("utf-8", errors="replace"), "utf-8 (replacement)"

    def _read_text(self, source: Path) -> ExtractedDocument:
        text, encoding = self._decode_text(source)
        return ExtractedDocument(
            source=source,
            kind="text",
            title=source.stem,
            text_blocks=[("متن", text[:120_000])],
            warnings=["متن برای جلوگیری از مصرف زیاد حافظه به ۱۲۰ هزار نویسه محدود شد."] if len(text) > 120_000 else [],
            metadata={"encoding": encoding},
            classification="text",
            extraction_method="utf8_text",
            confidence=1.0,
        )

    def _read_csv(self, source: Path) -> ExtractedDocument:
        text, encoding = self._decode_text(source)
        sample = text[:8192]
        delimiter = ","
        try:
            delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
        except csv.Error:
            # Persian CSV files are often semicolon or tab separated.
            counts = {candidate: sample.count(candidate) for candidate in (",", ";", "\t", "|")}
            delimiter = max(counts, key=counts.get) if max(counts.values(), default=0) else ","
        rows: list[list[str]] = []
        try:
            for row in csv.reader(text.splitlines(), delimiter=delimiter):
                if not row or not any(str(cell).strip() for cell in row):
                    continue
                rows.append([str(cell).strip() for cell in row])
                if len(rows) > self.max_rows_per_table + 1:
                    break
        except csv.Error as exc:
            raise EngineError(f"خواندن CSV ناموفق بود: {exc}") from exc
        if not rows:
            raise EngineError("فایل CSV داده‌ای ندارد.")
        width = max(len(row) for row in rows)
        padded = [row + [""] * (width - len(row)) for row in rows]
        first = padded[0]
        # A header is accepted when it is mostly non-numeric text.
        from local_office_ai.excel.normalization import parse_number
        numeric_header_cells = sum(1 for value in first if parse_number(value, numeric_context=True).value is not None)
        header_present = bool(first) and numeric_header_cells <= max(0, len(first) // 3)
        headers = [value or f"ستون {index + 1}" for index, value in enumerate(first)] if header_present else [f"ستون {index + 1}" for index in range(width)]
        data_rows = padded[1:] if header_present else padded
        truncated = len(data_rows) > self.max_rows_per_table
        data_rows = data_rows[: self.max_rows_per_table]
        table = ExtractedTable(
            source=source,
            location="CSV",
            title=source.stem,
            headers=headers,
            rows=data_rows,
            truncated=truncated,
            warnings=["ردیف‌های CSV به سقف استخراج محدود شدند."] if truncated else [],
        )
        return ExtractedDocument(
            source=source,
            kind="csv",
            title=source.stem,
            tables=[table],
            metadata={"encoding": encoding, "delimiter": delimiter, "header_present": header_present},
            warnings=list(table.warnings),
            classification="csv",
            extraction_method="csv_reader",
            confidence=0.95 if header_present else 0.6,
        )

    def _read_docx(self, source: Path) -> ExtractedDocument:
        try:
            from docx import Document
            from docx.oxml.ns import qn
            from docx.table import Table
            from docx.text.paragraph import Paragraph
        except ImportError as exc:
            raise EngineError("برای خواندن Word، کتابخانه python-docx نصب نیست.") from exc
        try:
            document = Document(str(source))
        except Exception as exc:  # noqa: BLE001; boundary: data-processing
            raise EngineError(f"خواندن Word ناموفق بود: {exc}") from exc

        blocks: list[tuple[str, str]] = []
        tables: list[ExtractedTable] = []
        sequence: list[dict[str, Any]] = []
        headings: list[str] = []

        def iter_body(parent: Any) -> Any:
            for child in parent.element.body.iterchildren():
                if child.tag == qn("w:p"):
                    yield Paragraph(child, parent)
                elif child.tag == qn("w:tbl"):
                    yield Table(child, parent)

        paragraph_number = 0
        table_number = 0
        for item in iter_body(document):
            if isinstance(item, Paragraph):
                paragraph_number += 1
                text = item.text.strip()
                if not text:
                    continue
                style = getattr(getattr(item, "style", None), "name", "") or "متن"
                is_heading = style.casefold().startswith(
                    ("heading", "title", "subtitle")
                ) or "عنوان" in style
                location = (
                    f"عنوان {paragraph_number} / {style}"
                    if is_heading
                    else f"بند {paragraph_number} / {style}"
                )
                if is_heading:
                    headings.append(text)
                blocks.append((location, text))
                sequence.append(
                    {
                        "order": len(sequence) + 1,
                        "type": "heading" if is_heading else "paragraph",
                        "location": location,
                        "style": style,
                        "text": text,
                    }
                )
            elif isinstance(item, Table):
                table_number += 1
                raw, merged = _docx_table_rows(item)
                normalized = _normalize_table_rows(raw, self.max_rows_per_table)
                if normalized:
                    headers, rows, truncated = normalized
                    table = ExtractedTable(
                        source,
                        f"جدول Word {table_number}",
                        f"جدول {table_number}",
                        headers,
                        rows,
                        truncated,
                        merged_cells=merged,
                        header_confidence=_header_confidence(headers, rows),
                        source_order=table_number,
                    )
                    tables.append(table)
                    sequence.append(
                        {
                            "order": len(sequence) + 1,
                            "type": "table",
                            "location": table.location,
                            "table_index": len(tables) - 1,
                        }
                    )

        headers_footers: list[tuple[str, str]] = []
        for section_index, section in enumerate(document.sections, start=1):
            for variant, container in (
                ("header", section.header),
                ("footer", section.footer),
                ("first_page_header", section.first_page_header),
                ("first_page_footer", section.first_page_footer),
                ("even_page_header", section.even_page_header),
                ("even_page_footer", section.even_page_footer),
            ):
                try:
                    text = "\n".join(
                        paragraph.text.strip()
                        for paragraph in container.paragraphs
                        if paragraph.text.strip()
                    )
                    for table in container.tables:
                        rows, _ = _docx_table_rows(table)
                        text += "\n" + " | ".join(
                            " | ".join(row) for row in rows if any(row)
                        )
                    if text.strip():
                        headers_footers.append(
                            (f"{variant} بخش {section_index}", text.strip())
                        )
                except (AttributeError, KeyError, ValueError) as exc:  # noqa: BLE001 - a missing header part is normal; boundary: optional-fallback
                    record_failure(
                        LOGGER,
                        FailureCategory.OPTIONAL_FALLBACK,
                        "ingestion.reader",
                        "docx.header_footer",
                        exc,
                        level=logging.DEBUG,
                        context={"section": section_index, "variant": variant},
                    )
                    continue

        footnotes = _docx_footnotes(source)
        warnings: list[str] = []
        if not blocks and not tables:
            warnings.append("متن یا جدول قابل استخراج در سند Word پیدا نشد.")
        if any("ادغام" in item for table in tables for item in table.merged_cells):
            warnings.append(
                "سلول‌های ادغام‌شده Word شناسایی شدند؛ متن تکراری سلول ادغامی یک‌بار ثبت شد."
            )
        metadata = {
            "headings": headings,
            "body_items": len(sequence),
            "table_count": len(tables),
            "header_footer_count": len(headers_footers),
            "footnote_count": len(footnotes),
            "dates": _document_dates(
                [text for _, text in blocks]
                + [cell for table in tables for row in table.rows for cell in row]
                + [text for _, text in headers_footers]
                + footnotes
            ),
        }
        return ExtractedDocument(
            source=source,
            kind="word",
            title=source.stem,
            text_blocks=blocks,
            tables=tables,
            warnings=warnings,
            metadata=metadata,
            block_sequence=sequence,
            headers_footers=headers_footers,
            footnotes=footnotes,
            classification="docx",
            extraction_method="python-docx",
            confidence=1.0 if (blocks or tables) else 0.0,
        )

    def _read_pptx(self, source: Path) -> ExtractedDocument:
        try:
            from pptx import Presentation
        except ImportError as exc:
            raise EngineError("برای خواندن PowerPoint، کتابخانه python-pptx نصب نیست.") from exc
        try:
            presentation = Presentation(str(source))
        except Exception as exc:  # noqa: BLE001; boundary: data-processing
            raise EngineError(f"خواندن PowerPoint ناموفق بود: {exc}") from exc
        blocks: list[tuple[str, str]] = []
        tables: list[ExtractedTable] = []
        charts: list[dict[str, Any]] = []
        sequence: list[dict[str, Any]] = []
        warnings: list[str] = []
        slides = list(presentation.slides)
        for slide_number, slide in enumerate(slides[: self.max_pages], start=1):
            title = ""
            try:
                if slide.shapes.title is not None:
                    title = slide.shapes.title.text.strip()
            except (AttributeError, ValueError) as exc:  # noqa: BLE001; boundary: optional-fallback
                record_failure(
                    LOGGER,
                    FailureCategory.OPTIONAL_FALLBACK,
                    "ingestion.reader",
                    "pptx.title",
                    exc,
                    level=logging.DEBUG,
                    context={"slide": slide_number},
                )
                title = ""
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    text = shape.text.strip()
                    if not text:
                        continue
                    location = f"اسلاید {slide_number}" + (f" / {title}" if title else "")
                    blocks.append((location, text))
                    sequence.append(
                        {
                            "order": len(sequence) + 1,
                            "type": "title" if text == title else "text",
                            "location": location,
                            "slide": slide_number,
                            "text": text,
                        }
                    )
                if getattr(shape, "has_table", False):
                    raw = [[cell.text.strip() for cell in row.cells] for row in shape.table.rows]
                    normalized = _normalize_table_rows(raw, self.max_rows_per_table)
                    if normalized:
                        headers, rows, truncated = normalized
                        table = ExtractedTable(
                            source,
                            f"اسلاید {slide_number}",
                            f"جدول اسلاید {slide_number}",
                            headers,
                            rows,
                            truncated,
                            header_confidence=_header_confidence(headers, rows),
                            source_order=slide_number,
                        )
                        tables.append(table)
                        sequence.append(
                            {
                                "order": len(sequence) + 1,
                                "type": "table",
                                "location": table.location,
                                "slide": slide_number,
                                "table_index": len(tables) - 1,
                            }
                        )
                if getattr(shape, "has_chart", False):
                    chart_record = _pptx_chart_record(shape.chart, slide_number)
                    if chart_record is not None:
                        charts.append(chart_record)
                        sequence.append(
                            {
                                "order": len(sequence) + 1,
                                "type": "chart",
                                "location": f"اسلاید {slide_number}",
                                "slide": slide_number,
                                "chart_index": len(charts) - 1,
                            }
                        )
            try:
                notes = slide.notes_slide.notes_text_frame.text.strip()
                if notes:
                    blocks.append((f"یادداشت سخنران اسلاید {slide_number}", notes))
                    sequence.append(
                        {
                            "order": len(sequence) + 1,
                            "type": "notes",
                            "location": f"یادداشت سخنران اسلاید {slide_number}",
                            "slide": slide_number,
                            "text": notes,
                        }
                    )
            except (AttributeError, KeyError, ValueError) as exc:  # noqa: BLE001; boundary: optional-fallback
                record_failure(
                    LOGGER,
                    FailureCategory.OPTIONAL_FALLBACK,
                    "ingestion.reader",
                    "pptx.notes",
                    exc,
                    level=logging.DEBUG,
                    context={"slide": slide_number},
                )
        if len(slides) > self.max_pages:
            warnings.append(f"تعداد اسلایدها از سقف {self.max_pages} بیشتر بود؛ ادامه بررسی نشد.")
        if not blocks and not tables and not charts:
            warnings.append("متن یا جدول قابل استخراج در اسلایدها پیدا نشد.")
        metadata = {
            "slides": len(slides),
            "charts": len(charts),
            "tables": len(tables),
            "notes": sum(1 for item in sequence if item["type"] == "notes"),
            "dates": _document_dates([text for _, text in blocks]),
        }
        return ExtractedDocument(
            source=source,
            kind="powerpoint",
            title=source.stem,
            text_blocks=blocks,
            tables=tables,
            slide_count=len(slides),
            warnings=warnings,
            metadata=metadata,
            block_sequence=sequence,
            charts=charts,
            classification="pptx",
            extraction_method="python-pptx",
            confidence=1.0 if (blocks or tables or charts) else 0.0,
        )

    def _read_pdf(self, source: Path) -> ExtractedDocument:
        try:
            import pdfplumber
        except ImportError as exc:
            raise EngineError("برای خواندن PDF، کتابخانه pdfplumber نصب نیست.") from exc
        blocks: list[tuple[str, str]] = []
        tables: list[ExtractedTable] = []
        warnings: list[str] = []
        page_records: list[dict[str, Any]] = []
        sequence: list[dict[str, Any]] = []
        total_pages = 0
        try:
            with pdfplumber.open(str(source)) as pdf:
                total_pages = len(pdf.pages)
                pages = pdf.pages[: self.max_pages]
                for page_number, page in enumerate(pages, start=1):
                    text = (page.extract_text(layout=False) or "").strip()
                    table_error = ""
                    try:
                        page_tables = page.extract_tables() or []
                    except Exception as exc:  # noqa: BLE001; boundary: data-processing
                        page_tables = []
                        table_error = record_failure(
                            LOGGER,
                            FailureCategory.DATA_PROCESSING,
                            "ingestion.reader",
                            "pdf.extract_tables",
                            exc,
                            context={"page": page_number},
                        )
                    images = list(getattr(page, "images", []) or [])
                    page_area = max(1.0, float(getattr(page, "width", 1)) * float(getattr(page, "height", 1)))
                    image_area = 0.0
                    max_image_size = 0
                    for image in images:
                        try:
                            width = float(image.get("x1", 0)) - float(image.get("x0", 0))
                            height = float(image.get("bottom", 0)) - float(image.get("top", 0))
                            image_area += max(0.0, width) * max(0.0, height)
                            max_image_size = max(max_image_size, int(width), int(height))
                        except (TypeError, ValueError):
                            continue
                    image_ratio = min(1.0, image_area / page_area)
                    has_text = len(text) >= 20
                    has_images = bool(images)
                    if has_text and has_images:
                        page_kind = "mixed"
                    elif has_text:
                        page_kind = "text"
                    elif has_images:
                        page_kind = "scanned" if image_ratio >= 0.55 else "image"
                    else:
                        page_kind = "empty"
                    record: dict[str, Any] = {
                        "page": page_number,
                        "kind": page_kind,
                        "text_characters": len(text),
                        "table_count": len(page_tables),
                        "image_count": len(images),
                        "image_area_ratio": round(image_ratio, 4),
                        "image_quality": (
                            "low" if has_images and max_image_size and max_image_size < 600
                            else ("high" if has_images else "")
                        ),
                        "ocr_used": False,
                        "ocr_confidence": None,
                        "unreadable": False,
                        "table_extraction_failed": bool(table_error),
                        "warnings": [],
                    }
                    if table_error:
                        record["warnings"].append(
                            f"استخراج جدول این صفحه ناموفق بود: {table_error}"
                        )
                        warnings.append(
                            f"صفحه {page_number}: استخراج جدول ناموفق بود؛ "
                            "متن همان صفحه حفظ شد و هیچ جدولی برای آن ساخته نشد."
                        )
                    if text:
                        blocks.append((f"صفحه {page_number}", text[:20_000]))
                        sequence.append(
                            {
                                "order": len(sequence) + 1,
                                "type": "page_text",
                                "location": f"صفحه {page_number}",
                                "page": page_number,
                                "text": text[:20_000],
                            }
                        )
                    for table_index, raw in enumerate(page_tables, start=1):
                        normalized = _normalize_table_rows(raw, self.max_rows_per_table)
                        if normalized:
                            headers, rows, truncated = normalized
                            table = ExtractedTable(
                                source,
                                f"صفحه {page_number}",
                                f"جدول صفحه {page_number} - {table_index}",
                                headers,
                                rows,
                                truncated,
                                header_confidence=_header_confidence(headers, rows),
                                source_order=page_number,
                            )
                            tables.append(table)
                            sequence.append(
                                {
                                    "order": len(sequence) + 1,
                                    "type": "table",
                                    "location": table.location,
                                    "page": page_number,
                                    "table_index": len(tables) - 1,
                                }
                            )
                    if not text and has_images:
                        # OCR is a fallback, never the first choice.  A page with a
                        # real text layer is never sent through OCR.
                        try:
                            image = page.to_image(resolution=150).original
                            ocr_text = self._ocr_pil_image(image)
                            if ocr_text.strip():
                                confidence = _ocr_confidence(ocr_text, max_image_size)
                                record["ocr_used"] = True
                                record["ocr_confidence"] = confidence
                                blocks.append((f"صفحه {page_number} / OCR", ocr_text[:20_000]))
                                sequence.append(
                                    {
                                        "order": len(sequence) + 1,
                                        "type": "page_ocr",
                                        "location": f"صفحه {page_number} / OCR",
                                        "page": page_number,
                                        "text": ocr_text[:20_000],
                                        "confidence": confidence,
                                    }
                                )
                            else:
                                record["unreadable"] = True
                                record["warnings"].append("OCR متنی برنگرداند.")
                        except Exception as exc:  # noqa: BLE001; boundary: external-service
                            record["unreadable"] = True
                            record["warnings"].append(f"OCR در دسترس نبود: {exc}")
                            warnings.append(f"صفحه {page_number} متن قابل استخراج نداشت؛ OCR در دسترس نبود: {exc}")
                    elif not text and not has_images:
                        record["unreadable"] = True
                        record["warnings"].append("صفحه نه متن دارد و نه تصویر قابل OCR.")
                        warnings.append(f"صفحه {page_number} خوانا نبود و هیچ مقدار ساختگی برای آن ساخته نشد.")
                    page_records.append(record)
                    warnings.extend(f"صفحه {page_number}: {item}" for item in record["warnings"])
                total_pages = len(pdf.pages)
        except Exception as exc:  # noqa: BLE001; boundary: data-processing
            raise EngineError(f"خواندن PDF ناموفق بود: {exc}") from exc
        if total_pages > self.max_pages:
            warnings.append(f"فقط {self.max_pages} صفحه از {total_pages} صفحه بررسی شد.")
        if not blocks and not tables:
            warnings.append("متن قابل استخراج در PDF پیدا نشد؛ ممکن است سند اسکن‌شده یا رمزگذاری‌شده باشد.")
        classification = _pdf_classification(page_records)
        confidences = [
            record["ocr_confidence"]
            for record in page_records
            if record.get("ocr_confidence") is not None
        ]
        if any(record["kind"] == "text" for record in page_records):
            confidences.append(1.0)
        confidence = sum(confidences) / len(confidences) if confidences else 0.0
        metadata = {
            "classification": classification,
            "pages": total_pages,
            "page_kinds": {kind: sum(1 for r in page_records if r["kind"] == kind) for kind in {r["kind"] for r in page_records}},
            "ocr_pages": sum(1 for record in page_records if record["ocr_used"]),
            "unreadable_pages": [record["page"] for record in page_records if record["unreadable"]],
            "tables": len(tables),
            "dates": _document_dates([text for _, text in blocks]),
        }
        return ExtractedDocument(
            source=source,
            kind="pdf",
            title=source.stem,
            text_blocks=blocks,
            tables=tables,
            page_count=total_pages,
            warnings=warnings,
            metadata=metadata,
            block_sequence=sequence,
            page_records=page_records,
            classification=classification,
            extraction_method="pdfplumber+ocr_fallback",
            confidence=confidence,
        )

    def _read_image(self, source: Path) -> ExtractedDocument:
        try:
            from PIL import Image, ImageOps
        except ImportError as exc:
            raise EngineError("برای OCR تصویر، کتابخانه Pillow نصب نیست.") from exc
        try:
            with Image.open(source) as original:
                image = ImageOps.exif_transpose(original).convert("RGB")
                image.thumbnail((3000, 3000))
                max_image_size = max(0, max(image.size))
                text = self._ocr_pil_image(image)
        except EngineError:
            raise
        except Exception as exc:  # noqa: BLE001; boundary: data-processing
            raise EngineError(f"بازکردن تصویر ناموفق بود: {exc}") from exc
        warnings = []
        if not text.strip():
            warnings.append("متنی از تصویر استخراج نشد؛ کیفیت تصویر یا زبان OCR را بررسی کنید.")
        confidence = _ocr_confidence(text, max_image_size) if text.strip() else 0.0
        image_quality = "low" if max_image_size and max_image_size < 600 else "high"
        page_record = {
            "page": 1,
            "kind": "image",
            "text_characters": len(text),
            "table_count": 0,
            "image_count": 1,
            "image_area_ratio": 1.0,
            "image_quality": image_quality,
            "ocr_used": True,
            "ocr_confidence": confidence if text.strip() else None,
            "unreadable": not bool(text.strip()),
            "warnings": list(warnings),
        }
        sequence = (
            [
                {
                    "order": 1,
                    "type": "paragraph",
                    "location": "OCR تصویر",
                    "text": text,
                }
            ]
            if text.strip()
            else []
        )
        return ExtractedDocument(
            source=source,
            kind="image_ocr",
            title=source.stem,
            text_blocks=[("OCR تصویر", text)] if text.strip() else [],
            warnings=warnings,
            metadata={
                "image_quality": image_quality,
                "ocr_confidence": confidence if text.strip() else None,
            },
            block_sequence=sequence,
            page_records=[page_record],
            classification="image",
            extraction_method="tesseract_ocr",
            confidence=confidence,
        )

    def _ocr_pil_image(self, image: Any) -> str:
        try:
            import pytesseract
        except ImportError as exc:
            raise EngineError("برای OCR، pytesseract نصب نیست.") from exc
        configured = os.environ.get("TESSERACT_CMD", "").strip()
        candidates = [
            configured,
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            str(self.settings.project_root / "tools" / "Tesseract-OCR" / "tesseract.exe"),
        ]
        executable = next((item for item in candidates if item and Path(item).is_file()), None)
        if executable:
            pytesseract.pytesseract.tesseract_cmd = executable
        elif not shutil.which("tesseract"):
            raise EngineError("موتور Tesseract در ویندوز نصب یا در PATH ثبت نشده است.")
        try:
            languages = set(pytesseract.get_languages(config=""))
        except Exception as exc:  # noqa: BLE001; boundary: data-processing
            raise EngineError(f"Tesseract اجرا نشد: {exc}") from exc
        if "fas" not in languages:
            raise EngineError("زبان فارسی Tesseract (fas.traineddata) نصب نیست؛ OCR فارسی قابل اجرا نیست.")
        lang = "fas+eng" if "eng" in languages else "fas"
        try:
            return pytesseract.image_to_string(image, lang=lang, config="--psm 6")
        except Exception as exc:  # noqa: BLE001; boundary: data-processing
            raise EngineError(f"استخراج OCR ناموفق بود: {exc}") from exc


def _ocr_confidence(text: str, max_image_size: int) -> float:
    """Conservative confidence: text volume and image resolution, never invented."""
    length_score = min(1.0, len(text.strip()) / 400.0)
    resolution_score = 0.4 if max_image_size and max_image_size < 600 else 0.9
    return round(max(0.0, min(0.99, 0.35 + 0.45 * length_score + 0.2 * resolution_score)), 4)


def _pdf_classification(records: list[dict[str, Any]]) -> str:
    kinds = [record["kind"] for record in records]
    if not kinds:
        return "empty_pdf"
    text_pages = sum(1 for kind in kinds if kind == "text")
    mixed_pages = sum(1 for kind in kinds if kind == "mixed")
    scanned_pages = sum(1 for kind in kinds if kind == "scanned")
    image_pages = sum(1 for kind in kinds if kind == "image")
    if mixed_pages or (text_pages and (scanned_pages or image_pages)):
        return "mixed_pdf"
    if scanned_pages and not text_pages:
        return "scanned_pdf"
    if image_pages and not text_pages:
        return "image_pdf"
    if text_pages:
        return "text_pdf"
    return "empty_pdf"


def _pptx_chart_record(chart: Any, slide_number: int) -> dict[str, Any] | None:
    """Record chart type, series and categories without recomputing any value."""
    try:
        chart_type = str(getattr(chart, "chart_type", "unknown"))
    except (AttributeError, TypeError, ValueError) as exc:  # noqa: BLE001; boundary: optional-fallback
        record_failure(
            LOGGER,
            FailureCategory.OPTIONAL_FALLBACK,
            "ingestion.reader",
            "pptx.chart_type",
            exc,
            level=logging.DEBUG,
            context={"slide": slide_number},
        )
        chart_type = "unknown"
    categories: list[Any] = []
    try:
        plots = list(getattr(chart, "plots", []) or [])
        if plots:
            categories = [str(item) for item in (getattr(plots[0], "categories", []) or [])]
    except (AttributeError, IndexError, KeyError, TypeError, ValueError) as exc:  # noqa: BLE001; boundary: optional-fallback
        record_failure(
            LOGGER,
            FailureCategory.OPTIONAL_FALLBACK,
            "ingestion.reader",
            "pptx.chart_categories",
            exc,
            level=logging.DEBUG,
            context={"slide": slide_number},
        )
        categories = []
    series: list[dict[str, Any]] = []
    try:
        from pptx.oxml.ns import qn

        for item in getattr(chart, "series", []) or []:
            values = []
            for value in getattr(item, "values", []) or []:
                values.append(str(value) if value is not None else None)
            references = [
                str(node.text)
                for node in getattr(item, "_element", None).iter(qn("c:f"))
                if getattr(node, "text", None)
            ] if getattr(item, "_element", None) is not None else []
            series.append(
                {
                    "name": str(getattr(item, "name", "") or ""),
                    "values": values,
                    "references": references,
                }
            )
    except (AttributeError, ImportError, IndexError, KeyError, TypeError, ValueError) as exc:  # noqa: BLE001; boundary: optional-fallback
        record_failure(
            LOGGER,
            FailureCategory.OPTIONAL_FALLBACK,
            "ingestion.reader",
            "pptx.chart_series",
            exc,
            level=logging.DEBUG,
            context={"slide": slide_number},
        )
        series = []
    if not series and not categories:
        return None
    embedded_workbook = ""
    relationship_id = ""
    try:
        for rel_id, relationship in getattr(getattr(chart, "part", None), "rels", {}).items():
            target = str(getattr(relationship, "target_ref", "") or "")
            if target.lower().endswith((".xlsx", ".xlsm")):
                embedded_workbook = target
                relationship_id = str(rel_id)
                break
    except (AttributeError, KeyError, TypeError, ValueError) as exc:  # noqa: BLE001 - optional package relationship; boundary: optional-fallback
        record_failure(
            LOGGER,
            FailureCategory.OPTIONAL_FALLBACK,
            "ingestion.reader",
            "pptx.chart_relationship",
            exc,
            level=logging.DEBUG,
            context={"slide": slide_number},
        )
        embedded_workbook = ""
    return {
        "slide": slide_number,
        "chart_type": chart_type,
        "categories": categories,
        "series": series,
        "source": "embedded_chart_workbook",
        "embedded_workbook": embedded_workbook,
        "relationship_id": relationship_id,
        "data_link_status": "embedded_workbook" if embedded_workbook else "cached_series_only",
        "note": "مقادیر نمودار همان‌طور که در فایل ذخیره شده‌اند ثبت شده‌اند؛ محاسبه مجدد انجام نشد.",
    }


def _document_dates(texts: Any) -> list[str]:
    """Find date tokens in extracted text without interpreting or shifting them."""
    import re

    from local_office_ai.excel.normalization import looks_like_date, normalize_digits

    pattern = re.compile(r"[0-9۰-۹٠-٩]{2,4}[/\-][0-9۰-۹٠-٩]{1,2}[/\-][0-9۰-۹٠-٩]{1,2}")
    found: list[str] = []
    for text in texts:
        for token in pattern.findall(str(text or "")):
            normalized = normalize_digits(token)
            if looks_like_date(normalized) and normalized not in found:
                found.append(normalized)
    return found


def _docx_table_rows(table: Any) -> tuple[list[list[str]], list[str]]:
    """Read a Word table without repeating merged-cell text.

    ``python-docx`` returns the same underlying ``w:tc`` for every grid column a
    horizontal merge covers, so a merged header would otherwise appear two or
    three times.  Each unique cell is emitted once and the duplicate positions
    are recorded as merged-cell evidence.
    """
    rows: list[list[str]] = []
    merged: list[str] = []
    seen_global: dict[str, tuple[int, int]] = {}
    for row_index, row in enumerate(table.rows, start=1):
        seen: dict[str, int] = {}
        values: list[str] = []
        for column_index, cell in enumerate(row.cells, start=1):
            identity = cell._tc.getroottree().getpath(cell._tc)
            if identity in seen:
                merged.append(
                    f"R{row_index}C{column_index} از R{row_index}C{seen[identity]} ادغام افقی شده است"
                )
                continue
            seen[identity] = column_index
            if identity in seen_global:
                origin_row, origin_col = seen_global[identity]
                merged.append(
                    f"R{row_index}C{column_index} از R{origin_row}C{origin_col} ادغام عمودی شده است"
                )
                values.append("")
                continue
            seen_global[identity] = (row_index, column_index)
            values.append(cell.text.strip())
        rows.append(values)
    return rows, merged


def _docx_footnotes(source: Path) -> list[str]:
    """Read footnote text from the Word package when the part exists."""
    try:
        import xml.etree.ElementTree as ET

        with zipfile.ZipFile(source) as archive:
            if "word/footnotes.xml" not in archive.namelist():
                return []
            root = ET.fromstring(archive.read("word/footnotes.xml"))
    except (OSError, KeyError, SyntaxError, ValueError, zipfile.BadZipFile) as exc:  # noqa: BLE001 - optional part; boundary: optional-fallback
        record_failure(
            LOGGER,
            FailureCategory.OPTIONAL_FALLBACK,
            "ingestion.reader",
            "docx.footnotes",
            exc,
            level=logging.DEBUG,
        )
        return []
    namespace = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    notes: list[str] = []
    for footnote in root.iter(f"{namespace}footnote"):
        text = "".join(node.text or "" for node in footnote.iter(f"{namespace}t")).strip()
        if text:
            notes.append(text)
    return notes


def _header_confidence(headers: list[str], rows: list[list[Any]]) -> float:
    if not headers:
        return 0.0
    text_headers = 0
    for header in headers:
        from local_office_ai.excel.normalization import looks_like_number

        if header and not looks_like_number(header):
            text_headers += 1
    text_ratio = text_headers / len(headers)
    return round(min(1.0, 0.5 + 0.5 * text_ratio), 4) if rows else round(0.4 * text_ratio, 4)


def _normalize_table_rows(raw: list[list[Any]] | None, limit: int) -> tuple[list[str], list[list[Any]], bool] | None:
    if not raw:
        return None
    cleaned = [[str(value).strip() if value is not None else "" for value in row] for row in raw]
    cleaned = [row for row in cleaned if any(cell for cell in row)]
    if not cleaned:
        return None
    width = max(len(row) for row in cleaned)
    cleaned = [row + [""] * (width - len(row)) for row in cleaned]
    first = cleaned[0]
    headers = [cell or f"ستون {index + 1}" for index, cell in enumerate(first)]
    rows = cleaned[1:]
    truncated = len(rows) > limit
    return headers, rows[:limit], truncated
