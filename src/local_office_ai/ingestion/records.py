"""The Phase-03 intermediate extraction standard.

Every extracted cell becomes one :class:`ExtractionRecord` with a stable set
of provenance fields:

``SourceFile``, ``SourceHash``, ``Sheet/Page/Slide``, ``TableID``, ``RowID``,
``ColumnID``, ``CellRange``, ``OriginalValue``, ``NormalizedValue``,
``DataType``, ``RowRole``, ``Unit``, ``ExtractionMethod``, ``Confidence`` and
``ValidationStatus``.

The raw value is never replaced by the normalized value.  When normalization is
uncertain, the record keeps both and marks ``WARNING`` instead of inventing a
value.  The report that wraps these records also carries coverage, duplicate
rows, and every incomplete/error finding.
"""

from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass, field
from datetime import date, datetime
from enum import Enum
from pathlib import Path
from typing import Any, Iterable

from local_office_ai.core.models import ValueKind
from local_office_ai.excel.normalization import parse_value
from local_office_ai.excel.row_roles import RowRole
from local_office_ai.excel.sheet_analyzer import summary_label_role
from local_office_ai.excel.units import UnitInfo, detect_unit
from local_office_ai.ingestion.models import ExtractedDocument

MAX_RECORDS = 200_000


class ValidationStatus(str, Enum):
    PASS = "PASS"
    WARNING = "WARNING"
    FAIL = "FAIL"
    UNKNOWN = "UNKNOWN"


def file_sha256(path: Path | str) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _jsonable(value: Any) -> Any:
    from decimal import Decimal

    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    if isinstance(value, Enum):
        return value.value
    return value


@dataclass
class ExtractionRecord:
    source_file: str
    source_hash: str
    location_type: str
    location: str
    table_id: str
    row_id: str
    column_id: str
    cell_range: str
    original_value: Any
    normalized_value: Any
    data_type: str
    row_role: str
    unit: str = ""
    extraction_method: str = ""
    confidence: float = 1.0
    validation_status: str = ValidationStatus.PASS.value
    header: str = ""
    notes: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_file": self.source_file,
            "source_hash": self.source_hash,
            "location_type": self.location_type,
            "location": self.location,
            "table_id": self.table_id,
            "row_id": self.row_id,
            "column_id": self.column_id,
            "cell_range": self.cell_range,
            "original_value": _jsonable(self.original_value),
            "normalized_value": _jsonable(self.normalized_value),
            "data_type": self.data_type,
            "row_role": self.row_role,
            "unit": self.unit,
            "extraction_method": self.extraction_method,
            "confidence": round(float(self.confidence), 4),
            "validation_status": self.validation_status,
            "header": self.header,
            "notes": list(self.notes),
        }


@dataclass
class ExtractionIssue:
    source_file: str
    location: str
    table_id: str
    kind: str
    message: str
    severity: str = ValidationStatus.WARNING.value
    row_id: str = ""
    column_id: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_file": self.source_file,
            "location": self.location,
            "table_id": self.table_id,
            "row_id": self.row_id,
            "column_id": self.column_id,
            "kind": self.kind,
            "message": self.message,
            "severity": self.severity,
        }


@dataclass
class DuplicateRowGroup:
    table_id: str
    row_numbers: list[int]
    signature: str

    def to_dict(self) -> dict[str, Any]:
        return {
            "table_id": self.table_id,
            "row_numbers": list(self.row_numbers),
            "signature": self.signature,
        }


@dataclass
class TableCoverage:
    table_id: str
    location: str
    title: str
    row_count: int
    column_count: int
    cell_count: int
    non_empty_cells: int
    normalized_cells: int
    missing_cells: int
    invalid_cells: int
    identifier_cells: int
    measure_cells: int
    duplicate_rows: int
    coverage: float
    normalization_coverage: float
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "table_id": self.table_id,
            "location": self.location,
            "title": self.title,
            "row_count": self.row_count,
            "column_count": self.column_count,
            "cell_count": self.cell_count,
            "non_empty_cells": self.non_empty_cells,
            "normalized_cells": self.normalized_cells,
            "missing_cells": self.missing_cells,
            "invalid_cells": self.invalid_cells,
            "identifier_cells": self.identifier_cells,
            "measure_cells": self.measure_cells,
            "duplicate_rows": self.duplicate_rows,
            "coverage": round(self.coverage, 4),
            "normalization_coverage": round(self.normalization_coverage, 4),
            "warnings": list(self.warnings),
        }


@dataclass
class ExtractionReport:
    source_file: str
    source_hash: str
    kind: str
    records: list[ExtractionRecord] = field(default_factory=list)
    issues: list[ExtractionIssue] = field(default_factory=list)
    tables: list[TableCoverage] = field(default_factory=list)
    duplicates: list[DuplicateRowGroup] = field(default_factory=list)
    format_summary: dict[str, Any] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    generated_at: str = field(default_factory=lambda: datetime.now().isoformat(timespec="seconds"))

    @property
    def record_count(self) -> int:
        return len(self.records)

    @property
    def table_count(self) -> int:
        return len(self.tables)

    @property
    def cell_count(self) -> int:
        return sum(table.cell_count for table in self.tables)

    @property
    def non_empty_cells(self) -> int:
        return sum(table.non_empty_cells for table in self.tables)

    @property
    def coverage(self) -> float:
        if not self.tables or not self.cell_count:
            return 0.0
        return self.non_empty_cells / self.cell_count

    @property
    def normalization_coverage(self) -> float:
        if not self.non_empty_cells:
            return 0.0
        return sum(table.normalized_cells for table in self.tables) / self.non_empty_cells

    @property
    def failed(self) -> bool:
        return any(issue.severity == ValidationStatus.FAIL.value for issue in self.issues)

    def role_counts(self) -> dict[str, int]:
        counts: dict[str, int] = {}
        for record in self.records:
            counts[record.row_role] = counts.get(record.row_role, 0) + 1
        return counts

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_file": self.source_file,
            "source_hash": self.source_hash,
            "kind": self.kind,
            "generated_at": self.generated_at,
            "record_count": self.record_count,
            "table_count": self.table_count,
            "cell_count": self.cell_count,
            "non_empty_cells": self.non_empty_cells,
            "coverage": round(self.coverage, 4),
            "normalization_coverage": round(self.normalization_coverage, 4),
            "failed": self.failed,
            "role_counts": self.role_counts(),
            "format_summary": dict(self.format_summary),
            "tables": [table.to_dict() for table in self.tables],
            "duplicates": [group.to_dict() for group in self.duplicates],
            "issues": [issue.to_dict() for issue in self.issues],
            "warnings": list(self.warnings),
            "records": [record.to_dict() for record in self.records],
        }

    def to_markdown(self) -> str:
        lines = [
            f"# گزارش استخراج — {self.source_file}",
            "",
            f"- نوع سند: `{self.kind}`",
            f"- هش فایل: `{self.source_hash}`",
            f"- زمان تولید: {self.generated_at}",
            f"- جدول‌ها: {self.table_count}",
            f"- رکوردهای سلولی: {self.record_count}",
            f"- پوشش سلول‌های غیرخالی: {self.coverage:.1%}",
            f"- پوشش نرمال‌سازی: {self.normalization_coverage:.1%}",
            f"- وضعیت: {'ناموفق' if self.failed else 'قابل استفاده با هشدارهای ثبت‌شده'}",
            "",
            "## نقش ردیف‌ها",
            "",
        ]
        for role, count in sorted(self.role_counts().items()):
            lines.append(f"- `{role}`: {count}")
        lines.extend(["", "## پوشش جدول‌ها", ""])
        for table in self.tables:
            lines.append(
                f"- `{table.table_id}` ({table.location}) — ردیف {table.row_count}، ستون "
                f"{table.column_count}، پوشش {table.coverage:.1%}، ردیف تکراری {table.duplicate_rows}"
            )
        if self.duplicates:
            lines.extend(["", "## ردیف‌های تکراری", ""])
            for group in self.duplicates:
                lines.append(f"- `{group.table_id}`: ردیف‌های {group.row_numbers}")
        lines.extend(["", "## خطاها و داده ناقص", ""])
        if not self.issues:
            lines.append("- موردی ثبت نشد.")
        for issue in self.issues:
            lines.append(
                f"- [{issue.severity}] `{issue.kind}` در `{issue.table_id}` "
                f"(ردیف {issue.row_id or '—'}، ستون {issue.column_id or '—'}): {issue.message}"
            )
        if self.warnings:
            lines.extend(["", "## هشدارهای کلی", ""])
            lines.extend(f"- {warning}" for warning in self.warnings)
        return "\n".join(lines) + "\n"


def _summary_role(first_value: Any) -> RowRole:
    if first_value is None:
        return RowRole.DATA
    text = str(first_value).strip()
    if not text:
        return RowRole.DATA
    role = summary_label_role(text)
    return {
        "total": RowRole.TOTAL,
        "subtotal": RowRole.SUBTOTAL,
        "difference": RowRole.UNKNOWN,
        "percentage": RowRole.PERCENTAGE,
        "note": RowRole.NOTE,
    }.get(role or "", RowRole.DATA)


def _identifier_header(header: str) -> bool:
    lowered = str(header or "").casefold()
    return any(
        word in lowered
        for word in ("شناسه", "کد", "شماره", "ردیف", "پلاک", "id", "code", "serial", "no.")
    )


def _numeric_header(header: str) -> bool:
    lowered = str(header or "").casefold()
    if not lowered or _identifier_header(lowered):
        return False
    return any(
        word in lowered
        for word in (
            "تعداد", "عدد", "مبلغ", "مقدار", "درصد", "امتیاز", "نفر", "مورد",
            "count", "number", "amount", "value", "total", "sum", "percent", "score",
        )
    )


def _record_cell(
    *,
    source_file: str,
    source_hash: str,
    location_type: str,
    location: str,
    table_id: str,
    row_id: str,
    column_id: str,
    cell_range: str,
    original: Any,
    header: str,
    role: RowRole,
    unit: UnitInfo,
    extraction_method: str,
    confidence: float,
    expected_numeric: bool = False,
) -> ExtractionRecord:
    if original is None or (isinstance(original, str) and not original.strip()):
        return ExtractionRecord(
            source_file, source_hash, location_type, location, table_id, row_id,
            column_id, cell_range, original, None, ValueKind.EMPTY.value, role.value,
            unit.canonical, extraction_method, confidence, ValidationStatus.WARNING.value,
            header, ["سلول خالی است"],
        )
    parsed = parse_value(original)
    status = ValidationStatus.PASS.value
    notes: list[str] = list(parsed.warnings)
    if parsed.kind is ValueKind.ERROR:
        status = ValidationStatus.FAIL.value
    elif parsed.kind is ValueKind.TEXT and expected_numeric:
        status = ValidationStatus.WARNING.value
        notes.append(
            "مقدار متنی در ستون عددی ثبت شد؛ به Missing یا صفر تبدیل نشد و نیاز به بررسی دارد."
        )
    elif parsed.value is None:
        status = ValidationStatus.WARNING.value
    return ExtractionRecord(
        source_file=source_file,
        source_hash=source_hash,
        location_type=location_type,
        location=location,
        table_id=table_id,
        row_id=row_id,
        column_id=column_id,
        cell_range=cell_range,
        original_value=original,
        normalized_value=parsed.value,
        data_type=parsed.kind.value,
        row_role=role.value,
        unit=unit.canonical,
        extraction_method=extraction_method,
        confidence=confidence,
        validation_status=status,
        header=header,
        notes=notes,
    )


def _row_signature(values: Iterable[Any]) -> str:
    return json.dumps([_jsonable(value) for value in values], ensure_ascii=False, default=str)


def build_document_report(
    document: ExtractedDocument,
    *,
    source_hash: str | None = None,
    max_records: int = MAX_RECORDS,
) -> ExtractionReport:
    digest = source_hash or file_sha256(document.source)
    report = ExtractionReport(
        source_file=document.source.name,
        source_hash=digest,
        kind=document.kind,
    )
    report.warnings.extend(document.warnings)
    for index, table in enumerate(document.tables, start=1):
        table_id = f"{document.kind}:{table.location}:T{index}"
        unit_by_column = [detect_unit(header) for header in table.headers]
        duplicate_map: dict[str, list[int]] = {}
        missing = invalid = normalized = non_empty = identifiers = measures = 0
        for col, header in enumerate(table.headers, start=1):
            if len(report.records) >= max_records:
                report.issues.append(
                    ExtractionIssue(
                        document.source.name, table.location, table_id, "record_cap",
                        f"سقف {max_records} رکورد اعمال شد؛ ادامه سلول‌ها ثبت نشد.",
                        ValidationStatus.WARNING.value,
                    )
                )
                break
            report.records.append(
                ExtractionRecord(
                    source_file=document.source.name,
                    source_hash=digest,
                    location_type=document.kind,
                    location=table.location,
                    table_id=table_id,
                    row_id="header",
                    column_id=f"C{col}",
                    cell_range=f"{table.location}!H{col}",
                    original_value=header,
                    normalized_value=str(header).strip(),
                    data_type=ValueKind.TEXT.value,
                    row_role=RowRole.HEADER.value,
                    unit=unit_by_column[col - 1].canonical,
                    extraction_method="document_table_reader",
                    confidence=1.0,
                    validation_status=ValidationStatus.PASS.value,
                    header=header,
                )
            )
        for row_number, row in enumerate(table.rows, start=1):
            first = row[0] if row else None
            role = _summary_role(first)
            numeric_cells = 0
            for col, value in enumerate(row, start=1):
                if col > len(table.headers):
                    continue
                if len(report.records) >= max_records:
                    break
                header = table.headers[col - 1]
                unit = unit_by_column[col - 1]
                cell_role = role
                parsed = parse_value(value)
                if parsed.kind is ValueKind.NUMBER:
                    numeric_cells += 1
                    if _identifier_header(header):
                        identifiers += 1
                        if role is RowRole.DATA:
                            cell_role = RowRole.IDENTIFIER
                    elif not unit.is_percentage:
                        measures += 1
                record = _record_cell(
                    source_file=document.source.name,
                    source_hash=digest,
                    location_type=document.kind,
                    location=table.location,
                    table_id=table_id,
                    row_id=f"R{row_number}",
                    column_id=f"C{col}",
                    cell_range=f"{table.location}!{col}:{row_number}",
                    original=value,
                    header=header,
                    role=cell_role,
                    unit=unit,
                    extraction_method="document_table_reader",
                    confidence=0.9,
                    expected_numeric=(
                        unit.unit != ""
                        or unit.is_percentage
                        or _numeric_header(header)
                    ),
                )
                report.records.append(record)
                if record.data_type == ValueKind.EMPTY.value:
                    missing += 1
                else:
                    non_empty += 1
                    if record.normalized_value is not None:
                        normalized += 1
                if record.validation_status == ValidationStatus.FAIL.value:
                    invalid += 1
                if record.validation_status == ValidationStatus.WARNING.value and record.notes:
                    report.issues.append(
                        ExtractionIssue(
                            document.source.name, table.location, table_id,
                            "normalization_warning", record.notes[0],
                            ValidationStatus.WARNING.value, record.row_id, record.column_id,
                        )
                    )
            if numeric_cells and role is RowRole.DATA:
                signature = _row_signature(row)
                duplicate_map.setdefault(signature, []).append(row_number)
        duplicates = [rows for rows in duplicate_map.values() if len(rows) > 1]
        for rows in duplicates:
            report.duplicates.append(
                DuplicateRowGroup(table_id, rows, _row_signature(table.rows[rows[0] - 1]))
            )
            report.issues.append(
                ExtractionIssue(
                    document.source.name, table.location, table_id, "duplicate_rows",
                    f"ردیف‌های {rows} محتوای یکسان دارند؛ حذف خودکار انجام نشد.",
                    ValidationStatus.WARNING.value,
                )
            )
        cell_count = len(table.rows) * max(1, len(table.headers))
        report.tables.append(
            TableCoverage(
                table_id=table_id,
                location=table.location,
                title=table.title,
                row_count=table.row_count,
                column_count=table.column_count,
                cell_count=cell_count,
                non_empty_cells=non_empty,
                normalized_cells=normalized,
                missing_cells=missing,
                invalid_cells=invalid,
                identifier_cells=identifiers,
                measure_cells=measures,
                duplicate_rows=sum(len(rows) for rows in duplicates),
                coverage=(non_empty / cell_count) if cell_count else 0.0,
                normalization_coverage=(normalized / non_empty) if non_empty else 0.0,
                warnings=list(table.warnings),
            )
        )
    report.format_summary = {
        "kind": document.kind,
        "text_blocks": len(document.text_blocks),
        "tables": len(document.tables),
        "pages": document.page_count,
        "slides": document.slide_count,
        "rows": document.extracted_rows,
        "characters": document.extracted_characters,
        "metadata": dict(document.metadata),
        **dict(document.metadata),
    }
    if not report.tables:
        has_text = bool(document.text_blocks) or bool(document.charts)
        if document.kind in {"pdf", "word", "powerpoint", "image_ocr", "csv"}:
            report.issues.append(
                ExtractionIssue(
                    document.source.name, "", "", "no_table",
                    "هیچ جدول قابل استخراجی پیدا نشد؛ متن/نمودار موجود است اما جدول تأیید نشد."
                    if has_text
                    else "هیچ جدول یا متن قابل استخراجی پیدا نشد؛ استخراج موفق شمرده نمی‌شود.",
                    ValidationStatus.WARNING.value if has_text else ValidationStatus.FAIL.value,
                )
            )
    return report


def build_excel_report(
    analysis: Any,
    *,
    source_hash: str | None = None,
    max_records: int = MAX_RECORDS,
) -> ExtractionReport:
    model = getattr(analysis, "extraction", None)
    source_name = getattr(getattr(analysis, "meta", None), "path", "") or "workbook.xlsx"
    path = Path(str(source_name))
    digest = source_hash or (file_sha256(path) if path.is_file() else "")
    report = ExtractionReport(source_file=path.name or str(source_name), source_hash=digest, kind="excel")
    if model is None:
        report.issues.append(
            ExtractionIssue(report.source_file, "", "", "no_model",
                            "مدل استخراج Excel ساخته نشده است.", ValidationStatus.FAIL.value)
        )
        return report
    report.warnings.extend(getattr(model, "warnings", []) or [])
    for sheet in getattr(model, "sheets", []) or []:
        for block in getattr(sheet, "blocks", []) or []:
            table_id = block.block_id
            role_map = {
                int(item["row"]): str(item["role"])
                for item in (getattr(block, "standard_row_roles", None) or [])
            }
            column_map = {column.index: column for column in block.columns}
            unit_map = {
                column.index: UnitInfo(
                    column.unit, column.unit_dimension, column.unit_scale, column.is_percentage
                )
                for column in block.columns
            }
            header_rows = set(block.header_rows or [block.boundaries.get("header_row", 0)])
            boundaries = block.boundaries
            first_data = int(boundaries.get("first_data_row", 0) or 0)
            block_end = int(boundaries.get("block_end_row", boundaries.get("last_data_row", 0)) or 0)
            missing = invalid = normalized = non_empty = identifiers = measures = 0
            duplicate_map: dict[str, list[int]] = {}
            for column in block.columns:
                if len(report.records) >= max_records:
                    break
                unit = unit_map[column.index]
                report.records.append(
                    ExtractionRecord(
                        source_file=report.source_file,
                        source_hash=digest,
                        location_type="sheet",
                        location=block.sheet,
                        table_id=table_id,
                        row_id="header",
                        column_id=column.letter,
                        cell_range=column.header_address,
                        original_value=column.header,
                        normalized_value=column.header,
                        data_type=ValueKind.TEXT.value,
                        row_role=RowRole.HEADER.value,
                        unit=unit.canonical,
                        extraction_method="openpyxl",
                        confidence=column.role_confidence,
                        validation_status=ValidationStatus.PASS.value,
                        header=column.header,
                    )
                )
            row_values: dict[int, list[Any]] = {}
            for cell in block.cells:
                if cell.row in header_rows or cell.row < first_data or cell.row > block_end:
                    continue
                if len(report.records) >= max_records:
                    report.issues.append(
                        ExtractionIssue(
                            report.source_file, block.sheet, table_id, "record_cap",
                            f"سقف {max_records} رکورد اعمال شد؛ ادامه سلول‌ها ثبت نشد.",
                            ValidationStatus.WARNING.value,
                        )
                    )
                    break
                column = column_map.get(cell.column)
                if column is None:
                    continue
                role = RowRole(role_map.get(cell.row, RowRole.DATA.value))
                unit = unit_map[cell.column]
                parsed = parse_value(cell.value)
                if parsed.kind is ValueKind.NUMBER:
                    if column.semantic_role == "identifier":
                        identifiers += 1
                        if role is RowRole.DATA:
                            role = RowRole.IDENTIFIER
                    elif not unit.is_percentage:
                        measures += 1
                method = "openpyxl+formula" if cell.formula else "openpyxl"
                record = _record_cell(
                    source_file=report.source_file,
                    source_hash=digest,
                    location_type="sheet",
                    location=block.sheet,
                    table_id=table_id,
                    row_id=f"R{cell.row}",
                    column_id=cell.letter,
                    cell_range=cell.merged_range or cell.address,
                    original=cell.value,
                    header=column.header,
                    role=role,
                    unit=unit,
                    extraction_method=method,
                    confidence=column.role_confidence,
                    expected_numeric=(
                        column.semantic_role in {"numeric_measure", "measure", "calculated"}
                    ),
                )
                if cell.formula:
                    record.notes.append(f"فرمول: {cell.formula}")
                report.records.append(record)
                if record.data_type == ValueKind.EMPTY.value:
                    missing += 1
                else:
                    non_empty += 1
                    if record.normalized_value is not None:
                        normalized += 1
                    row_values.setdefault(cell.row, []).append(record.normalized_value)
                if record.validation_status == ValidationStatus.FAIL.value:
                    invalid += 1
                if (
                    record.validation_status == ValidationStatus.WARNING.value
                    and record.notes
                    and record.data_type != ValueKind.EMPTY.value
                    and len(report.issues) < 5000
                ):
                    report.issues.append(
                        ExtractionIssue(
                            report.source_file, block.sheet, table_id,
                            "normalization_warning", record.notes[0],
                            ValidationStatus.WARNING.value,
                            record.row_id, record.column_id,
                        )
                    )
            for row, values in row_values.items():
                if len(values) < 2:
                    continue
                signature = _row_signature(values)
                duplicate_map.setdefault(signature, []).append(row)
            duplicates = [rows for rows in duplicate_map.values() if len(rows) > 1]
            for rows in duplicates:
                report.duplicates.append(DuplicateRowGroup(table_id, rows, ""))
                report.issues.append(
                    ExtractionIssue(
                        report.source_file, block.sheet, table_id, "duplicate_rows",
                        f"ردیف‌های {rows} مقادیر نرمال‌شده یکسان دارند؛ حذف خودکار انجام نشد.",
                        ValidationStatus.WARNING.value,
                    )
                )
            if getattr(block, "cells_truncated", False):
                report.issues.append(
                    ExtractionIssue(
                        report.source_file, block.sheet, table_id, "cells_truncated",
                        "سلول‌های این بلوک به سقف ذخیره‌سازی رسیدند؛ مرزها و سرستون‌ها کامل‌اند.",
                        ValidationStatus.WARNING.value,
                    )
                )
            if not any(role in {RowRole.DATA.value, RowRole.IDENTIFIER.value} for role in role_map.values()):
                report.issues.append(
                    ExtractionIssue(
                        report.source_file, block.sheet, table_id, "no_data_rows",
                        "این بلوک ردیف داده قابل اندازه‌گیری ندارد؛ استخراج موفق شمرده نمی‌شود.",
                        ValidationStatus.FAIL.value,
                    )
                )
            cell_count = (block_end - first_data + 1) * max(1, len(block.columns))
            report.tables.append(
                TableCoverage(
                    table_id=table_id,
                    location=block.sheet,
                    title=block.title,
                    row_count=max(0, int(boundaries.get("last_data_row", 0) or 0) - first_data + 1),
                    column_count=len(block.columns),
                    cell_count=cell_count,
                    non_empty_cells=non_empty,
                    normalized_cells=normalized,
                    missing_cells=missing,
                    invalid_cells=invalid,
                    identifier_cells=identifiers,
                    measure_cells=measures,
                    duplicate_rows=sum(len(rows) for rows in duplicates),
                    coverage=(non_empty / cell_count) if cell_count else 0.0,
                    normalization_coverage=(normalized / non_empty) if non_empty else 0.0,
                    warnings=list(block.reasons),
                )
            )
    report.format_summary = {
        "kind": "excel",
        "sheets": len(getattr(model, "sheets", []) or []),
        "blocks": sum(len(getattr(sheet, "blocks", []) or []) for sheet in getattr(model, "sheets", []) or []),
        "tables": len(report.tables),
        "records": report.record_count,
    }
    if not report.tables:
        report.issues.append(
            ExtractionIssue(
                report.source_file, "", "", "no_table",
                "هیچ جدول قابل استخراجی در فایل Excel پیدا نشد.",
                ValidationStatus.FAIL.value,
            )
        )
    return report


def write_extraction_reports(report: ExtractionReport, directory: Path | str) -> dict[str, str]:
    target = Path(directory)
    target.mkdir(parents=True, exist_ok=True)
    stem = Path(report.source_file).stem or "document"
    tag = (report.source_hash or "")[:8]
    base = f"{stem}_{tag}_extraction_report" if tag else f"{stem}_extraction_report"
    json_path = target / f"{base}.json"
    md_path = target / f"{base}.md"
    json_path.write_text(
        json.dumps(report.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8"
    )
    md_path.write_text(report.to_markdown(), encoding="utf-8")
    return {"json": str(json_path), "markdown": str(md_path)}
