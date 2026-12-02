"""Numerical and provenance parity between the XLSX and DOCX deliverables.

The project has one validated content model, :class:`ReportContent`.  This
module answers a narrow delivery question without recalculating anything:

* does every number the content model marks as delivered appear in both the
  analytical workbook and the Word report?
* does every evidence ID survive in both artifacts?
* are the source values of the analysed workbook preserved in the content
  model and in the analytical workbook?

Raw dataset values are intentionally not required in the Word report: Word is a
management document, while the analytical workbook is the complete data
artifact.  The shared content model keeps those values in ``datasets``, so they
are never lost; the Word report carries the provenance register instead.
"""

from __future__ import annotations

import zipfile
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

from local_office_ai.excel.normalization import (
    canonical_number,
    extract_numeric_claims,
    normalize_digits,
    parse_number,
)
from local_office_ai.reporting.specification import ReportContent


def canonical_numbers_in(value: Any) -> set[str]:
    """Canonical forms of every numeric claim in a cell or text value."""

    if value is None or isinstance(value, bool):
        return set()
    if isinstance(value, (Decimal, int, float)):
        try:
            return {canonical_number(Decimal(str(value)))}
        except (InvalidOperation, ValueError):
            return set()
    found: set[str] = set()
    for token in extract_numeric_claims(normalize_digits(str(value))):
        parsed = parse_number(token, numeric_context=True)
        if isinstance(parsed.value, Decimal):
            try:
                found.add(canonical_number(parsed.value))
            except (InvalidOperation, ValueError):
                continue
    return found


def _numbers_in_texts(texts: list[str]) -> set[str]:
    found: set[str] = set()
    for text in texts:
        found |= canonical_numbers_in(text)
    return found


def content_numeric_claims(content: ReportContent) -> set[str]:
    """Numbers that both renderers are expected to deliver.

    The contract covers tables, charts, evidence records, warnings and
    anomaly/issue values.  It deliberately excludes narrative-only sections
    (limitations, source notes, references) that the analytical workbook does
    not render.
    """

    texts: list[str] = []
    for table in content.tables:
        texts.append(table.title)
        texts.append(table.caption)
        texts.append(table.source_note)
        texts.append(table.statistical_note)
        texts.append(table.source_sheet)
        texts.append(table.source_range)
        texts.append(table.evidence_id)
        texts.extend(str(header) for header in table.headers)
        for row in table.rows:
            texts.extend(str(cell) for cell in row)
    for chart in content.charts:
        texts.extend(
            [
                chart.title,
                chart.caption,
                chart.source_note,
                chart.statistical_note,
                chart.source_sheet,
                chart.source_address,
                chart.unit,
                chart.evidence_id,
            ]
        )
        texts.extend(str(category) for category in chart.categories)
        texts.extend(chart.value_texts())
    for record in content.evidence:
        texts.extend(
            [
                record.evidence_id,
                record.claim_type,
                record.statement,
                record.value,
                record.source,
                record.source_address,
                record.method,
                record.validation,
            ]
        )
    for key, item in content.values.items():
        if key.startswith(("issue.", "warning.")):
            texts.append(item.value)
    return _numbers_in_texts(texts)


def source_values_in_content(content: ReportContent) -> set[str]:
    """Numbers present in the raw/normalized datasets kept by the content model."""

    texts: list[str] = []
    for dataset in content.datasets:
        texts.extend(str(header) for header in dataset.headers)
        for row in dataset.rows:
            texts.extend(str(cell) for cell in row)
    return _numbers_in_texts(texts)


def evidence_ids_in_content(content: ReportContent) -> set[str]:
    return {record.evidence_id for record in content.evidence if record.evidence_id}


def _xml_text(path: Path, member_prefix: str, local_tags: set[str]) -> list[str]:
    texts: list[str] = []
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            if not name.startswith(member_prefix) or not name.endswith(".xml"):
                continue
            try:
                root = ElementTree.fromstring(archive.read(name))
            except (ElementTree.ParseError, KeyError, OSError):
                continue
            for element in root.iter():
                local = element.tag.rsplit("}", 1)[-1]
                if local in local_tags and element.text:
                    texts.append(element.text)
    return texts


def _workbook_texts(path: Path) -> list[str]:
    from openpyxl import load_workbook

    texts: list[str] = []
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        for worksheet in workbook.worksheets:
            texts.append(worksheet.title)
            for row in worksheet.iter_rows(values_only=True):
                for value in row:
                    if value is not None:
                        texts.append(str(value))
    finally:
        workbook.close()
    texts.extend(_xml_text(path, "xl/charts/", {"v", "t"}))
    return texts


def _document_texts(path: Path) -> list[str]:
    texts = _xml_text(path, "word/", {"t", "instrText"})
    texts.extend(_xml_text(path, "word/charts/", {"v", "t"}))
    return texts


def extract_artifact_numbers(path: str | Path) -> set[str]:
    """Numbers visible in a delivered XLSX or DOCX artifact."""

    artifact = Path(path)
    suffix = artifact.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        texts = _workbook_texts(artifact)
    elif suffix == ".docx":
        texts = _document_texts(artifact)
    else:
        raise ValueError(f"فرمت گزارش پشتیبانی نمی‌شود: {suffix or 'بدون پسوند'}")
    return _numbers_in_texts(texts)


def extract_artifact_text(path: str | Path) -> str:
    artifact = Path(path)
    suffix = artifact.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        texts = _workbook_texts(artifact)
    elif suffix == ".docx":
        texts = _document_texts(artifact)
    else:
        raise ValueError(f"فرمت گزارش پشتیبانی نمی‌شود: {suffix or 'بدون پسوند'}")
    return "\n".join(texts)


@dataclass
class ReportParity:
    """Measured parity between one analytical XLSX and one Word report."""

    expected_numbers: tuple[str, ...] = ()
    xlsx_numbers: tuple[str, ...] = ()
    docx_numbers: tuple[str, ...] = ()
    missing_from_xlsx: tuple[str, ...] = ()
    missing_from_docx: tuple[str, ...] = ()
    expected_evidence_ids: tuple[str, ...] = ()
    missing_evidence_ids_xlsx: tuple[str, ...] = ()
    missing_evidence_ids_docx: tuple[str, ...] = ()
    source_values: tuple[str, ...] = ()
    source_values_missing_xlsx: tuple[str, ...] = ()
    source_values_missing_docx: tuple[str, ...] = ()
    datasets_preserved: bool = True
    datasets_truncated: bool = False
    warnings: list[str] = field(default_factory=list)

    @property
    def numerical_parity(self) -> bool:
        return not self.missing_from_xlsx and not self.missing_from_docx

    @property
    def provenance_parity(self) -> bool:
        return not self.missing_evidence_ids_xlsx and not self.missing_evidence_ids_docx

    @property
    def source_parity(self) -> bool:
        return (
            self.datasets_preserved
            and not self.datasets_truncated
            and not self.source_values_missing_xlsx
        )

    @property
    def is_equivalent(self) -> bool:
        """True only when calculations, provenance and source retention agree."""

        return self.numerical_parity and self.provenance_parity and self.source_parity

    def to_dict(self) -> dict[str, Any]:
        return {
            "numerical_parity": self.numerical_parity,
            "provenance_parity": self.provenance_parity,
            "source_parity": self.source_parity,
            "is_equivalent": self.is_equivalent,
            "expected_numbers": list(self.expected_numbers),
            "xlsx_numbers": list(self.xlsx_numbers),
            "docx_numbers": list(self.docx_numbers),
            "missing_from_xlsx": list(self.missing_from_xlsx),
            "missing_from_docx": list(self.missing_from_docx),
            "expected_evidence_ids": list(self.expected_evidence_ids),
            "missing_evidence_ids_xlsx": list(self.missing_evidence_ids_xlsx),
            "missing_evidence_ids_docx": list(self.missing_evidence_ids_docx),
            "source_values": list(self.source_values),
            "source_values_missing_xlsx": list(self.source_values_missing_xlsx),
            "source_values_missing_docx": list(self.source_values_missing_docx),
            "datasets_preserved": self.datasets_preserved,
            "datasets_truncated": self.datasets_truncated,
            "warnings": list(self.warnings),
        }


def compare_deliverables(
    xlsx_path: str | Path,
    docx_path: str | Path,
    content: ReportContent,
) -> ReportParity:
    """Compare the delivered XLSX and DOCX with the shared content model."""

    expected = content_numeric_claims(content)
    xlsx_numbers = extract_artifact_numbers(xlsx_path)
    docx_numbers = extract_artifact_numbers(docx_path)
    xlsx_text = extract_artifact_text(xlsx_path)
    docx_text = extract_artifact_text(docx_path)

    expected_ids = evidence_ids_in_content(content)
    missing_ids_xlsx = tuple(sorted(item for item in expected_ids if item not in xlsx_text))
    missing_ids_docx = tuple(sorted(item for item in expected_ids if item not in docx_text))

    source_values = source_values_in_content(content)
    source_missing_xlsx = tuple(sorted(source_values - xlsx_numbers))
    source_missing_docx = tuple(sorted(source_values - docx_numbers))

    datasets_truncated = any(dataset.truncated for dataset in content.datasets)
    warnings: list[str] = []
    if datasets_truncated:
        warnings.append(
            "داده خام گزارش برای حجم بالا بریده شده است؛ همه مقادیر منبع در فایل اصلی "
            "دست‌نخورده باقی می‌مانند اما در سند تحلیلی تکرار نمی‌شوند."
        )
    if source_missing_docx:
        warnings.append(
            "برخی مقادیر خام منبع فقط در کارپوشه تحلیلی اکسل و مدل محتوا نگه داشته "
            "شده‌اند؛ گزارش Word سند مدیریتی است و همه ردیف‌های خام را تکرار نمی‌کند."
        )

    return ReportParity(
        expected_numbers=tuple(sorted(expected)),
        xlsx_numbers=tuple(sorted(xlsx_numbers)),
        docx_numbers=tuple(sorted(docx_numbers)),
        missing_from_xlsx=tuple(sorted(expected - xlsx_numbers)),
        missing_from_docx=tuple(sorted(expected - docx_numbers)),
        expected_evidence_ids=tuple(sorted(expected_ids)),
        missing_evidence_ids_xlsx=missing_ids_xlsx,
        missing_evidence_ids_docx=missing_ids_docx,
        source_values=tuple(sorted(source_values)),
        source_values_missing_xlsx=source_missing_xlsx,
        source_values_missing_docx=source_missing_docx,
        datasets_preserved=bool(content.datasets),
        datasets_truncated=datasets_truncated,
        warnings=warnings,
    )
