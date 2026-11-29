"""The public, stable row-role vocabulary for extracted tables.

Phase 03 requires one explicit role per row, independent of the internal
detector vocabulary in :mod:`row_classification`.  The internal classifier is
richer (it distinguishes categories, group headings and footers); this module
maps those findings onto the fixed contract:

``HEADER``, ``DATA``, ``SUBTOTAL``, ``TOTAL``, ``NOTE``, ``PERCENTAGE``,
``IDENTIFIER``, ``EMPTY``, ``UNKNOWN``.

A totals row is a structural row.  Callers must exclude ``SUBTOTAL`` and
``TOTAL`` rows from every sum, mean and group aggregation.  A row whose numeric
cells all belong to identifier columns is ``IDENTIFIER``, never a measure row,
even when every cell is numeric (a plate, personnel number or record number).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Iterable

from local_office_ai.core.models import ColumnProfile, DataRole, TableCandidate
from local_office_ai.excel.normalization import normalize_digits, normalize_text, parse_value
from local_office_ai.excel.row_classification import (
    ROW_BLANK,
    ROW_CATEGORY,
    ROW_DATA,
    ROW_DATA_MISSING,
    ROW_DIFFERENCE,
    ROW_FOOTER,
    ROW_GROUP_HEADING,
    ROW_HEADER,
    ROW_NOTE,
    ROW_PERCENTAGE,
    ROW_SUBHEADER,
    ROW_SUBTOTAL,
    ROW_TITLE,
    ROW_TOTAL,
    RowRole as InternalRowRole,
    classify_block_rows,
)
from local_office_ai.excel.sheet_analyzer import SheetGrid


class RowRole(str, Enum):
    HEADER = "header"
    DATA = "data"
    SUBTOTAL = "subtotal"
    TOTAL = "total"
    NOTE = "note"
    PERCENTAGE = "percentage"
    IDENTIFIER = "identifier"
    EMPTY = "empty"
    UNKNOWN = "unknown"


ROW_ROLE_FA = {
    RowRole.HEADER: "عنوان",
    RowRole.DATA: "داده",
    RowRole.SUBTOTAL: "جمع میانی",
    RowRole.TOTAL: "جمع کل",
    RowRole.NOTE: "توضیح",
    RowRole.PERCENTAGE: "درصد",
    RowRole.IDENTIFIER: "شناسه",
    RowRole.EMPTY: "خالی",
    RowRole.UNKNOWN: "نامشخص",
}

# Rows that must never enter a numeric aggregation.
STRUCTURAL_ROLES = frozenset(
    {RowRole.HEADER, RowRole.SUBTOTAL, RowRole.TOTAL, RowRole.NOTE, RowRole.PERCENTAGE, RowRole.EMPTY}
)

_INTERNAL_MAP = {
    ROW_HEADER: RowRole.HEADER,
    ROW_SUBHEADER: RowRole.HEADER,
    ROW_DATA: RowRole.DATA,
    ROW_DATA_MISSING: RowRole.DATA,
    ROW_TOTAL: RowRole.TOTAL,
    ROW_SUBTOTAL: RowRole.SUBTOTAL,
    ROW_DIFFERENCE: RowRole.UNKNOWN,
    ROW_PERCENTAGE: RowRole.PERCENTAGE,
    ROW_NOTE: RowRole.NOTE,
    ROW_FOOTER: RowRole.NOTE,
    ROW_BLANK: RowRole.EMPTY,
    ROW_TITLE: RowRole.UNKNOWN,
    ROW_CATEGORY: RowRole.UNKNOWN,
    ROW_GROUP_HEADING: RowRole.UNKNOWN,
}


@dataclass
class StandardRowRole:
    row: int
    role: RowRole
    label: str = ""
    source_role: str = ""
    has_numbers: bool = False
    numeric_measure_cells: int = 0
    numeric_identifier_cells: int = 0
    confidence: float = 1.0
    evidence: list[str] = field(default_factory=list)

    @property
    def role_label(self) -> str:
        return ROW_ROLE_FA[self.role]

    @property
    def is_structural(self) -> bool:
        return self.role in STRUCTURAL_ROLES

    def to_dict(self) -> dict[str, Any]:
        return {
            "row": self.row,
            "role": self.role.value,
            "role_label": self.role_label,
            "label": self.label[:160],
            "source_role": self.source_role,
            "has_numbers": self.has_numbers,
            "numeric_measure_cells": self.numeric_measure_cells,
            "numeric_identifier_cells": self.numeric_identifier_cells,
            "confidence": round(self.confidence, 4),
            "evidence": list(self.evidence),
        }


def _is_identifier_column(column: ColumnProfile) -> bool:
    return column.statistical_role is DataRole.IDENTIFIER or column.role.value == "id"


def _is_measure_column(column: ColumnProfile) -> bool:
    return column.statistical_role in {DataRole.NUMERIC_MEASURE, DataRole.PERIOD_MEASURE, DataRole.CALCULATED}


def _numeric_cells(
    grid: SheetGrid,
    table: TableCandidate,
    row: int,
) -> tuple[int, int, list[str]]:
    measures = identifiers = 0
    evidence: list[str] = []
    for column in table.columns:
        cell = grid.get(row, column.index)
        if cell is None or cell.is_empty:
            continue
        parsed = parse_value(cell.value)
        if parsed.kind.value != "number":
            continue
        if _is_identifier_column(column):
            identifiers += 1
            evidence.append(f"{cell.address} شناسه")
        elif _is_measure_column(column):
            measures += 1
            evidence.append(f"{cell.address} شاخص")
        else:
            # An unclassified numeric column is a measure only when the table
            # has no explicit identifier column that explains the number.
            if any(_is_identifier_column(item) for item in table.columns):
                identifiers += 1
                evidence.append(f"{cell.address} عدد بدون نقش")
            else:
                measures += 1
                evidence.append(f"{cell.address} عدد")
    return measures, identifiers, evidence


def classify_standard_rows(
    grid: SheetGrid,
    table: TableCandidate,
    header_rows: list[int] | None = None,
    *,
    block_end_row: int | None = None,
) -> list[StandardRowRole]:
    """Classify every row of a block with the stable Phase-03 vocabulary."""
    internal = classify_block_rows(
        grid, table, header_rows, block_end_row=block_end_row
    )
    records: list[StandardRowRole] = []
    for item in internal:
        role = _INTERNAL_MAP.get(item.role, RowRole.UNKNOWN)
        measures, identifiers, evidence = _numeric_cells(grid, table, item.row)
        confidence = 1.0
        if role is RowRole.DATA and measures == 0 and identifiers > 0:
            role = RowRole.IDENTIFIER
            evidence.append("همه سلول‌های عددی این ردیف به ستون شناسه تعلق دارند")
        elif role is RowRole.DATA and measures == 0 and identifiers == 0:
            # A text-only row inside the data range is not a measured record.
            if not item.has_numbers:
                role = RowRole.UNKNOWN
                confidence = 0.6
                evidence.append("ردیف داده، مقدار عددی قابل اندازه‌گیری ندارد")
        elif role is RowRole.UNKNOWN and item.role in {ROW_CATEGORY, ROW_GROUP_HEADING, ROW_TITLE}:
            confidence = 0.6
            evidence.append("ردیف ساختاری/گروهی است، نه یک رکورد اندازه‌گیری")
        elif role is RowRole.EMPTY:
            confidence = 1.0
        records.append(
            StandardRowRole(
                row=item.row,
                role=role,
                label=item.label,
                source_role=item.role,
                has_numbers=item.has_numbers,
                numeric_measure_cells=measures,
                numeric_identifier_cells=identifiers,
                confidence=confidence,
                evidence=evidence[:6],
            )
        )
    return records


def standard_summary_rows(records: Iterable[StandardRowRole]) -> dict[str, list[int]]:
    grouped: dict[str, list[int]] = {}
    for record in records:
        if record.role in {RowRole.SUBTOTAL, RowRole.TOTAL, RowRole.PERCENTAGE}:
            grouped.setdefault(record.role.value, []).append(record.row)
    return {key: sorted(value) for key, value in grouped.items()}


def role_counts(records: Iterable[StandardRowRole]) -> dict[str, int]:
    counts: dict[str, int] = {}
    for record in records:
        counts[record.role.value] = counts.get(record.role.value, 0) + 1
    return counts


def measure_row_numbers(
    records: Iterable[StandardRowRole],
    *,
    include_identifiers: bool = False,
) -> set[int]:
    """Rows that may enter a numeric aggregation.

    Structural rows are always excluded.  Identifier rows are records, not
    measures, so they are excluded unless a caller explicitly asks for them.
    """
    allowed = {RowRole.DATA}
    if include_identifiers:
        allowed.add(RowRole.IDENTIFIER)
    return {record.row for record in records if record.role in allowed}


def normalize_label(value: Any) -> str:
    if value is None:
        return ""
    return normalize_text(normalize_digits(str(value))).strip()
