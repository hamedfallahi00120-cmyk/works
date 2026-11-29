"""Shared parent/child category relation detection.

Both the duplicate-control report and the component-set policy must reach the
same decision about which row is an aggregate of which children.  Keeping the
detection in one place is what prevents reconciliation, descriptive statistics,
anomalies and accident checks from disagreeing about the same table.

A relation is ``confirmed`` only when structural evidence exists: the parent row
is itself a subtotal/total row, or a declared total after the children carries
the same value.  A plain data row whose value merely equals the sum of the rows
below it stays ``confirmed=False`` (probable); callers must not publish an
authoritative aggregate for it.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from enum import Enum
from typing import Any

from local_office_ai.core.models import DataRole, ValueKind
from local_office_ai.excel.normalization import (
    normalize_digits,
    normalize_text,
    parse_value,
)
from local_office_ai.excel.row_classification import (
    ROW_CATEGORY,
    ROW_DATA,
    ROW_DATA_MISSING,
    ROW_DIFFERENCE,
    ROW_GROUP_HEADING,
    ROW_PERCENTAGE,
    ROW_SUBTOTAL,
    ROW_TOTAL,
    classify_block_rows,
)

ZERO = Decimal(0)

_KEY_ROLES = {DataRole.IDENTIFIER.value, DataRole.TEMPORAL_KEY.value}
_CATEGORY_ROLES = {DataRole.CATEGORICAL.value, DataRole.GROUP.value}
_MEASURE_ROLES = {
    DataRole.NUMERIC_MEASURE.value,
    DataRole.PERIOD_MEASURE.value,
    DataRole.CALCULATED.value,
}
_DATA_ROLES = {ROW_DATA, ROW_DATA_MISSING, ROW_CATEGORY, ROW_GROUP_HEADING}
SUMMARY_ROLES = {ROW_SUBTOTAL, ROW_TOTAL, ROW_DIFFERENCE, ROW_PERCENTAGE}


class RelationKind(str, Enum):
    PARENT_OF = "parent_of"
    GRAND_TOTAL_OF = "grand_total_of"
    OVERLAP = "overlap"


RELATION_KIND_FA = {
    RelationKind.PARENT_OF: "والد → فرزندان",
    RelationKind.GRAND_TOTAL_OF: "جمع کل → اجزا",
    RelationKind.OVERLAP: "هم‌پوشانی گروه‌ها",
}


@dataclass
class CategoryRelation:
    relation_id: str
    kind: RelationKind
    source: str
    sheet: str
    block: str
    parent_label: str
    child_labels: list[str]
    column: str
    parent_value: str | None = None
    child_sum: str | None = None
    difference: str | None = None
    confirmed: bool = True
    evidence: list[str] = field(default_factory=list)
    addresses: list[str] = field(default_factory=list)
    parent_row: int = 0
    child_rows: list[int] = field(default_factory=list)

    @property
    def kind_label(self) -> str:
        return RELATION_KIND_FA.get(self.kind, self.kind.value)

    @property
    def parent_rows(self) -> set[int]:
        return {self.parent_row} if self.parent_row else set()

    def to_dict(self) -> dict[str, Any]:
        return {
            "relation_id": self.relation_id,
            "kind": self.kind.value,
            "kind_label": self.kind_label,
            "source": self.source,
            "sheet": self.sheet,
            "block": self.block,
            "parent_label": self.parent_label,
            "child_labels": list(self.child_labels),
            "column": self.column,
            "parent_value": self.parent_value,
            "child_sum": self.child_sum,
            "difference": self.difference,
            "confirmed": self.confirmed,
            "evidence": list(self.evidence),
            "addresses": list(self.addresses),
            "parent_row": self.parent_row,
            "child_rows": list(self.child_rows),
        }


def decimal_text(value: Decimal) -> str:
    if value == 0:
        return "0"
    try:
        text = format(value.normalize(), "f")
    except (ValueError, InvalidOperation):  # pragma: no cover - defensive
        return str(value)
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text or "0"


def normalize_value(value: Any) -> str:
    """Canonical text used by fingerprints and record comparisons."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, Decimal):
        return decimal_text(value)
    if isinstance(value, (int, float)):
        try:
            return decimal_text(Decimal(str(value)))
        except InvalidOperation:  # pragma: no cover - defensive
            return str(value)
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    text = normalize_text(normalize_digits(str(value))).lower().strip()
    if not text:
        return ""
    try:
        number = Decimal(text.replace(",", "").replace("٬", ""))
    except (InvalidOperation, ValueError):
        return text
    return decimal_text(number)


def as_decimal(value: Any) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    if isinstance(value, str):
        parsed = parse_value(value)
        if parsed.kind is ValueKind.NUMBER and isinstance(parsed.value, Decimal):
            return parsed.value
    return None


def close(left: Decimal, right: Decimal) -> bool:
    difference = abs(left - right)
    if difference == 0:
        return True
    return difference <= max(Decimal("0.01"), abs(right) * Decimal("0.005"))


def header_key(column: Any) -> str:
    parts = [
        str(getattr(column, name, "") or "")
        for name in ("header", "parent_header", "sub_header", "period")
    ]
    return " | ".join(normalize_value(part) for part in parts if str(part).strip())


def display_header(column: Any) -> str:
    header = str(getattr(column, "header", "") or "").strip()
    if header:
        return header
    letter = str(getattr(column, "letter", "") or "")
    return f"ستون {letter}" if letter else "—"


def label_tokens(text: str) -> set[str]:
    cleaned = re.sub(
        r"[^\w\u0600-\u06FF]+", " ", normalize_text(normalize_digits(text)).lower()
    )
    return {word for word in cleaned.split() if word}


def role_of(column: Any) -> str:
    return str(getattr(column, "semantic_role", "") or "")


def cell_value(cells: dict[tuple[int, int], Any], row: int, column: int) -> Any:
    cell = cells.get((row, column))
    return None if cell is None else getattr(cell, "value", None)


@dataclass
class RelationContext:
    """The minimum block shape the shared detector needs.

    It can be built from the extraction model (``context_from_block``) or from a
    detected table and its grid (``context_from_table``), so the same algorithm
    serves both the early statistics stage and the later duplicate-control
    report.
    """

    source: str
    sheet: str
    block: str
    columns: list[Any]
    cells: dict[tuple[int, int], Any]
    roles: dict[int, str]
    labels: dict[int, str]
    first_data: int
    last_data: int
    summary_rows: list[int]


@dataclass
class _AdapterColumn:
    index: int
    letter: str
    header: str
    semantic_role: str
    data_type: str
    parent_header: str = ""
    sub_header: str = ""
    period: str = ""


@dataclass
class _GridCell:
    row: int
    column: int
    value: Any
    address: str = ""


def _row_text(
    cells: dict[tuple[int, int], Any],
    labels: dict[int, str],
    row: int,
    label_column: Any | None,
) -> str:
    if label_column is not None:
        value = cell_value(cells, row, int(getattr(label_column, "index", 0) or 0))
        text = str(value or "").strip()
        if text and as_decimal(value) is None:
            return text
    return labels.get(row) or f"ردیف {row}"


def detect_category_relations(context: RelationContext) -> list[CategoryRelation]:
    """Detect parent/child and grand-total relations inside one block."""

    cells = context.cells
    roles = context.roles
    labels = context.labels
    first_data = context.first_data
    last_data = context.last_data
    columns = list(context.columns)
    active = [column for column in columns if header_key(column)] or columns
    label_column = next(
        (
            column
            for column in active
            if role_of(column)
            in {*_CATEGORY_ROLES, *_KEY_ROLES, DataRole.TEXT.value}
        ),
        None,
    )
    measure_columns = [column for column in active if role_of(column) in _MEASURE_ROLES]
    if not measure_columns:
        measure_columns = [
            column
            for column in active
            if str(getattr(column, "data_type", "")) == ValueKind.NUMBER.value
            and role_of(column) not in _KEY_ROLES
        ]
    if not measure_columns:
        return []

    data_rows = [
        row for row in range(first_data, last_data + 1) if roles.get(row) in _DATA_ROLES
    ]
    if not data_rows:
        data_rows = [
            row
            for row in range(first_data, last_data + 1)
            if any(
                as_decimal(cell_value(cells, row, int(getattr(column, "index", 0) or 0)))
                is not None
                for column in measure_columns
            )
        ]
    summary_rows = sorted(context.summary_rows)
    relations: list[CategoryRelation] = []

    def matched_columns(
        row: int, children: list[int], strict: bool = False
    ) -> list[tuple[Any, Decimal, Decimal]]:
        matched: list[tuple[Any, Decimal, Decimal]] = []
        considered = 0
        for column in measure_columns:
            index = int(getattr(column, "index", 0) or 0)
            parent = as_decimal(cell_value(cells, row, index))
            if parent is None:
                continue
            considered += 1
            values = [as_decimal(cell_value(cells, child, index)) for child in children]
            if any(value is None for value in values):
                if strict:
                    return []
                continue
            total = sum((value for value in values if value is not None), ZERO)
            if close(parent, total):
                matched.append((column, parent, total))
            elif strict:
                return []
        if strict and considered and len(matched) != considered:
            return []
        return matched

    def is_parent(row: int, children: list[int]) -> bool:
        matched = matched_columns(row, children)
        if not matched:
            return False
        for column, parent, _total in matched:
            index = int(getattr(column, "index", 0) or 0)
            values = [as_decimal(cell_value(cells, child, index)) for child in children]
            numbers = [value for value in values if value is not None]
            if numbers and parent <= max(numbers):
                return False
        return True

    def top_level(rows: list[int]) -> list[int]:
        """Collapse nested parent rows so a grand total is not summed twice."""
        result: list[int] = []
        index = 0
        while index < len(rows):
            row = rows[index]
            span = 0
            for size in range(2, min(20, len(rows) - index) + 1):
                if is_parent(row, rows[index + 1 : index + 1 + size]):
                    span = size
            result.append(row)
            index += 1 + span
        return result

    def corroborating_total(
        row: int, children: list[int], matched: list[tuple[Any, Decimal, Decimal]]
    ) -> list[int]:
        """Declared summary rows after the children that repeat the parent value.

        This is the structural evidence that upgrades a probable parent row to a
        confirmed aggregate: the workbook itself declares the same total later.
        """

        if not children:
            return []
        last_child = max(children)
        found: list[int] = []
        for summary in summary_rows:
            if summary <= last_child:
                continue
            for column, parent, _total in matched:
                index = int(getattr(column, "index", 0) or 0)
                declared = as_decimal(cell_value(cells, summary, index))
                if declared is not None and close(declared, parent):
                    found.append(summary)
                    break
        return found

    previous_summary = first_data - 1
    previous_total = first_data - 1
    for summary_row in summary_rows:
        role = roles.get(summary_row)
        start = previous_total if role == ROW_TOTAL else max(previous_summary, previous_total)
        children = top_level([row for row in data_rows if start < row < summary_row])
        previous_summary = summary_row
        if role == ROW_TOTAL:
            previous_total = summary_row
        if len(children) < 2:
            continue
        matched = matched_columns(summary_row, children)
        if not matched:
            continue
        kind = RelationKind.GRAND_TOTAL_OF if role == ROW_TOTAL else RelationKind.PARENT_OF
        column_label = "، ".join(display_header(item[0]) for item in matched)
        parent_label = _row_text(cells, labels, summary_row, label_column)
        child_labels = [_row_text(cells, labels, row, label_column) for row in children]
        letter = str(getattr(matched[0][0], "letter", "") or "")
        relations.append(
            CategoryRelation(
                relation_id=f"R{len(relations) + 1}",
                kind=kind,
                source=context.source,
                sheet=context.sheet,
                block=context.block,
                parent_label=parent_label,
                child_labels=child_labels,
                column=column_label,
                parent_value=decimal_text(matched[0][1]),
                child_sum=decimal_text(matched[0][2]),
                difference=decimal_text(matched[0][1] - matched[0][2]),
                confirmed=True,
                evidence=[
                    (
                        "مقدار ردیف والد با مجموع ردیف‌های جزئی برابر است "
                        f"({column_label}: {decimal_text(matched[0][1])} = "
                        f"{decimal_text(matched[0][2])})."
                    )
                ],
                addresses=[f"{letter}{summary_row}", *[f"{letter}{row}" for row in children]],
                parent_row=summary_row,
                child_rows=list(children),
            )
        )
        if len(relations) >= 60:
            return relations

    # A parent row that is not classified as a summary row can still be a
    # category parent: its value equals the sum of the following rows.  It is
    # confirmed only when a declared total repeats the same value; otherwise it
    # stays probable and no aggregate may be published from it.
    data_set = set(data_rows)
    used_parents = {relation.parent_row for relation in relations}
    for row in data_rows:
        if row in used_parents:
            continue
        run: list[int] = []
        cursor = row + 1
        while cursor in data_set and len(run) < 20:
            run.append(cursor)
            cursor += 1
        if len(run) < 2:
            continue
        matched: list[tuple[Any, Decimal, Decimal]] = []
        span = 0
        for size in range(2, len(run) + 1):
            if not is_parent(row, run[:size]):
                continue
            candidate = matched_columns(row, run[:size], strict=True)
            if candidate:
                matched, span = candidate, size
        if not matched:
            continue
        run = run[:span]
        parent_label = _row_text(cells, labels, row, label_column)
        child_labels = [_row_text(cells, labels, child, label_column) for child in run]
        parent_tokens = label_tokens(parent_label)
        if not parent_tokens:
            continue
        column_label = "، ".join(display_header(item[0]) for item in matched)
        letter = str(getattr(matched[0][0], "letter", "") or "")
        totals = corroborating_total(row, run, matched)
        evidence = [
            (
                "مقدار این ردیف با مجموع ردیف‌های بعدی برابر است؛ رابطه والد/فرزند "
                "احتمالی است و باید بازبینی شود (حذف خودکار انجام نشد)."
            )
        ]
        if totals:
            evidence.append(
                "جمع کل اعلامی ردیف‌های "
                f"{'، '.join(str(item) for item in totals)} همان مقدار را دارد؛ "
                "بنابراین این ردیف جمع ردیف‌های جزئی است."
            )
        relations.append(
            CategoryRelation(
                relation_id=f"R{len(relations) + 1}",
                kind=RelationKind.PARENT_OF,
                source=context.source,
                sheet=context.sheet,
                block=context.block,
                parent_label=parent_label,
                child_labels=child_labels,
                column=column_label,
                parent_value=decimal_text(matched[0][1]),
                child_sum=decimal_text(matched[0][2]),
                difference=decimal_text(matched[0][1] - matched[0][2]),
                confirmed=bool(totals),
                evidence=evidence,
                addresses=[f"{letter}{row}", *[f"{letter}{child}" for child in run]],
                parent_row=row,
                child_rows=list(run),
            )
        )
        if len(relations) >= 60:
            break
    return relations


def context_from_block(
    block: Any,
    *,
    source: str,
    sheet: str | None = None,
    block_id: str | None = None,
    summary_rows: list[int] | None = None,
) -> RelationContext:
    bounds = dict(getattr(block, "boundaries", {}) or {})
    first_data = int(bounds.get("first_data_row") or 0)
    last_data = int(bounds.get("last_data_row") or 0)
    block_end = int(bounds.get("block_end_row") or last_data)
    cells = {
        (int(getattr(cell, "row", 0)), int(getattr(cell, "column", 0))): cell
        for cell in (getattr(block, "cells", []) or [])
    }
    roles: dict[int, str] = {}
    labels: dict[int, str] = {}
    for record in getattr(block, "row_roles", []) or []:
        if not isinstance(record, dict):
            continue
        row = int(record.get("row") or 0)
        if row:
            roles[row] = str(record.get("role") or "")
            labels[row] = str(record.get("label") or "")
    if summary_rows is None:
        summary_rows = [
            row for row in range(first_data, block_end + 1) if roles.get(row) in SUMMARY_ROLES
        ]
    return RelationContext(
        source=source,
        sheet=sheet or str(getattr(block, "sheet", "") or ""),
        block=block_id or str(getattr(block, "block_id", "") or ""),
        columns=list(getattr(block, "columns", []) or []),
        cells=cells,
        roles=roles,
        labels=labels,
        first_data=first_data,
        last_data=last_data,
        summary_rows=sorted(set(summary_rows)),
    )


def context_from_table(
    grid: Any,
    table: Any,
    *,
    source: str,
    block_id: str | None = None,
) -> RelationContext:
    """Build the same context from a detected table, before extraction exists."""

    headers = list(getattr(table, "header_rows", None) or [getattr(table, "header_row", 0)])
    records = classify_block_rows(
        grid,
        table,
        headers,
        block_end_row=getattr(table, "block_end_row", None)
        or getattr(table, "last_data_row", None),
    )
    roles = {record.row: record.role for record in records}
    labels = {record.row: record.label for record in records}
    cells: dict[tuple[int, int], Any] = {}
    for row in range(
        int(getattr(table, "first_data_row", 0) or 0),
        int(getattr(table, "block_end", 0) or getattr(table, "last_data_row", 0)) + 1,
    ):
        for column in getattr(table, "columns", []) or []:
            cell = grid.get(row, int(getattr(column, "index", 0) or 0))
            if cell is None:
                continue
            cells[(row, int(column.index))] = _GridCell(
                row=row,
                column=int(column.index),
                value=getattr(cell, "value", None),
                address=str(getattr(cell, "address", "") or ""),
            )
    columns = [
        _AdapterColumn(
            index=int(getattr(column, "index", 0) or 0),
            letter=str(getattr(column, "letter", "") or ""),
            header=str(getattr(column, "header", "") or ""),
            semantic_role=str(getattr(column, "statistical_role", "") or ""),
            data_type=str(
                getattr(
                    getattr(column, "data_type", ""),
                    "value",
                    getattr(column, "data_type", ""),
                )
            ),
            parent_header=str(getattr(column, "parent_header", "") or ""),
            sub_header=str(getattr(column, "sub_header", "") or ""),
            period=str(getattr(column, "period", "") or ""),
        )
        for column in getattr(table, "columns", []) or []
    ]
    summary_rows = sorted(
        {
            *[int(row) for row in getattr(table, "subtotal_rows", []) or []],
            *[int(row) for row in getattr(table, "grand_total_rows", []) or []],
            *[row for row, role in roles.items() if role in SUMMARY_ROLES],
        }
    )
    return RelationContext(
        source=source,
        sheet=str(getattr(table, "sheet", "") or ""),
        block=block_id or str(getattr(table, "address", "") or ""),
        columns=columns,
        cells=cells,
        roles=roles,
        labels=labels,
        first_data=int(getattr(table, "first_data_row", 0) or 0),
        last_data=int(getattr(table, "last_data_row", 0) or 0),
        summary_rows=summary_rows,
    )


def relation_affects_header(relation: CategoryRelation, header: str) -> bool:
    if not relation.column or not header:
        return True
    return header in [part.strip() for part in relation.column.split("،")]
