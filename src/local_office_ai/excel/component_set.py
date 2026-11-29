"""One validated component set per block and measure, shared by every engine.

The workbook can contain a parent category row and its child rows at the same
time.  Adding both counts the same quantity twice, while picking one of them
without evidence invents an aggregate.  This module resolves that once:

* ``ADDITIVE``     – every overlapping parent is a confirmed aggregate (a
                     subtotal/total row or a row corroborated by a declared
                     total); it is excluded and the remaining rows are the
                     validated components.
* ``NON_ADDITIVE`` – at least one parent/child relation is only probable.  All
                     raw rows are preserved, but no authoritative total, mean,
                     share or ranking is published from this measure.
* ``UNRESOLVED``   – the relations contradict each other (overlapping child
                     sets or a row acting as parent twice).  Same consequence:
                     no authoritative aggregate.

Descriptive statistics, anomalies, category shares, reconciliation, accident
checks and multi-source decisions read this same report, so they cannot reach
contradictory conclusions for one aggregation.  Nothing is deleted or repaired.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Iterable

from local_office_ai.core.models import DataRole
from local_office_ai.excel.component_relations import (
    SUMMARY_ROLES,
    CategoryRelation,
    RelationContext,
    RelationKind,
    as_decimal,
    cell_value,
    context_from_table,
    decimal_text,
    detect_category_relations,
    display_header,
    role_of,
)
from local_office_ai.excel.row_classification import (
    ROW_BLANK,
    ROW_DATA,
    ROW_DATA_MISSING,
    ROW_CATEGORY,
    ROW_FOOTER,
    ROW_GROUP_HEADING,
    ROW_HEADER,
    ROW_NOTE,
    ROW_SUBHEADER,
    ROW_TITLE,
)
from local_office_ai.excel.table_detector import is_report_sheet

_MEASURE_ROLES = {
    DataRole.NUMERIC_MEASURE.value,
    DataRole.PERIOD_MEASURE.value,
    DataRole.CALCULATED.value,
}
_KEY_ROLES = {DataRole.IDENTIFIER.value, DataRole.TEMPORAL_KEY.value}
_DATA_ROLES = {ROW_DATA, ROW_DATA_MISSING, ROW_CATEGORY, ROW_GROUP_HEADING}
_STRUCTURAL_ROLES = {
    ROW_HEADER,
    ROW_SUBHEADER,
    ROW_TITLE,
    ROW_BLANK,
    ROW_NOTE,
    ROW_FOOTER,
    *SUMMARY_ROLES,
}


class ComponentStatus(str, Enum):
    ADDITIVE = "additive"
    NON_ADDITIVE = "non_additive"
    UNRESOLVED = "unresolved"


COMPONENT_STATUS_FA = {
    ComponentStatus.ADDITIVE: "جمع‌پذیر (اجزای معتبر)",
    ComponentStatus.NON_ADDITIVE: "غیرجمع‌پذیر (رابطه والد/فرزند حل‌نشده)",
    ComponentStatus.UNRESOLVED: "نامشخص (شواهد متناقض)",
}


@dataclass
class ComponentRow:
    row: int
    label: str
    role: str
    kind: str
    reason: str
    address: str = ""
    value: str | None = None
    relation_id: str = ""
    confirmed: bool = False

    @property
    def kind_label(self) -> str:
        return {
            "included": "جزء معتبر",
            "parent_confirmed": "والد تأییدشده (کنار گذاشته شد)",
            "parent_ambiguous": "والد احتمالی (حفظ شد، جمع نامعتبر)",
            "structural": "ردیف ساختاری",
        }.get(self.kind, self.kind)

    def to_dict(self) -> dict[str, Any]:
        return {
            "row": self.row,
            "label": self.label,
            "role": self.role,
            "kind": self.kind,
            "kind_label": self.kind_label,
            "reason": self.reason,
            "address": self.address,
            "value": self.value,
            "relation_id": self.relation_id,
            "confirmed": self.confirmed,
        }


@dataclass
class ComponentDecision:
    source: str
    sheet: str
    block: str
    measure_header: str
    column_letter: str
    column_index: int
    status: ComponentStatus
    included_rows: list[int] = field(default_factory=list)
    excluded_rows: list[ComponentRow] = field(default_factory=list)
    ambiguous_rows: list[ComponentRow] = field(default_factory=list)
    structural_rows: list[ComponentRow] = field(default_factory=list)
    relations: list[CategoryRelation] = field(default_factory=list)
    evidence: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def additive(self) -> bool:
        return self.status is ComponentStatus.ADDITIVE

    @property
    def authoritative(self) -> bool:
        """Only an additive decision may publish a total, mean or share."""
        return self.additive

    @property
    def status_label(self) -> str:
        return COMPONENT_STATUS_FA[self.status]

    def includes(self, row: int) -> bool:
        return row in self.included_rows

    def is_excluded(self, row: int) -> bool:
        return any(item.row == row for item in self.excluded_rows)

    def is_ambiguous(self, row: int) -> bool:
        return any(item.row == row for item in self.ambiguous_rows)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source": self.source,
            "sheet": self.sheet,
            "block": self.block,
            "measure": self.measure_header,
            "column_letter": self.column_letter,
            "column_index": self.column_index,
            "status": self.status.value,
            "status_label": self.status_label,
            "additive": self.additive,
            "authoritative": self.authoritative,
            "included_rows": list(self.included_rows),
            "excluded_rows": [item.to_dict() for item in self.excluded_rows],
            "ambiguous_rows": [item.to_dict() for item in self.ambiguous_rows],
            "structural_rows": [item.to_dict() for item in self.structural_rows],
            "relations": [item.to_dict() for item in self.relations],
            "evidence": list(self.evidence),
            "warnings": list(self.warnings),
        }


@dataclass
class BlockComponentSet:
    source: str
    sheet: str
    block: str
    decisions: list[ComponentDecision] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def additive(self) -> bool:
        return all(decision.authoritative for decision in self.decisions)

    @property
    def status(self) -> ComponentStatus:
        if not self.decisions:
            return ComponentStatus.ADDITIVE
        statuses = {decision.status for decision in self.decisions}
        if ComponentStatus.UNRESOLVED in statuses:
            return ComponentStatus.UNRESOLVED
        if ComponentStatus.NON_ADDITIVE in statuses:
            return ComponentStatus.NON_ADDITIVE
        return ComponentStatus.ADDITIVE

    @property
    def non_additive_measures(self) -> list[str]:
        return [
            decision.measure_header
            for decision in self.decisions
            if not decision.authoritative
        ]

    def decision_for(
        self,
        *,
        header: str | None = None,
        column_index: int | None = None,
    ) -> ComponentDecision | None:
        if column_index is not None:
            for decision in self.decisions:
                if decision.column_index == column_index:
                    return decision
        if header:
            for decision in self.decisions:
                if decision.measure_header == header:
                    return decision
        return None

    def to_dict(self) -> dict[str, Any]:
        return {
            "source": self.source,
            "sheet": self.sheet,
            "block": self.block,
            "status": self.status.value,
            "status_label": COMPONENT_STATUS_FA[self.status],
            "additive": self.additive,
            "non_additive_measures": self.non_additive_measures,
            "decisions": [item.to_dict() for item in self.decisions],
            "warnings": list(self.warnings),
        }


@dataclass
class ComponentSetReport:
    source: str = ""
    blocks: list[BlockComponentSet] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def decisions(self) -> list[ComponentDecision]:
        return [decision for block in self.blocks for decision in block.decisions]

    @property
    def additive_decisions(self) -> list[ComponentDecision]:
        return [item for item in self.decisions if item.status is ComponentStatus.ADDITIVE]

    @property
    def non_additive_decisions(self) -> list[ComponentDecision]:
        return [
            item
            for item in self.decisions
            if item.status in {ComponentStatus.NON_ADDITIVE, ComponentStatus.UNRESOLVED}
        ]

    @property
    def relations(self) -> list[CategoryRelation]:
        seen: dict[int, CategoryRelation] = {}
        for decision in self.decisions:
            for relation in decision.relations:
                seen[id(relation)] = relation
        return list(seen.values())

    def block_status(self, sheet: str, block: str) -> ComponentStatus:
        found = self.block_for(sheet, block)
        return found.status if found else ComponentStatus.ADDITIVE

    def block_for(self, sheet: str, block: str) -> BlockComponentSet | None:
        for item in self.blocks:
            if item.sheet == sheet and item.block == block:
                return item
        return None

    def decision(
        self,
        sheet: str,
        block: str,
        *,
        header: str | None = None,
        column_index: int | None = None,
    ) -> ComponentDecision | None:
        found = self.block_for(sheet, block)
        return found.decision_for(header=header, column_index=column_index) if found else None

    def counts(self) -> dict[str, int]:
        counts = {status.value: 0 for status in ComponentStatus}
        for decision in self.decisions:
            counts[decision.status.value] += 1
        counts["blocks"] = len(self.blocks)
        return counts

    def to_dict(self) -> dict[str, Any]:
        return {
            "source": self.source,
            "blocks": [item.to_dict() for item in self.blocks],
            "warnings": list(self.warnings),
            "counts": self.counts(),
        }


def _measure_columns(context: RelationContext) -> list[Any]:
    measures = [column for column in context.columns if role_of(column) in _MEASURE_ROLES]
    if measures:
        return measures
    return [
        column
        for column in context.columns
        if str(getattr(column, "data_type", "")) == "number"
        and role_of(column) not in _KEY_ROLES
    ]


def _structural_rows(context: RelationContext, measures: list[Any]) -> list[ComponentRow]:
    rows: list[ComponentRow] = []
    for row in range(context.first_data, context.last_data + 1):
        role = context.roles.get(row, ROW_DATA)
        if role not in _STRUCTURAL_ROLES:
            continue
        value = ""
        for column in measures:
            number = as_decimal(
                cell_value(context.cells, row, int(getattr(column, "index", 0) or 0))
            )
            if number is not None:
                value = decimal_text(number)
                break
        rows.append(
            ComponentRow(
                row=row,
                label=context.labels.get(row, ""),
                role=role,
                kind="structural",
                reason="ردیف ساختاری (عنوان/جمع/درصد/توضیح) هرگز جزء محاسبه نمی‌شود.",
                value=value or None,
            )
        )
    return rows


def _row_address(context: RelationContext, row: int, column: Any) -> str:
    letter = str(getattr(column, "letter", "") or "")
    return f"{letter}{row}" if letter else str(row)


def _row_value(context: RelationContext, row: int, column: Any) -> str | None:
    number = as_decimal(
        cell_value(context.cells, row, int(getattr(column, "index", 0) or 0))
    )
    return decimal_text(number) if number is not None else None


def _relation_status(
    confirmed: list[CategoryRelation], ambiguous: list[CategoryRelation]
) -> ComponentStatus:
    if ambiguous:
        return ComponentStatus.NON_ADDITIVE
    parents: dict[int, set[tuple[int, ...]]] = {}
    children: dict[int, int] = {}
    for relation in confirmed:
        parents.setdefault(relation.parent_row, set()).add(tuple(relation.child_rows))
        for child in relation.child_rows:
            children[child] = children.get(child, 0) + 1
    if any(len(sets) > 1 for sets in parents.values()):
        return ComponentStatus.UNRESOLVED
    if any(count > 1 for count in children.values()):
        return ComponentStatus.UNRESOLVED
    return ComponentStatus.ADDITIVE


def _decision_for_column(
    context: RelationContext,
    column: Any,
    relations: list[CategoryRelation],
    structural: list[ComponentRow],
    source: str,
) -> ComponentDecision:
    header = display_header(column)
    index = int(getattr(column, "index", 0) or 0)
    relevant = [
        relation
        for relation in relations
        if relation.kind in {RelationKind.PARENT_OF, RelationKind.GRAND_TOTAL_OF}
        and relation.parent_row
        and (
            not relation.column
            or header in [part.strip() for part in relation.column.split("،")]
        )
    ]
    data_rows = [
        row for row in range(context.first_data, context.last_data + 1)
        if context.roles.get(row, ROW_DATA) in _DATA_ROLES
    ]
    confirmed = [relation for relation in relevant if relation.confirmed]
    ambiguous = [relation for relation in relevant if not relation.confirmed]
    # A subtotal row is already a structural row and never enters the
    # components.  Its relation can legitimately share detail rows with a
    # grand-total relation, so only relations whose parent is a data row can
    # make the component set contradictory.
    status = _relation_status(
        [relation for relation in confirmed if relation.parent_row in data_rows],
        [relation for relation in ambiguous if relation.parent_row in data_rows],
    )
    excluded: list[ComponentRow] = []
    ambiguous_rows: list[ComponentRow] = []
    confirmed_parent_rows = {
        relation.parent_row for relation in confirmed if relation.parent_row in data_rows
    }
    ambiguous_parent_rows = {
        relation.parent_row
        for relation in ambiguous
        if relation.parent_row in data_rows and relation.parent_row not in confirmed_parent_rows
    }
    relation_by_parent = {
        relation.parent_row: relation for relation in relevant if relation.parent_row
    }
    for row in sorted(confirmed_parent_rows):
        relation = relation_by_parent[row]
        excluded.append(
            ComponentRow(
                row=row,
                label=context.labels.get(row, relation.parent_label),
                role=context.roles.get(row, ROW_DATA),
                kind="parent_confirmed",
                reason=(
                    "مقدار ردیف والد با مجموع ردیف‌های فرزند برابر است و شاهد ساختاری "
                    "(ردیف جمع یا جمع کل اعلامی) دارد؛ برای جلوگیری از شمارش دوباره کنار گذاشته شد."
                ),
                address=_row_address(context, row, column),
                value=_row_value(context, row, column),
                relation_id=relation.relation_id,
                confirmed=True,
            )
        )
    for row in sorted(ambiguous_parent_rows):
        relation = relation_by_parent[row]
        ambiguous_rows.append(
            ComponentRow(
                row=row,
                label=context.labels.get(row, relation.parent_label),
                role=context.roles.get(row, ROW_DATA),
                kind="parent_ambiguous",
                reason=(
                    "مقدار این ردیف با مجموع ردیف‌های بعدی برابر است، اما شاهد ساختاری "
                    "کافی برای تأیید رابطه والد/فرزند وجود ندارد؛ ردیف حفظ شد و جمع این "
                    "ستون معتبر نیست."
                ),
                address=_row_address(context, row, column),
                value=_row_value(context, row, column),
                relation_id=relation.relation_id,
                confirmed=False,
            )
        )
    included_rows = [
        row for row in data_rows if row not in confirmed_parent_rows
    ]
    evidence = [
        f"ستون «{header}»: {len(data_rows)} ردیف داده، {len(confirmed_parent_rows)} والد "
        f"تأییدشده و {len(ambiguous_parent_rows)} والد احتمالی."
    ]
    for relation in relevant:
        evidence.extend(relation.evidence[:2])
    warnings: list[str] = []
    if status is ComponentStatus.NON_ADDITIVE:
        warnings.append(
            f"جمع/میانگین ستون «{header}» در «{context.sheet}!{context.block}» "
            "منتشر نشد؛ رابطه والد/فرزند حل‌نشده است و ردیف‌ها دست‌نخورده حفظ شدند."
        )
    elif status is ComponentStatus.UNRESOLVED:
        warnings.append(
            f"روابط والد/فرزند ستون «{header}» در «{context.sheet}!{context.block}» "
            "با هم سازگار نیستند؛ جمع معتبر منتشر نشد."
        )
    return ComponentDecision(
        source=source,
        sheet=context.sheet,
        block=context.block,
        measure_header=header,
        column_letter=str(getattr(column, "letter", "") or ""),
        column_index=index,
        status=status,
        included_rows=included_rows,
        excluded_rows=excluded,
        ambiguous_rows=ambiguous_rows,
        structural_rows=structural,
        relations=relevant,
        evidence=evidence,
        warnings=warnings,
    )


def _strictly_contains(outer: Any, inner: Any) -> bool:
    if outer.sheet != inner.sheet:
        return False
    if outer.first_col > inner.first_col or outer.last_col < inner.last_col:
        return False
    if outer.header_row > inner.header_row or outer.block_end < inner.block_end:
        return False
    return (
        outer.first_col < inner.first_col
        or outer.last_col > inner.last_col
        or outer.header_row < inner.header_row
        or outer.block_end > inner.block_end
    )


def _analyzable_tables(analysis: Any) -> list[Any]:
    tables = [
        table
        for table in getattr(analysis, "tables", []) or []
        if not is_report_sheet(getattr(table, "sheet", ""))
        and getattr(table, "row_count", 0) >= 1
        and len(getattr(table, "columns", []) or []) >= 1
    ]
    seen: set[int] = set()
    unique: list[Any] = []
    for table in tables:
        if id(table) in seen:
            continue
        seen.add(id(table))
        unique.append(table)
    return [
        table
        for table in unique
        if not any(other is not table and _strictly_contains(other, table) for other in unique)
    ]


def build_component_set(
    analysis: Any,
    grids: dict[str, Any] | None = None,
    *,
    source: str | None = None,
) -> ComponentSetReport:
    """Build the validated component set for every analyzable block."""

    grids = grids or {}
    name = source or str(getattr(getattr(analysis, "meta", None), "path", "") or "")
    if not name:
        extraction = getattr(analysis, "extraction", None)
        name = str(getattr(extraction, "source_filename", "") or "")
    name = Path(name).name if name else ""
    report = ComponentSetReport(source=name)
    for table in _analyzable_tables(analysis):
        grid = grids.get(getattr(table, "sheet", ""))
        if grid is None:
            continue
        context = context_from_table(
            grid, table, source=name, block_id=str(getattr(table, "address", "") or "")
        )
        relations = detect_category_relations(context)
        measures = _measure_columns(context)
        if not measures:
            continue
        structural = _structural_rows(context, measures)
        block = BlockComponentSet(
            source=name,
            sheet=context.sheet,
            block=context.block,
        )
        for column in measures:
            decision = _decision_for_column(
                context, column, relations, structural, name
            )
            block.decisions.append(decision)
            report.warnings.extend(decision.warnings)
        if block.decisions:
            report.blocks.append(block)
    return report


def combine_component_sets(reports: Iterable[ComponentSetReport]) -> ComponentSetReport:
    """Merge per-file reports for a folder/multi-source run without summing."""

    merged = ComponentSetReport()
    for report in reports:
        if report is None:
            continue
        if not merged.source:
            merged.source = report.source
        merged.blocks.extend(report.blocks)
        merged.warnings.extend(report.warnings)
    return merged
