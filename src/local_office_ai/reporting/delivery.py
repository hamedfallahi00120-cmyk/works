"""Read comparison evidence back from a delivered report artifact.

A quality gate may not accept an internal calculation as proof that the user
received the requested comparison.  This module reads the final XLSX or DOCX
file and returns the comparison rows that are really present.  It recognises
the deterministic tables this project writes and never invents a row.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterable

from local_office_ai.excel.normalization import normalize_digits, normalize_text


@dataclass
class DeliveredComparison:
    metric: str
    base_period: str = ""
    base_value: Decimal | None = None
    compare_period: str = ""
    compare_value: Decimal | None = None
    difference: Decimal | None = None
    percent: Decimal | None = None
    direction: str = ""
    location: str = ""
    kind: str = "period"

    def to_dict(self) -> dict[str, Any]:
        return {
            "metric": self.metric,
            "base_period": self.base_period,
            "base_value": "" if self.base_value is None else format(self.base_value, "f"),
            "compare_period": self.compare_period,
            "compare_value": (
                "" if self.compare_value is None else format(self.compare_value, "f")
            ),
            "difference": "" if self.difference is None else format(self.difference, "f"),
            "percent": "" if self.percent is None else format(self.percent, "f"),
            "direction": self.direction,
            "location": self.location,
            "kind": self.kind,
        }


def _norm(value: Any) -> str:
    text = normalize_text(normalize_digits(str(value or "")))
    return re.sub(r"\s+", "", text).lower()


def _decimal(value: Any) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = normalize_digits(str(value)).strip()
    text = (
        text.replace("٬", "")
        .replace(",", "")
        .replace("٫", ".")
        .replace("%", "")
        .replace("٪", "")
        .replace("+", "")
        .replace("−", "-")
    )
    if text in {"", "-", "—", "در دسترس نیست", "قابل محاسبه نیست", "نامشخص"}:
        return None
    try:
        return Decimal(text)
    except (InvalidOperation, ValueError):
        return None


def _index(headers: Iterable[Any]) -> dict[str, int]:
    return {_norm(header): position for position, header in enumerate(headers)}


def _first(index: dict[str, int], names: Iterable[str]) -> int | None:
    for name in names:
        position = index.get(_norm(name))
        if position is not None:
            return position
    return None


def _row_value(row: list[Any], position: int | None) -> Any:
    if position is None or position >= len(row):
        return None
    return row[position]


def _classify(headers: Iterable[Any]) -> tuple[str, dict[str, Any]] | None:
    values = list(headers)
    index = _index(values)
    metric = _first(index, ("شاخص", "نماگر", "شاخص/نماگر"))
    if metric is None:
        return None
    base_value = _first(
        index, ("مقدار پایه", "مقدار دوره قبل", "مقدار سال پایه", "مقدار اول", "مقدار الف")
    )
    compare_value = _first(
        index,
        ("مقدار مقایسه", "مقدار دوره جاری", "مقدار سال مقایسه", "مقدار دوم", "مقدار ب"),
    )
    if base_value is not None and compare_value is not None:
        return "period", {
            "metric": metric,
            "base_period": _first(index, ("دوره پایه", "سال پایه", "دوره اول", "دوره الف")),
            "base_value": base_value,
            "compare_period": _first(
                index, ("دوره مقایسه", "سال مقایسه", "دوره دوم", "دوره ب")
            ),
            "compare_value": compare_value,
            "difference": _first(index, ("اختلاف", "تفاضل")),
            "percent": _first(index, ("درصد تغییر", "درصد")),
            "direction": _first(index, ("جهت", "جهت تغییر")),
        }
    previous = _first(index, ("دوره قبل", "دوره پیشین"))
    current = _first(index, ("دوره جاری", "دوره کنونی"))
    if previous is not None and current is not None and not any(
        "مقدار" in _norm(header) for header in values
    ):
        return "indicator", {
            "metric": metric,
            "base_value": previous,
            "compare_value": current,
            "difference": _first(index, ("اختلاف", "تفاضل")),
            "percent": _first(index, ("درصد تغییر", "درصد")),
            "direction": _first(index, ("جهت", "جهت تغییر")),
        }
    if any("جمعفایل" in _norm(header) for header in values):
        return "cross_file", {"metric": metric}
    join_columns = [
        position
        for position, header in enumerate(values)
        if _norm(header).startswith("جمع")
        and _decimal(_norm(header)[len("جمع") :]) is not None
    ]
    if (
        len(join_columns) >= 2
        and _first(index, ("اختلاف", "تفاضل")) is not None
        and _first(index, ("درصد تغییر",)) is not None
    ):
        return "matrix", {
            "metric": metric,
            "base_value": join_columns[0],
            "compare_value": join_columns[-1],
            "difference": _first(index, ("اختلاف", "تفاضل")),
            "percent": _first(index, ("درصد تغییر", "درصد")),
            "direction": _first(index, ("جهت", "جهت تغییر")),
        }
    return None


def _rows_from_table(
    table: Iterable[Iterable[Any]], location: str
) -> list[DeliveredComparison]:
    rows = [list(row) for row in table]
    if not rows:
        return []
    collected: list[DeliveredComparison] = []
    for header_index, row in enumerate(rows):
        if _first(_index(row), ("شاخص", "نماگر", "شاخص/نماگر")) is None:
            continue
        classified = _classify(row)
        if classified is None:
            continue
        kind, columns = classified
        delivered: list[DeliveredComparison] = []
        for data in rows[header_index + 1 :]:
            metric = _row_value(data, columns["metric"])
            metric_text = str(metric or "").strip()
            if not metric_text:
                if delivered:
                    break
                continue
            if _norm(metric_text) in {"شاخص", "دوره", "جمع", "جمعپایه", "جمعمقایسه"}:
                continue
            item = DeliveredComparison(
                metric=metric_text,
                base_period=str(_row_value(data, columns.get("base_period")) or ""),
                base_value=_decimal(_row_value(data, columns.get("base_value"))),
                compare_period=str(
                    _row_value(data, columns.get("compare_period")) or ""
                ),
                compare_value=_decimal(_row_value(data, columns.get("compare_value"))),
                difference=_decimal(_row_value(data, columns.get("difference"))),
                percent=_decimal(_row_value(data, columns.get("percent"))),
                direction=str(_row_value(data, columns.get("direction")) or ""),
                location=location,
                kind=kind,
            )
            if kind != "cross_file" and all(
                value is None
                for value in (
                    item.base_value,
                    item.compare_value,
                    item.difference,
                    item.percent,
                )
            ):
                continue
            if kind in {"cross_file", "matrix"} and item.base_period == "":
                item.base_period = str(_row_value(row, columns.get("base_value")) or "")
                item.compare_period = str(
                    _row_value(row, columns.get("compare_value")) or ""
                )
            delivered.append(item)
        if delivered:
            collected.extend(delivered)
    return collected


def delivered_comparisons_from_content(content: Any) -> list[DeliveredComparison]:
    delivered: list[DeliveredComparison] = []
    for table in list(getattr(content, "tables", []) or []):
        rows = [list(getattr(table, "headers", []) or [])]
        rows.extend([list(row) for row in getattr(table, "rows", []) or []])
        delivered.extend(
            _rows_from_table(rows, location=f"content:{getattr(table, 'title', '')}")
        )
    return delivered


def _from_xlsx(path: Path) -> list[DeliveredComparison]:
    from openpyxl import load_workbook

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        delivered: list[DeliveredComparison] = []
        for worksheet in workbook.worksheets:
            rows = [list(row) for row in worksheet.iter_rows(values_only=True)]
            delivered.extend(_rows_from_table(rows, location=worksheet.title))
        return delivered
    finally:
        workbook.close()


def _from_docx(path: Path) -> list[DeliveredComparison]:
    from docx import Document

    document = Document(str(path))
    delivered: list[DeliveredComparison] = []
    for index, table in enumerate(document.tables, start=1):
        rows = [[cell.text for cell in row.cells] for row in table.rows]
        delivered.extend(_rows_from_table(rows, location=f"docx-table-{index}"))
    return delivered


def extract_delivered_comparisons(path: str | Path) -> list[DeliveredComparison]:
    """Comparison rows that are really present in the final artifact."""

    candidate = Path(str(path or ""))
    if not candidate.is_file():
        return []
    suffix = candidate.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        return _from_xlsx(candidate)
    if suffix == ".docx":
        return _from_docx(candidate)
    return []


def _normalized_metric(value: str) -> str:
    return normalize_text(normalize_digits(str(value or "")))


# --------------------------------------------------------------------------- #
# Ranking delivery
# --------------------------------------------------------------------------- #
RANKING_HEADERS = ["رتبه", "برچسب", "مقدار", "دوره", "واحد", "منبع", "توضیح"]


@dataclass
class DeliveredRanking:
    """One ranking row that is really present in the final artifact."""

    rank: int
    label: str
    value: Decimal | None = None
    period: str = ""
    unit: str = ""
    location: str = ""
    metric: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "rank": self.rank,
            "label": self.label,
            "value": "" if self.value is None else format(self.value, "f"),
            "period": self.period,
            "unit": self.unit,
            "location": self.location,
            "metric": self.metric,
        }


def _ranking_rows(
    table: Iterable[Iterable[Any]], location: str
) -> list[DeliveredRanking]:
    rows = [list(row) for row in table]
    collected: list[DeliveredRanking] = []
    for header_index, row in enumerate(rows):
        index = _index(row)
        rank = _first(index, ("رتبه",))
        label = _first(index, ("برچسب", "مقدار/برچسب", "شاخص"))
        value = _first(index, ("مقدار", "مقدار عددی"))
        if rank is None or label is None or value is None:
            continue
        period = _first(index, ("دوره", "دوره گزارش"))
        unit = _first(index, ("واحد",))
        metric = _first(index, ("شاخص", "سنجه"))
        block: list[DeliveredRanking] = []
        for data in rows[header_index + 1 :]:
            rank_value = _decimal(_row_value(data, rank))
            label_text = str(_row_value(data, label) or "").strip()
            if rank_value is None or not label_text:
                break
            block.append(
                DeliveredRanking(
                    rank=int(rank_value),
                    label=label_text,
                    value=_decimal(_row_value(data, value)),
                    period=str(_row_value(data, period) or ""),
                    unit=str(_row_value(data, unit) or ""),
                    location=location,
                    metric=str(_row_value(data, metric) or ""),
                )
            )
        collected.extend(block)
    return collected


def delivered_rankings_from_content(content: Any) -> list[DeliveredRanking]:
    delivered: list[DeliveredRanking] = []
    for table in list(getattr(content, "tables", []) or []):
        rows = [list(getattr(table, "headers", []) or [])]
        rows.extend([list(row) for row in getattr(table, "rows", []) or []])
        delivered.extend(
            _ranking_rows(rows, location=f"content:{getattr(table, 'title', '')}")
        )
    return delivered


def extract_delivered_rankings(path: str | Path) -> list[DeliveredRanking]:
    """Ranking rows that are really present in the final artifact."""

    candidate = Path(str(path or ""))
    if not candidate.is_file():
        return []
    suffix = candidate.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook

        workbook = load_workbook(candidate, read_only=True, data_only=True)
        try:
            delivered: list[DeliveredRanking] = []
            for worksheet in workbook.worksheets:
                rows = [list(row) for row in worksheet.iter_rows(values_only=True)]
                delivered.extend(_ranking_rows(rows, location=worksheet.title))
            return delivered
        finally:
            workbook.close()
    if suffix == ".docx":
        from docx import Document

        document = Document(str(candidate))
        delivered = []
        for index, table in enumerate(document.tables, start=1):
            rows = [[cell.text for cell in row.cells] for row in table.rows]
            delivered.extend(_ranking_rows(rows, location=f"docx-table-{index}"))
        return delivered
    return []


def covers_expected(
    expected: Iterable[Any], delivered: Iterable[DeliveredComparison]
) -> tuple[bool, list[str]]:
    """Every expected comparison must appear with the same two values."""

    rows = list(delivered)
    missing: list[str] = []
    for item in expected:
        metric = _normalized_metric(getattr(item, "metric", ""))
        base = getattr(item, "base_value", None)
        current = getattr(item, "compare_value", None)
        difference = getattr(item, "difference", None)
        percent = getattr(item, "percent", None)
        base_period = str(getattr(item, "base_period", "") or "")
        compare_period = str(getattr(item, "compare_period", "") or "")
        match = None
        for row in rows:
            if _normalized_metric(row.metric) != metric:
                continue
            if row.kind in {"period", "matrix"} and base_period:
                delivered_period = _norm(row.base_period).replace("جمع", "")
                if delivered_period and delivered_period != _norm(base_period):
                    continue
            if row.kind in {"period", "matrix"} and compare_period:
                delivered_period = _norm(row.compare_period).replace("جمع", "")
                if delivered_period and delivered_period != _norm(compare_period):
                    continue
            if base is not None and row.base_value != base:
                continue
            if current is not None and row.compare_value != current:
                continue
            if row.kind in {"period", "indicator", "matrix"}:
                if difference is not None and row.difference != difference:
                    continue
                if percent is None:
                    if row.percent is not None:
                        continue
                elif row.percent != percent:
                    continue
            match = row
            break
        if match is None:
            missing.append(str(getattr(item, "metric", "")))
    return (not missing, missing)
