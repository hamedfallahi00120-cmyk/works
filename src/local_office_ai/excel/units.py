"""Header-level unit and percentage evidence.

Units are read from the column header only.  They are never inferred from a
single cell, because a value such as ``۱۲`` carries no unit on its own.  The
detected unit is recorded next to the raw and normalized value so a later
stage can refuse to aggregate two columns that measure different things.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from local_office_ai.excel.normalization import normalize_digits, normalize_text

# canonical unit -> aliases.  A dimension groups units that are convertible;
# the engine does not convert between dimensions without an explicit request.
_UNIT_ALIASES: dict[str, tuple[str, ...]] = {
    "تومان": ("تومان", "تومن", "tooman", "toman"),
    "ریال": ("ریال", "ريال", "rial", "irr"),
    "درهم": ("درهم", "درهم", "aed"),
    "دلار": ("دلار", "دلار", "dollar", "usd", "$"),
    "یورو": ("یورو", "يورو", "euro", "eur", "€"),
    "نفر": ("نفر", "نفرات", "اشخاص", "person", "persons", "people"),
    "مورد": ("مورد", "موارد", "case", "cases"),
    "فقره": ("فقره", "فقرات", "item", "items"),
    "دستگاه": ("دستگاه", "وسیله", "vehicle", "vehicles", "device"),
    "کیلومتر": ("کیلومتر", "km", "kilometer", "kilometre"),
    "متر": ("متر", "meter", "metre", "m"),
    "تن": ("تن", "ton", "tonne"),
    "لیتر": ("لیتر", "liter", "litre", "l"),
    "ساعت": ("ساعت", "hour", "hours", "h"),
    "روز": ("روز", "day", "days"),
    "ماه": ("ماه", "month", "months"),
    "سال": ("سال", "year", "years"),
    "درصد": (
        "درصد", "٪", "%", "percent", "percentage", "per cent", "pct",
        "بالمئه", "بالمائه", "فی المئه", "فی المائه",
    ),
    "امتیاز": ("امتیاز", "score", "point", "points"),
    "کیلوگرم": ("کیلوگرم", "kg", "kilogram"),
}

_DIMENSIONS: dict[str, str] = {
    "تومان": "currency",
    "ریال": "currency",
    "درهم": "currency",
    "دلار": "currency",
    "یورو": "currency",
    "نفر": "person",
    "مورد": "count",
    "فقره": "count",
    "دستگاه": "device",
    "کیلومتر": "length",
    "متر": "length",
    "تن": "mass",
    "کیلوگرم": "mass",
    "لیتر": "volume",
    "ساعت": "time",
    "روز": "time",
    "ماه": "time",
    "سال": "time",
    "درصد": "ratio",
    "امتیاز": "score",
}

_SCALE_WORDS = {
    "هزار": 1_000,
    "میلیون": 1_000_000,
    "میلیارد": 1_000_000_000,
    "همت": 1_000_000_000_000,
    "thousand": 1_000,
    "million": 1_000_000,
    "billion": 1_000_000_000,
}


@dataclass(frozen=True)
class UnitInfo:
    unit: str = ""
    dimension: str = ""
    scale: int = 1
    is_percentage: bool = False
    evidence: str = ""

    @property
    def canonical(self) -> str:
        if not self.unit:
            return ""
        return f"{self.unit}×{self.scale}" if self.scale != 1 else self.unit

    def to_dict(self) -> dict[str, object]:
        return {
            "unit": self.unit,
            "dimension": self.dimension,
            "scale": self.scale,
            "is_percentage": self.is_percentage,
            "canonical": self.canonical,
            "evidence": self.evidence,
        }


def detect_unit(header: object) -> UnitInfo:
    text = normalize_text(normalize_digits(str(header or ""))).strip()
    if not text:
        return UnitInfo()
    lowered = text.casefold()
    unit = ""
    evidence = ""
    for canonical, aliases in _UNIT_ALIASES.items():
        for alias in aliases:
            if alias in {"%", "٪", "$", "€"}:
                if alias in text:
                    unit, evidence = canonical, alias
                    break
                continue
            pattern = rf"(?<![\w]){re.escape(alias.casefold())}(?![\w])"
            if re.search(pattern, lowered):
                unit, evidence = canonical, alias
                break
        if unit:
            break
    scale = 1
    for word, multiplier in _SCALE_WORDS.items():
        if re.search(rf"(?<![\w]){re.escape(word)}(?![\w])", lowered):
            scale = multiplier
            evidence = (evidence + " " if evidence else "") + word
            break
    return UnitInfo(
        unit=unit,
        dimension=_DIMENSIONS.get(unit, ""),
        scale=scale,
        is_percentage=unit == "درصد",
        evidence=evidence or text,
    )


def units_compatible(left: UnitInfo, right: UnitInfo) -> bool:
    """Two columns may share an aggregate only when their units agree."""
    if not left.unit and not right.unit:
        return True
    if not left.unit or not right.unit:
        return False
    return left.unit == right.unit and left.scale == right.scale
