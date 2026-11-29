"""Persian DOCX font selection with an explicit fallback.

A DOCX file records a font *name*; it does not carry the font.  The Windows
target may or may not have B Nazanin installed, so the writer accepts a primary
and a fallback family and reports which one it chose.  When the environment
cannot be inspected, the primary name is kept and Word substitutes it; that is
stated in the report notes instead of being silently assumed.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Iterable

DEFAULT_PRIMARY_FONT = "B Nazanin"
DEFAULT_FALLBACK_FONT = "Tahoma"

_KNOWN_FONT_FILES = {
    "bnazanin": DEFAULT_PRIMARY_FONT,
    "b nazanin": DEFAULT_PRIMARY_FONT,
    "tahoma": DEFAULT_FALLBACK_FONT,
    "vazirmatn": "Vazirmatn",
    "iransans": "IRANSans",
    "calibri": "Calibri",
    "arial": "Arial",
}


@dataclass(frozen=True)
class FontResolution:
    primary: str
    fallback: str
    chosen: str
    inspected: bool
    note: str

    def to_dict(self) -> dict[str, object]:
        return {
            "primary": self.primary,
            "fallback": self.fallback,
            "chosen": self.chosen,
            "inspected": self.inspected,
            "note": self.note,
        }


def _normalize(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(name or "").lower()).strip()


def resolve_docx_font(
    available_fonts: Iterable[str] | None = None,
    *,
    primary: str = DEFAULT_PRIMARY_FONT,
    fallback: str = DEFAULT_FALLBACK_FONT,
) -> FontResolution:
    """Choose the primary font when it exists, otherwise the explicit fallback."""

    primary = (primary or DEFAULT_PRIMARY_FONT).strip()
    fallback = (fallback or DEFAULT_FALLBACK_FONT).strip()
    if available_fonts is None:
        return FontResolution(
            primary=primary,
            fallback=fallback,
            chosen=primary,
            inspected=False,
            note=(
                f"فونت «{primary}» تنظیم شد؛ فهرست فونت‌های محیط بررسی نشد. "
                f"اگر نصب نباشد، Word از «{fallback}» استفاده می‌کند."
            ),
        )
    names = {_normalize(item): str(item) for item in available_fonts if str(item).strip()}
    if _normalize(primary) in names:
        return FontResolution(
            primary=primary,
            fallback=fallback,
            chosen=names[_normalize(primary)],
            inspected=True,
            note=f"فونت «{primary}» در محیط موجود است.",
        )
    if _normalize(fallback) in names:
        return FontResolution(
            primary=primary,
            fallback=fallback,
            chosen=names[_normalize(fallback)],
            inspected=True,
            note=f"فونت «{primary}» نصب نیست؛ «{fallback}» به‌عنوان جانشین انتخاب شد.",
        )
    return FontResolution(
        primary=primary,
        fallback=fallback,
        chosen=fallback,
        inspected=True,
        note=(
            f"هیچ‌یک از «{primary}» و «{fallback}» در محیط پیدا نشد؛ "
            f"«{fallback}» ثبت شد و Word در صورت نبود آن جانشین می‌کند."
        ),
    )


def _discover_installed_fonts(directories: Iterable[Path | str] | None) -> set[str]:
    if directories is None:
        candidates = [
            Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
            Path.home() / ".fonts",
            Path.home() / ".local" / "share" / "fonts",
            Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"),
        ]
    else:
        candidates = [Path(item) for item in directories]
    found: set[str] = set()
    for directory in candidates:
        if not directory.exists() or not directory.is_dir():
            continue
        try:
            entries = list(directory.rglob("*"))
        except OSError:
            continue
        for entry in entries:
            if not entry.is_file():
                continue
            stem = _normalize(entry.stem)
            for key, name in _KNOWN_FONT_FILES.items():
                if key in stem:
                    found.add(name)
    return found


@lru_cache(maxsize=1)
def default_installed_fonts() -> frozenset[str]:
    """Cache the host font scan; the result is stable for one process run."""

    return frozenset(_discover_installed_fonts(None))


def discover_installed_fonts(directories: Iterable[Path | str] | None = None) -> set[str]:
    """Best-effort font discovery by file name; never loads or installs a font."""

    if directories is None:
        return set(default_installed_fonts())
    return _discover_installed_fonts(directories)
