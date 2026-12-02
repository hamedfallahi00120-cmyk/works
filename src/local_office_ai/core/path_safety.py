"""Consistent path normalization and source-overwrite protection.

Input files are immutable.  Every workflow resolves the output target before it
starts expensive analysis and rejects a target that is the same file as an input
source, whether the caller passed a relative path, an absolute path or a symlink.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Iterable


def normalize_path(value: str | os.PathLike[str]) -> Path:
    """Expand ``~`` and resolve the path without requiring it to exist."""

    return Path(value).expanduser().resolve()


def same_path(left: str | os.PathLike[str], right: str | os.PathLike[str]) -> bool:
    """True when two paths name the same file or directory.

    ``resolve`` handles relative paths and symlinks; ``samefile`` also catches a
    hard link when both paths already exist.
    """

    first = normalize_path(left)
    second = normalize_path(right)
    if first == second:
        return True
    try:
        return first.exists() and second.exists() and first.samefile(second)
    except OSError:
        return False


def conflicting_source(
    output: str | os.PathLike[str],
    sources: Iterable[str | os.PathLike[str]],
) -> Path | None:
    """Return the first source that the output path would overwrite."""

    for source in sources:
        if same_path(output, source):
            return normalize_path(source)
    return None
