"""Controlled exception boundaries and privacy-safe failure logging.

Every broad ``except Exception`` in this package carries an inline
``# boundary: <category>`` marker (see ``docs/EXCEPTION_HANDLING_AUDIT.md``).
The marker records *why* the catch is broad, so a new handler cannot be added
without classifying it, and ``tests/test_p2_03_exception_boundaries.py``
enforces the convention.

``record_failure`` is the shared logging helper for those boundaries.  It keeps
the entry structured (category, component, operation, exception type) and
bounded (message truncated, newlines collapsed) so a log line never carries a
whole cell, document body or credential.  Callers pass only non-sensitive
context: file name, worksheet name, page number, block address.
"""

from __future__ import annotations

import logging
from enum import Enum
from typing import Any, Mapping

MAX_DESCRIPTION_CHARS = 300


class FailureCategory(str, Enum):
    """Why a broad handler is allowed to exist."""

    # Extraction/analysis failure that must stay visible (warning, status or raise).
    DATA_PROCESSING = "data-processing"
    # Optional feature or metadata; the documented behaviour is to continue.
    OPTIONAL_FALLBACK = "optional-fallback"
    # UI thread/worker boundary; the operator is told through a signal or log.
    UI_BOUNDARY = "ui-boundary"
    # Ollama, ComfyUI, OCR, sensors: the service is not ours to fix.
    EXTERNAL_SERVICE = "external-service"
    # Cleanup that must not mask the original exception; it always re-raises.
    CLEANUP = "cleanup"
    # Best-effort read of a private/version-specific attribute or config value.
    DEFENSIVE = "defensive"


BOUNDARY_CATEGORIES: frozenset[str] = frozenset(item.value for item in FailureCategory)

# Handlers in these categories are allowed to swallow the failure only after
# logging it or recording it in a user-visible warning/status.
VISIBLE_CATEGORIES: frozenset[str] = frozenset(
    {
        FailureCategory.DATA_PROCESSING.value,
        FailureCategory.UI_BOUNDARY.value,
        FailureCategory.EXTERNAL_SERVICE.value,
    }
)


def describe_exception(exc: BaseException, *, limit: int = MAX_DESCRIPTION_CHARS) -> str:
    """Return ``Type: message`` bounded to one short, single-line log field."""
    text = " ".join(str(exc).split())
    if len(text) > limit:
        text = text[: limit - 1] + "…"
    return f"{type(exc).__name__}: {text}" if text else type(exc).__name__


def record_failure(
    logger: logging.Logger,
    category: FailureCategory | str,
    component: str,
    operation: str,
    exc: BaseException,
    *,
    level: int = logging.WARNING,
    context: Mapping[str, Any] | None = None,
) -> str:
    """Log one classified boundary failure and return its safe description.

    The description is reusable in a warning, a gate finding or a status field.
    ``context`` must contain identifiers only (file, sheet, page, cell address),
    never raw cell values or document text.
    """
    resolved = FailureCategory(category)
    description = describe_exception(exc)
    details = dict(context or {})
    rendered = " ".join(
        f"{key}={value}" for key, value in details.items() if value not in (None, "")
    )
    logger.log(
        level,
        "boundary failure [%s] %s/%s: %s%s",
        resolved.value,
        component,
        operation,
        description,
        f" ({rendered})" if rendered else "",
        extra={
            "boundary_category": resolved.value,
            "boundary_component": component,
            "boundary_operation": operation,
            "boundary_exception": type(exc).__name__,
            "boundary_context": details,
        },
        exc_info=level >= logging.ERROR,
    )
    return description
