"""P2-03: controlled exception boundaries.

Audit finding D-10 counted the broad ``except Exception`` handlers in ``src``.
This suite keeps the classification honest instead of forbidding the construct:
every broad handler carries a ``# boundary: <category>`` marker, categories that
may swallow a failure still record it, cleanup always re-raises, and the shared
logger stays structured, bounded and free of raw cell content.
"""

from __future__ import annotations

import ast
import logging
import re
from pathlib import Path

import pytest

from local_office_ai.core.error_boundary import (
    BOUNDARY_CATEGORIES,
    MAX_DESCRIPTION_CHARS,
    VISIBLE_CATEGORIES,
    FailureCategory,
    describe_exception,
    record_failure,
)
from local_office_ai.core.exceptions import EngineError
from local_office_ai.excel import workbook_inspector
from local_office_ai.excel.reader import WorkbookReader

SRC_ROOT = Path(__file__).resolve().parents[1] / "src" / "local_office_ai"
MARKER = re.compile(r"boundary:\s*([a-z-]+)")

# A visible handler must do at least one of: log/record the failure, re-raise it,
# put it in a warning/status the operator sees, or fail a gate stage.
VISIBILITY_TOKENS = (
    "record_failure",
    "LOGGER",
    "logger",
    "raise",
    "warnings",
    "errors",
    "emit",
    "status",
    "_stage",
    "_finding",
    "suspicious",
    "table_error",
    "docx_details",
)


def _broad_handlers():
    for path in sorted(SRC_ROOT.rglob("*.py")):
        source = path.read_text(encoding="utf-8")
        lines = source.splitlines()
        tree = ast.parse(source, filename=str(path))
        for node in ast.walk(tree):
            if not isinstance(node, ast.ExceptHandler) or node.type is None:
                continue
            if (ast.get_source_segment(source, node.type) or "").strip() != "Exception":
                continue
            yield path, lines, node


def _category(lines: list[str], node: ast.ExceptHandler) -> str | None:
    match = MARKER.search(lines[node.lineno - 1])
    return match.group(1) if match else None


def _body(lines: list[str], node: ast.ExceptHandler) -> str:
    return "\n".join(lines[node.lineno : node.end_lineno])


# --------------------------------------------------------------------------- #
# Static contract
# --------------------------------------------------------------------------- #
def test_boundary_categories_are_the_documented_set() -> None:
    assert BOUNDARY_CATEGORIES == {
        "data-processing",
        "optional-fallback",
        "ui-boundary",
        "external-service",
        "cleanup",
        "defensive",
    }
    assert FailureCategory("ui-boundary") is FailureCategory.UI_BOUNDARY
    assert "data-processing" in VISIBLE_CATEGORIES
    assert "cleanup" not in VISIBLE_CATEGORIES


def test_every_broad_handler_carries_a_known_boundary_marker() -> None:
    unclassified: list[str] = []
    total = 0
    for path, lines, node in _broad_handlers():
        total += 1
        category = _category(lines, node)
        if category not in BOUNDARY_CATEGORIES:
            unclassified.append(f"{path.relative_to(SRC_ROOT)}:{node.lineno}")
    assert total >= 60, f"expected the audited broad handlers, found {total}"
    assert unclassified == [], (
        "broad handlers need '# boundary: <category>':\n" + "\n".join(unclassified)
    )


def test_no_bare_or_base_exception_handler() -> None:
    offenders: list[str] = []
    for path in sorted(SRC_ROOT.rglob("*.py")):
        source = path.read_text(encoding="utf-8")
        tree = ast.parse(source, filename=str(path))
        for node in ast.walk(tree):
            if not isinstance(node, ast.ExceptHandler):
                continue
            if node.type is None:
                offenders.append(f"{path.relative_to(SRC_ROOT)}:{node.lineno}: bare except")
            elif (ast.get_source_segment(source, node.type) or "").strip() == "BaseException":
                offenders.append(f"{path.relative_to(SRC_ROOT)}:{node.lineno}: BaseException")
    assert offenders == [], "\n".join(offenders)


def test_visible_boundaries_record_the_failure() -> None:
    silent: list[str] = []
    for path, lines, node in _broad_handlers():
        if _category(lines, node) not in VISIBLE_CATEGORIES:
            continue
        body = _body(lines, node)
        if not any(token in body for token in VISIBILITY_TOKENS):
            silent.append(f"{path.relative_to(SRC_ROOT)}:{node.lineno}")
    assert silent == [], (
        "these handlers swallow a failure nobody can see:\n" + "\n".join(silent)
    )


def test_cleanup_handlers_always_re_raise() -> None:
    for path, lines, node in _broad_handlers():
        if _category(lines, node) != "cleanup":
            continue
        assert "raise" in _body(lines, node), (
            f"{path.relative_to(SRC_ROOT)}:{node.lineno} cleanup must re-raise"
        )


# --------------------------------------------------------------------------- #
# Structured, privacy-safe logging
# --------------------------------------------------------------------------- #
def test_record_failure_logs_structured_fields(caplog) -> None:
    logger = logging.getLogger("p2_03.boundary")
    with caplog.at_level(logging.WARNING, logger="p2_03.boundary"):
        description = record_failure(
            logger,
            FailureCategory.DATA_PROCESSING,
            "ingestion.reader",
            "pdf.extract_tables",
            ValueError("row 3 could not be parsed"),
            context={"page": 2},
        )
    record = caplog.records[-1]
    assert record.levelno == logging.WARNING
    assert record.boundary_category == "data-processing"
    assert record.boundary_component == "ingestion.reader"
    assert record.boundary_operation == "pdf.extract_tables"
    assert record.boundary_exception == "ValueError"
    assert record.boundary_context == {"page": 2}
    assert "page=2" in record.getMessage()
    assert not record.exc_info
    assert description.startswith("ValueError: ")


def test_record_failure_bounds_and_flattens_the_message(caplog) -> None:
    logger = logging.getLogger("p2_03.boundary")
    noisy = "line one\nline two\r\n" + ("x" * 5000)
    description = describe_exception(ValueError(noisy))
    assert "\n" not in description and "\r" not in description
    assert len(description) <= MAX_DESCRIPTION_CHARS + len("ValueError: ")
    with caplog.at_level(logging.ERROR, logger="p2_03.boundary"):
        record_failure(
            logger,
            FailureCategory.EXTERNAL_SERVICE,
            "ai.ollama",
            "chat",
            RuntimeError("timeout"),
            level=logging.ERROR,
        )
    record = caplog.records[-1]
    assert record.boundary_category == "external-service"
    assert record.exc_info is not None


def test_unknown_category_is_rejected() -> None:
    with pytest.raises(ValueError):
        record_failure(
            logging.getLogger("p2_03.boundary"),
            "not-a-category",
            "component",
            "operation",
            RuntimeError("x"),
        )


# --------------------------------------------------------------------------- #
# Representative failures
# --------------------------------------------------------------------------- #
def test_corrupt_document_fails_loudly(settings, tmp_path: Path) -> None:
    from local_office_ai.ingestion.reader import DocumentReader

    broken = tmp_path / "broken.docx"
    broken.write_bytes(b"this is not a zip package")
    with pytest.raises(EngineError) as info:
        DocumentReader(settings).read(broken)
    assert "Word" in str(info.value)


def test_broken_sheet_is_reported_instead_of_silently_dropped(
    settings, make_workbook, monkeypatch
) -> None:
    path = make_workbook(
        "one_broken_sheet.xlsx",
        {"داده": [["شاخص", "تعداد"], ["الف", 3], ["ب", 4]]},
    )

    def boom(*args, **kwargs):
        raise RuntimeError("synthetic inspection failure")

    monkeypatch.setattr(workbook_inspector, "inspect_sheet", boom)
    bundle = WorkbookReader(settings).load(path)
    try:
        meta = workbook_inspector.inspect_workbook(bundle, settings)
        warnings = list(bundle.warnings)
    finally:
        bundle.close()

    assert [sheet.title for sheet in meta.sheets] == ["داده"]
    assert meta.sheets[0].max_row == 0
    assert meta.sheets[0].suspicious
    assert any("بازرسی نشد" in warning for warning in warnings)


def test_corrupt_workbook_is_reported_not_silently_dropped(settings, tmp_path: Path) -> None:
    from local_office_ai.app.folder_workflow import FolderWorkflow

    folder = tmp_path / "sources"
    folder.mkdir()
    (folder / "broken.xlsx").write_bytes(b"not a workbook")
    result = FolderWorkflow(settings).run(folder, use_ai=False)

    assert result.files == []
    assert result.status == "no_files"
    assert [item["name"] for item in result.unsupported] == ["broken.xlsx"]
    assert "فایل Excel معتبر" in result.unsupported[0]["reason"]
    assert any("broken.xlsx" in warning for warning in result.warnings)


def test_ui_worker_failure_is_logged_and_surfaced(caplog) -> None:
    pytest.importorskip("PySide6")
    from local_office_ai.ui.desktop.workers import _log_worker_failure, friendly_error

    class FakeWorker:
        pass

    with caplog.at_level(logging.WARNING, logger="local_office_ai.ui.desktop.workers"):
        _log_worker_failure(FakeWorker(), RuntimeError("boom"))
    record = caplog.records[-1]
    assert record.boundary_category == "ui-boundary"
    assert "FakeWorker" in record.getMessage()
    assert friendly_error(RuntimeError("boom")).startswith("خطای غیرمنتظره")


def test_ai_failure_stays_distinguishable_from_python_analysis(
    settings, make_workbook, monkeypatch, caplog
) -> None:
    from local_office_ai.ai.analyzer import AIAnalyzer
    from local_office_ai.ai.telemetry import AI_ANALYSIS_FAILED
    from local_office_ai.app.workflow import ExcelIntelligenceWorkflow

    path = make_workbook(
        "ai_boundary.xlsx",
        {"داده": [["شاخص", "تعداد"], ["الف", 3], ["ب", 4]]},
    )
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(path)

    def boom(*args, **kwargs):
        raise RuntimeError("unexpected model failure")

    monkeypatch.setattr(AIAnalyzer, "_select_model", boom)
    with caplog.at_level(logging.ERROR, logger="local_office_ai.ai.analyzer"):
        outcome = AIAnalyzer(settings).analyze(analysis, use_ai=True)

    assert outcome.mode == "offline"
    assert outcome.status == AI_ANALYSIS_FAILED
    assert outcome.metadata["provenance"] == {
        "python_analysis": "executed",
        "model_analysis": "not_executed",
        "rule_based_fallback": "executed",
    }
    assert any("Python" in warning for warning in outcome.response.warnings)
    assert "unexpected AI failure" in caplog.text
