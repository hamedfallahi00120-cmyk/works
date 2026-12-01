"""P1-05: desktop workflow options reach the real analysis workflow.

These tests use the real PySide6 window, the real worker and the real engine.
The only patch is the native file/question dialog, which cannot be operated in
an offscreen test; the worker and the report writers are never stubbed.
"""

from __future__ import annotations

import os
import time
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
os.environ.setdefault("QT_LOGGING_RULES", "qt.qpa.*=false")

try:
    from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox
except (ImportError, OSError) as exc:  # pragma: no cover - host without Qt
    pytest.skip(f"PySide6 is not usable here: {exc}", allow_module_level=True)

from docx import Document  # noqa: E402
from openpyxl import Workbook  # noqa: E402

from local_office_ai.core.settings import load_settings  # noqa: E402
from local_office_ai.quality import GateStage, GateStatus  # noqa: E402
from local_office_ai.reporting.formats import OutputFormat  # noqa: E402
from local_office_ai.ui.desktop import fonts  # noqa: E402
from local_office_ai.ui.desktop.main_window import MainWindow  # noqa: E402
from local_office_ai.ui.desktop.state import AppState  # noqa: E402
from local_office_ai.ui.desktop.ui_settings import (  # noqa: E402
    UiSettings,
    load_ui_settings,
    save_ui_settings,
)
from local_office_ai.ui.desktop.workers import AnalysisWorker, FolderWorker  # noqa: E402


@pytest.fixture(scope="module")
def qt_app() -> QApplication:
    application = QApplication.instance() or QApplication([])
    yield application


def _project_root(tmp_path: Path) -> Path:
    root = tmp_path / "workflow_ui"
    for name in ("config", "data", "data/input", "data/output", "data/processed", "logs"):
        (root / name).mkdir(parents=True, exist_ok=True)
    # The desktop probes this URL in the background; make "Ollama unavailable"
    # deterministic instead of depending on the test host.
    (root / "config/settings.json").write_text(
        '{"ollama_base_url": "http://127.0.0.1:9", "ollama_connect_timeout_seconds": 0.5}',
        encoding="utf-8",
    )
    return root


def _workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "هزینه‌ها"
    rows = [
        ["گزارش هزینه‌های اداری"],
        [],
        ["ردیف", "شرح", "مبلغ", "تاریخ", "دسته"],
        [1, "اجاره دفتر", 12_500_000, "1404/01/15", "اجاره"],
        [2, "برق", 3_200_000, "1404/01/18", "انرژی"],
        [3, "آب", 1_500_000, "1404/02/02", "انرژی"],
        [4, "اینترنت", 2_400_000, "1404/02/11", "ارتباطات"],
        [5, "نظافت", 1_800_000, "1404/03/05", "خدمات"],
        [6, "تعمیر", 4_600_000, "1404/03/20", "خدمات"],
        ["جمع کل", "", 26_000_000, "", ""],
    ]
    for row_index, row in enumerate(rows, start=1):
        for column_index, value in enumerate(row, start=1):
            sheet.cell(row_index, column_index, value)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def _template(path: Path) -> Path:
    document = Document()
    document.add_heading("قالب گزارش رسمی", level=0)
    document.add_paragraph("این متن از قالب می‌آید.")
    document.add_paragraph("{{content}}")
    document.save(path)
    return path


def _window(qt_app: QApplication, tmp_path: Path) -> MainWindow:
    root = _project_root(tmp_path)
    settings = load_settings(project_root=root)
    settings.ensure_directories()
    ui = load_ui_settings(root)
    ui.theme = "light"
    ui.font_family = fonts.resolve_family("")
    window = MainWindow(settings, ui)
    window.resize(1280, 860)
    window.show()
    qt_app.processEvents()
    return window


def _wait(qt_app: QApplication, predicate, timeout: float = 120.0) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        qt_app.processEvents()
        if predicate():
            return True
        time.sleep(0.02)
    qt_app.processEvents()
    return bool(predicate())


def _ai_stage(result):
    gate = getattr(result, "quality_gate", None)
    assert gate is not None
    return next(stage for stage in gate.stages if stage.stage is GateStage.AI_PARTICIPATION)


# --------------------------------------------------------------------------- #
def test_ui_settings_persist_workflow_options_and_accept_legacy_files(tmp_path: Path) -> None:
    root = _project_root(tmp_path)
    defaults = load_ui_settings(root)
    assert defaults.output_format == ""
    assert defaults.docx_template == ""
    assert defaults.require_ai is False

    defaults.output_format = "docx"
    defaults.docx_template = str(root / "template.docx")
    defaults.require_ai = True
    save_ui_settings(root, defaults)

    saved = load_ui_settings(root)
    assert saved.output_format == "docx"
    assert saved.docx_template == str(root / "template.docx")
    assert saved.require_ai is True

    legacy = UiSettings.from_dict({"theme": "dark", "last_source": "old.xlsx"})
    assert legacy.theme == "dark"
    assert legacy.output_format == ""
    assert legacy.require_ai is False
    unsupported = UiSettings.from_dict({"output_format": "pdf"})
    assert unsupported.output_format == ""


def test_state_resolves_template_only_for_word_and_persists(qt_app, tmp_path: Path) -> None:
    root = _project_root(tmp_path)
    state = AppState(load_settings(project_root=root), load_ui_settings(root))
    template = _template(root / "template.docx")

    assert state.resolved_output_format() is OutputFormat.XLSX
    state.set_output_format("docx")
    state.set_docx_template(str(template))
    state.set_require_ai(True)

    assert state.resolved_output_format() is OutputFormat.DOCX
    assert Path(state.workflow_template()) == template
    saved = load_ui_settings(root)
    assert saved.output_format == "docx"
    assert Path(saved.docx_template) == template
    assert saved.require_ai is True

    state.set_output_format("xlsx")
    assert state.workflow_template() == ""
    before = state.output_format
    state.set_output_format("pdf")
    assert state.output_format == before

    state.set_output_format("")
    assert state.resolved_output_format() is OutputFormat.XLSX
    state.base_settings.report_format = "docx"
    state.invalidate_settings()
    assert state.resolved_output_format() is OutputFormat.DOCX


def test_analysis_worker_forwards_docx_template_and_require_ai(qt_app, tmp_path: Path) -> None:
    root = _project_root(tmp_path)
    settings = load_settings(project_root=root)
    settings.ensure_directories()
    workbook = _workbook(root / "data/input/sample.xlsx")
    template = _template(root / "template.docx")

    worker = AnalysisWorker(
        settings,
        workbook,
        request="گزارش مدیریتی تهیه کن",
        use_ai=False,
        require_ai=True,
        output_format="docx",
        template=template,
    )
    captured = []
    worker.completed.connect(lambda result: captured.append(result))
    worker._confirm = lambda analysis: True  # the native confirmation dialog is not part of this test
    worker.run()

    assert captured, "worker did not emit a result"
    result = captured[0]
    output = Path(result.output_path)
    assert output.is_file()
    assert output.suffix == ".docx"
    assert result.status == "partially_completed"
    stage = _ai_stage(result)
    assert stage.status is GateStatus.FAIL
    assert stage.evidence.get("required") is True

    document = Document(output)
    paragraphs = [paragraph.text for paragraph in document.paragraphs]
    assert any("قالب گزارش رسمی" in text for text in paragraphs)
    assert any("INCOMPLETE" in text for text in paragraphs)


def test_desktop_controls_drive_the_real_run(qt_app, tmp_path: Path, monkeypatch) -> None:
    window = _window(qt_app, tmp_path)
    try:
        card = window.file_page.options_card
        workbook = _workbook(window.state.project_root / "data/input/sample.xlsx")
        template = _template(window.state.project_root / "template.docx")

        assert card.format_combo.currentData() == ""
        assert card.require_ai_check.isChecked() is False
        assert window.state.use_ai is False

        card.format_combo.setCurrentIndex(card.format_combo.findData("docx"))
        qt_app.processEvents()
        assert window.state.output_format == "docx"
        assert card.template_edit.isEnabled() is True

        monkeypatch.setattr(
            QFileDialog,
            "getOpenFileName",
            staticmethod(lambda *args, **kwargs: (str(template), "")),
        )
        card.template_button.click()
        qt_app.processEvents()
        assert Path(window.state.docx_template) == template
        assert card.template_edit.text() == str(template)

        card.require_ai_check.setChecked(True)
        qt_app.processEvents()
        assert window.state.require_ai is True
        assert "Ollama" in card.ai_hint.text()

        monkeypatch.setattr(
            QMessageBox,
            "question",
            staticmethod(lambda *args, **kwargs: QMessageBox.StandardButton.Yes),
        )
        assert window._accept_file(workbook) is True
        window._start_file("گزارش مدیریتی تهیه کن")
        assert window.state.busy is True
        assert card.isEnabled() is False
        assert _wait(qt_app, lambda: window.state.last_result is not None)
        qt_app.processEvents()
        assert card.isEnabled() is True

        result = window.state.last_result
        output = Path(result.output_path)
        assert output.is_file()
        assert output.suffix == ".docx"
        assert result.status == "partially_completed"
        assert _ai_stage(result).status is GateStatus.FAIL

        document = Document(output)
        assert any("قالب گزارش رسمی" in paragraph.text for paragraph in document.paragraphs)
        assert "الزامی" in window.banner.text_label.text()
        assert window.banner.property("tone") == "danger"
        assert "جزئی" in window.file_page.composer.hint.text()
    finally:
        window.close()
        qt_app.processEvents()


def test_folder_worker_forwards_docx_template_and_require_ai(qt_app, tmp_path: Path) -> None:
    root = _project_root(tmp_path)
    settings = load_settings(project_root=root)
    settings.ensure_directories()
    workbook = _workbook(root / "data/input/sample.xlsx")
    template = _template(root / "template.docx")

    worker = FolderWorker(
        settings,
        root / "data/input",
        request="گزارش مدیریتی تهیه کن",
        use_ai=False,
        require_ai=True,
        output_format="docx",
        template=template,
        selected_files=[workbook],
    )
    captured = []
    worker.completed.connect(lambda result: captured.append(result))
    worker.run()

    assert captured
    result = captured[0]
    output = Path(result.output_path)
    assert output.is_file()
    assert output.suffix == ".docx"
    assert result.status == "partially_completed"
    gate = getattr(result, "quality_gate", None)
    assert gate is not None
    stage = next(item for item in gate.stages if item.stage is GateStage.AI_PARTICIPATION)
    assert stage.status is GateStatus.FAIL
    document = Document(output)
    assert any("قالب گزارش رسمی" in paragraph.text for paragraph in document.paragraphs)


def test_required_ai_hint_distinguishes_offline_from_a_missing_model(qt_app, tmp_path: Path) -> None:
    window = _window(qt_app, tmp_path)
    try:
        card = window.file_page.options_card
        card.require_ai_check.setChecked(True)
        assert "Ollama در دسترس نیست" in card.ai_hint.text()

        window.state.set_models(True, [], "")
        assert "مدل فعالی انتخاب نشده" in card.ai_hint.text()
        assert card.ai_hint.objectName() == "WarningText"

        window.state.set_models(False, [], "")
        assert "Ollama در دسترس نیست" in card.ai_hint.text()
    finally:
        window.close()
        qt_app.processEvents()


def test_word_output_is_refused_before_a_multi_source_run(qt_app, tmp_path: Path) -> None:
    window = _window(qt_app, tmp_path)
    try:
        root = window.state.project_root
        first = _workbook(root / "data/input/first.xlsx")
        second = _workbook(root / "data/input/second.xlsx")
        window.state.set_sources([first, second])
        window.file_page.set_sources([first, second])
        card = window.file_page.options_card
        card.format_combo.setCurrentIndex(card.format_combo.findData("docx"))

        window._start_file("گزارش مقایسه‌ای تهیه کن")

        assert window.state.busy is False
        assert window.banner.property("tone") == "danger"
        assert "Word" in window.banner.text_label.text()
        assert card.isEnabled() is True
    finally:
        window.close()
        qt_app.processEvents()


def test_default_desktop_options_keep_excel_and_optional_ai(qt_app, tmp_path: Path, monkeypatch) -> None:
    window = _window(qt_app, tmp_path)
    try:
        assert window._workflow_options() == {
            "output_format": None,
            "template": None,
            "require_ai": False,
        }
        workbook = _workbook(window.state.project_root / "data/input/sample.xlsx")
        monkeypatch.setattr(
            QMessageBox,
            "question",
            staticmethod(lambda *args, **kwargs: QMessageBox.StandardButton.Yes),
        )
        assert window._accept_file(workbook) is True
        window._start_file("گزارش مدیریتی تهیه کن")
        assert _wait(qt_app, lambda: window.state.last_result is not None)
        qt_app.processEvents()

        result = window.state.last_result
        assert Path(result.output_path).suffix == ".xlsx"
        assert result.status != "failed"
        assert window.banner.property("tone") in {"success", "warning"}
    finally:
        window.close()
        qt_app.processEvents()
