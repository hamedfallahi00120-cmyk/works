"""Output format, Word template and required-AI options for analysis runs.

The card is a view over :class:`AppState`: every control writes the persisted
UI setting immediately, and the window reads that setting when it builds the
engine worker.  No control is decorative.
"""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import QCheckBox, QComboBox, QFileDialog, QLineEdit, QWidget

from local_office_ai.core.logging_config import get_logger
from local_office_ai.reporting.formats import OutputFormat
from local_office_ai.ui.desktop.components import (
    CallbackButton,
    Card,
    SectionHeader,
    form_row,
    make_label,
)
from local_office_ai.ui.desktop.theme import Palette

LOGGER = get_logger(__name__)


class WorkflowOptionsCard(Card):
    """Choose the delivered format, an optional Word template and AI policy."""

    changed = Signal()

    def __init__(self, state: Any, palette: Palette, parent: QWidget | None = None) -> None:
        super().__init__(parent, margins=(20, 16, 20, 14), spacing=10)
        self.state = state
        self._palette = palette
        self._syncing = False

        self.add(
            SectionHeader(
                "قالب خروجی و هوش مصنوعی",
                "این انتخاب‌ها روی تحلیل بعدی اعمال می‌شوند و در تنظیمات رابط ذخیره می‌مانند.",
            )
        )

        self.format_combo = QComboBox()
        self.format_combo.setMinimumWidth(230)
        self.format_combo.setToolTip("قالب فایل گزارش نهایی: Excel یا Word")
        self.format_combo.currentIndexChanged.connect(self._format_changed)
        self.add_layout(form_row("قالب خروجی:", self.format_combo))

        self.template_edit = QLineEdit()
        self.template_edit.setReadOnly(True)
        self.template_edit.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.template_edit.setPlaceholderText("بدون قالب — گزارش Word مستقل ساخته می‌شود")
        self.template_button = CallbackButton(
            "انتخاب…", self._browse_template, object_name="Ghost", icon_name="folder-open"
        )
        self.clear_template_button = CallbackButton(
            "حذف", self._clear_template, object_name="Quiet", icon_name="trash"
        )
        template_row = form_row("قالب Word:", self.template_edit, stretch=True)
        template_row.addWidget(self.template_button)
        template_row.addWidget(self.clear_template_button)
        self.add_layout(template_row)

        self.require_ai_check = QCheckBox("تحلیل هوش مصنوعی محلی الزامی باشد")
        self.require_ai_check.setToolTip(
            "اگر Ollama در دسترس نباشد یا پاسخ مدل ناقص باشد، اجرا «جزئی» یا «ناموفق» گزارش می‌شود."
        )
        self.require_ai_check.toggled.connect(self._require_ai_changed)
        self.add_layout(form_row("هوش مصنوعی:", self.require_ai_check, stretch=True))

        self.template_hint = make_label("", "Caption", wrap=True)
        self.ai_hint = make_label("", "Caption", wrap=True)
        self.add(self.template_hint)
        self.add(self.ai_hint)

        state.workflow_options_changed.connect(self._refresh)
        state.ollama_changed.connect(self._refresh)
        state.model_changed.connect(self._refresh)
        self._refresh()

    # ------------------------------------------------------------------ #
    def _default_label(self) -> str:
        try:
            resolved = OutputFormat.from_token(getattr(self.state.settings, "report_format", ""))
        except Exception as exc:  # noqa: BLE001 - an invalid config keeps the safe default; boundary: ui-boundary
            LOGGER.debug("invalid default format setting: %s", type(exc).__name__)
            resolved = None
        return (resolved or OutputFormat.XLSX).label_fa

    def _refresh(self) -> None:
        self._syncing = True
        self.format_combo.blockSignals(True)
        self.format_combo.clear()
        self.format_combo.addItem(f"پیش‌فرض برنامه ({self._default_label()})", "")
        self.format_combo.addItem("Excel (xlsx)", "xlsx")
        self.format_combo.addItem("Word (docx)", "docx")
        current = self.state.output_format
        index = self.format_combo.findData(current)
        self.format_combo.setCurrentIndex(index if index >= 0 else 0)
        self.format_combo.blockSignals(False)

        self.template_edit.setText(self.state.docx_template)
        self.template_edit.setToolTip(self.state.docx_template)
        self.require_ai_check.blockSignals(True)
        self.require_ai_check.setChecked(self.state.require_ai)
        self.require_ai_check.blockSignals(False)
        self._syncing = False
        self._sync_availability()

    def _sync_availability(self) -> None:
        word = self.state.resolved_output_format() is OutputFormat.DOCX
        for widget in (self.template_edit, self.template_button):
            widget.setEnabled(word)
        self.clear_template_button.setEnabled(bool(self.state.docx_template))
        if word:
            path = self.state.docx_template
            if not path:
                self._set_hint(
                    self.template_hint,
                    "قالب اختیاری است؛ بدون قالب یک گزارش Word مستقل و کامل ساخته می‌شود.",
                    "Caption",
                )
            elif Path(path).is_file():
                self._set_hint(
                    self.template_hint,
                    "قالب انتخاب‌شده در گزارش Word اعمال می‌شود؛ چیدمان، سرصفحه و پاصفحه آن حفظ می‌شود.",
                    "Caption",
                )
            else:
                self._set_hint(
                    self.template_hint,
                    "فایل قالب پیدا نشد؛ بدون قالب، گزارش Word مستقل ساخته می‌شود.",
                    "WarningText",
                )
        else:
            self._set_hint(
                self.template_hint,
                "قالب Word فقط برای خروجی Word کاربرد دارد؛ خروجی Excel بدون قالب ساخته می‌شود.",
                "Caption",
            )

        if self.state.require_ai:
            if self.state.use_ai:
                self._set_hint(
                    self.ai_hint,
                    "تحلیل مدل الزامی است؛ گزارش فقط با پاسخ واقعی مدل «کامل» محسوب می‌شود.",
                    "Caption",
                )
            elif self.state.ollama_online:
                self._set_hint(
                    self.ai_hint,
                    "Ollama در دسترس است اما مدل فعالی انتخاب نشده؛ اجرا «جزئی» گزارش می‌شود و "
                    "ادعای تحلیل هوشمند کامل نمی‌شود.",
                    "WarningText",
                )
            else:
                self._set_hint(
                    self.ai_hint,
                    "Ollama در دسترس نیست. با فعال بودن این گزینه، اجرا «جزئی» گزارش می‌شود و "
                    "ادعای تحلیل هوشمند کامل نمی‌شود.",
                    "WarningText",
                )
        else:
            self._set_hint(
                self.ai_hint,
                "اختیاری: اگر مدل در دسترس نباشد، تحلیل با قواعد قطعی Python انجام می‌شود.",
                "Caption",
            )

    @staticmethod
    def _set_hint(label: Any, text: str, object_name: str) -> None:
        label.setText(text)
        label.setObjectName(object_name)
        label.style().unpolish(label)
        label.style().polish(label)

    # ------------------------------------------------------------------ #
    def _format_changed(self, _index: int) -> None:
        if self._syncing:
            return
        token = self.format_combo.currentData() or ""
        self.state.set_output_format(str(token))
        self._sync_availability()
        self.changed.emit()

    def _require_ai_changed(self, checked: bool) -> None:
        if self._syncing:
            return
        self.state.set_require_ai(bool(checked))
        self._sync_availability()
        self.changed.emit()

    def _browse_template(self) -> None:
        start = self.state.docx_template
        start_dir = str(Path(start).parent) if start else str(self.state.project_root)
        path, _ = QFileDialog.getOpenFileName(
            self,
            "انتخاب قالب Word برای گزارش",
            start_dir,
            "قالب Word (*.docx)",
        )
        if not path:
            return
        candidate = Path(path)
        valid, error = self._validate_template(candidate)
        if not valid:
            self._set_hint(self.template_hint, error, "ErrorText")
            return
        self.state.set_docx_template(str(candidate))
        if self.state.output_format != "docx":
            self.state.set_output_format("docx")
        self._refresh()
        self.changed.emit()

    def _clear_template(self) -> None:
        self.state.set_docx_template("")
        self._refresh()
        self.changed.emit()

    @staticmethod
    def _validate_template(path: Path) -> tuple[bool, str]:
        if path.suffix.lower() != ".docx":
            return False, "قالب گزارش باید فایل Word با پسوند docx باشد."
        if not path.is_file():
            return False, "فایل قالب پیدا نشد."
        try:
            with zipfile.ZipFile(path) as archive:
                if "word/document.xml" not in set(archive.namelist()):
                    return False, "ساختار داخلی فایل Word معتبر نیست."
        except (OSError, zipfile.BadZipFile):
            return False, "فایل قالب، بسته Word معتبری نیست یا خراب است."
        return True, ""

    # ------------------------------------------------------------------ #
    def apply_palette(self, palette: Palette) -> None:
        self._palette = palette
        self.template_button.apply_palette(palette)
        self.clear_template_button.apply_palette(palette)
