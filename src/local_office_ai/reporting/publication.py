"""Publication policy for generated report artifacts.

A generated file is not automatically a final report.  The run status decides
how the artifact may be delivered:

* ``COMPLETED`` / ``COMPLETED_WITH_WARNINGS`` -- final artifact, content
  unchanged.
* ``PARTIALLY_COMPLETED`` / ``FAILED`` -- diagnostic artifact.  It is kept
  (the numerical evidence and provenance stay available) but its front face
  carries an explicit "not valid for official publication" notice.
* ``BLOCKED`` / unknown -- withheld.  It is never delivered under the
  requested name.

A partial artifact never overwrites an existing file at the requested path.
The existing file is preserved and the marked diagnostic copy is written next
to it with an explicit ``_INCOMPLETE_`` suffix.
"""

from __future__ import annotations

import os
import uuid
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

from local_office_ai.core.logging_config import get_logger
from local_office_ai.quality.status import RUN_STATUS_FA, RunStatus, run_status_from_value

LOGGER = get_logger(__name__)

INCOMPLETE_NOTICE_EN = "INCOMPLETE — NOT VALID FOR OFFICIAL PUBLICATION"
INCOMPLETE_NOTICE_FA = "این گزارش ناقص است و برای انتشار رسمی معتبر نیست."
INCOMPLETE_EVIDENCE_NOTE = (
    "شواهد عددی و ردیابی منبع در این سند حفظ شده‌اند، اما این سند گزارش نهایی "
    "معتبر یا قابل انتشار نیست."
)
STATUS_SHEET_NAME = "وضعیت انتشار — گزارش ناقص"

KIND_FINAL = "final"
KIND_DIAGNOSTIC = "diagnostic"
KIND_WITHHELD = "withheld"

_MAX_REASON_LENGTH = 300


@dataclass(frozen=True)
class PublicationDecision:
    """One publication rule derived from the final run status."""

    status: RunStatus | None
    kind: str
    mark_incomplete: bool
    label_fa: str

    @property
    def deliverable(self) -> bool:
        return self.kind != KIND_WITHHELD


@dataclass
class PublicationOutcome:
    """Where the generated artifact actually went, and why."""

    requested_path: Path
    published_path: Path | None
    decision: PublicationDecision
    marked_incomplete: bool = False
    preserved_existing: bool = False
    note: str = ""

    @property
    def withheld(self) -> bool:
        return self.published_path is None


def publication_decision(status: Any) -> PublicationDecision:
    """Map a run status to exactly one publication rule."""

    resolved = run_status_from_value(status)
    if resolved in {RunStatus.COMPLETED, RunStatus.COMPLETED_WITH_WARNINGS}:
        return PublicationDecision(
            status=resolved,
            kind=KIND_FINAL,
            mark_incomplete=False,
            label_fa=RUN_STATUS_FA[resolved],
        )
    if resolved in {RunStatus.PARTIALLY_COMPLETED, RunStatus.FAILED}:
        return PublicationDecision(
            status=resolved,
            kind=KIND_DIAGNOSTIC,
            mark_incomplete=True,
            label_fa=RUN_STATUS_FA[resolved],
        )
    label = (
        RUN_STATUS_FA.get(resolved, str(status or "نامشخص"))
        if resolved
        else str(status or "نامشخص")
    )
    return PublicationDecision(
        status=resolved,
        kind=KIND_WITHHELD,
        mark_incomplete=False,
        label_fa=label,
    )


def publication_staging_path(requested_path: Path | str) -> Path:
    """A same-directory, same-suffix temporary path for the writer."""

    requested = Path(requested_path)
    token = uuid.uuid4().hex[:12]
    return requested.with_name(f".{requested.stem}.publish-{token}{requested.suffix}")


def diagnostic_path_for(requested_path: Path | str) -> Path:
    """A sibling path that never replaces an existing report."""

    requested = Path(requested_path)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = requested.with_name(f"{requested.stem}_INCOMPLETE_{stamp}{requested.suffix}")
    counter = 1
    while candidate.exists():
        candidate = requested.with_name(
            f"{requested.stem}_INCOMPLETE_{stamp}_{counter}{requested.suffix}"
        )
        counter += 1
    return candidate


def incomplete_lines(status: Any, reasons: Iterable[str] = ()) -> list[str]:
    """The front-face notice shared by DOCX and XLSX artifacts."""

    decision = publication_decision(status)
    lines = [
        INCOMPLETE_NOTICE_EN,
        INCOMPLETE_NOTICE_FA,
        f"وضعیت اجرا: {decision.label_fa}",
    ]
    cleaned = []
    for reason in reasons:
        text = " ".join(str(reason or "").split())
        if not text:
            continue
        if len(text) > _MAX_REASON_LENGTH:
            text = text[: _MAX_REASON_LENGTH - 1] + "…"
        cleaned.append(text)
    if cleaned:
        lines.append("دلایل: " + "؛ ".join(cleaned[:5]))
    lines.append(INCOMPLETE_EVIDENCE_NOTE)
    return lines


def mark_artifact_incomplete(
    path: Path | str,
    status: Any,
    reasons: Iterable[str] = (),
) -> bool:
    """Write the status notice into an existing artifact.

    Returns ``True`` when the artifact was rewritten.  An unsupported suffix
    returns ``False`` instead of producing a file that looks final.
    """

    target = Path(path)
    suffix = target.suffix.lower()
    lines = incomplete_lines(status, reasons)
    if suffix == ".docx":
        return _mark_docx(target, lines)
    if suffix in {".xlsx", ".xlsm"}:
        return _mark_xlsx(target, lines)
    return False


def _rebind_value(value: Any, old: str, new: str) -> Any:
    if isinstance(value, str):
        return new if old and value == old else value
    if isinstance(value, dict):
        for key, item in list(value.items()):
            value[key] = _rebind_value(item, old, new)
        return value
    if isinstance(value, list):
        for index, item in enumerate(list(value)):
            value[index] = _rebind_value(item, old, new)
        return value
    return value


def rebind_gate_paths(
    gate: Any,
    staging_path: Path | str | None,
    published_path: Path | str | None,
    generation: Any = None,
) -> None:
    """Point the final gate at the delivered path, not the deleted staging file."""

    old = str(staging_path or "")
    new = str(published_path or "")
    if generation is not None:
        validation = getattr(generation, "validation", None)
        if validation is not None:
            if hasattr(validation, "path"):
                validation.path = new
            elif isinstance(validation, dict):
                _rebind_value(validation, old, new)
    if gate is None:
        return
    if hasattr(gate, "output_path"):
        gate.output_path = new
    for stage in getattr(gate, "stages", ()):
        evidence = getattr(stage, "evidence", None)
        if isinstance(evidence, dict):
            _rebind_value(evidence, old, new)
        for check in getattr(stage, "checks", ()):
            if old and getattr(check, "location", "") == old:
                check.location = new
            check_evidence = getattr(check, "evidence", None)
            if isinstance(check_evidence, dict):
                _rebind_value(check_evidence, old, new)


def publish_artifact(
    staging_path: Path | str,
    requested_path: Path | str,
    status: Any,
    *,
    reasons: Iterable[str] = (),
) -> PublicationOutcome:
    """Apply the publication policy and return the real delivery path."""

    staging = Path(staging_path)
    requested = Path(requested_path)
    decision = publication_decision(status)
    if not staging.exists():
        return PublicationOutcome(
            requested_path=requested,
            published_path=None,
            decision=decision,
            note="فایل تولیدشده پیدا نشد؛ هیچ گزارشی تحویل داده نشد.",
        )
    if decision.kind == KIND_WITHHELD:
        staging.unlink(missing_ok=True)
        return PublicationOutcome(
            requested_path=requested,
            published_path=None,
            decision=decision,
            note=(
                "خروجی نامعتبر منتشر نشد؛ فایل موقت حذف شد و گزارش قبلی "
                "(در صورت وجود) دست‌نخورده ماند."
            ),
        )

    marked = False
    if decision.mark_incomplete:
        try:
            marked = mark_artifact_incomplete(staging, status, reasons)
        except Exception as exc:  # noqa: BLE001 - a failed mark must not publish; boundary: data-processing
            LOGGER.warning("marking partial artifact failed for %s: %s", staging, exc)
            marked = False
        if not marked:
            # An unmarked partial artifact could be mistaken for a final report.
            staging.unlink(missing_ok=True)
            return PublicationOutcome(
                requested_path=requested,
                published_path=None,
                decision=decision,
                note=(
                    "نشانه‌گذاری «غیرقابل انتشار» روی خروجی ناقص ممکن نشد؛ "
                    "برای جلوگیری از اشتباه با گزارش نهایی، فایل منتشر نشد."
                ),
            )

    target = requested
    preserved = False
    if decision.mark_incomplete and requested.exists():
        # Never replace an existing report with a partial one.
        target = diagnostic_path_for(requested)
        preserved = True

    target.parent.mkdir(parents=True, exist_ok=True)
    os.replace(staging, target)
    if decision.mark_incomplete:
        note = "گزارش ناقص است؛ نسخه تشخیصی با هشدار «غیرقابل انتشار» ذخیره شد."
        if preserved:
            note += " گزارش معتبر قبلی در مسیر درخواستی حفظ شد."
    else:
        note = "گزارش نهایی معتبر تحویل داده شد."
    return PublicationOutcome(
        requested_path=requested,
        published_path=target,
        decision=decision,
        marked_incomplete=marked,
        preserved_existing=preserved,
        note=note,
    )


# --------------------------------------------------------------------------- #
# DOCX front-face notice
# --------------------------------------------------------------------------- #
def _mark_docx(path: Path, lines: list[str]) -> bool:
    try:
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
        from docx.shared import Pt, RGBColor
    except ImportError:  # pragma: no cover - python-docx is a document dependency
        return False

    from local_office_ai.reporting.docx_rtl import PERSIAN_RANGE, format_paragraph

    document = Document(str(path))
    created: list[Any] = []
    for index, text in enumerate(lines):
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(text)
        if index == 0:
            run.bold = True
            run.font.size = Pt(16)
            run.font.color.rgb = RGBColor(0xB0, 0x00, 0x00)
            _shade_paragraph(paragraph, "FFC7CE")
            _border_paragraph(paragraph, "C00000")
        else:
            run.font.size = Pt(10.5)
            run.font.color.rgb = RGBColor(0x40, 0x40, 0x40)
            _shade_paragraph(paragraph, "FFF2CC")
        if PERSIAN_RANGE.search(text):
            format_paragraph(
                paragraph,
                alignment=WD_ALIGN_PARAGRAPH.CENTER,
                font_name=None,
                size_pt=11 if index == 1 else None,
                bold=index in {1, 2},
            )
        created.append(paragraph)

    page_break = document.add_paragraph()
    page_break.add_run().add_break(WD_BREAK.PAGE)
    created.append(page_break)

    body = document.element.body
    for paragraph in reversed(created):
        body.insert(0, paragraph._p)

    title = (document.core_properties.title or "").strip()
    document.core_properties.title = (
        f"{INCOMPLETE_NOTICE_EN} — {title}" if title else INCOMPLETE_NOTICE_EN
    )
    document.save(str(path))
    _verify_docx_package(path)
    check = Document(str(path))
    if not check.paragraphs or check.paragraphs[0].text.strip() != lines[0]:
        return False
    return True


def _shade_paragraph(paragraph: Any, fill: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    properties = paragraph._p.get_or_add_pPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    properties.append(shading)


def _border_paragraph(paragraph: Any, color: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    properties = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    for edge in ("top", "left", "bottom", "right"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "12")
        element.set(qn("w:space"), "4")
        element.set(qn("w:color"), color)
        borders.append(element)
    properties.append(borders)


def _verify_docx_package(path: Path) -> None:
    import zipfile

    from local_office_ai.core.exceptions import ReportFormatError

    if not zipfile.is_zipfile(path):
        raise ReportFormatError("خروجی Word پس از نشانه‌گذاری، بسته ZIP معتبر نیست.")
    with zipfile.ZipFile(path) as archive:
        if "word/document.xml" not in archive.namelist():
            raise ReportFormatError("خروجی Word پس از نشانه‌گذاری، سند اصلی را ندارد.")
    from docx import Document

    Document(str(path))


# --------------------------------------------------------------------------- #
# XLSX front-face notice
# --------------------------------------------------------------------------- #
def _diagnostic_banner_sheet(workbook: Any) -> str | None:
    for name in workbook.sheetnames:
        if "غیرتحلیلی" in str(name):
            return str(name)
    return None


def _mark_xlsx(path: Path, lines: list[str]) -> bool:
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Alignment, Font, PatternFill
    except ImportError:  # pragma: no cover - openpyxl is a document dependency
        return False

    workbook = load_workbook(path, keep_vba=path.suffix.lower() == ".xlsm")
    banner = _diagnostic_banner_sheet(workbook)
    if banner is not None:
        # A non-analytical workbook already opens with an explicit warning
        # sheet.  Strengthen that sheet instead of adding a second front page.
        sheet = workbook[banner]
        current = str(sheet["A1"].value or "")
        if INCOMPLETE_NOTICE_EN not in current:
            sheet["A1"] = f"{INCOMPLETE_NOTICE_EN}\n{current}".strip()
        title = str(workbook.properties.title or "")
        if INCOMPLETE_NOTICE_EN not in title:
            workbook.properties.title = (
                f"{INCOMPLETE_NOTICE_EN} — {title}" if title else INCOMPLETE_NOTICE_EN
            )
        workbook.active = workbook.sheetnames.index(banner)
        workbook.save(path)
        check = load_workbook(path, read_only=True)
        try:
            if banner not in check.sheetnames:
                return False
            return INCOMPLETE_NOTICE_EN in str(check[banner]["A1"].value or "")
        finally:
            check.close()

    if STATUS_SHEET_NAME in workbook.sheetnames:
        del workbook[STATUS_SHEET_NAME]
    worksheet = workbook.create_sheet(STATUS_SHEET_NAME, 0)
    worksheet.sheet_view.rightToLeft = True
    worksheet.sheet_view.showGridLines = False

    worksheet.merge_cells("A1:F1")
    headline = worksheet["A1"]
    headline.value = lines[0]
    headline.font = Font(name="B Nazanin", size=15, bold=True, color="9C0006")
    headline.fill = PatternFill("solid", fgColor="FFC7CE")
    headline.alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True, readingOrder=2
    )
    worksheet.row_dimensions[1].height = 44

    row = 3
    for index, text in enumerate(lines[1:]):
        worksheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell = worksheet.cell(row, 1, text)
        cell.font = Font(name="B Nazanin", size=11, bold=index in {0, 1})
        cell.fill = PatternFill("solid", fgColor="FFF2CC")
        cell.alignment = Alignment(
            horizontal="right", vertical="center", wrap_text=True, readingOrder=2
        )
        worksheet.row_dimensions[row].height = 32
        row += 1

    for column in "ABCDEF":
        worksheet.column_dimensions[column].width = 24

    workbook.active = 0
    title = (workbook.properties.title or "").strip()
    workbook.properties.title = (
        f"{INCOMPLETE_NOTICE_EN} — {title}" if title else INCOMPLETE_NOTICE_EN
    )

    temp = path.with_name(f".{path.stem}.status-{uuid.uuid4().hex[:8]}{path.suffix}")
    try:
        workbook.save(temp)
        check = load_workbook(temp, read_only=True)
        check.close()
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)
    return True
