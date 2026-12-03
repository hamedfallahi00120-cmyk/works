"""Command line interface.

The CLI is the primary entry point; the GUI is an optional layer on top of it.
It works headless, which is what makes the engine testable.
"""

from __future__ import annotations

import argparse
import re
import sys
from datetime import date
from pathlib import Path

from local_office_ai.app.coordinator import Coordinator
from local_office_ai.ai.ollama_client import OllamaClient
from local_office_ai.core.exceptions import (
    AIServiceError,
    EngineError,
    ProcessingAborted,
    ReportFormatError,
    ReportTemplateError,
)
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.models import AnalysisResult, TableKind
from local_office_ai.core.settings import load_settings
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.quality import (
    ACCEPTANCE_EXIT_CODES,
    ExitCode,
    SCENARIO_KEYS,
    exit_code_for_run_status,
)
from local_office_ai.reporting import (
    OutputFormat,
    ReportSpecification,
    inspect_docx_template,
    resolve_output_intent,
)

LOGGER = get_logger(__name__)

KIND_FA = {
    TableKind.LOAN: "جدول وام",
    TableKind.OBLIGATION: "جدول تعهدات",
    TableKind.TIME_SERIES: "سری زمانی",
    TableKind.KPI: "شاخص‌ها",
    TableKind.GENERIC: "عمومی",
}


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="local-office-ai",
        description="موتور تحلیل داده، آمار توصیفی و گزارش‌گیری Excel با مدل محلی Ollama",
    )
    parser.add_argument("--file", "-f", help="مسیر فایل Excel ورودی")
    parser.add_argument(
        "--folder",
        help=(
            "تحلیل فایل‌های Excel یک پوشه و مقایسه بین آن‌ها؛ با "
            "--include-documents اسناد پشتیبان هم خوانده می‌شوند"
        ),
    )
    parser.add_argument(
        "--include-documents",
        action="store_true",
        help=(
            "در تحلیل پوشه، اسناد پشتیبانی‌شده (DOCX/PDF/PPTX/CSV/TXT/تصویر) را هم "
            "بخوان؛ این اسناد فقط زمینه/الگو هستند و در جمع عددی وارد نمی‌شوند"
        ),
    )
    parser.add_argument(
        "--document",
        "--documents",
        dest="documents",
        action="append",
        metavar="PATH",
        help="افزودن یک سند پشتیبان مشخص به تحلیل پوشه (قابل تکرار)",
    )
    parser.add_argument(
        "--request",
        "-r",
        help="درخواست کاربر به زبان فارسی (نوع تحلیل و شاخص‌های هدف از همین متن خوانده می‌شود)",
    )
    parser.add_argument(
        "--audit",
        action="store_true",
        help="افزودن برگه‌های فنی و ردیابی منبع به خروجی (حالت توسعه/حسابرسی)",
    )
    parser.add_argument("--model", "-m", help="نام مدل Ollama (پیش‌فرض: خودکار)")
    parser.add_argument("--no-ai", action="store_true", help="تحلیل مدل را غیرفعال کن")
    parser.add_argument(
        "--require-ai",
        action="store_true",
        help="تحلیل مدل الزامی است؛ شکست مدل وضعیت موفق کامل نمی‌گیرد",
    )
    parser.add_argument(
        "--task",
        default="general_analysis",
        choices=[
            "general_analysis", "management_analysis", "data_quality", "trend_analysis",
            "group_comparison", "correlation_analysis", "explain_discrepancies",
            "column_meaning", "executive_summary",
        ],
        help="نوع تحلیلی که از مدل خواسته می‌شود",
    )
    parser.add_argument("--question", "-q", help="پرسش کاربر درباره فایل")
    parser.add_argument("--goal", help="هدف تحلیل به زبان طبیعی؛ مکمل یا جایگزین پرسش")
    parser.add_argument("--output", "-o", help="مسیر فایل خروجی")
    parser.add_argument(
        "--format",
        "-F",
        dest="output_format",
        help="قالب خروجی: xlsx، docx یا pdf (پیش‌فرض از پسوند --output یا درخواست کاربر)",
    )
    parser.add_argument(
        "--template",
        help=(
            "مسیر قالب DOCX اختیاری برای گزارش Word؛ با قالب، چیدمان و جایگاه‌ها حفظ "
            "و بدنه تحلیلی افزوده می‌شود. بدون قالب، گزارش کامل ساخته می‌شود."
        ),
    )
    parser.add_argument(
        "--keep-template-figures",
        action="store_true",
        help="اعداد ثابت قالب Word را به‌عنوان داده تاریخی نگه دار (پیش‌فرض: حذف)",
    )
    parser.add_argument(
        "--inspect-template",
        metavar="PATH",
        help="بازرسی ساختار، سبک‌ها و جایگاه‌های یک قالب Word و چاپ خلاصه",
    )
    parser.add_argument("--json", dest="json_path", help="ذخیره خلاصه ماشین‌خوان در این مسیر")
    parser.add_argument("--list-models", action="store_true", help="فهرست مدل‌های نصب‌شده Ollama")
    parser.add_argument(
        "--hardware-status",
        action="store_true",
        help="گزارش فقط‌خواندنی سخت‌افزار، Ollama، VRAM و وضعیت GPU Offload",
    )
    parser.add_argument("--list-checkpoints", action="store_true", help="فهرست checkpoint های ComfyUI")
    parser.add_argument(
        "--image",
        nargs="?",
        const="",
        help="تولید تصویر با ComfyUI پس از تحلیل (بدون مقدار: پرامپت خودکار از داده‌ها)",
    )
    parser.add_argument("--image-size", help="اندازه تصویر، مثال 512x512")
    parser.add_argument("--image-steps", type=int, help="تعداد گام نمونه‌گیری")
    parser.add_argument("--checkpoint", help="نام checkpoint در ComfyUI")
    parser.add_argument("--no-image-ai", action="store_true", help="بهبود پرامپت تصویر با مدل انجام نشود")
    parser.add_argument("--check-structure", action="store_true", help="فقط ساختار فایل را گزارش کن")
    parser.add_argument(
        "--profile",
        choices=("clean", "audit", "analytical"),
        help="نمایه گزارش: clean، audit یا analytical (کارپوشه تحلیلی با نمودار و شواهد)",
    )
    parser.add_argument(
        "--report-date",
        help="تاریخ گزارش به شمسی یا میلادی (YYYY-MM-DD)؛ پیش‌فرض تاریخ امروز",
    )
    parser.add_argument(
        "--acceptance",
        action="store_true",
        help="اجرای پذیرش سرتاسری چندمنبعی و تولید گزارش حسابرسی",
    )
    parser.add_argument(
        "--acceptance-input",
        dest="acceptance_inputs",
        action="append",
        help="فایل ورودی پذیرش (قابل تکرار)؛ Excel به‌عنوان داده و Word فقط به‌عنوان مرجع قالب",
    )
    parser.add_argument(
        "--checkpoints",
        help="فایل JSON مقادیر شاهد تاریخی (فقط برای تأیید، نه ورود به گزارش)",
    )
    parser.add_argument(
        "--acceptance-dir",
        help="پوشه نوشتن گزارش حسابرسی پذیرش (JSON و Markdown)",
    )
    parser.add_argument(
        "--windows-acceptance",
        action="store_true",
        help=(
            "تولید رجیستر پذیرش نهایی P3-03 برای ده سناریوی ویندوز/داده واقعی؛ "
            "هر سناریو جداگانه تأیید، جزئی یا تأییدنشده گزارش می‌شود"
        ),
    )
    parser.add_argument(
        "--windows-input",
        dest="windows_inputs",
        action="append",
        metavar="SCENARIO=PATH",
        help=(
            "ورودی یک سناریوی پذیرش، مثال accident_workbooks=accidents.xlsx؛ "
            "قابل تکرار. کلیدها: " + "، ".join(SCENARIO_KEYS)
        ),
    )
    parser.add_argument(
        "--windows-evidence",
        dest="windows_evidence",
        action="append",
        metavar="SCENARIO=PATH",
        help=(
            "شاهد JSON یک سناریو (real_qwen، desktop_ui_rtl، hardware_gpu)؛ "
            "مثال real_qwen=docs/evidence/P3_02_REAL_RUN.json"
        ),
    )
    parser.add_argument(
        "--windows-owner-data",
        help="سناریوهایی که ورودی آن‌ها داده واقعی مالک است (جدا‌شده با کاما)",
    )
    parser.add_argument(
        "--windows-live-ai",
        action="store_true",
        help="در نبود شاهد P3-02، اجرای زنده سه سناریوی Qwen را امتحان کن",
    )
    parser.add_argument(
        "--windows-ai-input",
        metavar="PATH",
        help="فایل Excel یا پوشه واقعی مالک برای اجرای زنده Qwen (بدون کپی شدن)",
    )
    parser.add_argument(
        "--release-manifest",
        help="مسیر RELEASE_MANIFEST.json برای تطبیق نسخه نصب‌شده با کامیت انتشار",
    )
    parser.add_argument("--yes", "-y", action="store_true", help="تأیید خودکار ساختار مشکوک")
    parser.add_argument("--gui", action="store_true", help="اجرای رابط گرافیکی")
    parser.add_argument("--root", help="ریشه پروژه (پیش‌فرض: محل همین بسته)")
    parser.add_argument("--quiet", action="store_true", help="خروجی کنسول کم‌تر")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    settings = load_settings(args.root)

    if args.gui:
        from local_office_ai.ui.wizard import launch

        return launch(settings)

    if args.hardware_status:
        return _hardware_status(settings, args)
    if args.list_models:
        return _list_models(settings)
    if args.list_checkpoints:
        return _list_checkpoints(settings)
    if args.inspect_template:
        return _inspect_template(Path(args.inspect_template))

    profile = (
        args.profile
        or ("audit" if args.audit else None)
        or (settings.report_profile or "clean")
    )
    try:
        report_date = _parse_report_date(args.report_date)
    except ValueError as exc:
        print(f"خطا: {exc}", file=sys.stderr)
        return 2

    if args.acceptance:
        return _run_acceptance(settings, args)

    if args.windows_acceptance:
        return _run_windows_acceptance(settings, args)

    if args.folder:
        return _run_folder(settings, args, profile, report_date=report_date)

    if args.include_documents or args.documents:
        print(
            "خطا: --include-documents و --document فقط همراه با --folder معنا دارند.",
            file=sys.stderr,
        )
        return 2

    if not args.file:
        print("خطا: مسیر فایل ورودی لازم است. مثال: --file \"C:\\data\\book.xlsx\"", file=sys.stderr)
        return 2
    source = Path(args.file)
    if not source.exists():
        print(f"خطا: فایل پیدا نشد: {source}", file=sys.stderr)
        return 2

    if args.check_structure:
        return _check_structure(settings, source, request=args.request)

    request = args.request or args.goal or args.question
    try:
        _validate_cli_output(settings, args, profile=profile, request=request)
    except (ReportFormatError, ReportTemplateError) as exc:
        print(f"خطا: {exc}", file=sys.stderr)
        return 2

    coordinator = Coordinator(
        settings,
        progress=(lambda message: None) if args.quiet else None,
        console=not args.quiet,
    )
    confirm = _confirmation(settings, args.yes)
    try:
        result = coordinator.run(
            source,
            model=args.model,
            use_ai=not args.no_ai,
            require_ai=args.require_ai,
            task=args.task,
            question=args.question,
            goal=args.goal,
            request=request,
            output=args.output,
            output_format=args.output_format,
            template=args.template,
            keep_template_figures=args.keep_template_figures,
            profile=profile,
            confirm_structure=confirm,
            report_date=report_date,
        )
    except ProcessingAborted as exc:
        print(f"پردازش متوقف شد: {exc}", file=sys.stderr)
        return 2
    except EngineError as exc:
        print(f"خطا: {exc}", file=sys.stderr)
        print(f"لاگ کامل: {coordinator.log_path}", file=sys.stderr)
        return int(ExitCode.FAILED)
    except Exception as exc:  # noqa: BLE001 - last line of defence for the CLI; boundary: ui-boundary
        LOGGER.exception("unexpected CLI failure")
        print(f"خطای غیرمنتظره: {type(exc).__name__}: {exc}", file=sys.stderr)
        print(f"لاگ کامل: {coordinator.log_path}", file=sys.stderr)
        return int(ExitCode.FAILED)

    if args.json_path:
        path = coordinator.export_json(result, args.json_path)
        print(f"خلاصه JSON: {path}")
    if args.image is not None:
        return _generate_image(settings, args, result)
    return exit_code_for_run_status(result.status)


def _resolve_cli_template(settings, value) -> Path | None:
    candidate = value or settings.docx_template or None
    if not candidate:
        return None
    path = Path(candidate).expanduser()
    if not path.is_absolute():
        path = (settings.project_root / path).resolve()
    return path


def _validate_cli_output(settings, args, *, profile: str, request: str | None) -> None:
    default = OutputFormat.from_token(settings.report_format) or OutputFormat.XLSX
    intent = resolve_output_intent(
        explicit_format=args.output_format,
        output_path=args.output,
        request_text=request,
        default=default,
    )
    output_path = (
        Path(args.output)
        if args.output
        else settings.temp_dir / f"report-validation{intent.output_format.extension}"
    )
    explicit_template = args.template or None
    if explicit_template is None and intent.output_format is not OutputFormat.DOCX:
        template_path = None
    else:
        template_path = _resolve_cli_template(settings, explicit_template)
    specification = ReportSpecification(
        output_format=intent.output_format,
        output_path=output_path,
        profile=profile,
        template_path=template_path,
        request=request or "",
        evidence=intent.evidence,
    )
    specification.validate()


def _inspect_template(path: Path) -> int:
    try:
        template = inspect_docx_template(path)
    except ReportTemplateError as exc:
        print(f"خطا: {exc}", file=sys.stderr)
        return 1
    print(f"قالب: {template.path}")
    print(f"معتبر: {'بله' if template.valid else 'خیر'} | بخش‌ها: {template.section_count}")
    for layout in template.page_layouts:
        print(
            f"  بخش {layout.index}: {layout.width_twips}×{layout.height_twips} twips | "
            f"حاشیه بالا/پایین/چپ/راست: {layout.top_margin_twips}/{layout.bottom_margin_twips}/"
            f"{layout.left_margin_twips}/{layout.right_margin_twips} | "
            f"RTL: {'بله' if layout.bidi or layout.rtl_gutter else 'خیر'}"
        )
    print(f"سبک‌های پاراگراف: {len(template.styles)} | سبک‌های استفاده‌شده: {len(template.used_styles)}")
    print(f"فونت‌های شناسایی‌شده: {len(template.fonts)}")
    print(f"عنوان‌ها: {len(template.headings)}")
    for heading in template.headings[:20]:
        print(f"  سطح {heading.heading_level}: {heading.text[:80]}")
    print(f"جدول‌ها: {len(template.tables)}")
    for table in template.tables:
        print(f"  {table.location}: {table.rows}×{table.columns} | سبک: {table.style or '—'}")
    print(f"سرصفحه‌ها: {len(template.headers)} | پاصفحه‌ها: {len(template.footers)}")
    print(f"شماره‌گذاری‌ها: {len(template.numbering)}")
    rtl = template.rtl
    print(
        "RTL: "
        f"سند={rtl.get('document_bidi')} | بخش={rtl.get('section_bidi')} | "
        f"پاراگراف={rtl.get('bidi_paragraphs')} | اجرا={rtl.get('rtl_runs')}"
    )
    print(f"جایگاه‌ها ({len(template.placeholder_keys)}):")
    for key in template.placeholder_keys:
        print(f"  {key} ← {', '.join(template.placeholder_locations(key))}")
    if template.static_numeric_literals:
        print(f"اعداد ثابت قالب (به‌عنوان داده استفاده نمی‌شوند): {len(template.static_numeric_literals)}")
    for warning in template.warnings:
        print(f"هشدار: {warning}", file=sys.stderr)
    return 0


def _parse_report_date(value: str | None) -> date | None:
    if not value:
        return None
    from local_office_ai.excel.normalization import (
        jalali_to_gregorian,
        normalize_digits,
    )

    match = re.fullmatch(
        r"\s*([0-9۰-۹٠-٩]{4})[/-]([0-9۰-۹٠-٩]{1,2})[/-]([0-9۰-۹٠-٩]{1,2})\s*",
        value,
    )
    if not match:
        raise ValueError("تاریخ گزارش باید به شکل YYYY-MM-DD یا YYYY/MM/DD باشد.")
    normalized = normalize_digits(match.group(0)).strip()
    year, month, day = (int(part) for part in re.split(r"[/-]", normalized))
    if not 1 <= month <= 12 or not 1 <= day <= 31:
        raise ValueError(f"تاریخ گزارش معتبر نیست: {value}")
    try:
        if year < 1700:
            year, month, day = jalali_to_gregorian(year, month, day)
        return date(year, month, day)
    except ValueError as exc:
        raise ValueError(f"تاریخ گزارش معتبر نیست: {value}") from exc


def _hardware_status(settings, args) -> int:
    from local_office_ai.monitoring.status_report import collect_hardware_status, write_status_report

    report = collect_hardware_status(settings, model=args.model or "")
    print(report.to_text())
    if args.json_path:
        path = write_status_report(report, args.json_path)
        print(f"خلاصه JSON: {path}")
    return 0


def _run_folder(
    settings, args, profile: str, *, report_date: date | None = None
) -> int:
    from local_office_ai.app.folder_workflow import FolderWorkflow

    folder = Path(args.folder)
    if not folder.is_dir():
        print(f"خطا: پوشه پیدا نشد: {folder}", file=sys.stderr)
        return 2
    workflow = FolderWorkflow(
        settings,
        progress=(lambda message: None) if args.quiet else print,
    )
    try:
        result = workflow.run(
            folder,
            request=args.request or args.goal or args.question,
            model=args.model,
            use_ai=not args.no_ai,
            require_ai=args.require_ai,
            output=args.output,
            output_format=args.output_format,
            profile=profile,
            documents=args.documents,
            include_documents=args.include_documents,
            template=args.template,
            keep_template_figures=args.keep_template_figures,
            report_date=report_date,
        )
    except ReportFormatError as exc:
        print(f"خطا: {exc}", file=sys.stderr)
        return 2
    except EngineError as exc:
        print(f"خطا: {exc}", file=sys.stderr)
        return int(ExitCode.FAILED)
    print(f"تعداد فایل: {len(result.files)}")
    for item in result.files:
        role = f" | نقش: {item.role_label}" if item.role_label else ""
        print(
            f"  - {item.name}: {item.status}{role} | شاخص {item.metrics} | "
            f"ماه‌ها {item.months or '—'}"
        )
        if item.error:
            print(f"      خطا: {item.error}")
    for item in result.unsupported:
        print(
            f"  - {item['name']}: پشتیبانی نمی‌شود | {item['reason']}",
            file=sys.stderr,
        )
    if result.output_path:
        print(f"خروجی: {result.output_path}")
    gate = getattr(result, "quality_gate", None)
    if gate is not None:
        print(f"دروازه کیفیت: {gate.status.label_fa} | وضعیت اجرا: {result.status}")
        counts = {}
        for stage in gate.stages:
            counts[stage.status.value] = counts.get(stage.status.value, 0) + 1
        print("  " + " | ".join(f"{key}: {value}" for key, value in counts.items()))
    for warning in result.warnings[:10]:
        print(f"هشدار: {warning}", file=sys.stderr)
    return exit_code_for_run_status(result.status)


def _run_acceptance(settings, args) -> int:
    from local_office_ai.quality.acceptance import (
        AcceptanceRunner,
        load_checkpoints,
    )

    inputs = [Path(item) for item in (args.acceptance_inputs or [])]
    if not inputs:
        print(
            "خطا: برای پذیرش، دست‌کم یک --acceptance-input لازم است.",
            file=sys.stderr,
        )
        return 2
    checkpoints = load_checkpoints(args.checkpoints) if args.checkpoints else []
    runner = AcceptanceRunner(
        settings,
        progress=(lambda message: None) if args.quiet else print,
    )
    try:
        report = runner.run(
            inputs,
            request=args.request or args.goal or args.question or "گزارش مدیریتی چندمنبعی",
            output=args.output,
            output_dir=args.acceptance_dir,
            template=args.template,
            checkpoints=checkpoints,
            use_ai=not args.no_ai,
            require_ai=args.require_ai,
            output_format=args.output_format or "docx",
        )
    except (ReportFormatError, ReportTemplateError) as exc:
        print(f"خطا: {exc}", file=sys.stderr)
        return 2
    print("")
    print(f"وضعیت پذیرش: {report.status_label}")
    for check in report.checks:
        print(f"  [{check.status}] {check.code}: {check.message}")
    if report.artifacts:
        json_path = report.artifacts.get("json", "")
        markdown_path = report.artifacts.get("markdown", "")
    else:
        output_dir = Path(args.acceptance_dir) if args.acceptance_dir else settings.output_dir
        written_json, written_markdown = report.write(output_dir)
        json_path, markdown_path = str(written_json), str(written_markdown)
    print(f"گزارش حسابرسی JSON: {json_path}")
    print(f"گزارش حسابرسی Markdown: {markdown_path}")
    for error in report.errors:
        print(f"خطا: {error}", file=sys.stderr)
    return int(ACCEPTANCE_EXIT_CODES.get(report.status, ExitCode.FAILED))


def _parse_scenario_entries(values: list[str] | None) -> tuple[dict[str, list[Path]], list[str]]:
    """Parse repeated ``SCENARIO=PATH`` options without guessing a scenario."""

    mapping: dict[str, list[Path]] = {}
    errors: list[str] = []
    for raw in values or []:
        if "=" not in raw:
            errors.append(f"ورودی «{raw}» باید به شکل SCENARIO=PATH باشد.")
            continue
        key, _, value = raw.partition("=")
        key = key.strip()
        if key not in SCENARIO_KEYS:
            errors.append(f"سناریوی ناشناخته: «{key}».")
            continue
        path = Path(value.strip()).expanduser()
        if not path.exists():
            errors.append(f"مسیر پیدا نشد: {path}")
            continue
        mapping.setdefault(key, []).append(path)
    return mapping, errors


def _run_windows_acceptance(settings, args) -> int:
    from local_office_ai.quality.windows_acceptance import WindowsAcceptanceRunner

    inputs, input_errors = _parse_scenario_entries(args.windows_inputs)
    evidence_map, evidence_errors = _parse_scenario_entries(args.windows_evidence)
    evidence = {key: paths[0] for key, paths in evidence_map.items()}
    errors = input_errors + evidence_errors
    if errors:
        for message in errors:
            print(f"خطا: {message}", file=sys.stderr)
        return int(ExitCode.USAGE)
    owner_data = [
        item.strip()
        for item in (args.windows_owner_data or "").split(",")
        if item.strip()
    ]
    ai_input = Path(args.windows_ai_input) if args.windows_ai_input else None
    if ai_input is not None and not ai_input.exists():
        print(f"خطا: ورودی Qwen پیدا نشد: {ai_input}", file=sys.stderr)
        return int(ExitCode.USAGE)
    runner = WindowsAcceptanceRunner(
        settings,
        progress=(lambda message: None) if args.quiet else print,
    )
    register = runner.run(
        inputs=inputs,
        evidence=evidence,
        owner_data=owner_data,
        live_ai=args.windows_live_ai,
        ai_input=ai_input,
        repo_root=getattr(settings, "project_root", None),
        release_manifest=args.release_manifest,
    )
    output_dir = Path(args.acceptance_dir) if args.acceptance_dir else settings.output_dir
    json_path, markdown_path = register.write(output_dir)
    print("")
    print(f"آمادگی نهایی: {register.status_label}")
    for scenario in register.scenarios:
        print(f"  [{scenario.status}] {scenario.title_fa}")
    print(f"رجیستر JSON: {json_path}")
    print(f"رجیستر Markdown: {markdown_path}")
    for error in register.errors:
        print(f"خطا: {error}", file=sys.stderr)
    return register.exit_code


def _list_models(settings) -> int:
    client = OllamaClient(settings)
    try:
        models = client.list_models()
    except AIServiceError as exc:
        print(f"اتصال به Ollama برقرار نشد: {exc}", file=sys.stderr)
        return 1
    if not models:
        print("هیچ مدلی در Ollama نصب نیست.")
        return 0
    print("مدل‌های نصب‌شده Ollama:")
    for model in models:
        marker = "*" if any(model.name.lower().startswith(prefix) for prefix in settings.model_name_prefixes) else " "
        print(f" {marker} {model.name:32} {model.size_gb:6.2f} GB  {model.parameter_size:>6}  {model.family}")
    return 0


def _list_checkpoints(settings) -> int:
    from local_office_ai.ai.image_studio import ComfyUIClient

    try:
        names = ComfyUIClient(settings).checkpoints()
    except EngineError as exc:
        print(f"ComfyUI در دسترس نیست: {exc}", file=sys.stderr)
        return 1
    if not names:
        print("هیچ checkpoint ای در ComfyUI پیدا نشد.")
        return 0
    for name in names:
        print(name)
    return 0


def _generate_image(settings, args, result) -> int:
    from local_office_ai.ai.image_studio import ImageRequest, ImageStudio

    width, height = settings.comfyui_width, settings.comfyui_height
    if args.image_size:
        try:
            width_text, height_text = args.image_size.lower().split("x", 1)
            width, height = int(width_text), int(height_text)
        except ValueError:
            print("خطا: قالب --image-size باید مانند 512x512 باشد.", file=sys.stderr)
            return 2
    request = ImageRequest(
        prompt="",
        checkpoint=args.checkpoint or None,
        width=width,
        height=height,
        steps=args.image_steps or settings.comfyui_steps,
        cfg=settings.comfyui_cfg,
    )
    studio = ImageStudio(settings)
    try:
        outcome = studio.generate(
            args.image or "",
            analysis=result.analysis,
            model=args.model,
            use_ai=not args.no_image_ai,
            request=request,
            progress=lambda message: None if args.quiet else print(message),
        )
    except EngineError as exc:
        print(f"تولید تصویر انجام نشد: {exc}", file=sys.stderr)
        return 1
    for path in outcome.images:
        print(f"تصویر: {path}")
    for warning in outcome.warnings:
        print(f"هشدار: {warning}", file=sys.stderr)
    return 0


def _check_structure(settings, source: Path, request: str | None = None) -> int:
    workflow = ExcelIntelligenceWorkflow(settings)
    try:
        analysis = workflow.analyze_only(source, request=request)
    except EngineError as exc:
        print(f"خطا: {exc}", file=sys.stderr)
        return 1
    print(f"فایل: {source}")
    print(f"برگه‌ها: {len(analysis.meta.sheets)}")
    for sheet in analysis.meta.sheets:
        print(f"  - {sheet.title}: داده {sheet.used_dimensions} | فرمت {sheet.declared_dimensions} | فرمول {sheet.formula_count}")
    print("جدول‌های شناسایی‌شده:")
    for table in analysis.tables:
        print(
            f"  - [{KIND_FA.get(table.kind, table.kind.value)}] {table.sheet}!{table.address} "
            f"ردیف={table.row_count} اطمینان={table.confidence:.0%}"
        )
        for column in table.columns:
            print(f"      {column.letter}: {column.header or '(بدون عنوان)'} → {column.role.value} ({column.data_type.value})")
    if analysis.primary_table is None:
        print("جدول اصلی: پیدا نشد")
        return 0
    print(f"جدول اصلی: {analysis.primary_table.sheet}!{analysis.primary_table.address}")
    integration = getattr(analysis, "integration", None)
    if integration is not None:
        print(
            f"ماتریس ماهانه: {len(integration.months)} ماه ({'، '.join(integration.months)}) | "
            f"دوره‌ها: {'، '.join(integration.periods)} | شاخص‌ها: {len(integration.series)}"
        )
    intent = getattr(analysis, "request_intent", None)
    if intent is not None and intent.text:
        print(f"درخواست: {intent.text}")
        print(f"تفسیر: {'، '.join(intent.scope_labels)}")
    return 0


def _confirmation(settings, auto_yes: bool):
    def confirm(analysis: AnalysisResult) -> bool:
        threshold = 0.6
        if auto_yes or analysis.primary_table is None:
            return True
        if analysis.structure_confidence >= threshold:
            return True
        print("\nساختار فایل با اطمینان پایین شناسایی شد:")
        for table in analysis.tables[:10]:
            print(f"  - {table.sheet}!{table.address} ({table.kind.value}) اطمینان {table.confidence:.0%}")
        print(f"جدول انتخاب‌شده: {analysis.primary_table.sheet}!{analysis.primary_table.address}")
        if not sys.stdin.isatty():
            print("ورودی تعاملی نیست؛ پردازش با جدول انتخاب‌شده ادامه می‌یابد.")
            return True
        answer = input("ادامه پردازش با این ساختار؟ [y/N] ").strip().lower()
        return answer in {"y", "yes", "بله", "ب"}
    return confirm


if __name__ == "__main__":
    raise SystemExit(main())
