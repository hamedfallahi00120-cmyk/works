"""P3-03 final Windows and real-data acceptance register.

This module does not replace the quality gate or the Phase-05B acceptance
runner.  It answers a different question: *which of the ten owner-side
acceptance scenarios has real evidence, and what exactly is still unverified?*

Every scenario is evaluated from an artifact that already exists (an analysis,
a delivered DOCX, a reader result, a P3-02 model record, a hardware report, a
UI probe) or from an explicit input supplied by the owner.  Nothing is
invented, no missing capability becomes zero, and a synthetic workbook can
never turn an owner-data scenario into ``verified``.

Evidence written to disk is sanitized: file names, sizes and SHA-256 digests
only.  Cell values, document text and absolute owner paths are never copied
into the register.
"""

from __future__ import annotations

import hashlib
import json
import os
import platform
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from local_office_ai.core.error_boundary import FailureCategory, record_failure
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.settings import Settings
from local_office_ai.core.version import RELEASE_STAGE, __version__
from local_office_ai.quality.status import ExitCode

LOGGER = get_logger(__name__)

# ---------------------------------------------------------------------- #
# Status vocabulary
# ---------------------------------------------------------------------- #
SCENARIO_VERIFIED = "verified"
SCENARIO_PARTIAL = "partially_verified"
SCENARIO_UNVERIFIED = "unverified"
SCENARIO_FAILED = "failed"

SCENARIO_STATUS_FA = {
    SCENARIO_VERIFIED: "تأییدشده",
    SCENARIO_PARTIAL: "تا حدی تأییدشده",
    SCENARIO_UNVERIFIED: "تأییدنشده",
    SCENARIO_FAILED: "ناموفق",
}
SCENARIO_STATUS_EN = {
    SCENARIO_VERIFIED: "VERIFIED",
    SCENARIO_PARTIAL: "PARTIALLY VERIFIED",
    SCENARIO_UNVERIFIED: "UNVERIFIED",
    SCENARIO_FAILED: "FAILED",
}

CHECK_PASS = "pass"
CHECK_WARNING = "warning"
CHECK_FAIL = "fail"
CHECK_UNVERIFIED = "unverified"
CHECK_UNAVAILABLE = "unavailable"

READINESS_READY = "ready_for_administrative_use"
READINESS_CONDITIONAL = "conditionally_ready"
READINESS_NOT_READY = "not_ready"
READINESS_UNVERIFIED = "unverified"

READINESS_FA = {
    READINESS_READY: "آماده استفاده اداری",
    READINESS_CONDITIONAL: "مشروط — با محدودیت‌های مستند",
    READINESS_NOT_READY: "آماده نیست",
    READINESS_UNVERIFIED: "تأییدنشده — شواهد کافی نیست",
}

READINESS_EXIT = {
    READINESS_READY: int(ExitCode.COMPLETED),
    READINESS_CONDITIONAL: int(ExitCode.PARTIALLY_COMPLETED),
    READINESS_NOT_READY: int(ExitCode.FAILED),
    READINESS_UNVERIFIED: int(ExitCode.BLOCKED),
}

# ---------------------------------------------------------------------- #
# Scenario catalogue
# ---------------------------------------------------------------------- #
@dataclass(frozen=True)
class ScenarioDefinition:
    key: str
    title_fa: str
    purpose_fa: str
    inputs_fa: str


SCENARIOS: tuple[ScenarioDefinition, ...] = (
    ScenarioDefinition(
        "accident_workbooks",
        "کارپوشه‌های پنج‌ماهه تصادفات",
        "استخراج، دوره، تفکیک تصادف/فوتی/مجروح و منبع هر عدد",
        "یک یا چند فایل Excel تصادفات",
    ),
    ScenarioDefinition(
        "violation_workbooks",
        "کارپوشه‌های پنج‌ماهه تخلفات",
        "تشخیص دامنه تخلفات، دوره و مقایسه بدون جمع ناسازگار",
        "یک یا چند فایل Excel تخلفات",
    ),
    ScenarioDefinition(
        "historical_word_template",
        "گزارش/قالب Word تاریخی",
        "حذف ارقام و سال‌های منسوخ، حفظ هویت و ساخت گزارش تازه",
        "یک قالب DOCX و یک فایل Excel",
    ),
    ScenarioDefinition(
        "text_pdf",
        "PDF متنی",
        "استخراج لایه متن بدون OCR ساختگی",
        "یک PDF دارای لایه متن",
    ),
    ScenarioDefinition(
        "scanned_pdf_ocr",
        "PDF اسکن‌شده (OCR)",
        "OCR واقعی با اطمینان ثبت‌شده؛ نبود موتور هرگز صفر نمی‌شود",
        "یک PDF اسکن‌شده واقعی",
    ),
    ScenarioDefinition(
        "mixed_format_workflow",
        "گردش‌کار چندقالبی",
        "پوشه ترکیبی Excel/Word/PDF بدون جمع عددی اسناد و بدون تغییر منبع",
        "یک پوشه شامل چند قالب",
    ),
    ScenarioDefinition(
        "jalali_periods",
        "دوره‌های شمسی/جلالی",
        "تشخیص ماه و سال شمسی و عدم تبدیل به دوره میلادی",
        "یک فایل Excel با دوره شمسی",
    ),
    ScenarioDefinition(
        "real_qwen",
        "استنتاج واقعی Qwen",
        "سه سناریوی مدل واقعی با ارقام مجاز و عدم تغییر محاسبات Python",
        "شاهد JSON از P3-02 یا اجرای زنده",
    ),
    ScenarioDefinition(
        "desktop_ui_rtl",
        "رابط دسکتاپ و چیدمان RTL",
        "پنجره واقعی، جهت راست‌به‌چپ، فونت فارسی و نبود جعبه سیاه",
        "شاهد JSON از probe رابط کاربری",
    ),
    ScenarioDefinition(
        "hardware_gpu",
        "سخت‌افزار و GPU Offload",
        "گزارش فقط‌خواندنی؛ Offload فقط با size_vram مثبت تأیید می‌شود",
        "شاهد JSON از --hardware-status",
    ),
)

SCENARIO_KEYS = tuple(item.key for item in SCENARIOS)


# ---------------------------------------------------------------------- #
# Evidence models
# ---------------------------------------------------------------------- #
@dataclass
class ScenarioCheck:
    name: str
    status: str
    detail: str
    value: Any = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "status": self.status,
            "detail": self.detail,
            "value": self.value,
        }


@dataclass
class ScenarioResult:
    key: str
    title_fa: str
    status: str = SCENARIO_UNVERIFIED
    owner_data: bool = False
    executed: bool = False
    checks: list[ScenarioCheck] = field(default_factory=list)
    evidence: list[dict[str, Any]] = field(default_factory=list)
    inputs: list[dict[str, Any]] = field(default_factory=list)
    limitations: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    @property
    def status_label(self) -> str:
        return SCENARIO_STATUS_FA[self.status]

    @property
    def failed(self) -> bool:
        return self.status == SCENARIO_FAILED

    def check(self, name: str) -> ScenarioCheck | None:
        for item in self.checks:
            if item.name == name:
                return item
        return None

    def add(self, name: str, status: str, detail: str, value: Any = None) -> None:
        self.checks.append(ScenarioCheck(name, status, detail, value))

    def to_dict(self) -> dict[str, Any]:
        return {
            "key": self.key,
            "title_fa": self.title_fa,
            "status": self.status,
            "status_label": self.status_label,
            "status_en": SCENARIO_STATUS_EN[self.status],
            "owner_data": self.owner_data,
            "executed": self.executed,
            "checks": [item.to_dict() for item in self.checks],
            "evidence": list(self.evidence),
            "inputs": list(self.inputs),
            "limitations": list(self.limitations),
            "errors": list(self.errors),
        }


@dataclass
class AcceptanceRegister:
    status: str = READINESS_UNVERIFIED
    status_label: str = ""
    generated_at: str = ""
    environment: dict[str, Any] = field(default_factory=dict)
    release: dict[str, Any] = field(default_factory=dict)
    scenarios: list[ScenarioResult] = field(default_factory=list)
    limitations: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    @property
    def exit_code(self) -> int:
        return READINESS_EXIT.get(self.status, int(ExitCode.BLOCKED))

    def scenario(self, key: str) -> ScenarioResult | None:
        for item in self.scenarios:
            if item.key == key:
                return item
        return None

    def counts(self) -> dict[str, int]:
        counts = {
            SCENARIO_VERIFIED: 0,
            SCENARIO_PARTIAL: 0,
            SCENARIO_UNVERIFIED: 0,
            SCENARIO_FAILED: 0,
        }
        for item in self.scenarios:
            counts[item.status] = counts.get(item.status, 0) + 1
        return counts

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": "p3-03/1",
            "generated_at": self.generated_at,
            "status": self.status,
            "status_label": self.status_label or READINESS_FA.get(self.status, self.status),
            "counts": self.counts(),
            "environment": dict(self.environment),
            "release": dict(self.release),
            "scenarios": [item.to_dict() for item in self.scenarios],
            "limitations": list(self.limitations),
            "errors": list(self.errors),
        }

    def to_markdown(self) -> str:
        counts = self.counts()
        lines = [
            "# P3-03 — Final Windows and Real-Data Acceptance Register",
            "",
            f"- **Readiness:** {self.status_label or READINESS_FA.get(self.status, self.status)}",
            f"- **Status code:** `{self.status}`",
            f"- **Generated:** {self.generated_at}",
            f"- **Scenarios:** verified {counts[SCENARIO_VERIFIED]}, "
            f"partially verified {counts[SCENARIO_PARTIAL]}, "
            f"unverified {counts[SCENARIO_UNVERIFIED]}, "
            f"failed {counts[SCENARIO_FAILED]}",
            "",
            "## Environment",
            "",
        ]
        for key, value in self.environment.items():
            lines.append(f"- `{key}`: {value if value not in (None, '') else 'در دسترس نیست'}")
        lines.extend(["", "## Release identity", ""])
        for key, value in self.release.items():
            lines.append(f"- `{key}`: {value if value not in (None, '') else 'در دسترس نیست'}")
        lines.extend(
            [
                "",
                "## Scenario register",
                "",
                "| # | Scenario | Status | Owner data | Executed |",
                "| --- | --- | --- | --- | --- |",
            ]
        )
        for index, item in enumerate(self.scenarios, start=1):
            lines.append(
                f"| {index} | {item.title_fa} | {SCENARIO_STATUS_EN[item.status]} | "
                f"{'yes' if item.owner_data else 'no'} | {'yes' if item.executed else 'no'} |"
            )
        for item in self.scenarios:
            lines.extend(["", f"### {item.title_fa}", ""])
            lines.append(f"- Status: **{SCENARIO_STATUS_EN[item.status]}**")
            for check in item.checks:
                detail = check.detail.replace("|", "/")
                lines.append(f"- `{check.name}` [{check.status}]: {detail}")
            for evidence in item.evidence:
                lines.append(
                    f"- evidence: `{evidence.get('name', '')}` "
                    f"sha256=`{evidence.get('sha256', '')}`"
                )
            for limitation in item.limitations:
                lines.append(f"- limitation: {limitation}")
            for error in item.errors:
                lines.append(f"- error: {error}")
        lines.extend(["", "## Register limitations", ""])
        for item in self.limitations:
            lines.append(f"- {item}")
        for item in self.errors:
            lines.append(f"- error: {item}")
        lines.append("")
        return "\n".join(lines)

    def write(self, output_dir: Path | str) -> tuple[Path, Path]:
        target = Path(output_dir)
        target.mkdir(parents=True, exist_ok=True)
        base = target / "p3_03_acceptance_register"
        json_path = base.with_suffix(".json")
        md_path = base.with_suffix(".md")
        json_path.write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8"
        )
        md_path.write_text(self.to_markdown(), encoding="utf-8")
        return json_path, md_path


# ---------------------------------------------------------------------- #
# Helpers
# ---------------------------------------------------------------------- #
def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _sanitized_file(path: Path | str) -> dict[str, Any]:
    """Name, size and digest only; never a full path or any content."""

    target = Path(path)
    record: dict[str, Any] = {"name": target.name}
    try:
        record["bytes"] = target.stat().st_size
        record["sha256"] = _sha256(target)
    except OSError:
        record["bytes"] = None
        record["sha256"] = None
    return record


def _package_version(name: str) -> str | None:
    try:
        from importlib.metadata import PackageNotFoundError, version

        try:
            return version(name)
        except PackageNotFoundError:
            return None
    except Exception:  # noqa: BLE001 - metadata is optional evidence; boundary: optional-fallback
        return None


def environment_snapshot() -> dict[str, Any]:
    return {
        "system": platform.system(),
        "platform": platform.platform(),
        "machine": platform.machine(),
        "python": sys.version.split()[0],
        "is_windows": os.name == "nt",
        "application_version": __version__,
        "release_stage": RELEASE_STAGE,
        "packages": {
            name: _package_version(name)
            for name in ("openpyxl", "python-docx", "pdfplumber", "pytesseract", "PySide6", "psutil")
        },
    }


def _git_head(repo_root: Path) -> str | None:
    try:
        completed = subprocess.run(
            ["git", "rev-parse", "HEAD"],
            cwd=str(repo_root),
            capture_output=True,
            text=True,
            timeout=15,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    value = completed.stdout.strip()
    return value if len(value) == 40 else None


def verify_release_identity(
    repo_root: Path | str | None = None,
    *,
    manifest_path: Path | str | None = None,
    head: str | None = None,
) -> dict[str, Any]:
    """Compare the installed code with the release manifest and its commit."""

    root = Path(repo_root) if repo_root is not None else Path(__file__).resolve().parents[3]
    manifest_file = Path(manifest_path) if manifest_path else root / "RELEASE_MANIFEST.json"
    current_head = head if head is not None else _git_head(root)
    record: dict[str, Any] = {
        "status": CHECK_UNVERIFIED,
        "git_head": current_head,
        "application_version": __version__,
        "release_stage": RELEASE_STAGE,
        "manifest": None,
        "manifest_version": None,
        "manifest_commit": None,
        "reason": "",
    }
    if not manifest_file.is_file():
        record["reason"] = "فایل RELEASE_MANIFEST.json در بسته نصب‌شده نیست؛ تطابق نسخه با کامیت انتشار تأیید نشد."
        return record
    try:
        manifest = json.loads(manifest_file.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        record["reason"] = f"خواندن مانیفست انتشار ممکن نشد: {type(exc).__name__}"
        return record
    manifest_version = str(manifest.get("application_version") or "")
    manifest_commit = str(manifest.get("source_commit") or "")
    record["manifest"] = _sanitized_file(manifest_file)
    record["manifest_version"] = manifest_version or None
    record["manifest_commit"] = manifest_commit or None
    problems: list[str] = []
    if len(manifest_commit) != 40:
        problems.append("source_commit در مانیفست یک SHA کامل ۴۰ نویسه‌ای نیست")
    if current_head and manifest_commit and current_head != manifest_commit:
        problems.append("کامیت فعلی با source_commit مانیفست یکسان نیست")
    if manifest_version and manifest_version != __version__:
        problems.append("نسخه برنامه با application_version مانیفست یکسان نیست")
    if problems:
        record["status"] = CHECK_FAIL
        record["reason"] = "؛ ".join(problems)
    elif not current_head:
        record["status"] = CHECK_UNVERIFIED
        record["reason"] = "کامیت فعلی Git خوانده نشد؛ تطابق فایل‌های نصب‌شده با کامیت انتشار تأییدنشده است."
    else:
        record["status"] = CHECK_PASS
        record["reason"] = "نسخه نصب‌شده با کامیت و مانیفست انتشار یکسان است."
    return record


def _status_from_checks(checks: Sequence[ScenarioCheck], *, owner_data: bool) -> str:
    if any(item.status == CHECK_FAIL for item in checks):
        return SCENARIO_FAILED
    if any(item.status in (CHECK_UNVERIFIED, CHECK_UNAVAILABLE) for item in checks):
        return SCENARIO_UNVERIFIED
    if any(item.status == CHECK_WARNING for item in checks):
        return SCENARIO_PARTIAL
    return SCENARIO_VERIFIED if owner_data else SCENARIO_PARTIAL


def _value_text(value: Any) -> str:
    if value is None:
        return "در دسترس نیست"
    if isinstance(value, bool):
        return "بله" if value else "خیر"
    return str(value)


# ---------------------------------------------------------------------- #
# Runner
# ---------------------------------------------------------------------- #
class WindowsAcceptanceRunner:
    """Evaluate the ten owner-side scenarios from real artifacts."""

    def __init__(
        self,
        settings: Settings,
        *,
        progress: Any | None = None,
    ) -> None:
        self.settings = settings
        self.progress = progress or (lambda message: LOGGER.info(message))

    # -- public ---------------------------------------------------------- #
    def run(
        self,
        *,
        inputs: Mapping[str, Sequence[Path | str]] | None = None,
        evidence: Mapping[str, Path | str] | None = None,
        owner_data: Iterable[str] = (),
        live_ai: bool = False,
        repo_root: Path | str | None = None,
        release_manifest: Path | str | None = None,
    ) -> AcceptanceRegister:
        inputs = {key: [Path(item) for item in value] for key, value in (inputs or {}).items()}
        evidence = {key: Path(value) for key, value in (evidence or {}).items()}
        owner = set(owner_data)
        unknown = (set(inputs) | set(evidence) | owner) - set(SCENARIO_KEYS)
        register = AcceptanceRegister(
            generated_at=datetime.now().isoformat(timespec="seconds"),
            environment=environment_snapshot(),
            release=verify_release_identity(
                repo_root, manifest_path=release_manifest
            ),
        )
        if unknown:
            register.errors.append(
                "سناریوی ناشناخته نادیده گرفته شد: " + "، ".join(sorted(unknown))
            )
        for definition in SCENARIOS:
            self.progress(f"P3-03: {definition.title_fa}")
            scenario = ScenarioResult(
                key=definition.key,
                title_fa=definition.title_fa,
                owner_data=definition.key in owner,
            )
            try:
                self._evaluate(
                    definition,
                    scenario,
                    inputs.get(definition.key, []),
                    evidence.get(definition.key),
                    live_ai=live_ai,
                )
            except Exception as exc:  # noqa: BLE001 - one scenario must not abort the register; boundary: data-processing
                scenario.errors.append(f"{type(exc).__name__}: {exc}")
                scenario.add("scenario_execution", CHECK_FAIL, "اجرای سناریو با خطا متوقف شد.")
                scenario.status = SCENARIO_FAILED
            register.scenarios.append(scenario)
        register.status, register.status_label = self._readiness(register)
        self._register_limitations(register)
        return register

    # -- readiness ------------------------------------------------------- #
    @staticmethod
    def _readiness(register: AcceptanceRegister) -> tuple[str, str]:
        counts = register.counts()
        if counts[SCENARIO_FAILED]:
            return READINESS_NOT_READY, READINESS_FA[READINESS_NOT_READY]
        if counts[SCENARIO_UNVERIFIED] or not register.scenarios:
            return READINESS_UNVERIFIED, READINESS_FA[READINESS_UNVERIFIED]
        if counts[SCENARIO_PARTIAL]:
            return READINESS_CONDITIONAL, READINESS_FA[READINESS_CONDITIONAL]
        if register.release.get("status") != CHECK_PASS:
            return READINESS_CONDITIONAL, READINESS_FA[READINESS_CONDITIONAL]
        return READINESS_READY, READINESS_FA[READINESS_READY]

    @staticmethod
    def _register_limitations(register: AcceptanceRegister) -> None:
        register.limitations.extend(
            [
                "شاهد خارجی (JSON) توسط مالک تولید و ارائه می‌شود؛ این رجیستر آن را بازبینی ساختاری می‌کند، نه امضای رمزنگاری‌شده.",
                "اجرای ویندوز، رندر Word، OCR، GPU و رابط دسکتاپ فقط با شاهد همان میزبان تأیید می‌شوند.",
                "فایل‌های خصوصی مالک هرگز در رجیستر کپی نمی‌شوند؛ فقط نام، اندازه و SHA-256 ثبت می‌شود.",
                "مقدار در دسترس نبودن هیچ‌گاه صفر ثبت نمی‌شود.",
            ]
        )

    # -- dispatch -------------------------------------------------------- #
    def _evaluate(
        self,
        definition: ScenarioDefinition,
        scenario: ScenarioResult,
        paths: list[Path],
        evidence_path: Path | None,
        *,
        live_ai: bool,
    ) -> None:
        if definition.key == "hardware_gpu":
            self._hardware(scenario, evidence_path)
            return
        if definition.key == "real_qwen":
            self._real_qwen(scenario, evidence_path, live_ai=live_ai)
            return
        if definition.key == "desktop_ui_rtl":
            self._desktop_ui(scenario, evidence_path)
            return
        if not paths:
            scenario.add(
                "input_available",
                CHECK_UNVERIFIED,
                "هیچ ورودی‌ای برای این سناریو ارائه نشد؛ نتیجه تأییدنشده است.",
            )
            scenario.status = SCENARIO_UNVERIFIED
            scenario.limitations.append(
                "برای تأیید، فایل واقعی مالک را با همین سناریو اجرا کنید."
            )
            return
        scenario.inputs = [_sanitized_file(path) for path in paths]
        scenario.executed = True
        before = [item["sha256"] for item in scenario.inputs]
        dispatch = {
            "accident_workbooks": self._excel_domain,
            "violation_workbooks": self._excel_domain,
            "jalali_periods": self._jalali,
            "historical_word_template": self._word_template,
            "text_pdf": self._text_pdf,
            "scanned_pdf_ocr": self._scanned_pdf,
            "mixed_format_workflow": self._mixed_format,
        }
        handler = dispatch.get(definition.key)
        if handler is None:
            scenario.add("scenario_supported", CHECK_UNVERIFIED, "این سناریو پیاده‌سازی نشده است.")
            scenario.status = SCENARIO_UNVERIFIED
            return
        handler(definition.key, scenario, paths)
        after = [_sha256(item) if item.is_file() else None for item in paths]
        unchanged = before == after
        scenario.add(
            "sources_unchanged",
            CHECK_PASS if unchanged else CHECK_FAIL,
            "هیچ فایل ورودی تغییر نکرد." if unchanged else "یک فایل ورودی تغییر کرده است.",
        )
        scenario.status = _status_from_checks(scenario.checks, owner_data=scenario.owner_data)
        if not scenario.owner_data and scenario.status == SCENARIO_PARTIAL:
            scenario.limitations.append(
                "ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی."
            )

    # -- Excel scenarios ------------------------------------------------- #
    def _analyze(self, path: Path, request: str | None = None):
        from local_office_ai.app.workflow import ExcelIntelligenceWorkflow

        return ExcelIntelligenceWorkflow(self.settings).analyze_only(
            path, request=request
        )

    def _excel_domain(self, key: str, scenario: ScenarioResult, paths: list[Path]) -> None:
        from local_office_ai.excel.domain_profiles import DOMAIN_ACCIDENT, DOMAIN_VIOLATION

        expected = DOMAIN_ACCIDENT if key == "accident_workbooks" else DOMAIN_VIOLATION
        request = (
            "مقایسه ماه‌های سال و بیشترین ماه از نظر تعداد تصادف"
            if key == "accident_workbooks"
            else "مقایسه ماه‌های سال و بیشترین ماه از نظر تعداد تخلف"
        )
        analyses = []
        for path in paths:
            try:
                analysis = self._analyze(path, request=request)
            except Exception as exc:  # noqa: BLE001 - reported per file; boundary: data-processing
                description = record_failure(
                    LOGGER,
                    FailureCategory.DATA_PROCESSING,
                    "windows_acceptance",
                    "analyze",
                    exc,
                    context={"file": path.name},
                )
                scenario.add("analysis", CHECK_FAIL, f"{path.name}: {description}")
                continue
            analyses.append((path, analysis))
            domain = getattr(analysis, "domain", None)
            detected = getattr(domain, "primary", None)
            scenario.add(
                "domain",
                CHECK_PASS if detected == expected else CHECK_FAIL,
                f"{path.name}: دامنه «{_value_text(detected)}» (انتظار «{expected}»).",
                detected,
            )
            tables = len(getattr(analysis, "tables", []) or [])
            scenario.add(
                "tables",
                CHECK_PASS if tables else CHECK_FAIL,
                f"{path.name}: {tables} جدول شناسایی شد.",
                tables,
            )
            integration = getattr(analysis, "integration", None)
            months = list(getattr(integration, "months", []) or [])
            scenario.add(
                "period_months",
                CHECK_PASS if len(months) >= 5 else CHECK_WARNING,
                f"{path.name}: {len(months)} ماه شناسایی شد.",
                len(months),
            )
            if key == "accident_workbooks":
                semantics = getattr(analysis, "accident_semantics", None)
                metrics = list(getattr(semantics, "metrics", []) or [])
                scenario.add(
                    "accident_semantics",
                    CHECK_PASS if metrics else CHECK_FAIL,
                    f"{path.name}: {len(metrics)} شاخص تصادف/فوتی/مجروح تفکیک شد.",
                    len(metrics),
                )
            gate = getattr(analysis, "quality_gate", None)
            blocked = bool(getattr(gate, "blocked", False))
            gate_status = getattr(getattr(gate, "status", None), "value", "")
            gate_check = CHECK_FAIL if blocked else (CHECK_WARNING if gate_status == "fail" else CHECK_PASS)
            scenario.add(
                "quality_gate",
                gate_check,
                f"{path.name}: دروازه {'مسدود' if blocked else 'باز'} است (وضعیت: {_value_text(gate_status)}).",
                blocked,
            )
        if not analyses:
            scenario.add("analysis", CHECK_FAIL, "هیچ فایلی تحلیل نشد.")
        elif len(analyses) != len(paths):
            scenario.add("analysis", CHECK_FAIL, "دست‌کم یک فایل تحلیل نشد.")

    def _jalali(self, key: str, scenario: ScenarioResult, paths: list[Path]) -> None:
        from local_office_ai.excel.period_alignment import parse_period

        analysis = self._analyze(paths[0], request="مقایسه ماه‌های شمسی")
        integration = getattr(analysis, "integration", None)
        periods = list(getattr(integration, "periods", []) or [])
        months = list(getattr(integration, "months", []) or [])
        scenario.add(
            "periods",
            CHECK_PASS if periods else CHECK_WARNING,
            f"{len(periods)} دوره شناسایی شد.",
            len(periods),
        )
        scenario.add(
            "months",
            CHECK_PASS if months else CHECK_WARNING,
            f"{len(months)} ماه شناسایی شد.",
            len(months),
        )
        parsed = [parse_period(item) for item in periods]
        jalali = [item for item in parsed if item is not None and item.calendar == "jalali"]
        gregorian = [item for item in parsed if item is not None and item.calendar == "gregorian"]
        scenario.add(
            "calendar",
            CHECK_PASS if jalali and not gregorian else CHECK_WARNING,
            f"{len(jalali)} دوره شمسی و {len(gregorian)} دوره میلادی.",
            {"jalali": len(jalali), "gregorian": len(gregorian)},
        )

    # -- Word ------------------------------------------------------------ #
    def _word_template(self, key: str, scenario: ScenarioResult, paths: list[Path]) -> None:
        from local_office_ai.reporting.docx_report_writer import DocxReportWriter
        from local_office_ai.reporting.specification import ReportContent

        templates = [path for path in paths if path.suffix.lower() == ".docx"]
        workbooks = [path for path in paths if path.suffix.lower() == ".xlsx"]
        if not templates or not workbooks:
            scenario.add(
                "inputs",
                CHECK_UNVERIFIED,
                "برای این سناریو یک قالب DOCX و یک فایل Excel لازم است.",
            )
            return
        analysis = self._analyze(workbooks[0], request="گزارش مدیریتی")
        content = ReportContent.from_analysis(analysis, request="گزارش مدیریتی")
        output = Path(tempfile.mkdtemp(prefix="p3_03_word_")) / "report.docx"
        result = DocxReportWriter().build(
            content, output, template_path=templates[0], strip_static_figures=True
        )
        validation = result.validation
        scenario.add(
            "docx_valid",
            CHECK_PASS if validation is not None and validation.valid else CHECK_FAIL,
            "گزارش Word بازگشایی و معتبر شد."
            if validation is not None and validation.valid
            else "گزارش Word معتبر نیست.",
        )
        rtl_sections = getattr(validation, "sections_with_rtl", 0) if validation else 0
        scenario.add(
            "rtl_sections",
            CHECK_PASS if rtl_sections else CHECK_WARNING,
            f"{rtl_sections} بخش راست‌به‌چپ.",
            rtl_sections,
        )
        unresolved = list(getattr(validation, "unresolved_placeholders", ()) or ())
        scenario.add(
            "placeholders",
            CHECK_PASS if not unresolved else CHECK_WARNING,
            f"{len(unresolved)} جایگاه حل‌نشده.",
            len(unresolved),
        )
        removed = list(result.removed_static_figures or ())
        scenario.add(
            "stale_figures",
            CHECK_PASS if removed else CHECK_WARNING,
            f"{len(removed)} رقم ثابت منسوخ حذف شد.",
            len(removed),
        )
        scenario.evidence.append(_sanitized_file(output))

    # -- PDF ------------------------------------------------------------- #
    def _read_document(self, path: Path):
        from local_office_ai.ingestion.reader import DocumentReader

        return DocumentReader(self.settings).read(path)

    def _text_pdf(self, key: str, scenario: ScenarioResult, paths: list[Path]) -> None:
        path = paths[0]
        if path.suffix.lower() != ".pdf":
            scenario.add("input", CHECK_FAIL, "ورودی این سناریو باید PDF باشد.")
            return
        document = self._read_document(path)
        characters = document.extracted_characters
        ocr_pages = int(document.metadata.get("ocr_pages", 0) or 0)
        scenario.add(
            "text_layer",
            CHECK_PASS if characters > 0 else CHECK_FAIL,
            f"{characters} نویسه از لایه متن استخراج شد.",
            characters,
        )
        scenario.add(
            "no_ocr_needed",
            CHECK_PASS if ocr_pages == 0 else CHECK_WARNING,
            f"{ocr_pages} صفحه با OCR خوانده شد؛ PDF متنی نباید OCR لازم داشته باشد.",
            ocr_pages,
        )

    def _scanned_pdf(self, key: str, scenario: ScenarioResult, paths: list[Path]) -> None:
        path = paths[0]
        if path.suffix.lower() != ".pdf":
            scenario.add("input", CHECK_FAIL, "ورودی این سناریو باید PDF باشد.")
            return
        document = self._read_document(path)
        ocr_pages = int(document.metadata.get("ocr_pages", 0) or 0)
        confidences = [
            record.get("ocr_confidence")
            for record in document.page_records
            if record.get("ocr_confidence") is not None
        ]
        unavailable = any(
            "OCR در دسترس نبود" in warning or "Tesseract" in warning
            for warning in document.warnings
        )
        scenario.add(
            "ocr_used",
            CHECK_PASS if ocr_pages else (CHECK_UNAVAILABLE if unavailable else CHECK_FAIL),
            f"{ocr_pages} صفحه با OCR خوانده شد."
            if ocr_pages
            else (
                "موتور OCR یا زبان فارسی در این میزبان در دسترس نیست؛ مقدار صفر ثبت نمی‌شود."
                if unavailable
                else "هیچ صفحه‌ای با OCR خوانده نشد."
            ),
            ocr_pages if ocr_pages or not unavailable else None,
        )
        if confidences:
            average = sum(confidences) / len(confidences)
            scenario.add(
                "ocr_confidence",
                CHECK_PASS if average > 0 else CHECK_WARNING,
                f"میانگین اطمینان OCR: {average:.4f}",
                round(average, 4),
            )
        else:
            scenario.add(
                "ocr_confidence",
                CHECK_UNAVAILABLE,
                "اطمینان OCR در دسترس نیست؛ صفر ثبت نمی‌شود.",
                None,
            )

    # -- mixed formats --------------------------------------------------- #
    def _mixed_format(self, key: str, scenario: ScenarioResult, paths: list[Path]) -> None:
        from local_office_ai.app.folder_workflow import FolderWorkflow

        folder = paths[0]
        if not folder.is_dir():
            scenario.add("input", CHECK_FAIL, "ورودی این سناریو باید یک پوشه باشد.")
            return
        output = Path(tempfile.mkdtemp(prefix="p3_03_mixed_")) / "report.xlsx"
        result = FolderWorkflow(self.settings).run(
            folder,
            request="مقایسه شاخص‌ها بین منابع",
            use_ai=False,
            output=output,
            output_format="xlsx",
            include_documents=True,
        )
        analyzed = [item for item in result.files if item.document is None and item.analysis is not None]
        documents = [item for item in result.files if item.document is not None]
        scenario.add(
            "workbooks_analyzed",
            CHECK_PASS if analyzed else CHECK_FAIL,
            f"{len(analyzed)} کارپوشه تحلیل شد.",
            len(analyzed),
        )
        scenario.add(
            "documents_read",
            CHECK_PASS if documents else CHECK_WARNING,
            f"{len(documents)} سند پشتیبان خوانده شد.",
            len(documents),
        )
        scenario.add(
            "source_unchanged",
            CHECK_PASS if getattr(result, "input_unchanged", False) else CHECK_FAIL,
            "گردش‌کار تأیید کرد که منبع تغییر نکرد."
            if getattr(result, "input_unchanged", False)
            else "گردش‌کار تغییر منبع را گزارش کرد.",
        )
        gate = getattr(result, "quality_gate", None)
        blocked = bool(getattr(gate, "blocked", False))
        gate_status = getattr(getattr(gate, "status", None), "value", "")
        scenario.add(
            "quality_gate",
            CHECK_FAIL if blocked else (CHECK_WARNING if gate_status == "fail" else CHECK_PASS),
            f"دروازه پوشه {'مسدود' if blocked else 'باز'} است (وضعیت: {_value_text(gate_status)}).",
            blocked,
        )
        if output.is_file():
            scenario.evidence.append(_sanitized_file(output))

    # -- real Qwen ------------------------------------------------------- #
    def _real_qwen(
        self, scenario: ScenarioResult, evidence_path: Path | None, *, live_ai: bool
    ) -> None:
        from local_office_ai.ai.runtime_validation import (
            STATUS_VERIFIED,
            probe_runtime,
            run_validation,
        )
        from local_office_ai.ai.ollama_client import OllamaClient

        if evidence_path is not None:
            scenario.evidence.append(_sanitized_file(evidence_path))
            try:
                payload = json.loads(evidence_path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError) as exc:
                scenario.add("evidence", CHECK_FAIL, f"شاهد P3-02 خوانده نشد: {type(exc).__name__}")
                return
            self._assess_qwen_payload(scenario, payload)
            return
        if not live_ai:
            scenario.add(
                "evidence",
                CHECK_UNVERIFIED,
                "شاهد P3-02 ارائه نشد و اجرای زنده درخواست نشده است.",
            )
            return
        try:
            probe = probe_runtime(self.settings, client=OllamaClient(self.settings))
        except Exception as exc:  # noqa: BLE001 - reported; boundary: external-service
            description = record_failure(
                LOGGER,
                FailureCategory.EXTERNAL_SERVICE,
                "windows_acceptance",
                "probe_runtime",
                exc,
            )
            scenario.add("ollama", CHECK_UNAVAILABLE, f"Ollama در دسترس نیست: {description}")
            return
        if not probe.available:
            scenario.add(
                "ollama",
                CHECK_UNAVAILABLE,
                probe.error or "سرویس Ollama یا مدل Qwen در دسترس نیست.",
            )
            return
        report = run_validation(self.settings)
        self._assess_qwen_payload(scenario, report.to_dict())

    @staticmethod
    def _assess_qwen_payload(scenario: ScenarioResult, payload: dict[str, Any]) -> None:
        status = str(payload.get("status") or "")
        scenario.add(
            "model_run",
            CHECK_PASS if status == "verified" else CHECK_FAIL,
            f"وضعیت P3-02: «{_value_text(status)}».",
            status,
        )
        scenarios = list(payload.get("scenarios") or [])
        scenario.add(
            "scenario_count",
            CHECK_PASS if len(scenarios) >= 3 else CHECK_WARNING,
            f"{len(scenarios)} سناریوی مدل ثبت شد.",
            len(scenarios),
        )
        completed = [
            item
            for item in scenarios
            if item.get("status") == "AI_ANALYSIS_COMPLETED" and item.get("grounded")
        ]
        scenario.add(
            "grounded_responses",
            CHECK_PASS if len(completed) == len(scenarios) and scenarios else CHECK_FAIL,
            f"{len(completed)} از {len(scenarios)} پاسخ کامل و منطبق بود.",
            {"grounded": len(completed), "total": len(scenarios)},
        )
        authority = [
            bool((item.get("python_authority") or {}).get("intact"))
            for item in scenarios
        ]
        scenario.add(
            "python_authority",
            CHECK_PASS if authority and all(authority) else CHECK_FAIL,
            "هیچ مقدار Python تغییر نکرد." if authority and all(authority) else "تغییر مقدار Python ثبت شد.",
            all(authority) if authority else None,
        )
        scenario.add(
            "evidence_date",
            CHECK_PASS,
            f"شاهد در {_value_text(payload.get('generated_at'))} تولید شده است؛ تازگی آن با تاریخ اجرای ویندوز سنجیده شود.",
            payload.get("generated_at"),
        )
        scenario.status = _status_from_checks(scenario.checks, owner_data=True)

    # -- desktop UI ------------------------------------------------------ #
    def _desktop_ui(self, scenario: ScenarioResult, evidence_path: Path | None) -> None:
        if evidence_path is None:
            scenario.add(
                "evidence",
                CHECK_UNVERIFIED,
                "شاهد probe رابط کاربری ارائه نشد؛ رندر ویندوز تأییدنشده است.",
            )
            return
        scenario.evidence.append(_sanitized_file(evidence_path))
        try:
            payload = json.loads(evidence_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            scenario.add("evidence", CHECK_FAIL, f"شاهد رابط کاربری خوانده نشد: {type(exc).__name__}")
            return
        available = bool(payload.get("qt_available"))
        scenario.add(
            "qt_available",
            CHECK_PASS if available else CHECK_UNAVAILABLE,
            "Qt در دسترس است." if available else "Qt در این میزبان در دسترس نیست.",
            available,
        )
        direction = str(payload.get("layout_direction") or "")
        scenario.add(
            "rtl_direction",
            CHECK_PASS if direction.lower() == "righttoleft" else CHECK_FAIL,
            f"جهت چیدمان: {_value_text(direction)}.",
            direction,
        )
        widgets = int(payload.get("widget_count") or 0)
        scenario.add(
            "widgets",
            CHECK_PASS if widgets > 0 else CHECK_FAIL,
            f"{widgets} ویجت ساخته شد.",
            widgets,
        )
        font = payload.get("font_family") or None
        scenario.add(
            "font",
            CHECK_PASS if font else CHECK_WARNING,
            f"فونت رابط: {_value_text(font)}.",
            font,
        )
        screenshot = payload.get("screenshot")
        screenshot_hash = payload.get("screenshot_sha256")
        screenshot_ok = bool(screenshot and screenshot_hash)
        scenario.add(
            "screenshot",
            CHECK_PASS if screenshot_ok else CHECK_WARNING,
            "تصویر رابط ثبت و درهم‌سازی شد." if screenshot_ok else "تصویر رابط ثبت نشد.",
        )
        stddev = payload.get("screenshot_stddev")
        if stddev is None:
            scenario.add(
                "screenshot_not_blank",
                CHECK_WARNING,
                "انحراف معیار تصویر ثبت نشده است؛ جعبه سیاه به‌صورت برنامه‌ای رد نشد.",
                None,
            )
        else:
            scenario.add(
                "screenshot_not_blank",
                CHECK_FAIL if float(stddev) < 1.0 else CHECK_PASS,
                f"انحراف معیار تصویر: {float(stddev):.2f} (تصویر یکنواخت/جعبه سیاه رد می‌شود).",
                float(stddev),
            )
        host = str(payload.get("platform") or "")
        scenario.add(
            "windows_host",
            CHECK_PASS if host.lower().startswith("win") else CHECK_WARNING,
            f"میزبان شاهد: {_value_text(host)}.",
            host,
        )
        scenario.status = _status_from_checks(scenario.checks, owner_data=True)

    # -- hardware -------------------------------------------------------- #
    def _hardware(self, scenario: ScenarioResult, evidence_path: Path | None) -> None:
        from local_office_ai.monitoring.status_report import collect_hardware_status

        if evidence_path is not None:
            scenario.evidence.append(_sanitized_file(evidence_path))
            try:
                payload = json.loads(evidence_path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError) as exc:
                scenario.add("evidence", CHECK_FAIL, f"شاهد سخت‌افزار خوانده نشد: {type(exc).__name__}")
                return
        else:
            payload = collect_hardware_status(self.settings).to_dict()
        scenario.executed = True
        hardware = payload.get("hardware") or {}
        scenario.add(
            "hardware_report",
            CHECK_PASS if hardware else CHECK_UNAVAILABLE,
            "گزارش سخت‌افزار جمع‌آوری شد." if hardware else "هیچ داده سخت‌افزاری خوانده نشد.",
        )
        cpu = hardware.get("cpu")
        scenario.add(
            "cpu",
            CHECK_PASS if cpu else CHECK_UNAVAILABLE,
            f"CPU: {_value_text(cpu)}.",
        )
        ollama = payload.get("ollama") or {}
        reachable = bool(ollama.get("reachable"))
        models = list(ollama.get("models") or [])
        scenario.add(
            "ollama",
            CHECK_PASS if reachable else CHECK_UNAVAILABLE,
            "Ollama در دسترس است." if reachable else "Ollama در دسترس نیست.",
            reachable,
        )
        gpu = payload.get("gpu") or {}
        offload = str(gpu.get("offload_status") or gpu.get("status") or "")
        vram = None
        for model in models:
            value = model.get("size_vram")
            if value is None:
                value = model.get("vram_bytes")
            if value is not None:
                vram = value
                break
        if offload == "verified" or (isinstance(vram, (int, float)) and vram > 0):
            scenario.add(
                "gpu_offload",
                CHECK_PASS,
                f"Offload با size_vram={_value_text(vram)} تأیید شد.",
                vram,
            )
        elif reachable and models:
            scenario.add(
                "gpu_offload",
                CHECK_WARNING,
                f"مدل بارگذاری شده اما Offload مشاهده نشد (size_vram={_value_text(vram)}).",
                vram,
            )
        else:
            scenario.add(
                "gpu_offload",
                CHECK_UNAVAILABLE,
                "Offload تأییدنشده است؛ نبود VRAM یا مدل به صفر تبدیل نمی‌شود.",
                vram,
            )
        scenario.add(
            "vram_not_invented",
            CHECK_PASS if vram is not None or not reachable else CHECK_WARNING,
            f"VRAM: {_value_text(vram)}؛ مقدار ناموجود صفر ثبت نمی‌شود.",
            vram,
        )
        host = str((payload.get("environment") or {}).get("platform") or "")
        scenario.add(
            "windows_host",
            CHECK_PASS if host.lower().startswith("win") else CHECK_WARNING,
            f"میزبان شاهد: {_value_text(host)}.",
            host,
        )
        scenario.status = _status_from_checks(scenario.checks, owner_data=True)
