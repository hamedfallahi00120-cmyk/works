"""One read-only status report for hardware, Ollama and GPU offload.

This is the evidence source for the Phase 07 hardware reports.  It never
installs a driver, starts a service, downloads a model or invents a reading.
Run it on the real Windows target to collect the owner-side evidence:

    python run_engine.py --hardware-status
    python run_engine.py --hardware-status --json data/processed/hardware.json
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from local_office_ai.ai.model_status import OllamaRuntimeStatus, collect_ollama_status
from local_office_ai.core.settings import Settings
from local_office_ai.monitoring.gpu_backend import GpuBackendReport, assess_gpu
from local_office_ai.monitoring.performance_report import environment_snapshot
from local_office_ai.ui.desktop.hardware import HardwareMonitor, HardwareSnapshot


@dataclass
class HardwareStatusReport:
    collected_at: str
    environment: dict[str, Any] = field(default_factory=dict)
    hardware: dict[str, Any] = field(default_factory=dict)
    ollama: dict[str, Any] = field(default_factory=dict)
    gpu: dict[str, Any] = field(default_factory=dict)
    resource_monitoring_default: bool = True
    limitations: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "collected_at": self.collected_at,
            "environment": self.environment,
            "hardware": self.hardware,
            "ollama": self.ollama,
            "gpu": self.gpu,
            "resource_monitoring_default": self.resource_monitoring_default,
            "limitations": list(self.limitations),
            "errors": list(self.errors),
        }

    def to_text(self) -> str:
        lines: list[str] = []
        lines.append("گزارش وضعیت سخت‌افزار و Ollama")
        lines.append(f"زمان جمع‌آوری: {self.collected_at}")
        lines.append("")
        lines.append("— محیط —")
        for key, value in self.environment.items():
            lines.append(f"  {key}: {value if value not in (None, '') else 'در دسترس نیست'}")
        lines.append("")
        lines.append("— سخت‌افزار —")
        hardware = self.hardware
        lines.append(f"  CPU: {hardware.get('cpu') or 'در دسترس نیست'}")
        lines.append(f"  RAM: {hardware.get('ram') or 'در دسترس نیست'}")
        cards = hardware.get("gpus") or []
        if cards:
            for card in cards:
                lines.append(
                    "  GPU: {name} | مصرف: {utilization} | دما: {temperature} | "
                    "VRAM: {used} از {total}".format(
                        name=card.get("name") or "در دسترس نیست",
                        utilization=_show(card.get("utilization"), "%"),
                        temperature=_show(card.get("temperature"), "°C"),
                        used=_show(card.get("vram_used_mb"), "MB"),
                        total=_show(card.get("vram_total_mb"), "MB"),
                    )
                )
        else:
            lines.append("  GPU: در دسترس نیست")
        lhm = hardware.get("lhm") or {}
        last_sample = lhm.get("last_sample_at")
        sample_text = (
            datetime.fromtimestamp(float(last_sample)).isoformat(timespec="seconds")
            if isinstance(last_sample, (int, float))
            else "ثبت نشده"
        )
        lines.append(
            f"  LibreHardwareMonitor: {lhm.get('state_label') or 'بررسی نشده'}"
            + (f" | {lhm.get('last_error')}" if lhm.get("last_error") else "")
        )
        lines.append(f"  آخرین نمونه LHM: {sample_text}")
        lines.append("")
        lines.append("— Ollama —")
        ollama = self.ollama
        lines.append(f"  اتصال: {'برقرار' if ollama.get('reachable') else 'قطع'}")
        if ollama.get("error"):
            lines.append(f"  خطا: {ollama.get('error')}")
        lines.append(f"  بارگذاری مدل: {ollama.get('model_loading_label') or 'نامشخص'}")
        lines.append(f"  وضعیت استنتاج: {ollama.get('inference_state_label') or 'نامشخص'}")
        lines.append(f"  بک‌اند: {ollama.get('backend') or 'نامشخص'}")
        for model in ollama.get("models") or []:
            lines.append(
                "  مدل: {name} | اندازه: {size} | VRAM: {vram} | پردازنده: {placement} | Context: {ctx}".format(
                    name=model.get("name"),
                    size=_show(model.get("size_gb"), "GB"),
                    vram=_show(model.get("vram_gb"), "GB"),
                    placement=model.get("processor_placement_label"),
                    ctx=model.get("context_length") or "در دسترس نیست",
                )
            )
        lines.append("")
        lines.append("— GPU Offload —")
        gpu = self.gpu
        lines.append(f"  وضعیت: {gpu.get('offload_label')}")
        lines.append(f"  شاهد VRAM مثبت: {'بله' if gpu.get('gpu_offload_observed') else 'خیر'}")
        lines.append(f"  CPU Offload: {_tri(gpu.get('cpu_offload_observed'))}")
        lines.append(f"  Vulkan: {gpu.get('vulkan_status')}")
        lines.append(f"  یادداشت: {gpu.get('engine_note')}")
        for note in gpu.get("notes") or []:
            lines.append(f"  - {note}")
        lines.append("")
        lines.append("— محدودیت‌ها —")
        for item in self.limitations:
            lines.append(f"  - {item}")
        if self.errors:
            lines.append("")
            lines.append("— خطاها —")
            for item in self.errors:
                lines.append(f"  - {item}")
        return "\n".join(lines)


def _show(value: Any, unit: str) -> str:
    if value is None:
        return "در دسترس نیست"
    if isinstance(value, float):
        return f"{value:.2f} {unit}".strip()
    return f"{value} {unit}".strip()


def _tri(value: Any) -> str:
    if value is True:
        return "بله"
    if value is False:
        return "خیر"
    return "نامشخص"


def collect_hardware_status(
    settings: Settings,
    *,
    model: str = "",
    include_environment: bool = True,
) -> HardwareStatusReport:
    errors: list[str] = []
    hardware_snapshot: HardwareSnapshot | None = None
    try:
        hardware_snapshot = HardwareMonitor(enable_gpu=settings.enable_gpu_monitoring).sample()
    except Exception as exc:  # noqa: BLE001 - a sensor failure is not a crash; boundary: external-service
        errors.append(f"خواندن سخت‌افزار ممکن نشد: {type(exc).__name__}: {exc}")
    runtime: OllamaRuntimeStatus = collect_ollama_status(
        settings,
        selected_model=model,
        timeout=settings.ollama_connect_timeout_seconds,
    )
    gpu: GpuBackendReport = assess_gpu(runtime=runtime, hardware=hardware_snapshot)

    limitations = [
        "پایش GPU Engine در ویندوز مجموع چند Engine است و مصرف کل کارت نیست.",
        "LibreHardwareMonitor یک ابزار اختیاری و فقط خواندنی است؛ نبود آن با «قطع» گزارش می‌شود.",
        "Ollama بک‌اند محاسباتی را اعلام نمی‌کند؛ GPU Offload فقط با size_vram مثبت تأیید می‌شود.",
        "این گزارش چیزی نصب، جایگزین یا اجرا نمی‌کند.",
    ]
    if hardware_snapshot is None:
        limitations.append("هیچ داده سخت‌افزاری در این میزبان خوانده نشد.")
    if runtime.reachable and not runtime.models:
        limitations.append("هیچ مدلی بارگذاری نشده است؛ برای سنجش VRAM ابتدا یک مدل را اجرا کنید.")

    hardware_payload: dict[str, Any] = {}
    if hardware_snapshot is not None:
        hardware_payload = {
            "cpu": _cpu_text(hardware_snapshot),
            "ram": _ram_text(hardware_snapshot),
            "gpus": [
                {
                    "name": gpu_item.name,
                    "utilization": gpu_item.utilization,
                    "temperature": gpu_item.temperature,
                    "vram_used_mb": gpu_item.vram_used_mb,
                    "vram_total_mb": gpu_item.vram_total_mb,
                    "source": gpu_item.source,
                }
                for gpu_item in hardware_snapshot.gpus
            ],
            "lhm": hardware_snapshot.lhm.to_dict(),
            "providers": dict(hardware_snapshot.providers),
            "notes": list(hardware_snapshot.notes),
        }
    return HardwareStatusReport(
        collected_at=datetime.now().isoformat(timespec="seconds"),
        environment=environment_snapshot() if include_environment else {},
        hardware=hardware_payload,
        ollama=runtime.to_dict(),
        gpu=gpu.to_dict(),
        resource_monitoring_default=bool(settings.enable_resource_monitoring),
        limitations=limitations,
        errors=errors,
    )


def _cpu_text(snapshot: HardwareSnapshot) -> str:
    cpu = snapshot.cpu
    parts = []
    if cpu.utilization is not None:
        parts.append(f"مصرف {cpu.utilization:.1f}%")
    if cpu.temperature is not None:
        parts.append(f"دما {cpu.temperature:.0f}°C")
    if cpu.logical_cores:
        parts.append(f"{cpu.logical_cores} هسته منطقی")
    return " | ".join(parts) or "در دسترس نیست"


def _ram_text(snapshot: HardwareSnapshot) -> str:
    ram = snapshot.ram
    if ram.percent is None:
        return "در دسترس نیست"
    if ram.used_bytes is not None and ram.total_bytes is not None:
        return (
            f"{ram.percent:.1f}% | {ram.used_bytes / (1024 ** 3):.2f} از "
            f"{ram.total_bytes / (1024 ** 3):.2f} GB"
        )
    return f"{ram.percent:.1f}%"


def write_status_report(report: HardwareStatusReport, path: Path | str) -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(
        json.dumps(report.to_dict(), ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return target
