"""Honest GPU backend and offload assessment.

The product runs on a Windows host with an AMD Radeon RX 580 (Polaris).  That
architecture is old enough that a GPU backend cannot be assumed: Ollama may
use ROCm, Vulkan or plain CPU depending on the installed runtime.  This module
never installs, replaces or probes drivers; it reports what is observable.

Evidence rules:
* GPU offload is *observed* only when Ollama reports ``size_vram > 0`` for a
  loaded model.
* CPU-only loading is *observed* when a model is loaded with ``size_vram == 0``.
* A card name alone is not evidence of support; without a real offload test the
  status stays ``unverified``.
"""

from __future__ import annotations

import shutil
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

from local_office_ai.ai.model_status import OllamaRuntimeStatus
from local_office_ai.monitoring.resource_monitor import IS_WINDOWS
from local_office_ai.ui.desktop.hardware import HardwareMonitor, HardwareSnapshot

OFFLOAD_VERIFIED = "verified"
OFFLOAD_NOT_OBSERVED = "not_observed"
OFFLOAD_UNVERIFIED = "unverified"

OFFLOAD_LABELS_FA = {
    OFFLOAD_VERIFIED: "تأییدشده با شاهد واقعی VRAM",
    OFFLOAD_NOT_OBSERVED: "مشاهده نشد (بارگذاری CPU)",
    OFFLOAD_UNVERIFIED: "تأییدنشده — آزمون واقعی لازم است",
}

POLARIS_TOKENS = ("rx 580", "rx580", "polaris", "ellesmere")


@dataclass
class GpuBackendReport:
    cards: list[dict[str, Any]] = field(default_factory=list)
    runtime_backend: str = "نامشخص"
    offload_status: str = OFFLOAD_UNVERIFIED
    offload_label: str = OFFLOAD_LABELS_FA[OFFLOAD_UNVERIFIED]
    gpu_offload_observed: bool = False
    cpu_offload_observed: bool | None = None
    vram_used_mb: float | None = None
    vram_total_mb: float | None = None
    engine_note: str = ""
    vulkan_status: str = "تأییدنشده"
    runtime_state: str = "نامشخص"
    observed_at: str = ""
    notes: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "cards": list(self.cards),
            "runtime_backend": self.runtime_backend,
            "offload_status": self.offload_status,
            "offload_label": self.offload_label,
            "gpu_offload_observed": self.gpu_offload_observed,
            "cpu_offload_observed": self.cpu_offload_observed,
            "vram_used_mb": self.vram_used_mb,
            "vram_total_mb": self.vram_total_mb,
            "engine_note": self.engine_note,
            "vulkan_status": self.vulkan_status,
            "runtime_state": self.runtime_state,
            "observed_at": self.observed_at,
            "notes": list(self.notes),
        }


def _card_payload(snapshot: HardwareSnapshot | None) -> list[dict[str, Any]]:
    if snapshot is None:
        return []
    cards: list[dict[str, Any]] = []
    for gpu in list(getattr(snapshot, "gpus", []) or []):
        cards.append(
            {
                "name": gpu.name,
                "utilization": gpu.utilization,
                "temperature": gpu.temperature,
                "vram_used_mb": gpu.vram_used_mb,
                "vram_total_mb": gpu.vram_total_mb,
                "source": gpu.source,
            }
        )
    return cards


def _is_polaris(cards: list[dict[str, Any]]) -> bool:
    for card in cards:
        name = str(card.get("name") or "").casefold()
        if any(token in name for token in POLARIS_TOKENS):
            return True
    return False


def assess_gpu(
    *,
    runtime: OllamaRuntimeStatus | None = None,
    hardware: HardwareSnapshot | None = None,
) -> GpuBackendReport:
    cards = _card_payload(hardware)
    report = GpuBackendReport(
        cards=cards,
        observed_at=datetime.now().isoformat(timespec="seconds"),
        engine_note=(
            "درصد GPU Engine ویندوز مجموع چند Engine است و درصد کل کارت گرافیک نیست؛ "
            "در این گزارش به‌عنوان مصرف کل کارت تفسیر نمی‌شود."
        ),
    )
    if runtime is not None:
        report.runtime_state = runtime.inference_state_label
        report.runtime_backend = runtime.backend
        report.vram_used_mb = (
            round(runtime.total_vram_bytes / (1024 ** 2), 1)
            if runtime.total_vram_bytes is not None
            else None
        )
        loaded = [model for model in runtime.models if model.size_bytes is not None]
        if loaded:
            if any(model.gpu_offload_verified for model in runtime.models):
                report.offload_status = OFFLOAD_VERIFIED
                report.gpu_offload_observed = True
            else:
                report.offload_status = OFFLOAD_NOT_OBSERVED
            observed_cpu = [
                model.cpu_offload_observed
                for model in runtime.models
                if model.cpu_offload_observed is not None
            ]
            report.cpu_offload_observed = any(observed_cpu) if observed_cpu else None
            report.notes.append(
                "تخصیص VRAM از /api/ps خوانده شد: "
                + "، ".join(
                    f"{model.name}: {model.vram_gb if model.vram_gb is not None else 'در دسترس نیست'} GB"
                    for model in runtime.models
                )
            )
        elif not runtime.reachable:
            report.notes.append(
                "سرویس Ollama در دسترس نبود؛ وضعیت GPU Offload تأییدنشده می‌ماند."
            )
        else:
            report.notes.append("هیچ مدلی در حافظه بارگذاری نشده است؛ شاهد Offload وجود ندارد.")

    if report.vram_total_mb is None:
        totals = [
            card.get("vram_total_mb")
            for card in cards
            if isinstance(card.get("vram_total_mb"), (int, float))
        ]
        if totals:
            report.vram_total_mb = float(totals[0])

    if shutil.which("vulkaninfo"):
        report.vulkan_status = "ابزار vulkaninfo موجود است؛ پشتیبانی واقعی آزمون نشده؛ وضعیت تأییدنشده است"
    elif IS_WINDOWS:
        report.vulkan_status = "ابزار Vulkan در PATH پیدا نشد؛ تأییدنشده"
    else:
        report.vulkan_status = "فقط ویندوز/درایور واقعی قابل تأیید است؛ تأییدنشده"

    if _is_polaris(cards):
        report.notes.append(
            "کارت Radeon RX 580 (Polaris) شناسایی شد. بدون آزمون واقعی Offload، "
            "پشتیبانی GPU اعلام نمی‌شود؛ اجرای پایدار CPU حفظ می‌شود."
        )
    if not cards:
        report.notes.append("کارت گرافیک از منابع محلی شناسایی نشد؛ وضعیت «در دسترس نیست» است.")
    if report.offload_status == OFFLOAD_UNVERIFIED:
        report.notes.append(
            "برای تأیید GPU Offload باید مدل واقعی بارگذاری و مقدار size_vram در /api/ps "
            "بزرگ‌تر از صفر دیده شود؛ نام کارت یا وجود درایور کافی نیست."
        )
    report.notes.append(
        "انتخاب بک‌اند جایگزین (ROCm، Vulkan یا CPU) فقط با آزمون واقعی روی همان ماشین "
        "مجاز است؛ این گزارش هیچ درایور، Runtime یا ابزاری نصب یا جایگزین نمی‌کند."
    )
    report.offload_label = OFFLOAD_LABELS_FA[report.offload_status]
    return report


def assess_local_gpu(*, runtime: OllamaRuntimeStatus | None = None) -> GpuBackendReport:
    """Sample hardware once and combine it with an optional runtime status."""
    snapshot = HardwareMonitor(enable_gpu=True).sample()
    return assess_gpu(runtime=runtime, hardware=snapshot)
