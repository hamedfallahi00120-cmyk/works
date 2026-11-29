"""Real Ollama runtime state, read from the local API.

``/api/tags`` only lists installed models.  This module reads the runtime
endpoints that describe the *loaded* model: ``/api/ps`` for size, VRAM
allocation, expiry and context length, and ``/api/show`` for model metadata.
Every value that Ollama does not report stays ``None`` and is presented as
«در دسترس نیست»; no VRAM figure or GPU placement is invented.

Ollama does not expose its compute backend.  GPU offload is therefore only
reported as *observed* when ``size_vram > 0`` for a loaded model.  CPU-only
loading is reported as observed when the model is loaded and ``size_vram`` is
zero.  Everything else is ``unverified``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

from local_office_ai.ai.ollama_client import OllamaClient
from local_office_ai.core.exceptions import AIServiceError
from local_office_ai.core.settings import Settings

UNAVAILABLE = "در دسترس نیست"

# Processor placement values.
PLACEMENT_GPU = "gpu"
PLACEMENT_PARTIAL = "partial"
PLACEMENT_CPU = "cpu"
PLACEMENT_UNKNOWN = "unknown"

# Runtime states.
STATE_INFERENCE = "inference"
STATE_LOADED_IDLE = "loaded_idle"
STATE_NOT_LOADED = "not_loaded"
STATE_OFFLINE = "offline"

PLACEMENT_LABELS_FA = {
    PLACEMENT_GPU: "کامل روی GPU",
    PLACEMENT_PARTIAL: "ترکیبی CPU و GPU",
    PLACEMENT_CPU: "فقط CPU",
    PLACEMENT_UNKNOWN: "نامشخص",
}

STATE_LABELS_FA = {
    STATE_INFERENCE: "در حال استنتاج",
    STATE_LOADED_IDLE: "بارگذاری‌شده و بی‌کار",
    STATE_NOT_LOADED: "بارگذاری نشده",
    STATE_OFFLINE: "سرویس در دسترس نیست",
}


def _float_or_none(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if result >= 0 else None


def _int_or_none(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        result = int(value)
    except (TypeError, ValueError):
        return None
    return result if result >= 0 else None


def _gb(value: float | None) -> float | None:
    return round(value / (1024 ** 3), 2) if value is not None else None


@dataclass
class RunningModel:
    """One entry of ``/api/ps`` plus the selected model's ``/api/show`` facts."""

    name: str
    model: str = ""
    size_bytes: float | None = None
    vram_bytes: float | None = None
    expires_at: str = ""
    context_length: int | None = None
    parameter_size: str = ""
    quantization: str = ""
    family: str = ""
    digest: str = ""
    details: dict[str, Any] = field(default_factory=dict)

    @property
    def size_gb(self) -> float | None:
        return _gb(self.size_bytes)

    @property
    def vram_gb(self) -> float | None:
        return _gb(self.vram_bytes)

    @property
    def vram_percent(self) -> float | None:
        if self.size_bytes is None or self.vram_bytes is None or self.size_bytes <= 0:
            return None
        return round(100.0 * self.vram_bytes / self.size_bytes, 1)

    @property
    def processor_placement(self) -> str:
        if self.size_bytes is None or self.vram_bytes is None or self.size_bytes <= 0:
            return PLACEMENT_UNKNOWN
        if self.vram_bytes <= 0:
            return PLACEMENT_CPU
        if self.vram_bytes >= self.size_bytes * 0.98:
            return PLACEMENT_GPU
        return PLACEMENT_PARTIAL

    @property
    def placement_label(self) -> str:
        return PLACEMENT_LABELS_FA[self.processor_placement]

    @property
    def gpu_offload_verified(self) -> bool:
        """Only a positive VRAM allocation is evidence of GPU offload."""

        return bool(self.vram_bytes and self.vram_bytes > 0)

    @property
    def cpu_offload_observed(self) -> bool | None:
        if self.size_bytes is None or self.vram_bytes is None:
            return None
        return self.vram_bytes < self.size_bytes

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "model": self.model,
            "size_bytes": self.size_bytes,
            "size_gb": self.size_gb,
            "vram_bytes": self.vram_bytes,
            "vram_gb": self.vram_gb,
            "vram_percent": self.vram_percent,
            "processor_placement": self.processor_placement,
            "processor_placement_label": self.placement_label,
            "gpu_offload_verified": self.gpu_offload_verified,
            "cpu_offload_observed": self.cpu_offload_observed,
            "expires_at": self.expires_at,
            "context_length": self.context_length,
            "parameter_size": self.parameter_size,
            "quantization": self.quantization,
            "family": self.family,
            "digest": self.digest,
        }


@dataclass
class OllamaRuntimeStatus:
    reachable: bool = False
    error: str = ""
    models: list[RunningModel] = field(default_factory=list)
    selected_model: str = ""
    selected_details: dict[str, Any] = field(default_factory=dict)
    selected_context_length: int | None = None
    active_requests: int = 0
    inference_state: str = STATE_OFFLINE
    backend: str = "نامشخص"
    version: str = ""
    queried_at: str = ""
    query_elapsed_seconds: float | None = None
    limitations: list[str] = field(default_factory=list)

    @property
    def loaded(self) -> bool:
        return bool(self.models)

    @property
    def loaded_model(self) -> RunningModel | None:
        if not self.models:
            return None
        if self.selected_model:
            for model in self.models:
                if model.name == self.selected_model or model.model == self.selected_model:
                    return model
        return self.models[0]

    @property
    def inference_state_label(self) -> str:
        return STATE_LABELS_FA.get(self.inference_state, "نامشخص")

    @property
    def model_loading_label(self) -> str:
        if not self.reachable:
            return "نامشخص"
        return "بارگذاری‌شده" if self.models else "بارگذاری نشده"

    @property
    def total_vram_bytes(self) -> float | None:
        values = [model.vram_bytes for model in self.models if model.vram_bytes is not None]
        return sum(values) if values else None

    @property
    def placement_summary(self) -> str:
        if not self.models:
            return "نامشخص"
        placements = {model.placement_label for model in self.models}
        return "، ".join(sorted(placements))

    def to_dict(self) -> dict[str, Any]:
        return {
            "reachable": self.reachable,
            "error": self.error,
            "models": [model.to_dict() for model in self.models],
            "selected_model": self.selected_model,
            "selected_context_length": self.selected_context_length,
            "active_requests": self.active_requests,
            "inference_state": self.inference_state,
            "inference_state_label": self.inference_state_label,
            "model_loading_label": self.model_loading_label,
            "backend": self.backend,
            "version": self.version,
            "queried_at": self.queried_at,
            "query_elapsed_seconds": self.query_elapsed_seconds,
            "loaded": self.loaded,
            "placement_summary": self.placement_summary,
            "total_vram_gb": _gb(self.total_vram_bytes),
            "limitations": list(self.limitations),
        }


def _context_length(details: dict[str, Any], runtime_entry: dict[str, Any]) -> int | None:
    for key in ("context_length", "num_ctx"):
        value = _int_or_none(runtime_entry.get(key))
        if value:
            return value
    model_info = details.get("model_info") or {}
    if isinstance(model_info, dict):
        for key, value in model_info.items():
            if str(key).endswith(".context_length"):
                parsed = _int_or_none(value)
                if parsed:
                    return parsed
    parameters = details.get("parameters")
    if isinstance(parameters, str):
        for line in parameters.splitlines():
            parts = line.split()
            if len(parts) == 2 and parts[0] == "num_ctx":
                parsed = _int_or_none(parts[1])
                if parsed:
                    return parsed
    return None


def _details_from_show(details: dict[str, Any]) -> dict[str, Any]:
    raw = details.get("details") if isinstance(details, dict) else {}
    return dict(raw) if isinstance(raw, dict) else {}


def build_running_model(
    entry: dict[str, Any],
    *,
    show_payload: dict[str, Any] | None = None,
) -> RunningModel:
    details = _details_from_show(show_payload or {})
    entry_details = entry.get("details") or {}
    if isinstance(entry_details, dict):
        details = {**details, **entry_details}
    name = str(entry.get("name") or entry.get("model") or "")
    return RunningModel(
        name=name,
        model=str(entry.get("model") or ""),
        size_bytes=_float_or_none(entry.get("size")),
        vram_bytes=_float_or_none(entry.get("size_vram")),
        expires_at=str(entry.get("expires_at") or ""),
        context_length=_context_length(show_payload or {}, entry),
        parameter_size=str(details.get("parameter_size") or ""),
        quantization=str(details.get("quantization_level") or ""),
        family=str(details.get("family") or ""),
        digest=str(entry.get("digest") or ""),
        details=details,
    )


class OllamaRuntimeMonitor:
    """Query the local Ollama runtime without changing it."""

    def __init__(self, settings: Settings, client: OllamaClient | None = None) -> None:
        self.settings = settings
        self.client = client or OllamaClient(settings)

    def query(
        self,
        *,
        selected_model: str = "",
        active_requests: int = 0,
        timeout: float = 2.0,
    ) -> OllamaRuntimeStatus:
        import time

        started = time.perf_counter()
        status = OllamaRuntimeStatus(
            selected_model=selected_model,
            active_requests=max(0, int(active_requests)),
            queried_at=datetime.now().isoformat(timespec="seconds"),
            limitations=[
                "Ollama بک‌اند محاسباتی (CUDA/ROCm/Vulkan/CPU) را از API اعلام نمی‌کند؛ "
                "پس پشتیبانی GPU فقط با شاهد واقعی تخصیص VRAM گزارش می‌شود.",
                "مقدار «در دسترس نیست» صفر نیست؛ یعنی Ollama آن را برنگرداند.",
            ],
        )
        try:
            payload = self.client.running_models(timeout=timeout)
        except AIServiceError as exc:
            status.error = str(exc)
            status.inference_state = STATE_OFFLINE
            status.query_elapsed_seconds = time.perf_counter() - started
            return status

        status.reachable = True
        entries = payload.get("models") if isinstance(payload, dict) else None
        entries = entries if isinstance(entries, list) else []
        show_payload: dict[str, Any] = {}
        target = selected_model or (str(entries[0].get("name") or "") if entries else "")
        if target:
            try:
                show_payload = self.client.show_model(target, timeout=timeout)
                status.selected_details = dict(show_payload or {})
                status.selected_context_length = _context_length(show_payload or {}, {})
            except AIServiceError as exc:
                status.limitations.append(f"خواندن جزئیات مدل {target} ممکن نشد: {exc}")
        for entry in entries:
            if not isinstance(entry, dict):
                continue
            show_for_entry = show_payload if target and str(entry.get("name") or "") == target else None
            status.models.append(build_running_model(entry, show_payload=show_for_entry))

        if status.active_requests > 0:
            status.inference_state = STATE_INFERENCE
        elif status.models:
            status.inference_state = STATE_LOADED_IDLE
        else:
            status.inference_state = STATE_NOT_LOADED

        if any(model.gpu_offload_verified for model in status.models):
            status.backend = "Ollama — تخصیص VRAM مشاهده شد (نام بک‌اند اعلام نشده)"
        elif status.models:
            status.backend = "Ollama — بدون تخصیص VRAM مشاهده‌شده (احتمال CPU)"
        else:
            status.backend = "Ollama — مدلی بارگذاری نشده است"
        status.query_elapsed_seconds = time.perf_counter() - started
        return status


def collect_ollama_status(
    settings: Settings,
    *,
    selected_model: str = "",
    active_requests: int = 0,
    timeout: float = 2.0,
) -> OllamaRuntimeStatus:
    return OllamaRuntimeMonitor(settings).query(
        selected_model=selected_model,
        active_requests=active_requests,
        timeout=timeout,
    )
