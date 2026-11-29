"""Phase 07: real Ollama runtime, honest GPU status, LHM and AI progress."""

from __future__ import annotations

import json
import socket
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import pytest

from local_office_ai.ai import analyzer as analyzer_module
from local_office_ai.ai.analyzer import AIAnalyzer
from local_office_ai.ai.model_status import (
    PLACEMENT_CPU,
    PLACEMENT_GPU,
    PLACEMENT_PARTIAL,
    STATE_INFERENCE,
    STATE_LOADED_IDLE,
    STATE_OFFLINE,
    build_running_model,
    collect_ollama_status,
)
from local_office_ai.ai.progress import (
    AIProgressPhase,
    AIProgressReporter,
    PHASE_LABELS_FA,
)
from local_office_ai.ai.telemetry import OFFLINE_RULE_BASED_ANALYSIS
from local_office_ai.core.models import AnalysisResult, WorkbookMeta
from local_office_ai.core.settings import Settings, load_settings
from local_office_ai.monitoring.gpu_backend import (
    OFFLOAD_NOT_OBSERVED,
    OFFLOAD_UNVERIFIED,
    OFFLOAD_VERIFIED,
    assess_gpu,
)
from local_office_ai.monitoring.performance_report import build_performance_report
from local_office_ai.monitoring.resource_monitor import ResourceMonitor
from local_office_ai.monitoring.status_report import collect_hardware_status
from local_office_ai.ui.desktop import hardware
from local_office_ai.ui.desktop.hardware import HardwareMonitor


def _show_payload() -> dict:
    return {
        "details": {
            "family": "qwen3",
            "parameter_size": "8.2B",
            "quantization_level": "Q4_K_M",
        },
        "model_info": {"qwen3.context_length": 40960},
        "capabilities": ["completion", "tools"],
    }


class _FakeOllama(BaseHTTPRequestHandler):
    runtime: dict = {}
    show: dict = {}

    def log_message(self, *_args):  # noqa: D102 - silence the test server
        return

    def _send(self, payload: dict, status: int = 200) -> None:
        raw = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self):  # noqa: N802
        if self.path == "/api/ps":
            self._send({"models": list(self.runtime.get("models") or [])})
        elif self.path == "/api/tags":
            self._send({"models": [{"name": "qwen3:8b", "size": 5_000_000_000, "details": {}}]})
        elif self.path == "/api/version":
            self._send({"version": "0.12.0-test"})
        else:
            self._send({"error": "not found"}, status=404)

    def do_POST(self):  # noqa: N802
        length = int(self.headers.get("Content-Length") or 0)
        if length:
            self.rfile.read(length)
        if self.path == "/api/show":
            self._send(self.show or _show_payload())
        else:
            self._send({"error": "not found"}, status=404)


@pytest.fixture()
def fake_ollama():
    runtime = {
        "models": [
            {
                "name": "qwen3:8b",
                "model": "qwen3:8b",
                "size": 5_000_000_000,
                "size_vram": 5_000_000_000,
                "digest": "abc",
                "expires_at": "2026-11-29T16:00:00Z",
                "details": {"family": "qwen3", "parameter_size": "8.2B"},
            }
        ]
    }
    _FakeOllama.runtime = runtime
    _FakeOllama.show = _show_payload()
    server = ThreadingHTTPServer(("127.0.0.1", 0), _FakeOllama)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        yield f"http://127.0.0.1:{server.server_address[1]}", runtime
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=2)


def _settings(tmp_path: Path, base_url: str) -> Settings:
    root = tmp_path / "project"
    (root / "config").mkdir(parents=True)
    settings = load_settings(project_root=root)
    settings.ollama_base_url = base_url
    settings.ollama_connect_timeout_seconds = 1.0
    settings.ollama_timeout_seconds = 2.0
    return settings


# --------------------------------------------------------------------------- #
# Ollama runtime
# --------------------------------------------------------------------------- #
def test_api_ps_and_show_give_real_vram_placement_and_context(fake_ollama, tmp_path):
    base_url, _ = fake_ollama
    settings = _settings(tmp_path, base_url)
    status = collect_ollama_status(settings, selected_model="qwen3:8b")
    assert status.reachable is True
    assert status.error == ""
    assert status.inference_state == STATE_LOADED_IDLE
    model = status.loaded_model
    assert model is not None
    assert model.name == "qwen3:8b"
    assert model.vram_bytes == 5_000_000_000
    assert model.processor_placement == PLACEMENT_GPU
    assert model.gpu_offload_verified is True
    assert model.cpu_offload_observed is False
    assert model.context_length == 40960
    assert status.selected_context_length == 40960
    assert model.parameter_size == "8.2B"
    assert status.model_loading_label == "بارگذاری‌شده"
    assert "VRAM" in status.backend
    payload = status.to_dict()
    assert payload["model_loading_label"] == "بارگذاری‌شده"
    json.dumps(payload, ensure_ascii=False)


def test_runtime_state_reports_inference_and_cpu_only(fake_ollama, tmp_path):
    base_url, runtime = fake_ollama
    settings = _settings(tmp_path, base_url)
    runtime["models"][0]["size_vram"] = 0
    status = collect_ollama_status(settings, active_requests=1)
    assert status.inference_state == STATE_INFERENCE
    model = status.loaded_model
    assert model.processor_placement == PLACEMENT_CPU
    assert model.gpu_offload_verified is False
    assert model.cpu_offload_observed is True


def test_partial_offload_is_not_labelled_full_gpu():
    model = build_running_model({"name": "m", "size": 1000, "size_vram": 400}, show_payload={})
    assert model.processor_placement == PLACEMENT_PARTIAL
    assert model.vram_percent == 40.0
    assert model.gpu_offload_verified is True


def test_ollama_disconnect_then_reconnect(tmp_path):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
        probe.bind(("127.0.0.1", 0))
        port = probe.getsockname()[1]
    settings = _settings(tmp_path, f"http://127.0.0.1:{port}")
    offline = collect_ollama_status(settings)
    assert offline.reachable is False
    assert offline.loaded_model is None
    assert offline.model_loading_label == "نامشخص"

    _FakeOllama.runtime = {
        "models": [
            {
                "name": "qwen3:8b",
                "model": "qwen3:8b",
                "size": 5_000_000_000,
                "size_vram": 5_000_000_000,
                "details": {"family": "qwen3", "parameter_size": "8.2B"},
            }
        ]
    }
    _FakeOllama.show = _show_payload()
    server = ThreadingHTTPServer(("127.0.0.1", port), _FakeOllama)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        online = collect_ollama_status(settings)
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=2)
    assert online.reachable is True
    assert online.loaded_model is not None
    assert online.model_loading_label == "بارگذاری‌شده"


def test_unreachable_ollama_is_offline_and_never_fakes_vram(tmp_path):
    settings = _settings(tmp_path, "http://127.0.0.1:9")
    status = collect_ollama_status(settings, timeout=0.3)
    assert status.reachable is False
    assert status.inference_state == STATE_OFFLINE
    assert status.models == []
    assert status.error


# --------------------------------------------------------------------------- #
# GPU assessment
# --------------------------------------------------------------------------- #
class _Snapshot:
    def __init__(self, gpus):
        self.gpus = gpus


class _Gpu:
    def __init__(self, name):
        self.name = name
        self.utilization = None
        self.temperature = None
        self.vram_used_mb = None
        self.vram_total_mb = 8192.0
        self.source = "test"


def test_gpu_offload_is_verified_only_with_positive_vram(fake_ollama, tmp_path):
    base_url, _ = fake_ollama
    settings = _settings(tmp_path, base_url)
    runtime = collect_ollama_status(settings)
    report = assess_gpu(runtime=runtime, hardware=_Snapshot([_Gpu("Radeon RX 580 Series")]))
    assert report.offload_status == OFFLOAD_VERIFIED
    assert report.gpu_offload_observed is True
    assert report.cpu_offload_observed is False


def test_rx580_without_real_test_is_unverified_not_supported():
    report = assess_gpu(runtime=None, hardware=_Snapshot([_Gpu("Radeon RX 580 Series")]))
    assert report.offload_status == OFFLOAD_UNVERIFIED
    assert report.gpu_offload_observed is False
    assert any("RX 580" in note for note in report.notes)
    assert "تأییدنشده" in report.vulkan_status


def test_loaded_cpu_model_is_not_observed_gpu_offload(fake_ollama, tmp_path):
    base_url, runtime = fake_ollama
    settings = _settings(tmp_path, base_url)
    runtime["models"][0]["size_vram"] = 0
    status = collect_ollama_status(settings)
    report = assess_gpu(runtime=status, hardware=None)
    assert report.offload_status == OFFLOAD_NOT_OBSERVED
    assert report.gpu_offload_observed is False


# --------------------------------------------------------------------------- #
# LibreHardwareMonitor bridge status
# --------------------------------------------------------------------------- #
def _lhm_rows():
    return [
        {"Name": "CPU Package", "SensorType": "Temperature", "RawValue": 38.0, "Path": ("CPU",), "PathText": "CPU"},
        {"Name": "GPU Core", "SensorType": "Load", "RawValue": 12.0, "Path": ("Radeon RX 580 Series",), "PathText": "Radeon RX 580 Series"},
    ]


def test_lhm_connection_records_last_sample_and_sensor_count(monkeypatch):
    monkeypatch.setattr(hardware, "IS_WINDOWS", True)
    monitor = HardwareMonitor(enable_gpu=True)
    monkeypatch.setattr(monitor, "_query_lhm_rest", lambda _url, error_holder=None: _lhm_rows())
    snapshot = monitor.sample()
    assert snapshot.lhm.available is True
    assert snapshot.lhm.sensor_count == len(_lhm_rows())
    assert snapshot.lhm.last_sample_at is not None
    assert snapshot.lhm.state_label == "متصل"
    assert snapshot.lhm.last_error == ""


def test_lhm_outage_is_reported_and_never_invented(monkeypatch):
    monkeypatch.setattr(hardware, "IS_WINDOWS", True)

    def failing(_url, error_holder=None):
        if error_holder is not None:
            error_holder.append("اتصال به سرویس محلی LibreHardwareMonitor برقرار نشد")
        return []

    monitor = HardwareMonitor(enable_gpu=True)
    monkeypatch.setattr(monitor, "_query_lhm_rest", failing)
    snapshot = monitor.sample()
    assert snapshot.lhm.available is False
    assert snapshot.lhm.state_label == "قطع"
    assert "LibreHardwareMonitor" in snapshot.lhm.last_error
    assert any("LibreHardwareMonitor" in note for note in snapshot.notes)


def test_lhm_rejects_non_loopback_and_records_reason():
    reasons: list[str] = []
    assert HardwareMonitor._query_lhm_rest("http://192.168.1.10:8085/data.json", error_holder=reasons) == []
    assert reasons and "localhost" in reasons[0]


# --------------------------------------------------------------------------- #
# Resource monitoring defaults
# --------------------------------------------------------------------------- #
def test_resource_monitoring_is_enabled_by_default(tmp_path):
    settings = load_settings(project_root=tmp_path)
    assert settings.enable_resource_monitoring is True
    config = json.loads((Path(__file__).resolve().parents[1] / "config" / "settings.json").read_text(encoding="utf-8"))
    assert config.get("enable_resource_monitoring") is True


def test_performance_report_can_skip_expensive_environment_probe(settings):
    monitor = ResourceMonitor(settings)
    report = build_performance_report(
        monitor,
        settings,
        started_at=__import__("datetime").datetime(2026, 1, 1),
        finished_at=__import__("datetime").datetime(2026, 1, 1, 0, 0, 5),
        total_seconds=5.0,
        timings={},
        include_environment=False,
    )
    assert report.environment == {}


# --------------------------------------------------------------------------- #
# AI progress and status
# --------------------------------------------------------------------------- #
def test_ai_progress_reports_states_without_reasoning_content():
    messages: list[str] = []
    reporter = AIProgressReporter(messages.append)
    with reporter.stage(AIProgressPhase.PROCESSING, "زمینه آماده شد"):
        pass
    reporter.mark_done(AIProgressPhase.RECEIVING_RESPONSE)
    reporter.finish("AI_ANALYSIS_COMPLETED")
    joined = "\n".join(messages)
    assert PHASE_LABELS_FA[AIProgressPhase.PROCESSING] in joined
    assert PHASE_LABELS_FA[AIProgressPhase.RECEIVING_RESPONSE] in joined
    assert "تکمیل شد" in joined
    assert "زنجیره استدلال" not in joined


def test_analyzer_offline_still_reports_progress(monkeypatch, settings):
    monkeypatch.setattr(analyzer_module, "build_facts", lambda _analysis, _settings: ({}, {}))
    analysis = AnalysisResult(meta=WorkbookMeta(path="x.xlsx", sha256="", size_bytes=0))
    messages: list[str] = []
    outcome = AIAnalyzer(settings).analyze(analysis, use_ai=False, progress=messages.append)
    assert outcome.status == OFFLINE_RULE_BASED_ANALYSIS
    joined = "\n".join(messages)
    assert "شروع مرحله:" in joined
    assert "وضعیت هوش مصنوعی" in joined


# --------------------------------------------------------------------------- #
# Status report and Word preview
# --------------------------------------------------------------------------- #
def test_hardware_status_report_is_honest_on_this_host(tmp_path):
    settings = _settings(tmp_path, "http://127.0.0.1:9")
    report = collect_hardware_status(settings, include_environment=False)
    payload = report.to_dict()
    assert payload["ollama"]["reachable"] is False
    assert payload["gpu"]["offload_status"] == OFFLOAD_UNVERIFIED
    assert payload["resource_monitoring_default"] is True
    text = report.to_text()
    assert "GPU Offload" in text
    assert "در دسترس نیست" in text or "قطع" in text
    assert "بارگذاری مدل" in text
    assert "آخرین نمونه LHM" in text


def test_ai_result_card_does_not_call_offline_fallback_a_model_answer():
    try:
        from PySide6.QtWidgets import QApplication, QVBoxLayout, QWidget
    except (ImportError, OSError) as exc:  # pragma: no cover - host without Qt libraries
        pytest.skip(f"PySide6 is not usable here: {exc}")
    from local_office_ai.ui.desktop.components import Badge
    from local_office_ai.ui.desktop.results import ResultsView

    application = QApplication.instance() or QApplication([])
    container = QWidget()
    layout = QVBoxLayout(container)
    ai = {
        "mode": "offline",
        "status": "AI_ANALYSIS_FAILED",
        "response": {"summary": "پاسخ قاعده‌محور Python", "is_grounded": True},
        "metadata": {"ai_status": "AI_ANALYSIS_FAILED"},
        "telemetry": [{"total_duration_seconds": 1.25, "thinking_mode": "disabled"}],
    }
    ResultsView._add_ai_execution(
        layout,
        AnalysisResult(meta=WorkbookMeta(path="x.xlsx", sha256="", size_bytes=0)),
        ai,
    )
    badges = {badge.text() for badge in container.findChildren(Badge)}
    assert "Qwen فراخوانی شد" in badges
    assert "پاسخ نهایی دریافت نشد" in badges
    assert "پاسخ مدل برای اعتبارسنجی نرسید" in badges
    assert "پاسخ نهایی دریافت شد" not in badges
    application.processEvents()


def test_docx_report_preview_reads_headings_and_tables(tmp_path):
    from docx import Document

    try:
        from local_office_ai.ui.desktop.preview import read_docx_preview
    except (ImportError, OSError) as exc:  # pragma: no cover - host without Qt libraries
        pytest.skip(f"PySide6 is not usable here: {exc}")

    path = tmp_path / "report.docx"
    document = Document()
    document.add_heading("خلاصه مدیریتی", level=1)
    document.add_paragraph("این متن آزمایشی است.")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "شاخص"
    table.cell(0, 1).text = "مقدار"
    table.cell(1, 0).text = "تعداد"
    table.cell(1, 1).text = "12"
    document.save(path)
    sections = read_docx_preview(path)
    assert sections
    names = " ".join(section.name for section in sections)
    assert "خلاصه مدیریتی" in names
    assert any("جدول" in section.name for section in sections)
    table_section = next(section for section in sections if "جدول" in section.name)
    assert table_section.rows[1][0] == "تعداد"
