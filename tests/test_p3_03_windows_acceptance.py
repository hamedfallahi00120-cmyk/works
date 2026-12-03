"""P3-03: final Windows and real-data acceptance register.

All workbooks, DOCX files and PDFs are real files created in the test.  No
owner data is used and no scenario is allowed to become ``verified`` without
the owner-data flag.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook
from PIL import Image, ImageDraw
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

from local_office_ai.quality.windows_acceptance import (
    READINESS_CONDITIONAL,
    READINESS_NOT_READY,
    READINESS_READY,
    READINESS_UNVERIFIED,
    SCENARIO_FAILED,
    SCENARIO_KEYS,
    SCENARIO_PARTIAL,
    SCENARIO_UNVERIFIED,
    SCENARIO_VERIFIED,
    SCENARIOS,
    AcceptanceRegister,
    ScenarioResult,
    WindowsAcceptanceRunner,
    verify_release_identity,
)


def _workbook(path: Path, title: str, headers: list[str], rows: list[list]) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    return path


def _accident_workbook(path: Path) -> Path:
    return _workbook(
        path,
        "تصادفات 1403",
        ["ماه", "تعداد تصادف", "تعداد فوتی", "تعداد مجروح"],
        [
            ["فروردین", 10, 1, 5],
            ["اردیبهشت", 12, 2, 6],
            ["خرداد", 9, 1, 4],
            ["تیر", 14, 3, 8],
            ["مرداد", 11, 2, 7],
        ],
    )


def _violation_workbook(path: Path) -> Path:
    return _workbook(
        path,
        "تخلفات 1403",
        ["ماه", "تعداد تخلف", "مبلغ جریمه"],
        [
            ["فروردین", 40, 1200000],
            ["اردیبهشت", 55, 1600000],
            ["خرداد", 38, 1100000],
            ["تیر", 61, 1800000],
            ["مرداد", 49, 1400000],
        ],
    )


def _text_pdf(path: Path) -> Path:
    pdf = canvas.Canvas(str(path), pagesize=A4)
    pdf.drawString(72, 720, "Accident report 1403 monthly totals")
    pdf.drawString(72, 700, "Total accidents 120")
    pdf.showPage()
    pdf.save()
    return path


def _scanned_pdf(path: Path, image_path: Path) -> Path:
    image = Image.new("RGB", (1200, 600), "white")
    draw = ImageDraw.Draw(image)
    draw.text((60, 250), "Scanned report accident 1403 total 120", fill="black")
    image.save(image_path)
    pdf = canvas.Canvas(str(path), pagesize=A4)
    pdf.drawImage(str(image_path), 72, 400, width=450, height=225)
    pdf.showPage()
    pdf.save()
    return path


def _template(path: Path) -> Path:
    document = Document()
    document.add_heading("گزارش سال 1401", 0)
    document.add_paragraph("متن ثابت 9999")
    document.add_paragraph("{{content}}")
    document.save(path)
    return path


def _hardware_evidence(path: Path, *, reachable: bool = False, size_vram=None, offload="unverified", platform="Linux"):
    payload = {
        "collected_at": "2026-12-02T00:00:00",
        "environment": {"platform": platform},
        "hardware": {"cpu": "Test CPU", "ram": "16 GB"},
        "ollama": {
            "reachable": reachable,
            "models": ([{"name": "qwen3.5:9b", "vram_bytes": size_vram}] if reachable else []),
        },
        "gpu": {"offload_status": offload},
        "limitations": [],
        "errors": [],
    }
    path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    return path


def _qwen_evidence(path: Path, status: str = "verified", *, platform: str = "Windows-11") -> Path:
    scenarios = [
        {
            "key": f"scenario_{index}",
            "status": "AI_ANALYSIS_COMPLETED",
            "grounded": True,
            "python_authority": {"intact": True},
            "model": "qwen3.5:9b",
            "measured_output_tokens": True,
            "error": None,
        }
        for index in range(3)
    ]
    payload = {
        "schema_version": "p3-02/1",
        "generated_at": "2026-12-02T00:00:00",
        "status": status,
        "environment": {"platform": platform},
        "ollama": {
            "selected_model": "qwen3.5:9b",
            "identity_verified": True,
            "model_identity": {"family": "qwen35", "quantization_level": "Q4_K_M"},
        },
        "scenarios": scenarios,
        "limitations": [],
    }
    path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    return path


def _ui_evidence(path: Path, *, platform: str, direction: str = "RightToLeft") -> Path:
    payload = {
        "qt_available": True,
        "platform": platform,
        "layout_direction": direction,
        "widget_count": 42,
        "font_family": "Vazirmatn",
        "screenshot": "ui.png",
        "screenshot_sha256": "0" * 64,
        "screenshot_stddev": 25.0,
    }
    path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    return path


def _release_fixture(root: Path, head: str, *, include_listing: bool = True) -> Path:
    import hashlib

    from local_office_ai.core.version import __version__

    (root / "a.txt").write_bytes(b"alpha")
    digest = hashlib.sha256(b"alpha").hexdigest()
    listing = f"{digest}  a.txt\n".encode("utf-8")
    content_digest = ""
    if include_listing:
        (root / "RELEASE_FILES.sha256").write_bytes(listing)
        content_digest = hashlib.sha256(listing).hexdigest()
    manifest = root / "RELEASE_MANIFEST.json"
    manifest.write_text(
        json.dumps(
            {
                "application_version": __version__,
                "source_commit": head,
                "sha256": {"algorithm": "sha256", "value": content_digest},
            }
        ),
        encoding="utf-8",
    )
    return manifest


def _run(settings, tmp_path: Path, **kwargs) -> AcceptanceRegister:
    evidence = kwargs.pop("evidence", {})
    evidence.setdefault("hardware_gpu", _hardware_evidence(tmp_path / "hardware.json"))
    return WindowsAcceptanceRunner(settings).run(evidence=evidence, **kwargs)


def test_catalogue_contains_the_ten_required_scenarios():
    assert len(SCENARIOS) == 10
    assert len(SCENARIO_KEYS) == 10
    assert "accident_workbooks" in SCENARIO_KEYS
    assert "scanned_pdf_ocr" in SCENARIO_KEYS
    assert "desktop_ui_rtl" in SCENARIO_KEYS
    assert "hardware_gpu" in SCENARIO_KEYS


def test_register_without_evidence_is_unverified_not_success(settings, tmp_path):
    register = _run(settings, tmp_path)
    assert register.status == READINESS_UNVERIFIED
    assert register.exit_code == 5
    assert register.scenario("accident_workbooks").status == SCENARIO_UNVERIFIED
    assert register.scenario("real_qwen").status == SCENARIO_UNVERIFIED
    assert register.scenario("desktop_ui_rtl").status == SCENARIO_UNVERIFIED


def test_accident_workbook_is_partially_verified_without_owner_flag(settings, tmp_path):
    source = _accident_workbook(tmp_path / "accidents.xlsx")
    register = _run(settings, tmp_path, inputs={"accident_workbooks": [source]})
    scenario = register.scenario("accident_workbooks")
    assert scenario.status == SCENARIO_PARTIAL
    assert scenario.check("domain").status == "pass"
    assert scenario.check("tables").status == "pass"
    assert scenario.check("period_months").status == "pass"
    assert scenario.check("accident_semantics").status == "pass"
    assert scenario.check("sources_unchanged").status == "pass"


def test_owner_flagged_accident_workbook_can_be_verified(settings, tmp_path):
    source = _accident_workbook(tmp_path / "accidents.xlsx")
    register = _run(
        settings,
        tmp_path,
        inputs={"accident_workbooks": [source]},
        owner_data=["accident_workbooks"],
    )
    scenario = register.scenario("accident_workbooks")
    assert scenario.owner_data is True
    assert scenario.status == SCENARIO_VERIFIED


def test_violation_workbook_detects_violation_domain(settings, tmp_path):
    source = _violation_workbook(tmp_path / "violations.xlsx")
    register = _run(settings, tmp_path, inputs={"violation_workbooks": [source]})
    scenario = register.scenario("violation_workbooks")
    assert scenario.check("domain").status == "pass"
    assert scenario.check("domain").value == "violation"
    assert scenario.status in (SCENARIO_PARTIAL, SCENARIO_VERIFIED)


def test_synthetic_input_never_becomes_verified(settings, tmp_path):
    source = _accident_workbook(tmp_path / "accidents.xlsx")
    register = _run(settings, tmp_path, inputs={"accident_workbooks": [source]})
    scenario = register.scenario("accident_workbooks")
    assert scenario.status != SCENARIO_VERIFIED
    assert any("پذیرش فایل واقعی" in item for item in scenario.limitations)


def test_word_template_output_is_valid_and_template_is_untouched(settings, tmp_path):
    source = _accident_workbook(tmp_path / "accidents.xlsx")
    template = _template(tmp_path / "template.docx")
    before = template.read_bytes()
    register = _run(
        settings,
        tmp_path,
        inputs={"historical_word_template": [template, source]},
    )
    scenario = register.scenario("historical_word_template")
    assert scenario.check("docx_valid").status == "pass"
    assert scenario.check("rtl_sections").status == "pass"
    assert scenario.check("placeholders").status == "pass"
    assert template.read_bytes() == before
    assert scenario.status == SCENARIO_PARTIAL


def test_text_pdf_uses_text_layer_without_ocr(settings, tmp_path):
    pdf = _text_pdf(tmp_path / "text.pdf")
    register = _run(settings, tmp_path, inputs={"text_pdf": [pdf]})
    scenario = register.scenario("text_pdf")
    assert scenario.check("text_layer").status == "pass"
    assert scenario.check("no_ocr_needed").status == "pass"
    assert scenario.status == SCENARIO_PARTIAL


def test_scanned_pdf_without_ocr_engine_is_unverified_and_not_zero(settings, tmp_path):
    pdf = _scanned_pdf(tmp_path / "scan.pdf", tmp_path / "scan.png")
    register = _run(settings, tmp_path, inputs={"scanned_pdf_ocr": [pdf]})
    scenario = register.scenario("scanned_pdf_ocr")
    check = scenario.check("ocr_used")
    if check.status == "pass":
        pytest.skip("OCR engine is available in this environment")
    assert check.status == "unavailable"
    assert check.value is None
    assert scenario.check("ocr_confidence").value is None
    assert scenario.status == SCENARIO_UNVERIFIED


def test_mixed_format_folder_reads_documents_and_keeps_sources(settings, tmp_path):
    folder = tmp_path / "mixed"
    folder.mkdir()
    source = _accident_workbook(folder / "accidents.xlsx")
    template = _template(folder / "old.docx")
    pdf = _text_pdf(folder / "text.pdf")
    before = {path.name: path.read_bytes() for path in (source, template, pdf)}
    register = _run(settings, tmp_path, inputs={"mixed_format_workflow": [folder]})
    scenario = register.scenario("mixed_format_workflow")
    assert scenario.check("workbooks_analyzed").status == "pass"
    assert scenario.check("documents_read").status == "pass"
    assert scenario.check("source_unchanged").status == "pass"
    assert scenario.check("sources_unchanged").status == "pass"
    assert scenario.inputs[0]["kind"] == "directory"
    assert scenario.inputs[0]["file_count"] == 3
    assert scenario.inputs[0]["sha256"]
    assert {path.name: path.read_bytes() for path in (source, template, pdf)} == before


def test_jalali_periods_are_detected(settings, tmp_path):
    source = _accident_workbook(tmp_path / "accidents.xlsx")
    register = _run(settings, tmp_path, inputs={"jalali_periods": [source]})
    scenario = register.scenario("jalali_periods")
    assert scenario.check("periods").status == "pass"
    assert scenario.check("months").status == "pass"
    assert scenario.check("calendar").status == "pass"
    assert scenario.check("calendar").value["jalali"] >= 1
    assert scenario.check("calendar").value["gregorian"] == 0


def test_real_qwen_verified_evidence_is_accepted(settings, tmp_path):
    evidence = _qwen_evidence(tmp_path / "qwen.json")
    register = _run(settings, tmp_path, evidence={"real_qwen": evidence})
    scenario = register.scenario("real_qwen")
    assert scenario.check("model_run").status == "pass"
    assert scenario.check("grounded_responses").status == "pass"
    assert scenario.check("python_authority").status == "pass"
    assert scenario.check("measured_tokens").status == "pass"
    assert scenario.check("model_identity").status == "pass"
    assert scenario.check("evidence_host").status == "pass"
    assert scenario.status == SCENARIO_VERIFIED


def test_real_qwen_linux_evidence_is_partial_not_windows_verified(settings, tmp_path):
    evidence = _qwen_evidence(tmp_path / "qwen_linux.json", platform="Linux-6.8")
    register = _run(settings, tmp_path, evidence={"real_qwen": evidence})
    scenario = register.scenario("real_qwen")
    assert scenario.check("evidence_host").status == "warning"
    assert scenario.status == SCENARIO_PARTIAL


def test_real_qwen_missing_date_is_partial_and_unavailable_error_is_not_counted(settings, tmp_path):
    evidence = _qwen_evidence(tmp_path / "qwen.json")
    payload = json.loads(evidence.read_text(encoding="utf-8"))
    payload.pop("generated_at", None)
    for item in payload["scenarios"]:
        item["error"] = "Unavailable"
    evidence.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    register = _run(settings, tmp_path, evidence={"real_qwen": evidence})
    scenario = register.scenario("real_qwen")
    assert scenario.check("evidence_date").status == "warning"
    assert scenario.error_count == 0
    assert scenario.status == SCENARIO_PARTIAL


def test_real_qwen_invalid_evidence_is_failed(settings, tmp_path):
    evidence = _qwen_evidence(tmp_path / "qwen.json", status="partial")
    register = _run(settings, tmp_path, evidence={"real_qwen": evidence})
    scenario = register.scenario("real_qwen")
    assert scenario.status == SCENARIO_FAILED
    assert register.status == READINESS_NOT_READY


def test_desktop_ui_windows_evidence_is_verified_and_offscreen_is_partial(settings, tmp_path):
    windows = _ui_evidence(tmp_path / "ui_win.json", platform="Windows-11")
    register = _run(settings, tmp_path, evidence={"desktop_ui_rtl": windows})
    assert register.scenario("desktop_ui_rtl").status == SCENARIO_VERIFIED

    offscreen = _ui_evidence(tmp_path / "ui_linux.json", platform="Linux")
    register = _run(settings, tmp_path, evidence={"desktop_ui_rtl": offscreen})
    scenario = register.scenario("desktop_ui_rtl")
    assert scenario.status == SCENARIO_PARTIAL
    assert scenario.check("windows_host").status == "warning"


def test_desktop_ui_black_screenshot_is_rejected(settings, tmp_path):
    evidence = _ui_evidence(tmp_path / "ui_black.json", platform="Windows-11")
    payload = json.loads(evidence.read_text(encoding="utf-8"))
    payload["screenshot_stddev"] = 0.0
    evidence.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    register = _run(settings, tmp_path, evidence={"desktop_ui_rtl": evidence})
    scenario = register.scenario("desktop_ui_rtl")
    assert scenario.check("screenshot_not_blank").status == "fail"
    assert scenario.status == SCENARIO_FAILED


def test_hardware_offload_is_verified_only_with_positive_vram(settings, tmp_path):
    offload = _hardware_evidence(
        tmp_path / "hw.json", reachable=True, size_vram=8192, offload="verified", platform="Windows-11"
    )
    register = _run(settings, tmp_path, evidence={"hardware_gpu": offload})
    scenario = register.scenario("hardware_gpu")
    assert scenario.check("gpu_offload").status == "pass"
    assert scenario.check("gpu_offload").value == 8192
    assert scenario.status == SCENARIO_VERIFIED


def test_hardware_cpu_only_is_partial_and_unavailable_is_not_zero(settings, tmp_path):
    cpu_only = _hardware_evidence(
        tmp_path / "cpu.json", reachable=True, size_vram=0, offload="not_observed", platform="Windows-11"
    )
    register = _run(settings, tmp_path, evidence={"hardware_gpu": cpu_only})
    scenario = register.scenario("hardware_gpu")
    assert scenario.check("gpu_offload").status == "warning"
    assert scenario.status == SCENARIO_PARTIAL

    unavailable = _hardware_evidence(tmp_path / "none.json", reachable=False, size_vram=None)
    register = _run(settings, tmp_path, evidence={"hardware_gpu": unavailable})
    scenario = register.scenario("hardware_gpu")
    assert scenario.check("gpu_offload").status == "unavailable"
    assert scenario.check("gpu_offload").value is None
    assert scenario.check("vram_not_invented").value is None


def test_release_identity_requires_a_matching_manifest(tmp_path):
    head = "a" * 40
    manifest = _release_fixture(tmp_path, head)
    record = verify_release_identity(tmp_path, manifest_path=manifest, head=head)
    assert record["status"] == "pass"
    assert record["files"]["status"] == "pass"
    assert record["files"]["checked"] == 1

    record = verify_release_identity(tmp_path, manifest_path=manifest, head="b" * 40)
    assert record["status"] == "fail"
    assert "کامیت" in record["reason"]

    missing = verify_release_identity(tmp_path, manifest_path=tmp_path / "missing.json", head=head)
    assert missing["status"] == "unverified"

    no_git = verify_release_identity(tmp_path, manifest_path=manifest, head="")
    assert no_git["status"] == "unverified"


def test_release_identity_hashes_listing_bytes_with_crlf(tmp_path):
    import hashlib

    from local_office_ai.core.version import __version__

    head = "a" * 40
    (tmp_path / "a.txt").write_bytes(b"alpha")
    digest = hashlib.sha256(b"alpha").hexdigest()
    listing = f"{digest}  a.txt\r\n".encode("utf-8")
    (tmp_path / "RELEASE_FILES.sha256").write_bytes(listing)
    manifest = tmp_path / "RELEASE_MANIFEST.json"
    manifest.write_text(
        json.dumps(
            {
                "application_version": __version__,
                "source_commit": head,
                "sha256": {"value": hashlib.sha256(listing).hexdigest()},
            }
        ),
        encoding="utf-8",
    )
    record = verify_release_identity(tmp_path, manifest_path=manifest, head=head)
    assert record["status"] == "pass"
    assert record["files"]["status"] == "pass"


def test_release_identity_rejects_a_tampered_installed_file(tmp_path):
    head = "a" * 40
    manifest = _release_fixture(tmp_path, head)
    (tmp_path / "a.txt").write_bytes(b"tampered")
    record = verify_release_identity(tmp_path, manifest_path=manifest, head=head)
    assert record["status"] == "fail"
    assert record["files"]["status"] == "fail"
    assert record["files"]["mismatched"] == ["a.txt"]


def test_release_identity_without_a_listing_is_unverified(tmp_path):
    head = "a" * 40
    manifest = _release_fixture(tmp_path, head, include_listing=False)
    record = verify_release_identity(tmp_path, manifest_path=manifest, head=head)
    assert record["status"] == "unverified"
    assert record["files"]["status"] == "unverified"


def test_readiness_requires_every_scenario_and_a_verified_release():
    register = AcceptanceRegister(
        scenarios=[ScenarioResult(key=key, title_fa=key, status=SCENARIO_VERIFIED) for key in SCENARIO_KEYS],
        release={"status": "pass"},
    )
    assert WindowsAcceptanceRunner._readiness(register)[0] == READINESS_READY

    register.release = {"status": "unverified"}
    assert WindowsAcceptanceRunner._readiness(register)[0] == READINESS_CONDITIONAL

    register.release = {"status": "pass"}
    register.scenarios[0].status = SCENARIO_UNVERIFIED
    assert WindowsAcceptanceRunner._readiness(register)[0] == READINESS_UNVERIFIED

    register.scenarios[0].status = SCENARIO_FAILED
    assert WindowsAcceptanceRunner._readiness(register)[0] == READINESS_NOT_READY


def test_register_evidence_is_sanitized(settings, tmp_path):
    source = _workbook(
        tmp_path / "accidents.xlsx",
        "تصادفات 1403",
        ["ماه", "تعداد تصادف", "یادداشت"],
        [
            ["فروردین", 10, "محرمانه-123"],
            ["اردیبهشت", 12, "محرمانه-123"],
            ["خرداد", 9, "محرمانه-123"],
            ["تیر", 14, "محرمانه-123"],
            ["مرداد", 11, "محرمانه-123"],
        ],
    )
    register = _run(settings, tmp_path, inputs={"accident_workbooks": [source]})
    json_path, markdown_path = register.write(tmp_path / "out")
    payload = json_path.read_text(encoding="utf-8")
    assert "محرمانه-123" not in payload
    assert str(tmp_path) not in payload
    assert source.name in payload
    assert "sha256" in payload
    assert "P3-03" in markdown_path.read_text(encoding="utf-8")
    scenario = json.loads(payload)["scenarios"][0]
    assert scenario["purpose_fa"]
    assert scenario["required_input_fa"]
    assert scenario["environment"]["system"]
    assert isinstance(scenario["warning_count"], int)
    assert isinstance(scenario["error_count"], int)


def test_scenario_records_purpose_environment_and_warning_count(settings, tmp_path):
    register = _run(settings, tmp_path)
    scenario = register.scenario("accident_workbooks")
    assert scenario.purpose_fa
    assert scenario.required_input_fa
    assert scenario.environment["system"]
    assert scenario.warning_count == 0
    assert scenario.error_count == 0
    payload = scenario.to_dict()
    assert payload["purpose_fa"] == scenario.purpose_fa
    assert payload["environment"] == scenario.environment
    assert payload["warning_count"] == 0


def test_accident_scenario_records_warning_count(settings, tmp_path):
    source = _accident_workbook(tmp_path / "accidents.xlsx")
    register = _run(settings, tmp_path, inputs={"accident_workbooks": [source]})
    scenario = register.scenario("accident_workbooks")
    assert scenario.check("warnings_recorded").status == "pass"
    assert isinstance(scenario.check("warnings_recorded").value, int)
    assert scenario.warning_count == scenario.check("warnings_recorded").value


def test_cli_writes_register_and_returns_blocked_without_evidence(settings, project_root, tmp_path):
    from local_office_ai.ui import cli

    hardware = _hardware_evidence(tmp_path / "hw.json")
    out = tmp_path / "register"
    code = cli.main(
        [
            "--windows-acceptance",
            "--root",
            str(project_root),
            "--acceptance-dir",
            str(out),
            "--windows-evidence",
            f"hardware_gpu={hardware}",
            "--quiet",
        ]
    )
    assert code == 5
    assert (out / "p3_03_acceptance_register.json").is_file()
    assert (out / "p3_03_acceptance_register.md").is_file()


def test_cli_rejects_an_unknown_scenario(project_root, tmp_path):
    from local_office_ai.ui import cli

    code = cli.main(
        [
            "--windows-acceptance",
            "--root",
            str(project_root),
            "--windows-input",
            f"unknown_scenario={tmp_path}",
        ]
    )
    assert code == 2


def test_cli_rejects_a_missing_live_ai_input(project_root, tmp_path):
    from local_office_ai.ui import cli

    code = cli.main(
        [
            "--windows-acceptance",
            "--root",
            str(project_root),
            "--windows-ai-input",
            str(tmp_path / "missing.xlsx"),
            "--quiet",
        ]
    )
    assert code == 2
