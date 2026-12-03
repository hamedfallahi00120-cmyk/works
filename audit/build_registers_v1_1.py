#!/usr/bin/env python3
"""Build the AUDIT-01 (v1.1) corrected audit registers.

The v1 audit package in this folder is preserved as the historical record.  This
builder reads ``compliance_matrix.csv`` and writes *additional* v1.1 registers
that reconcile the requirement identifiers, separate defect severity from
remediation priority / release-blocking / verification status, repair the task
dependency graph, and make the scoring formula explicit and reproducible.

It touches only files under ``audit/``.  No application source, test or input
data is read or written.
"""

from __future__ import annotations

import csv
import re
from collections import Counter, OrderedDict
from pathlib import Path

AUDIT = Path(__file__).resolve().parent

# ---------------------------------------------------------------------------
# Curated v1.1 defect register
# ---------------------------------------------------------------------------
# Four independent axes are recorded for every defect:
#   severity             impact if the defect occurs (CRITICAL..INFORMATIONAL)
#   priority             remediation order (P0..P3)
#   release_blocking     does this defect block a real administrative release?
#   verification_status  was the defect itself reproduced by executable evidence?
# ``original_note`` records what v1 said when the v1 wording was wrong or
# incomplete, so the historical record is never silently overwritten.

DEFECTS = [
    {
        "defect_id": "D-01",
        "title_fa": "مقایسه دوره‌ای محاسبه‌شده در گزارش تک‌فایلی تحویل نمی‌شود و دروازه PASS می‌دهد",
        "severity": "CRITICAL",
        "priority": "P0",
        "release_blocking": "YES",
        "verification_status": "FAILED",
        "phase": "04/06",
        "files": "src/local_office_ai/excel/data_qa.py; src/local_office_ai/app/workflow.py; src/local_office_ai/quality/gate.py",
        "anchors": "data_qa.py:_comparison_answers (L225); app/workflow.py:answer_request call (L575); quality/gate.py:_request_fulfillment (L1464)",
        "evidence_ids": "E-05",
        "current_behavior": "۴ مقایسه داخلی ساخته می‌شود؛ پاسخ‌ها فقط scope+descriptive؛ gate PASS؛ exit 0",
        "expected_behavior": "مقایسه در «پاسخ درخواست» و DOCX چاپ شود و gate فقط تحویل واقعی را PASS کند",
        "impact": "سند اداری ناقص با ظاهر موفق؛ تصمیم غلط",
        "root_cause": "answer_request فقط PeriodIntegration را می‌بیند؛ indicator_periods به پاسخ متصل نیست",
        "remediation_task": "P0-1",
        "proposed_fix": "پس از build_indicator_periods، RequestAnswer(kind=comparison) بساز و در report_writer/generic_report چاپ کن؛ gate فقط تحویل واقعی را بشمار",
        "acceptance_test": "tests/test_phase06_quality_gates.py + proposed tests/test_request_comparison_delivery.py",
        "original_note": "v1 anchor for _request_fulfillment was 1505-1550; actual function starts at L1464.",
    },
    {
        "defect_id": "D-02",
        "title_fa": "تناقض حکم جمع بین reconciliation و anomaly/accident",
        "severity": "HIGH",
        "priority": "P0",
        "release_blocking": "YES",
        "verification_status": "FAILED",
        "phase": "02B/04",
        "files": "src/local_office_ai/excel/statistical_reconciliation.py; src/local_office_ai/app/workflow.py; src/local_office_ai/excel/accident_semantics.py",
        "anchors": "statistical_reconciliation.py (reconciliation verdict); app/workflow.py (anomaly build); accident_semantics.py:build_accident_semantics (L326)",
        "evidence_ids": "E-09; E-18",
        "current_behavior": "out.docx: «120=120 مطابقت» و «120 در برابر 240» (مغایرت کاذب با دوباره‌شماری والد)",
        "expected_behavior": "یک حکم واحد؛ حذف والد در همه موتورها",
        "impact": "بی‌اعتمادی به گزارش؛ اقدام اشتباه",
        "root_cause": "anomaly از مجموعه اجزای والد-حذف‌شده استفاده نمی‌کند",
        "remediation_task": "P0-2",
        "proposed_fix": "ComponentSetPolicy مشترک؛ anomaly از همان مجموعه استفاده کند",
        "acceptance_test": "tests/test_reconciliation_and_anomalies.py + proposed test_single_aggregation_verdict",
        "original_note": "",
    },
    {
        "defect_id": "D-02b",
        "title_fa": "آمار توصیفی ردیف والد را با فرزندان جمع می‌کند (240/60 به‌جای 120/40)",
        "severity": "HIGH",
        "priority": "P0",
        "release_blocking": "YES",
        "verification_status": "FAILED",
        "phase": "02B",
        "files": "src/local_office_ai/excel/statistical_analysis.py; src/local_office_ai/app/workflow.py",
        "anchors": "statistical_analysis.py:_profile_column (L549); statistical_analysis.py:_fill_numeric (L660)",
        "evidence_ids": "E-18",
        "current_behavior": "generic تعداد: count=4, total=240, mean=60؛ با حذف والد 120/40",
        "expected_behavior": "total=120 (یا غیرجمع‌پذیر) و mean=40 (یا حذف)",
        "impact": "جمع اداری 2 برابر؛ تصمیم غلط",
        "root_cause": "مجموعه ردیف آماری از روابط والد/فرزندِ duplicate_control جدا است",
        "remediation_task": "P0-2b",
        "proposed_fix": "ComponentSetPolicy مشترک برای آمار توصیفی و anomaly (همان سیاست P0-2)",
        "acceptance_test": "proposed tests/test_generic_statistics.py::test_descriptive_stats_exclude_probable_parent",
        "original_note": "v1 listed excel/duplicate_control.py and attributed _profile_column to it; _profile_column is in statistical_analysis.py (L549). duplicate_control.py supplies relations but is not the descriptive-statistics code path.",
    },
    {
        "defect_id": "D-03",
        "title_fa": "مقایسه چندفایلی فقط با دوره یکسان ممکن است",
        "severity": "HIGH",
        "priority": "P1",
        "release_blocking": "NO",
        "verification_status": "FAILED",
        "phase": "04",
        "files": "src/local_office_ai/excel/multi_source_engine.py",
        "anchors": "multi_source_engine.py:_cross_source_comparisons (L541)",
        "evidence_ids": "E-06",
        "current_behavior": "mordad+shahrivar → 0 مقایسه",
        "expected_behavior": "مقایسه دوره‌های متوالی با برچسب",
        "impact": "نبود مقایسه در رایج‌ترین سناریو",
        "root_cause": "شرط یکسانی دوره",
        "remediation_task": "P1-1",
        "proposed_fix": "پشتیبانی consecutive_period بدون جمع بین فایل",
        "acceptance_test": "tests/test_phase04_multi_source.py + proposed test_consecutive_period_comparison",
        "original_note": "v1 anchor 496-508 was stale; function starts at L541.",
    },
    {
        "defect_id": "D-04",
        "title_fa": "accident_semantics در چیدمان ردیفی تک‌ستونی خالی است",
        "severity": "HIGH",
        "priority": "P1",
        "release_blocking": "NO",
        "verification_status": "FAILED",
        "phase": "04",
        "files": "src/local_office_ai/excel/accident_semantics.py; src/local_office_ai/excel/indicator_periods.py",
        "anchors": "accident_semantics.py:build_accident_semantics (L326); indicator_periods.py:_collect_block (L409)",
        "evidence_ids": "E-08",
        "current_behavior": "acc.xlsx: domain=accident, metrics=[], findings=[]",
        "expected_behavior": "metrics غیرخالی + missing casualty",
        "impact": "نبود تحلیل تصادف در چیدمان رایج",
        "root_cause": "وابستگی به ≥۲ ستون دوره یا ستون برچسب‌دار",
        "remediation_task": "P1-2",
        "proposed_fix": "مسیر مستقل برچسب ردیف + ستون اندازه",
        "acceptance_test": "proposed tests/test_phase03_extraction.py::test_row_oriented_accident_semantics",
        "original_note": "",
    },
    {
        "defect_id": "D-05",
        "title_fa": "نمایش شماره ردیف به‌عنوان اولین/آخرین روز",
        "severity": "MEDIUM",
        "priority": "P2",
        "release_blocking": "NO",
        "verification_status": "FAILED",
        "phase": "03",
        "files": "src/local_office_ai/excel/structure_intelligence.py; src/local_office_ai/excel/generic_report.py",
        "anchors": "structure_intelligence.py:_coverage (L981); generic_report.py coverage sheet",
        "evidence_ids": "E-10",
        "current_behavior": "شیت پوشش: اولین روز=3، آخرین روز=6",
        "expected_behavior": "بدون ستون زمانی → «—»",
        "impact": "گمراهی کاربر",
        "root_cause": "استفاده از row number به‌جای label",
        "remediation_task": "P2-3",
        "proposed_fix": "فقط با temporal key مقدار بده",
        "acceptance_test": "proposed test_coverage_renders_dash_without_temporal_key",
        "original_note": "v1 anchor 1016-1021 was stale; _coverage starts at L981.",
    },
    {
        "defect_id": "D-06",
        "title_fa": "مانیفست/هش انتشار کهنه",
        "severity": "MEDIUM",
        "priority": "P0",
        "release_blocking": "YES",
        "verification_status": "FAILED",
        "phase": "07",
        "files": "RELEASE_FILES.sha256; RELEASE_MANIFEST.json; scripts/build_release.py",
        "anchors": "scripts/build_release.py:verify (L392)",
        "evidence_ids": "E-04",
        "current_behavior": "224 فایل، 18 مغایر؛ تست 548 در برابر 562",
        "expected_behavior": "0 مغایر؛ آمار = CI",
        "impact": "عدم امکان تأیید یکپارچگی",
        "root_cause": "ساخت از کامیت قدیمی 9a70cfe",
        "remediation_task": "P0-4",
        "proposed_fix": "بازتولید از HEAD و اعتبارسنجی با scripts/build_release.py --verify",
        "acceptance_test": "python scripts/build_release.py --verify <archive> --expect-commit <sha> → 0 mismatch",
        "original_note": "v1 acceptance command referenced a non-existent scripts/verify_release.py. The real verifier is scripts/build_release.py --verify (function at L392).",
    },
    {
        "defect_id": "D-07",
        "title_fa": "گزارش partial/blocked بدون مهر ابطال روی دیسک می‌ماند",
        "severity": "MEDIUM",
        "priority": "P0",
        "release_blocking": "YES",
        "verification_status": "FAILED",
        "phase": "06",
        "files": "src/local_office_ai/app/workflow.py; src/local_office_ai/app/folder_workflow.py; src/local_office_ai/reporting/docx_report_writer.py",
        "anchors": "app/workflow.py:run (L132); app/folder_workflow.py:run (L239)",
        "evidence_ids": "E-17",
        "current_behavior": "exit 3، فایل 49KB، بدون «معتبر نیست»",
        "expected_behavior": "مهر «قابل انتشار نیست» یا حذف",
        "impact": "انتشار سند ناقص",
        "root_cause": "نوشتن قبل از ارزیابی نهایی",
        "remediation_task": "P0-3",
        "proposed_fix": "افزودن بخش وضعیت سند / پسوند .partial",
        "acceptance_test": "proposed test_partial_report_stamped",
        "original_note": "",
    },
    {
        "defect_id": "D-08",
        "title_fa": "UI هیچ کنترل/پاس‌دادنی برای format/template/require_ai ندارد (نبود قابلیت، نه کنترل گمراه‌کننده)",
        "severity": "MEDIUM",
        "priority": "P1",
        "release_blocking": "NO",
        "verification_status": "FAILED",
        "phase": "07",
        "files": "src/local_office_ai/ui/desktop/workers.py; src/local_office_ai/ui/desktop/main_window.py",
        "anchors": "workers.py:AnalysisWorker.run (L110); main_window.py",
        "evidence_ids": "—",
        "current_behavior": "worker فقط use_ai/task/request/model",
        "expected_behavior": "اتصال کامل گزینه‌ها",
        "impact": "محدودیت UX و موفقیت کاذب AI",
        "root_cause": "پارامترهای Coordinator پاس نمی‌شوند",
        "remediation_task": "P1-3",
        "proposed_fix": "افزودن require_ai/output_format/template",
        "acceptance_test": "proposed test_ui_passes_format_template_require_ai",
        "original_note": "",
    },
    {
        "defect_id": "D-09",
        "title_fa": "CLI folder اسناد Word/PDF را نادیده می‌گیرد",
        "severity": "MEDIUM",
        "priority": "P1",
        "release_blocking": "NO",
        "verification_status": "PARTIALLY VERIFIED",
        "phase": "03/04",
        "files": "src/local_office_ai/app/folder_workflow.py; src/local_office_ai/ui/cli.py",
        "anchors": "folder_workflow.py:scan (L643); folder_workflow.py:run (L239)",
        "evidence_ids": "E-07",
        "current_behavior": "scan فقط xlsx/xlsm برمی‌گرداند؛ اما run() آرگومان documents و منابع صریح غیر-Excel را می‌پذیرد",
        "expected_behavior": "پوشه مختلط به‌صورت خودکار خوانده شود یا پیام صریح داده شود",
        "impact": "ناهم‌سانی CLI/UI",
        "root_cause": "scan فقط xlsx/xlsm",
        "remediation_task": "P1-4",
        "proposed_fix": "پذیرش خودکار docx/pdf/pptx در scan یا پیام صریح",
        "acceptance_test": "proposed test_folder_scan_accepts_documents",
        "original_note": "v1 said documents are entirely ignored. At the audited baseline run() already routes explicit non-Excel sources through documents_paths; only automatic scan() is Excel-only. Status is therefore PARTIALLY VERIFIED, not fully FAILED.",
    },
    {
        "defect_id": "D-10",
        "title_fa": "۷۸ except Exception و استثناهای خاموش",
        "severity": "MEDIUM",
        "priority": "P2",
        "release_blocking": "NO",
        "verification_status": "VERIFIED",
        "phase": "همه",
        "files": "src/**",
        "anchors": "grep -rn 'except Exception' src",
        "evidence_ids": "E-16",
        "current_behavior": "grep → 78",
        "expected_behavior": "except محدود + لاگ زمینه",
        "impact": "دشواری عیب‌یابی/موفقیت کاذب",
        "root_cause": "استفاده گسترده از except",
        "remediation_task": "P2-1",
        "proposed_fix": "بازبینی موردی",
        "acceptance_test": "proposed test_no_broad_except_without_boundary",
        "original_note": "",
    },
    {
        "defect_id": "D-11",
        "title_fa": "درصد ناهمگون",
        "severity": "LOW",
        "priority": "P2",
        "release_blocking": "NO",
        "verification_status": "VERIFIED",
        "phase": "03",
        "files": "src/local_office_ai/excel/normalization.py",
        "anchors": "normalization.py:parse_number",
        "evidence_ids": "E-21",
        "current_behavior": "«۲۵ درصد»=25 ولی «25%»=0.25",
        "expected_behavior": "نرمال‌سازی یکسان",
        "impact": "خطای 100 برابری در نسبت",
        "root_cause": "دو مسیر تجزیه",
        "remediation_task": "P2-2",
        "proposed_fix": "یکسان‌سازی",
        "acceptance_test": "proposed test_percentage_spellings",
        "original_note": "",
    },
    {
        "defect_id": "D-12",
        "title_fa": "بررسی output==input بعد از تحلیل انجام می‌شود",
        "severity": "LOW",
        "priority": "P2",
        "release_blocking": "NO",
        "verification_status": "VERIFIED",
        "phase": "06",
        "files": "src/local_office_ai/app/workflow.py",
        "anchors": "app/workflow.py:run (L250 and L283)",
        "evidence_ids": "E-11",
        "current_behavior": "same.xlsx تحلیل شد سپس exit 2",
        "expected_behavior": "بررسی پیش از تحلیل",
        "impact": "کار تلف‌شده",
        "root_cause": "ترتیب بررسی",
        "remediation_task": "P2-5",
        "proposed_fix": "انتقال بررسی به ابتدای run",
        "acceptance_test": "proposed test_output_input_check_before_analysis",
        "original_note": "v1 recorded D-12 but did not assign a remediation task. P2-5 is added in v1.1.",
    },
    {
        "defect_id": "D-13",
        "title_fa": "خلاصه پوشه «شاخص 0» گمراه‌کننده",
        "severity": "LOW",
        "priority": "P2",
        "release_blocking": "NO",
        "verification_status": "FAILED",
        "phase": "04",
        "files": "src/local_office_ai/app/folder_workflow.py",
        "anchors": "folder_workflow.py summary metric count (L335); _folder_summary (L807)",
        "evidence_ids": "E-05",
        "current_behavior": "yearcols در پوشه: شاخص 0 با 4 مقایسه",
        "expected_behavior": "نمایش مقایسه‌ها",
        "impact": "برداشت غلط",
        "root_cause": "معیار شمارش فقط series ماهانه است",
        "remediation_task": "P2-6",
        "proposed_fix": "افزودن شمار مقایسه‌های شاخص به خلاصه",
        "acceptance_test": "proposed test_folder_summary_counts_indicator_comparisons",
        "original_note": "v1 recorded D-13 but did not assign a remediation task. P2-6 is added in v1.1.",
    },
    {
        "defect_id": "D-14",
        "title_fa": "چند نویسنده گزارش موازی",
        "severity": "INFORMATIONAL",
        "priority": "P3",
        "release_blocking": "NO",
        "verification_status": "PARTIALLY VERIFIED",
        "phase": "05",
        "files": "src/local_office_ai/reporting/*; src/local_office_ai/excel/*report*",
        "anchors": "reporting/*; excel/report_writer.py; excel/generic_report.py; excel/mixed_report_writer.py",
        "evidence_ids": "E-09",
        "current_behavior": "D-01 نمونه واگرایی",
        "expected_behavior": "ReportContent + رندرکننده واحد",
        "impact": "واگرایی آینده",
        "root_cause": "تکامل موازی",
        "remediation_task": "P3-1",
        "proposed_fix": "ادغام تدریجی",
        "acceptance_test": "proposed test_renderer_parity",
        "original_note": "",
    },
    {
        "defect_id": "D-15",
        "title_fa": "Prompt Injection پوشش داده نشده",
        "severity": "MEDIUM",
        "priority": "P2",
        "release_blocking": "NO",
        "verification_status": "VERIFIED",
        "phase": "امنیت",
        "files": "src/local_office_ai/ai/context_builder.py; src/local_office_ai/ai/prompt_manager.py",
        "anchors": "ai/context_builder.py; ai/prompt_manager.py",
        "evidence_ids": "—",
        "current_behavior": "متن سند بدون جداسازی دستور",
        "expected_behavior": "بلوک‌بندی + دستور صریح + فیلتر",
        "impact": "نفوذ متن مخرب",
        "root_cause": "نبود مرز داده/دستور",
        "remediation_task": "P2-4",
        "proposed_fix": "افزودن بلوک document و آزمون",
        "acceptance_test": "proposed test_prompt_injection",
        "original_note": "v1 referenced ai/prompts.py, which does not exist. The prompt module is ai/prompt_manager.py.",
    },
    {
        "defect_id": "D-16",
        "title_fa": "فایل بدون جدول/داده «گزارش معتبر» و exit 0 می‌گیرد",
        "severity": "CRITICAL",
        "priority": "P0",
        "release_blocking": "YES",
        "verification_status": "FAILED",
        "phase": "06",
        "files": "src/local_office_ai/quality/status.py; src/local_office_ai/quality/gate.py; src/local_office_ai/app/workflow.py",
        "anchors": "status.py:run_status_from_gate (L127); quality/gate.py; app/workflow.py",
        "evidence_ids": "E-27",
        "current_behavior": "data_quality=FAIL غیرمسدودکننده؛ can_claim_valid_report=True؛ فایل نوشته می‌شود",
        "expected_behavior": "بدون بلوک/داده → PARTIALLY_COMPLETED/FAILED؛ can_claim_valid_report=False",
        "impact": "اتوماسیون تحلیل خالی را موفق می‌بیند",
        "root_cause": "can_claim_valid_report فقط not blocked است؛ FAIL غیرمسدودکننده → completed_with_warnings",
        "remediation_task": "P0-5",
        "proposed_fix": "در status/gate، blocks==0 یا FAIL داده را blocker/partial کن",
        "acceptance_test": "proposed test_text_only_workbook_not_valid",
        "original_note": "",
    },
    {
        "defect_id": "D-17",
        "title_fa": "جدول ماه‌در‌ردیف ماهانه شناخته نمی‌شود (months=[])",
        "severity": "HIGH",
        "priority": "P1",
        "release_blocking": "NO",
        "verification_status": "FAILED",
        "phase": "03/04",
        "files": "src/local_office_ai/excel/period_integration.py",
        "anchors": "period_integration.py:PeriodIntegration.build (L738)",
        "evidence_ids": "E-22",
        "current_behavior": "سه چیدمان → months=[]، granularity=year، ۰ ماه",
        "expected_behavior": "برچسب ماه در ردیف + سال معتبر → MonthCell برای هر ردیف",
        "impact": "روند/رتبه‌بندی ماهانه در جدول تک‌برگه‌ای ممکن نیست",
        "root_cause": "build از sheet.month استفاده می‌کند، نه row labels",
        "remediation_task": "P1-5",
        "proposed_fix": "تشخیص ستون ماه و ساخت MonthCell ردیفی",
        "acceptance_test": "proposed tests/test_month_in_row_periods.py",
        "original_note": "",
    },
    {
        "defect_id": "D-18",
        "title_fa": "درخواست رتبه‌بندی برای شاخص‌های ردیفی انجام نمی‌شود؛ فقط WARNING",
        "severity": "MEDIUM",
        "priority": "P1",
        "release_blocking": "NO",
        "verification_status": "FAILED",
        "phase": "04/06",
        "files": "src/local_office_ai/excel/data_qa.py; src/local_office_ai/quality/gate.py",
        "anchors": "data_qa.py:answer_request; gate.py:_request_fulfillment (L1464)",
        "evidence_ids": "E-23",
        "current_behavior": "بیشترین شاخص → پاسخ رتبه‌بندی ثبت نشد؛ exit 0",
        "expected_behavior": "ranking از indicator/generic هم؛ یا FAIL و exit 3",
        "impact": "درخواست رایج «بیشترین» بی‌پاسخ می‌ماند",
        "root_cause": "وابستگی ranking به دوره ماهانه/سالی",
        "remediation_task": "P1-7",
        "proposed_fix": "AnswerBuilder رتبه‌بندی ردیفی + FAIL در صورت عدم پاسخ",
        "acceptance_test": "proposed tests/test_row_indicator_ranking.py",
        "original_note": "",
    },
    {
        "defect_id": "D-19",
        "title_fa": "موتور چندمنبعی در چیدمان تک‌ستونی metric/تعارض نمی‌بیند",
        "severity": "HIGH",
        "priority": "P1",
        "release_blocking": "NO",
        "verification_status": "FAILED",
        "phase": "04",
        "files": "src/local_office_ai/excel/multi_source_engine.py",
        "anchors": "multi_source_engine.py:_profile_source",
        "evidence_ids": "E-26",
        "current_behavior": "a=500/b=520 → metrics=[]، comparisons=0، conflicts=[]",
        "expected_behavior": "پروفایل از indicator_periods/accident_semantics ردیفی؛ SourceConflict",
        "impact": "تعارض منابع در چیدمان رایج دیده نمی‌شود",
        "root_cause": "استخراج شاخص ردیفی در multi_source وجود ندارد",
        "remediation_task": "P1-6",
        "proposed_fix": "استخراج شاخص ردیفی مشترک و ساخت conflict",
        "acceptance_test": "proposed tests/test_phase04_multi_source.py::test_single_column_source_conflict",
        "original_note": "",
    },
]

# ---------------------------------------------------------------------------
# Curated v1.1 corrective roadmap
# ---------------------------------------------------------------------------
ROADMAP = [
    ("P0-1", "P0", "اتصال مقایسه شاخص به پاسخ/گزارش (D-01)",
     "درخواست مقایسه در سند نیست اما دروازه موفق می‌شود",
     "app/workflow.py; excel/data_qa.py; excel/report_writer.py; excel/generic_report.py; quality/gate.py",
     "", "۴ ردیف مقایسه در XLSX و DOCX؛ حذف آن → exit 3", "تغییر خروجی clean"),
    ("P0-2", "P0", "یکسان‌سازی حکم جمع (D-02)",
     "دو حکم متناقض اعتماد را از بین می‌برد",
     "excel/statistical_reconciliation.py; app/workflow.py; excel/accident_semantics.py",
     "", "یک حکم برای هر جمع", "از دست رفتن هشدار والد"),
    ("P0-2b", "P0", "حذف ردیف والد از آمار توصیفی (D-02b)",
     "جمع/میانگین سرصفحه با دوباره‌شماری والد دو برابر می‌شود",
     "excel/statistical_analysis.py; app/workflow.py",
     "P0-2", "sample_accident → total=120 و mean=40 (یا علامت غیرجمع‌پذیر)", "وابستگی به سیاست مشترک P0-2"),
    ("P0-3", "P0", "مهر/حذف گزارش ناقص (D-07)",
     "سند ناقص بدون مهر گمراه‌کننده است",
     "app/workflow.py; app/folder_workflow.py; reporting/docx_report_writer.py",
     "P0-5", "سند partial حاوی «قابل انتشار نیست» یا حذف", "تغییر مسیر خروجی"),
    ("P0-4", "P0", "بازتولید بسته انتشار (D-06)",
     "بسته کهنه نصب نسخه اشتباه را ممکن می‌کند",
     "scripts/build_release.py; RELEASE_FILES.sha256; RELEASE_MANIFEST.json",
     "", "۰ هش مغایر؛ آمار تست = CI؛ scripts/build_release.py --verify → 0", "—"),
    ("P0-5", "P0", "جلوگیری از موفقیت کاذب فایل بدون داده (D-16)",
     "فایل خالی نباید «گزارش معتبر» بگیرد",
     "quality/status.py; quality/gate.py; app/workflow.py",
     "", "textonly.xlsx → exit 3/4 و can_claim_valid_report=False", "تغییر وضعیت برخی اجراهای قبلی"),
    ("P1-0", "P1", "استخراج مشترک شاخص ردیفی (پایه D-04/D-18/D-19)",
     "سه مسیر جدا برای «شاخص در ردیف + یک ستون اندازه» وجود دارد",
     "excel/indicator_periods.py; excel/accident_semantics.py; excel/multi_source_engine.py",
     "", "یک مشاهده شاخص ردیفی مشترک با آدرس سلول", "تغییر مدل میانی"),
    ("P1-1", "P1", "مقایسه دوره‌های متوالی بین فایل‌ها (D-03)",
     "گزارش‌های ماه‌به‌ماه رایج‌اند و اکنون مقایسه نمی‌شوند",
     "excel/multi_source_engine.py; excel/period_alignment.py",
     "P1-5; P1-6", "دو فایل مرداد/شهریور → مقایسه با تاریخ واقعی", "استنتاج دوره نادرست"),
    ("P1-2", "P1", "accident_semantics ردیفی (D-04)",
     "چیدمان «شاخص / تعداد» رایج است",
     "excel/accident_semantics.py; excel/indicator_periods.py",
     "P1-0", "acc.xlsx → metrics/findings غیرخالی", "برچسب مبهم (فوتی)"),
    ("P1-3", "P1", "اتصال گزینه‌های UI (D-08)",
     "کاربر دسکتاپ نمی‌تواند Word/قالب/AI الزامی انتخاب کند",
     "ui/desktop/workers.py; ui/desktop/main_window.py",
     "", "UI → DOCX با قالب؛ require_ai", "پیچیدگی UI"),
    ("P1-4", "P1", "CLI مجموعه اسناد/فرمت مختلط (D-09)",
     "--folder اسناد Word/PDF را نادیده می‌گیرد",
     "app/folder_workflow.py; ui/cli.py",
     "", "folder شامل xlsx+docx → هر دو خوانده شوند", "رفتار قدیمی"),
    ("P1-5", "P1", "شناسایی ماه‌در‌ردیف (D-17)",
     "جدول تک‌برگه‌ای ماهانه اکنون «۰ ماه» می‌شود",
     "excel/period_integration.py",
     "P1-0", "monthly.xlsx → months و رتبه‌بندی", "تداخل با ماه‌به‌برگه"),
    ("P1-6", "P1", "پروفایل شاخص ردیفی چندمنبعی (D-19)",
     "تعارض منابع در چیدمان تک‌ستونی دیده نمی‌شود",
     "excel/multi_source_engine.py",
     "P1-0", "a=500/b=520 → یک conflict", "ادغام ناخواسته"),
    ("P1-7", "P1", "رتبه‌بندی شاخص‌های ردیفی (D-18)",
     "درخواست «بیشترین» بی‌پاسخ می‌ماند",
     "excel/data_qa.py; quality/gate.py",
     "P1-5; P1-0", "پاسخ رتبه‌بندی با منبع یا exit 3", "اولویت‌بندی اشتباه"),
    ("P2-1", "P2", "کاهش except Exception (D-10)",
     "خطاهای خاموش عیب‌یابی را سخت می‌کنند", "src/**", "", "لاگ زمینه‌دار؛ تست خطا", "—"),
    ("P2-2", "P2", "یکسان‌سازی درصد (D-11)",
     "۲۵ درصد و 25% یکسان نیستند", "excel/normalization.py", "", "تست هر دو شکل", "تغییر رفتار پارس"),
    ("P2-3", "P2", "اصلاح نمایش پوشش (D-05)",
     "شماره ردیف به‌عنوان روز نمایش داده می‌شود",
     "excel/structure_intelligence.py; excel/generic_report.py", "", "فایل بدون ستون روز → بدون روز", "—"),
    ("P2-4", "P2", "Prompt Injection (D-15)",
     "متن سند می‌تواند دستور تزریق کند",
     "ai/context_builder.py; ai/prompt_manager.py", "", "سند مخرب روایت را منحرف نکند", "—"),
    ("P2-5", "P2", "انتقال بررسی output==input به پیش از تحلیل (D-12)",
     "تحلیل کامل انجام می‌شود و سپس exit 2",
     "app/workflow.py", "", "same.xlsx → exit 2 پیش از تحلیل؛ بدون خروجی پردازش", "—"),
    ("P2-6", "P2", "شمارش مقایسه‌ها در خلاصه پوشه (D-13)",
     "خلاصه «شاخص 0» با ۴ مقایسه نشان می‌دهد",
     "app/folder_workflow.py", "", "خلاصه شامل ۴ مقایسه", "—"),
    ("P3-1", "P3", "ادغام نویسندگان گزارش (D-14)",
     "موازی‌کاری نگهداری را سخت می‌کند", "reporting/*; excel/*report*", "", "خروجی یکسان", "—"),
    ("P3-2", "P3", "آزمون واقعی Qwen",
     "مشارکت مدل UNVERIFIED است", "ai/*", "", "سه سناریو با telemetry", "—"),
    ("P3-3", "P3", "پذیرش فایل‌های مالک",
     "فایل واقعی در دسترس نیست", "—",
     "P0-1; P0-2; P0-2b; P0-3; P0-4; P0-5; P3-2", "پذیرش ویندوز", "—"),
]

# Directed edges: task -> prerequisite (task cannot start until prerequisite done)
EDGES = [
    ("P0-2b", "P0-2"),
    ("P0-3", "P0-5"),
    ("P1-2", "P1-0"),
    ("P1-5", "P1-0"),
    ("P1-6", "P1-0"),
    ("P1-1", "P1-5"),
    ("P1-1", "P1-6"),
    ("P1-7", "P1-5"),
    ("P1-7", "P1-0"),
    ("P3-3", "P0-1"),
    ("P3-3", "P0-2"),
    ("P3-3", "P0-2b"),
    ("P3-3", "P0-3"),
    ("P3-3", "P0-4"),
    ("P3-3", "P0-5"),
    ("P3-3", "P3-2"),
]

# EXT is the capability namespace.  EXT-01..03 are authoritative (they come from
# docs/PHASE_03_DOCUMENT_INGESTION.md); EXT-04..07 are audit-defined extensions.
# The 16 format/structure rows that v1 mislabelled EXT-01..16 become FMT-01..16.
EXT_CROSSWALK = [
    ("EXT-01", "جست‌وجوی تطبیقی هدر (بدون سقف ۲۰/۲۵)", "docs (authoritative)",
     "FMT-10; FMT-11", "sheet_analyzer.find_header", "tests/test_phase03_extraction.py", "VERIFIED"),
    ("EXT-02", "ادغام هدر merged و یک جدول از یک باند", "docs (authoritative)",
     "FMT-09; FMT-10", "detect_header_band; _drop_merge_overlaps", "tests/test_phase03_extraction.py", "VERIFIED"),
    ("EXT-03", "نقش‌های ردیف و محافظت شناسه", "docs (authoritative)",
     "FMT-12; FMT-13; FMT-14", "excel/row_roles.py; ExtractionModelBuilder", "tests/test_phase03_extraction.py", "VERIFIED"),
    ("EXT-04", "چندفرمت (Word/PDF/PPTX)", "audit-defined",
     "FMT-03; FMT-04; FMT-06", "ingestion/reader.py", "tests/test_multiformat_ingestion.py", "VERIFIED (synthetic)"),
    ("EXT-05", "OCR / PDF اسکن‌شده / تصویر", "audit-defined",
     "FMT-05; FMT-07; FMT-08", "ingestion/reader.py OCR fallback", "tests/test_phase03_extraction.py", "CODE-ONLY / UNVERIFIED"),
    ("EXT-06", "استاندارد رکورد میانی + گزارش استخراج", "audit-defined",
     "— (cross-cutting)", "ingestion/records.py", "audit/evidence/processed/*_extraction_report.json", "VERIFIED"),
    ("EXT-07", "داده تکراری/ناقص (گزارش، بدون حذف)", "audit-defined",
     "FMT-14; FMT-15", "ingestion/records.py", "tests/test_phase03_extraction.py", "VERIFIED"),
]

STATUS_CREDIT = OrderedDict([
    ("VERIFIED", 1.0),
    ("PARTIALLY VERIFIED", 0.5),
    ("CODE-ONLY", 0.25),
    ("UNVERIFIED", 0.0),
    ("FAILED", 0.0),
])

# Requirement namespace -> scoring domain (Security has no requirement rows).
DOMAIN_WEIGHTS = OrderedDict([
    ("AI", 0.20),
    ("FMT", 0.15),
    ("MS", 0.20),
    ("REP", 0.15),
    ("QG", 0.15),
    ("HW", 0.05),
])
SECURITY_WEIGHT = 0.10
SECURITY_EXPERT_COVERAGE = 0.60  # original expert score 3/5, no requirement rows
ORIGINAL_METHOD_A = 2.40

# Requirement -> defect traceability (only where the link is unambiguous).
REQ_DEFECT = {
    "REP-02": "D-01", "REP-04": "D-01", "REP-20": "D-01", "REP-25": "D-01",
    "QG-07": "D-01", "QG-10": "D-01",
    "QG-15": "D-06", "QG-16": "D-06",
    "MS-04": "D-03", "MS-07": "D-04", "MS-14": "D-19", "MS-18": "D-19",
    "AUD-01": "D-16", "AUD-02": "D-17", "AUD-03": "D-19", "AUD-04": "D-18",
}

DEFAULT_TASK = {
    "AI": "P3-2", "FMT": "P3-3", "MS": "P1-1", "REP": "P0-1",
    "QG": "P0-5", "HW": "P3-3", "AUD": "P0-5",
}
DEFAULT_TEST = {
    "AI": "tests/test_ollama_reliability.py + owner-side real Qwen (P3-2)",
    "FMT": "tests/test_phase03_extraction.py",
    "MS": "tests/test_phase04_multi_source.py",
    "REP": "tests/test_phase05_reporting.py",
    "QG": "tests/test_phase06_quality_gates.py",
    "HW": "tests/test_phase07_hardware_ux.py + owner hardware",
    "AUD": "see mapped defect acceptance test",
}
AUD_TASK = {"AUD-01": "P0-5", "AUD-02": "P1-5", "AUD-03": "P1-6", "AUD-04": "P1-7"}

NORMALIZE_STATUS = {
    "VERIFIED": "VERIFIED",
    "PARTIALLY": "PARTIALLY VERIFIED",
    "CODE-ONLY": "CODE-ONLY",
    "UNVERIFIED": "UNVERIFIED",
    "FAILED": "FAILED",
}


def read_requirements() -> list[dict]:
    with (AUDIT / "compliance_matrix.csv").open(encoding="utf-8-sig") as handle:
        return list(csv.DictReader(handle))


def corrected_id(original: str) -> tuple[str, str]:
    """Return (corrected_id, original_id)."""
    if original.startswith("EXT-"):
        number = int(original.split("-")[1])
        return f"FMT-{number:02d}", original
    return original, original


def build_requirement_rows(rows: list[dict]) -> list[dict]:
    out: list[dict] = []
    for row in rows:
        rid, original_id = corrected_id(row["Requirement ID"])
        namespace = rid.split("-")[0]
        status = NORMALIZE_STATUS[row["وضعیت"]]
        mapping_status = "DOCUMENTED"
        note = ""
        if original_id in {"QG-01", "QG-02", "QG-03"}:
            status = "PARTIALLY VERIFIED"
            mapping_status = "ASSUMED"
            note = ("Identifier QG-01..03 is an audit-inferred mapping from the fixed "
                    "17-stage gate order, not a documented requirement id. The stage "
                    "behaviour ran PASS in tpl_out.docx, so verification is partial.")
        if original_id.startswith("AUD-"):
            mapping_status = "AUDIT-DEFINED"
        defect = REQ_DEFECT.get(original_id, "")
        task = AUD_TASK.get(original_id) or DEFAULT_TASK.get(namespace, "—")
        acceptance = DEFAULT_TEST.get(namespace, "—")
        if defect:
            acceptance = next(d["acceptance_test"] for d in DEFECTS if d["defect_id"] == defect)
        out.append({
            "requirement_id": rid,
            "original_id": original_id,
            "namespace": namespace,
            "title_fa": row["درخواست اولیه"],
            "phase": row["فاز"],
            "verification_status": status,
            "mapping_status": mapping_status,
            "release_blocking": "YES" if defect and next(
                d for d in DEFECTS if d["defect_id"] == defect)["release_blocking"] == "YES" else "NO",
            "source_location": row["شاهد کد"],
            "evidence_ids": row["شاهد اجرا"],
            "defect_ids": defect,
            "remediation_task": task,
            "acceptance_test": acceptance,
            "gap_fa": row["فاصله"],
            "severity": row["شدت"],
            "action_fa": row["اقدام"],
            "notes": note,
        })
    return out


def build_compliance_matrix_rows(original_rows: list[dict],
                                 requirement_rows: list[dict]) -> list[dict]:
    """Corrected compliance matrix with the original schema plus correction columns."""
    out: list[dict] = []
    for original, req in zip(original_rows, requirement_rows):
        note = req["notes"]
        if original["Requirement ID"].startswith("EXT-"):
            note = ("v1 used EXT-01..16 for format/structure; v1.1 renames these to "
                    "FMT-01..16. EXT-01..07 now denotes extraction capabilities "
                    "(see ext_crosswalk_v1_1.csv).")
        out.append({
            "Requirement ID": req["requirement_id"],
            "Original ID": req["original_id"],
            "درخواست اولیه": original["درخواست اولیه"],
            "فاز": original["فاز"],
            "وضعیت v1": original["وضعیت"],
            "وضعیت v1.1": req["verification_status"],
            "Mapping Status": req["mapping_status"],
            "Release Blocking": req["release_blocking"],
            "شاهد کد": req["source_location"],
            "شاهد اجرا": req["evidence_ids"],
            "فاصله": req["gap_fa"],
            "شدت": req["severity"],
            "اقدام": req["action_fa"],
            "Defect IDs": req["defect_ids"],
            "Remediation Task": req["remediation_task"],
            "Acceptance Test": req["acceptance_test"],
            "Correction Note": note,
        })
    return out


def topo_sort(tasks: list[str], edges: list[tuple[str, str]]) -> list[str]:
    """Return a deterministic topological order; raise on a cycle."""
    indegree = {task: 0 for task in tasks}
    children: dict[str, list[str]] = {task: [] for task in tasks}
    for task, prereq in edges:
        if task not in indegree or prereq not in indegree:
            raise ValueError(f"unknown task in edge {task}->{prereq}")
        children[prereq].append(task)
        indegree[task] += 1
    ready = sorted(task for task, degree in indegree.items() if degree == 0)
    order: list[str] = []
    while ready:
        task = ready.pop(0)
        order.append(task)
        for child in sorted(children[task]):
            indegree[child] -= 1
            if indegree[child] == 0:
                ready.append(child)
        ready.sort()
    if len(order) != len(tasks):
        cycle = [task for task, degree in indegree.items() if degree > 0]
        raise ValueError(f"dependency cycle detected among {cycle}")
    return order


def build_scoring(requirement_rows: list[dict]) -> tuple[list[dict], dict]:
    rows: list[dict] = []
    weighted = 0.0
    for domain, weight in DOMAIN_WEIGHTS.items():
        subset = [r for r in requirement_rows if r["namespace"] == domain]
        counts = Counter(r["verification_status"] for r in subset)
        credit = sum(STATUS_CREDIT[r["verification_status"]] for r in subset)
        n = len(subset)
        coverage = credit / n if n else 0.0
        weighted += weight * coverage
        rows.append({
            "domain": domain,
            "weight": weight,
            "N": n,
            "verified": counts.get("VERIFIED", 0),
            "partially_verified": counts.get("PARTIALLY VERIFIED", 0),
            "code_only": counts.get("CODE-ONLY", 0),
            "unverified": counts.get("UNVERIFIED", 0),
            "failed": counts.get("FAILED", 0),
            "credit_sum": round(credit, 4),
            "coverage_index": round(coverage, 4),
            "coverage_score_0_5": round(5 * coverage, 4),
        })
    weighted += SECURITY_WEIGHT * SECURITY_EXPERT_COVERAGE
    rows.append({
        "domain": "SECURITY",
        "weight": SECURITY_WEIGHT,
        "N": 0,
        "verified": 0,
        "partially_verified": 0,
        "code_only": 0,
        "unverified": 0,
        "failed": 0,
        "credit_sum": "—",
        "coverage_index": SECURITY_EXPERT_COVERAGE,
        "coverage_score_0_5": 5 * SECURITY_EXPERT_COVERAGE,
    })
    rows.append({
        "domain": "WEIGHTED",
        "weight": 1.0,
        "N": sum(r["N"] for r in rows),
        "verified": sum(r["verified"] for r in rows),
        "partially_verified": sum(r["partially_verified"] for r in rows),
        "code_only": sum(r["code_only"] for r in rows),
        "unverified": sum(r["unverified"] for r in rows),
        "failed": sum(r["failed"] for r in rows),
        "credit_sum": "—",
        "coverage_index": round(weighted, 4),
        "coverage_score_0_5": round(5 * weighted, 4),
    })
    # QG sensitivity: the v1 register had QG-01..03 as VERIFIED. Recompute the
    # QG coverage both ways and transfer the difference one-to-one onto the
    # original expert Quality-Gates score (2.0/5).
    qg_before = Counter({"VERIFIED": 12, "PARTIALLY VERIFIED": 2, "FAILED": 2})
    qg_after = Counter({"VERIFIED": 9, "PARTIALLY VERIFIED": 5, "FAILED": 2})
    before_credit = sum(STATUS_CREDIT[k] * v for k, v in qg_before.items())
    after_credit = sum(STATUS_CREDIT[k] * v for k, v in qg_after.items())
    before_cov = before_credit / 16
    after_cov = after_credit / 16
    delta_points = 5 * (after_cov - before_cov)
    qg_expert = 2.0
    sensitivity_total = ORIGINAL_METHOD_A + DOMAIN_WEIGHTS["QG"] * delta_points
    summary = {
        "original_method_a": ORIGINAL_METHOD_A,
        "coverage_weighted": round(5 * weighted, 4),
        "qg_coverage_before": round(before_cov, 4),
        "qg_coverage_after": round(after_cov, 4),
        "qg_delta_points": round(delta_points, 4),
        "qg_expert_score": qg_expert,
        "qg_sensitivity_score": round(qg_expert + delta_points, 4),
        "sensitivity_total": round(sensitivity_total, 4),
        "requirement_count": len(requirement_rows),
    }
    return rows, summary


def write_csv(path: Path, fieldnames: list[str], rows: list[dict]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, lineterminator="\n")
        writer.writeheader()
        writer.writerows(rows)


def _excel_sheet(ws, headers: list[str], rows: list[list]) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill

    ws.sheet_view.rightToLeft = True
    ws.append(headers)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E79")
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in rows:
        ws.append(row)
    for column in ws.columns:
        width = max((len(str(cell.value)) for cell in column if cell.value is not None), default=8)
        ws.column_dimensions[column[0].column_letter].width = min(max(10, width + 2), 60)
    ws.freeze_panes = "A2"


def _copy_values_sheet(target_wb, source_path: Path, sheet_name: str) -> None:
    import openpyxl

    source = openpyxl.load_workbook(source_path, read_only=True, data_only=True)
    if sheet_name not in source.sheetnames:
        source.close()
        return
    values = list(source[sheet_name].iter_rows(values_only=True))
    source.close()
    if not values:
        return
    ws = target_wb.create_sheet(sheet_name)
    headers = ["" if value is None else str(value) for value in values[0]]
    _excel_sheet(ws, headers, [[("" if v is None else v) for v in row] for row in values[1:]])


def build_excel(requirements, defects, road_rows, edge_rows, order_rows,
                scoring_rows, summary_rows) -> None:
    import openpyxl

    summary = {row["metric"]: row["value"] for row in summary_rows}
    correction_summary = [
        ["اصلاح‌شده", "شناسه EXT", "۱۶ ردیف فرمت/ساختار از EXT-01..16 به FMT-01..16 تغییر نام یافت؛ EXT-01..07 به‌عنوان فضای نام قابلیت در ext_crosswalk_v1_1.csv تعریف شد."],
        ["اصلاح‌شده", "QG-01..03", "از VERIFIED به PARTIALLY VERIFIED با mapping_status=ASSUMED تغییر یافت؛ شاهد رفتاری PASS در tpl_out.docx، شاهد شناسه وجود ندارد."],
        ["اصلاح‌شده", "چهار محور", "شدت، اولویت، مسدودکنندگی انتشار و وضعیت تأیید برای هر ۲۰ ایراد جدا شد."],
        ["افزوده‌شده", "D-02b", "به وظیفه P0-2b و آزمون پذیرش متصل شد."],
        ["افزوده‌شده", "D-12/D-13", "به وظایف P2-5 و P2-6 با آزمون پذیرش متصل شدند."],
        ["اصلاح‌شده", "وابستگی", "چرخه P1-2↔P1-6 حذف شد؛ ترتیب P1-0 → P1-5 → P1-6 → P1-1 برقرار شد."],
        ["اصلاح‌شده", "مسیرها", "scripts/verify_release.py وجود ندارد؛ جایش scripts/build_release.py --verify است. ai/prompts.py وجود ندارد؛ جایش ai/prompt_manager.py است."],
        ["اصلاح‌شده", "خطوط", "لنگرهای خطی کهنه با نام تابع/لنگر واقعی جایگزین شدند (جدول در addendum)."],
        ["حفظ‌شده", "امتیاز اصلی", f"امتیاز کیفی اصلی Method A = {summary['original_method_a']} از ۵ حفظ شد."],
        ["محاسبه‌شده", "حساسیت QG", f"با اعمال یک‌به‌یک اصلاح QG-01..03: {summary['sensitivity_total']} از ۵."],
        ["محاسبه‌شده", "پوشش الزامات", f"شاخص پوشش قابل‌بازتولید (Method B) = {summary['coverage_weighted']} از ۵ (معیار پوشش، نه آمادگی)."],
        ["حفظ‌شده", "تصمیم", "NOT READY FOR REAL ADMINISTRATIVE USE — تصمیم اصلی تغییر نکرد."],
    ]

    # FINAL_AUDIT_REGISTER_v1_1.xlsx
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("خلاصه اصلاح")
    _excel_sheet(ws, ["نوع", "موضوع", "توضیح"], correction_summary)

    req_headers = ["Requirement ID", "Original ID", "Namespace", "درخواست اولیه",
                   "فاز", "وضعیت تأیید", "وضعیت نگاشت", "مسدودکننده انتشار",
                   "شاهد کد", "شاهد اجرا", "ایراد", "وظیفه اصلاح", "آزمون پذیرش",
                   "فاصله", "شدت", "اقدام", "یادداشت"]
    req_rows = [[r["requirement_id"], r["original_id"], r["namespace"], r["title_fa"],
                 r["phase"], r["verification_status"], r["mapping_status"],
                 r["release_blocking"], r["source_location"], r["evidence_ids"],
                 r["defect_ids"], r["remediation_task"], r["acceptance_test"],
                 r["gap_fa"], r["severity"], r["action_fa"], r["notes"]]
                for r in requirements]
    _excel_sheet(wb.create_sheet("ماتریس الزامات"), req_headers, req_rows)

    defect_headers = ["ID", "عنوان", "شدت", "اولویت", "مسدودکننده انتشار",
                      "وضعیت تأیید", "فاز", "فایل", "لنگر", "شاهد",
                      "رفتار فعلی", "رفتار مورد انتظار", "اثر", "علت ریشه‌ای",
                      "وظیفه اصلاح", "اصلاح پیشنهادی", "آزمون پذیرش", "یادداشت نسخه اصلی"]
    defect_rows = [[d["defect_id"], d["title_fa"], d["severity"], d["priority"],
                    d["release_blocking"], d["verification_status"], d["phase"],
                    d["files"], d["anchors"], d["evidence_ids"], d["current_behavior"],
                    d["expected_behavior"], d["impact"], d["root_cause"],
                    d["remediation_task"], d["proposed_fix"], d["acceptance_test"],
                    d["original_note"]] for d in defects]
    _excel_sheet(wb.create_sheet("ثبت ایرادات"), defect_headers, defect_rows)

    _excel_sheet(
        wb.create_sheet("نگاشت EXT"),
        ["EXT ID", "موضوع", "منشأ", "نگاشت به FMT", "منبع کد", "شاهد/آزمون", "وضعیت"],
        [list(item) for item in EXT_CROSSWALK],
    )

    road_headers = ["ترتیب", "ID", "دسته", "عنوان", "چرا", "فایل‌ها", "وابستگی", "آزمون پذیرش", "ریسک"]
    _excel_sheet(wb.create_sheet("نقشه راه اصلاحات"), road_headers,
                 [[r["sequence"], r["task_id"], r["priority"], r["title_fa"], r["why_fa"],
                   r["files"], r["depends_on"], r["acceptance_test"], r["risk_fa"]]
                  for r in road_rows])

    _excel_sheet(wb.create_sheet("گراف وابستگی"),
                 ["وظیفه", "پیش‌نیاز"], [[e["task"], e["depends_on"]] for e in edge_rows])
    _excel_sheet(wb.create_sheet("ترتیب اجرا"),
                 ["ترتیب", "وظیفه"], [[o["order"], o["task"]] for o in order_rows])

    score_headers = ["حوزه", "وزن", "N", "VERIFIED", "PARTIALLY", "CODE-ONLY",
                     "UNVERIFIED", "FAILED", "اعتبار", "شاخص پوشش", "امتیاز پوشش ۰-۵"]
    _excel_sheet(wb.create_sheet("امتیازدهی"), score_headers,
                 [[r["domain"], r["weight"], r["N"], r["verified"], r["partially_verified"],
                   r["code_only"], r["unverified"], r["failed"], r["credit_sum"],
                   r["coverage_index"], r["coverage_score_0_5"]] for r in scoring_rows])
    _excel_sheet(wb.create_sheet("خلاصه امتیاز"),
                 ["سنجه", "مقدار"], [[r["metric"], r["value"]] for r in summary_rows])

    _copy_values_sheet(wb, AUDIT / "FINAL_AUDIT_REGISTER.xlsx", "دروازه ۱۷ مرحله")
    _copy_values_sheet(wb, AUDIT / "FINAL_AUDIT_REGISTER.xlsx", "ماتریس فازها")
    _copy_values_sheet(wb, AUDIT / "FINAL_AUDIT_REGISTER.xlsx", "شواهد اجرا")
    wb.save(AUDIT / "FINAL_AUDIT_REGISTER_v1_1.xlsx")

    # COMPLIANCE_MATRIX_v1_1.xlsx
    wb2 = openpyxl.Workbook()
    wb2.remove(wb2.active)
    _excel_sheet(wb2.create_sheet("خلاصه اصلاح"),
                 ["نوع", "موضوع", "توضیح"], correction_summary)
    _excel_sheet(wb2.create_sheet("ثبت ایرادات"), defect_headers, defect_rows)
    _excel_sheet(wb2.create_sheet("ماتریس الزامات"), req_headers, req_rows)
    _excel_sheet(wb2.create_sheet("نقشه راه اصلاحات"), road_headers,
                 [[r["sequence"], r["task_id"], r["priority"], r["title_fa"], r["why_fa"],
                   r["files"], r["depends_on"], r["acceptance_test"], r["risk_fa"]]
                  for r in road_rows])
    _excel_sheet(wb2.create_sheet("گراف وابستگی"),
                 ["وظیفه", "پیش‌نیاز"], [[e["task"], e["depends_on"]] for e in edge_rows])
    _excel_sheet(wb2.create_sheet("ترتیب اجرا"),
                 ["ترتیب", "وظیفه"], [[o["order"], o["task"]] for o in order_rows])
    _copy_values_sheet(wb2, AUDIT / "FINAL_AUDIT_REGISTER.xlsx", "دروازه ۱۷ مرحله")
    wb2.save(AUDIT / "COMPLIANCE_MATRIX_v1_1.xlsx")


def main() -> int:
    original = read_requirements()
    requirements = build_requirement_rows(original)

    # Requirement register
    req_fields = [
        "requirement_id", "original_id", "namespace", "title_fa", "phase",
        "verification_status", "mapping_status", "release_blocking",
        "source_location", "evidence_ids", "defect_ids", "remediation_task",
        "acceptance_test", "gap_fa", "severity", "action_fa", "notes",
    ]
    write_csv(AUDIT / "requirement_register_v1_1.csv", req_fields, requirements)

    # Corrected compliance matrix (original schema + correction columns)
    cm_rows = build_compliance_matrix_rows(original, requirements)
    cm_fields = [
        "Requirement ID", "Original ID", "درخواست اولیه", "فاز",
        "وضعیت v1", "وضعیت v1.1", "Mapping Status", "Release Blocking",
        "شاهد کد", "شاهد اجرا", "فاصله", "شدت", "اقدام",
        "Defect IDs", "Remediation Task", "Acceptance Test", "Correction Note",
    ]
    write_csv(AUDIT / "compliance_matrix_v1_1.csv", cm_fields, cm_rows)

    # Defect register
    defect_fields = [
        "defect_id", "title_fa", "severity", "priority", "release_blocking",
        "verification_status", "phase", "files", "anchors", "evidence_ids",
        "current_behavior", "expected_behavior", "impact", "root_cause",
        "remediation_task", "proposed_fix", "acceptance_test", "original_note",
    ]
    write_csv(AUDIT / "defect_register_v1_1.csv", defect_fields, DEFECTS)

    # Roadmap + dependency order (sequence comes from the acyclic topological order)
    tasks = [item[0] for item in ROADMAP]
    order = topo_sort(tasks, EDGES)
    sequence = {task: i for i, task in enumerate(order, 1)}
    road_fields = ["sequence", "task_id", "priority", "title_fa", "why_fa", "files",
                   "depends_on", "acceptance_test", "risk_fa"]
    road_rows = [
        dict(sequence=sequence[item[0]], **dict(zip(road_fields[1:], item)))
        for item in ROADMAP
    ]
    write_csv(AUDIT / "corrective_roadmap_v1_1.csv", road_fields, road_rows)

    edge_rows = [{"task": t, "depends_on": p} for t, p in EDGES]
    write_csv(AUDIT / "dependency_graph_v1_1.csv", ["task", "depends_on"], edge_rows)
    order_rows = [{"order": i, "task": t} for i, t in enumerate(order, 1)]
    write_csv(AUDIT / "dependency_order_v1_1.csv", ["order", "task"], order_rows)

    # EXT crosswalk
    write_csv(
        AUDIT / "ext_crosswalk_v1_1.csv",
        ["ext_id", "title_fa", "origin", "maps_to_fmt", "source_location",
         "evidence_or_test", "status"],
        [dict(zip(
            ["ext_id", "title_fa", "origin", "maps_to_fmt", "source_location",
             "evidence_or_test", "status"], item)) for item in EXT_CROSSWALK],
    )

    # Scoring
    scoring_rows, scoring_summary = build_scoring(requirements)
    write_csv(
        AUDIT / "scoring_recalculation_v1_1.csv",
        ["domain", "weight", "N", "verified", "partially_verified", "code_only",
         "unverified", "failed", "credit_sum", "coverage_index",
         "coverage_score_0_5"],
        scoring_rows,
    )
    summary_rows = [{"metric": k, "value": v} for k, v in scoring_summary.items()]
    write_csv(AUDIT / "scoring_summary_v1_1.csv", ["metric", "value"], summary_rows)

    # Traceability matrix: requirement -> defect -> evidence -> source -> task -> test
    trace_rows = []
    for req in requirements:
        defect = req["defect_ids"]
        trace_rows.append({
            "requirement_id": req["requirement_id"],
            "defect_id": defect or "—",
            "evidence_ids": req["evidence_ids"] or "—",
            "source_location": req["source_location"],
            "remediation_task": req["remediation_task"],
            "acceptance_test": req["acceptance_test"],
            "verification_status": req["verification_status"],
        })
    write_csv(
        AUDIT / "traceability_matrix_v1_1.csv",
        ["requirement_id", "defect_id", "evidence_ids", "source_location",
         "remediation_task", "acceptance_test", "verification_status"],
        trace_rows,
    )

    build_excel(requirements, DEFECTS, road_rows, edge_rows, order_rows,
                scoring_rows, summary_rows)

    print("wrote v1.1 registers")
    print(f"requirements={len(requirements)} defects={len(DEFECTS)} tasks={len(tasks)}")
    print("topological order:", " -> ".join(order))
    for key, value in scoring_summary.items():
        print(f"  {key}: {value}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
