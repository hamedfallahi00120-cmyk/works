# پرامپت‌های اصلاحی مستقل — v1.1

این فایل نسخه اصلاح‌شده `CORRECTIVE_PROMPTS.md` است. نسخه v1 دست‌نخورده
می‌ماند. تغییرها:

- ترتیب اجرا مطابق گراف بدون چرخه (`dependency_order_v1_1.csv`).
- وظیفه پایه `P1-0` (استخراج مشترک شاخص ردیفی) اضافه شد.
- `P0-2b` (D-02b)، `P2-5` (D-12) و `P2-6` (D-13) اضافه شدند.
- `scripts/verify_release.py` ناموجود با `scripts/build_release.py --verify`
  جایگزین شد.
- `ai/prompts.py` ناموجود با `ai/prompt_manager.py` جایگزین شد.
- لنگرهای خطی با نام تابع/کلاس جایگزین شدند.
- چرخه `P1-2 ↔ P1-6` حذف شد؛ هر دو به `P1-0` وابسته‌اند.

ترتیب اجرا:

```
P0-1 → P0-2 → P0-2b → P0-4 → P0-5 → P0-3
→ P1-0 → P1-2 → P1-3 → P1-4 → P1-5 → P1-6 → P1-1 → P1-7
→ P2-1 → P2-2 → P2-3 → P2-4 → P2-5 → P2-6
→ P3-1 → P3-2 → P3-3
```

هیچ پرامپتی نباید پیش از تأیید این پیوست اجرا شود.

---

## P0-1 — اتصال مقایسه شاخص به پاسخ/گزارش (D-01)

```
هدف: مقایسه‌های IndicatorPeriodReport باید در «پاسخ درخواست» و در گزارش
XLSX/DOCX تحویل شوند و دروازه فقط تحویل واقعی را بپذیرد.

فایل‌ها:
- src/local_office_ai/app/workflow.py (پس از build_indicator_periods، حدود L532؛
  و answer_request در L575)
- src/local_office_ai/excel/data_qa.py (_comparison_answers، L225)
- src/local_office_ai/excel/report_writer.py و generic_report.py
- src/local_office_ai/quality/gate.py (_request_fulfillment، L1464)

قواعد:
1. برای هر IndicatorComparison با status=compared یک RequestAnswer(kind="comparison")
   بساز: مقدار پایه، مقدار مقایسه، اختلاف، درصد، آدرس دو سلول.
2. درصد صفر/غایب را None نگه دار؛ هرگز 0 نساز.
3. در gate فقط مقایسه‌ای را بشمار که در request_answers یا ReportContent.tables حاضر است.
4. آزمون‌های موجود را نشکن.

معیار پذیرش:
- yearcols.xlsx → ۴ ردیف مقایسه (۱۲۰۰/۱۳۵۰، ۱۲.۵٪) در XLSX و DOCX.
- حذف مقایسه از گزارش → REQUEST_FULFILLMENT=FAIL و exit 3.
- tests/test_phase06_quality_gates.py سبز بماند.
```

---

## P0-2 — یکسان‌سازی حکم جمع (D-02)

```
هدف: حذف تناقض حکم جمع بین statistical_reconciliation و anomaly/accident_semantics.

فایل‌ها:
- src/local_office_ai/excel/statistical_reconciliation.py
- src/local_office_ai/app/workflow.py (ساخت anomaly)
- src/local_office_ai/excel/accident_semantics.py (build_accident_semantics، L326)

قواعد:
1. یک ComponentSetPolicy بساز که «والد احتمالی» را یک‌بار و برای همه موتورها حذف کند.
2. اگر والد حذف شد، anomaly نباید «۱۲۰/۲۴۰» بدهد؛ باید «والد حذف شد و جمع فرزندان مطابق است» بدهد.
3. اگر والد اثبات نشد، هر دو موتور WARNING بدهند، نه یکی PASS و یکی FAIL.
4. هیچ عددی اصلاح نشود؛ فقط حکم یکسان شود.

معیار پذیرش:
- sample_accident.xlsx → فقط یک حکم درباره «جمع» در DOCX.
- proposed test_single_aggregation_verdict سبز شود.
```

---

## P0-2b — حذف ردیف والد از آمار توصیفی (D-02b)

```
هدف: آمار توصیفی نباید ردیف والد را با فرزندان جمع کند (۲۴۰/۶۰ به‌جای ۱۲۰/۴۰).

فایل‌ها:
- src/local_office_ai/excel/statistical_analysis.py
  (_profile_column، L549؛ _fill_numeric، L660)
- src/local_office_ai/app/workflow.py
- از ComponentSetPolicy مشترک P0-2 استفاده کن (وابستگی: P0-2)

قواعد:
1. مجموعه ردیف‌های آماری باید از همان سیاست والد/فرزندِ P0-2 بیاید.
2. اگر والد اثبات نشد، ستون «جمع‌پذیر نیست» علامت بخورد؛ جمع/میانگین به‌عنوان
   مقدار اداری ارائه نشود.
3. هیچ عددی دستکاری نشود؛ فقط مجموعه ردیف معتبر تغییر کند.

معیار پذیرش:
- sample_accident.xlsx → total=120 و mean=40 (یا علامت غیرجمع‌پذیر).
- هیچ گزارش با ۲۴۰ به‌عنوان جمع اداری منتشر نشود.
- proposed tests/test_generic_statistics.py::test_descriptive_stats_exclude_probable_parent
  سبز شود.
```

---

## P0-4 — بازتولید بسته انتشار (D-06)

```
هدف: بسته انتشار باید از HEAD نهایی ساخته شود و هش‌ها/آمار تست درست باشند.

فایل‌ها:
- scripts/build_release.py (تابع verify، L392)
- RELEASE_FILES.sha256
- RELEASE_MANIFEST.json

قواعد:
1. source_commit = HEAD فعلی.
2. RELEASE_FILES.sha256 در همان اجرا بازتولید شود.
3. test_evidence از آخرین اجرای CI همان commit گرفته شود.
4. اسکریپت تأیید موجود است؛ اسکریپت جداگانه نساز.

معیار پذیرش:
- python scripts/build_release.py --verify <archive> --expect-commit <sha> → 0 mismatch.
- آمار تست مانیفست با CI برابر باشد.
توجه: scripts/verify_release.py وجود ندارد؛ از دستور بالا استفاده کن.
```

---

## P0-5 — جلوگیری از موفقیت کاذب فایل بدون داده (D-16)

```
هدف: فایل بدون جدول/داده نباید «گزارش معتبر» یا exit 0 بگیرد.

فایل‌ها:
- src/local_office_ai/quality/status.py (run_status_from_gate، L127)
- src/local_office_ai/quality/gate.py (can_claim_valid_report)
- src/local_office_ai/app/workflow.py

قواعد:
1. اگر تعداد بلوک‌های استخراج‌شده صفر است یا extraction_completeness/data_quality
   در FAIL است: can_claim_valid_report=False و status=PARTIALLY_COMPLETED (۳)
   یا FAILED (۴).
2. هیچ خروجی «معتبر» نوشته نشود؛ در صورت نوشتن، مهر «قابل انتشار نیست» داشته باشد.
3. آزمون‌های موجود را نشکن.

معیار پذیرش:
- textonly.xlsx → exit 3 یا 4، can_claim_valid_report=False.
- فایل عادی سالم → exit 0.
```

---

## P0-3 — مهر/حذف گزارش ناقص (D-07)

```
هدف: گزارش partial/blocked نباید بدون مهر ابطال تحویل شود.

فایل‌ها:
- src/local_office_ai/app/workflow.py (run، L132)
- src/local_office_ai/app/folder_workflow.py (run، L239)
- src/local_office_ai/reporting/docx_report_writer.py
وابستگی: P0-5

قواعد:
1. اگر run_status در {PARTIALLY_COMPLETED, FAILED, BLOCKED} است، صفحه اول DOCX
   بخش «وضعیت سند» با متن «این گزارش کامل/معتبر نیست» و دلیل FAILها داشته باشد.
2. برای XLSX، شیت «وضعیت سند» با همان متن.
3. اگر blocked است، فایل نوشته نشود یا با پسوند .partial ذخیره شود.
4. هیچ عددی تغییر نکند.

معیار پذیرش:
- اجرای درخواست مقایسه ناموجود روی sample_accident.xlsx → سند حاوی مهر «قابل انتشار نیست».
- proposed test_partial_report_stamped سبز شود.
```

---

## P1-0 — استخراج مشترک شاخص ردیفی (پایه D-04/D-18/D-19)

```
هدف: یک استخراج واحد برای «شاخص در ردیف + یک ستون اندازه» بساز تا
accident_semantics، ranking و multi_source سه مسیر جدا نداشته باشند.

فایل‌ها:
- src/local_office_ai/excel/indicator_periods.py
- src/local_office_ai/excel/accident_semantics.py
- src/local_office_ai/excel/multi_source_engine.py

قواعد:
1. خروجی مشترک: indicator، value (Decimal)، label cell، value cell، unit، period.
2. شناسه/کلید زمانی هرگز measure نشود.
3. مقدار غایب None بماند؛ صفر نشود.
4. هیچ جمع بین منابع انجام نشود.

معیار پذیرش:
- acc.xlsx و a.xlsx/b.xlsx یک مشاهده شاخص ردیفی با آدرس سلول بدهند.
- proposed test_shared_row_indicator_extraction سبز شود.
```

---

## P1-2 — accident_semantics ردیفی (D-04)

```
هدف: accident_semantics در چیدمان «شاخص در ردیف + یک ستون تعداد» کار کند.

فایل‌ها:
- src/local_office_ai/excel/accident_semantics.py (build_accident_semantics، L326)
- src/local_office_ai/excel/indicator_periods.py (_collect_block، L409)
وابستگی: P1-0

قواعد:
1. اگر observations خالی بود، برچسب ردیف‌ها را با classify_indicator بسنج.
2. برای هر برچسب تصادف/فوتی/جرحی/خسارت، metric با kind و آدرس بساز.
3. اگر «فوتی» بدون «تعداد فوتی» بود، ambiguous ثبت کن؛ فوتی را با تعداد تلفات یکی نگیر.

معیار پذیرش:
- acc.xlsx → metrics غیرخالی و findings شامل missing casualty.
```

---

## P1-3 — اتصال گزینه‌های UI (D-08)

```
هدف: UI دسکتاپ بتواند Word/قالب/AI الزامی را انتخاب و به workflow پاس دهد.

فایل‌ها:
- src/local_office_ai/ui/desktop/workers.py (AnalysisWorker، L81؛ run، L110)
- src/local_office_ai/ui/desktop/main_window.py
- src/local_office_ai/app/coordinator.py

قواعد:
1. انتخاب‌گر قالب (XLSX/DOCX) و مسیر قالب اختیاری.
2. چک‌باکس «AI الزامی» به require_ai متصل شود.
3. هیچ کنترل بدون اتصال به workflow نباشد؛ پیش‌فرض سازگار بماند.

معیار پذیرش: UI → DOCX با قالب؛ require_ai بدون Ollama → partial/پیام صریح.
```

---

## P1-4 — CLI مجموعه اسناد/فرمت مختلط (D-09)

```
هدف: --folder اسناد Word/PDF/PPTX را بخواند و به‌عنوان supporting/pattern پردازش کند.

فایل‌ها:
- src/local_office_ai/app/folder_workflow.py (scan، L643)
- src/local_office_ai/ui/cli.py

قواعد:
1. scan فقط xlsx/xlsm نباشد؛ docx/pdf/pptx را هم بپذیرد.
   (run() از قبل documents و منابع صریح غیر-Excel را می‌پذیرد؛ شکاف در scan است.)
2. اسناد غیر Excel از DocumentReader خوانده شوند و در multi_source به‌عنوان
   supporting/pattern بیایند.
3. هرگز مقدار سند را به جمع Excel اضافه نکن.

معیار پذیرش: folder شامل xlsx+docx+pdf → هر سه در گزارش/شواهد.
```

---

## P1-5 — شناسایی ماه‌در‌ردیف (D-17)

```
هدف: جدول «ماه در ردیف» به‌عنوان سری ماهانه شناخته شود.

فایل: src/local_office_ai/excel/period_integration.py (PeriodIntegration.build، L738)
وابستگی: P1-0

قواعد:
1. اگر برگه یک ستون با برچسب ماه شمسی (فروردین..اسفند) دارد و سال از
   نام/عنوان/ستون سال معتبر است، برای هر ردیف یک MonthCell با month_index بساز.
2. months را پر کن؛ granularity=month.
3. اگر برچسب‌ها ماه نیستند، رفتار قبلی حفظ شود.
4. سال نامشخص/متناقض → ambiguous و هشدار صریح؛ حدس نزن.

معیار پذیرش: monthly.xlsx → months=[فروردین..تیر]؛ «بیشترین ماه» → اردیبهشت 150.
```

---

## P1-6 — پروفایل شاخص ردیفی چندمنبعی (D-19)

```
هدف: موتور چندمنبعی شاخص‌های ردیفی تک‌ستونی را ببیند و تعارض را تشخیص دهد.

فایل: src/local_office_ai/excel/multi_source_engine.py (_profile_source)
وابستگی: P1-0 (نه P1-2؛ چرخه v1 حذف شد)

قواعد:
1. SourceProfile.metrics را از استخراج مشترک شاخص ردیفی (P1-0) بساز.
2. دو فایل با شاخص یکسان و مقدار متفاوت → SourceConflict با دو آدرس سلول.
3. هرگز مقدار دو فایل را جمع نکن؛ فقط مقایسه/تعارض.

معیار پذیرش: a.xlsx=500 و b.xlsx=520 → یک conflict؛ comparisons/decisions ثبت شود.
```

---

## P1-1 — مقایسه دوره‌های متوالی بین فایل‌ها (D-03)

```
هدف: مقایسه شاخص‌های مشترک بین دو فایل با دوره‌های متوالی (مثلاً مرداد و شهریور).

فایل: src/local_office_ai/excel/multi_source_engine.py (_cross_source_comparisons، L541)
وابستگی: P1-5 و P1-6

قواعد:
1. اگر دوره‌ها یکسان نیستند اما مجاور/متوالی‌اند، kind="period_change" با label دوره‌ها بساز.
2. هرگز دو فایل را جمع نکن؛ فقط مقایسه.
3. اگر دوره نامشخص است، WARNING بده و مقایسه نساز.

معیار پذیرش: دو فایل مرداد/شهریور → یک مقایسه با اختلاف و درصد.
```

---

## P1-7 — رتبه‌بندی شاخص‌های ردیفی (D-18)

```
هدف: درخواست «بیشترین/رتبه‌بندی» برای شاخص‌های ردیفی پاسخ بگیرد.

فایل‌ها:
- src/local_office_ai/excel/data_qa.py (answer_request)
- src/local_office_ai/quality/gate.py (_request_fulfillment، L1464)
وابستگی: P1-5 و P1-0

قواعد:
1. ranking از شاخص ردیفی/ستون‌های generic هم ساخته شود.
2. اگر داده کافی نیست، request_fulfillment=FAIL (نه WARNING) تا exit 3 شود.
3. هر رتبه باید منبع/آدرس داشته باشد.

معیار پذیرش: «بیشترین شاخص» → ردیف رتبه‌بندی با منبع؛ یا exit 3.
```

---

## P2-1 — کاهش except Exception (D-10)

```
هدف: خطاهای خاموش قابل عیب‌یابی شوند.
فایل: src/**
قواعد: هر except محدود یا لاگ زمینه‌دار شود؛ رفتار عادی تغییر نکند.
معیار پذیرش: proposed test_no_broad_except_without_boundary.
```

## P2-2 — یکسان‌سازی درصد (D-11)

```
هدف: «۲۵ درصد» و «25%» یکسان شوند.
فایل: src/local_office_ai/excel/normalization.py (parse_number)
قواعد: مقدار خام حفظ شود؛ عدد بدون نشانه دستکاری نشود.
معیار پذیرش: proposed test_percentage_spellings.
```

## P2-3 — اصلاح نمایش پوشش (D-05)

```
هدف: شماره ردیف به‌عنوان روز نمایش داده نشود.
فایل‌ها: src/local_office_ai/excel/structure_intelligence.py (_coverage، L981)؛
        src/local_office_ai/excel/generic_report.py
قواعد: فقط با temporal key معتبر مقدار بده؛ در غیر این صورت «—».
معیار پذیرش: proposed test_coverage_renders_dash_without_temporal_key.
```

## P2-4 — Prompt Injection (D-15)

```
هدف: متن سند نتواند دستور تزریق کند.
فایل‌ها:
- src/local_office_ai/ai/context_builder.py
- src/local_office_ai/ai/prompt_manager.py   (نه ai/prompts.py؛ وجود ندارد)
قواعد: بلوک‌بندی داده/دستور، دستور سیستمی صریح، فیلتر الگو.
معیار پذیرش: proposed test_prompt_injection.
```

## P2-5 — انتقال بررسی output==input به پیش از تحلیل (D-12)

```
هدف: تحلیل تلف‌شده رخ ندهد.
فایل: src/local_office_ai/app/workflow.py (run؛ بررسی‌ها در L250 و L283)
قواعد: بررسی output==input به ابتدای run منتقل شود؛ هیچ خروجی پردازش نوشته نشود.
معیار پذیرش: same.xlsx → exit 2 پیش از تحلیل؛ بدون JSON پردازش.
```

## P2-6 — شمارش مقایسه‌ها در خلاصه پوشه (D-13)

```
هدف: خلاصه پوشه «شاخص 0» با ۴ مقایسه نشان ندهد.
فایل: src/local_office_ai/app/folder_workflow.py (شمارش L335؛ _folder_summary L807)
قواعد: شمارش شامل مقایسه‌های شاخص هم باشد؛ عدد ساختگی نساز.
معیار پذیرش: پوشه yearcols → خلاصه ۴ مقایسه.
```

## P3-1 — ادغام نویسندگان گزارش (D-14)

```
هدف: یک رندرکننده با آداپترها.
فایل‌ها: src/local_office_ai/reporting/*؛ src/local_office_ai/excel/*report*
قواعد: ReportContent → XlsxRenderer/DocxRenderer؛ خروجی clean/audit/analytical تغییر نکند.
معیار پذیرش: proposed test_renderer_parity.
```

## P3-2 — آزمون واقعی Qwen

```
هدف: مشارکت مدل با telemetry واقعی تأیید شود.
فایل‌ها: src/local_office_ai/ai/*
قواعد: سه سناریو (کوتاه، تحلیلی، چندفایلی)؛ بدون مدل، UNVERIFIED بماند.
معیار پذیرش: tests/test_real_ollama_phase02.py (opt-in) روی ویندوز مالک.
```

## P3-3 — پذیرش فایل‌های مالک

```
هدف: پذیرش ویندوز با فایل‌های واقعی.
وابستگی: P0-1؛ P0-2؛ P0-2b؛ P0-3؛ P0-4؛ P0-5؛ P3-2
قواعد: هیچ فایل مالک در مخزن ثبت نشود؛ شاهد اجرایی ویندوز ثبت شود.
معیار پذیرش: acceptance روی ویندوز مالک.
```
