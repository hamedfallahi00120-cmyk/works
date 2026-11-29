# پرامپت‌های اصلاحی مستقل

هر پرامپت برای اجرا در یک شاخه/جلسه مستقل طراحی شده است. ترتیب پیشنهادی:
P0-1 → P0-2 → P0-5 → P0-3 → P0-4 → P1-1 → P1-2 → P1-5 → P1-6 → P1-7 → P1-3 → P1-4 → P2/P3.
هیچ پرامپتی نباید قبل از تأیید گزارش ممیزی اجرا شود.

### پرامپت اجرایی P0-1 (مستقل)

```
هدف: مقایسه شاخص‌های ردیفی محاسبه‌شده در IndicatorPeriodReport باید در پاسخ درخواست و در گزارش XLSX/DOCX تحویل شود و دروازه کیفیت فقط تحویل واقعی را بپذیرد.

فایل‌ها:
- src/local_office_ai/app/workflow.py (پس از build_indicator_periods در خط ~532 و answer_request در ~575)
- src/local_office_ai/excel/data_qa.py (_comparison_answers / answer_request)
- src/local_office_ai/excel/report_writer.py و generic_report.py (شیت «پاسخ درخواست»)
- src/local_office_ai/quality/gate.py (_request_fulfillment)

قواعد:
1. برای هر IndicatorComparison با status=compared یک RequestAnswer(kind="comparison") بساز: مقدار پایه، مقدار مقایسه، اختلاف، درصد، آدرس دو سلول.
2. درصد صفر/غایب را None نگه دار؛ هرگز 0 نساز.
3. در gate، فقط مقایسه‌ای را بشمار که در request_answers یا ReportContent.tables حاضر است.
4. آزمون‌های موجود را نشکن؛ تست جدید برای yearcols اضافه کن که محتوای شیت و DOCX را بررسی کند.

معیار پذیرش:
- درخواست «مقایسه 1404 با 1403» روی جدول سال‌ستونی، ۴ ردیف مقایسه در «پاسخ درخواست» و در DOCX تولید کند.
- اگر مقایسه از گزارش حذف شود، REQUEST_FULFILLMENT=FAIL و exit=3.
- `python -m pytest tests -m "not requires_sample"` سبز بماند.
```

### پرامپت اجرایی P0-2 (مستقل)

```
هدف: حذف تناقض حکم جمع بین statistical_reconciliation و anomaly/accident_semantics.

فایل‌ها:
- src/local_office_ai/excel/statistical_reconciliation.py
- src/local_office_ai/app/workflow.py (ساخت anomaly از audits)
- src/local_office_ai/excel/accident_semantics.py

قواعد:
1. یک ComponentSetPolicy بساز که «والد احتمالی» را یک‌بار و برای همه موتورها حذف کند.
2. اگر والد حذف شد، anomaly نباید «مغایرت 120/240» بدهد؛ باید «والد حذف شد و جمع فرزندان مطابق است» بدهد.
3. اگر والد اثبات نشد، هر دو موتور باید WARNING بدهند، نه یکی PASS و یکی FAIL.
4. هیچ عددی اصلاح نشود؛ فقط حکم یکسان شود.

معیار پذیرش:
- برای sample_accident.xlsx فقط یک حکم درباره «جمع» در DOCX دیده شود.
- تست جدید: جمع با والد هم‌پوشان → یک verdict.
```

### پرامپت اجرایی P0-3 (مستقل)

```
هدف: گزارش partial/blocked نباید بدون مهر ابطال تحویل شود.

فایل‌ها:
- src/local_office_ai/app/workflow.py (پس از evaluate نهایی)
- src/local_office_ai/app/folder_workflow.py
- src/local_office_ai/reporting/docx_report_writer.py

قواعد:
1. اگر run_status در {PARTIALLY_COMPLETED, FAILED, BLOCKED} است، در صفحه اول DOCX بخش «وضعیت سند» با متن «این گزارش کامل/معتبر نیست» و دلیل مراحل FAIL درج شود.
2. برای XLSX، شیت «وضعیت سند» با همان متن.
3. اگر blocked است، فایل نوشته نشود یا با پسوند `.partial` ذخیره شود.
4. هیچ عددی تغییر نکند.

معیار پذیرش:
- اجرای `--request "مقایسه مرداد با شهریور"` روی sample_accident.xlsx: سند حاوی مهر «قابل انتشار نیست» باشد.
- تست جدید برای blocked/partial.
```

### پرامپت اجرایی P0-4 (مستقل)

```
هدف: بسته انتشار باید از HEAD نهایی ساخته شود و هش‌ها/آمار تست درست باشند.

فایل‌ها:
- scripts/build_release.py
- RELEASE_FILES.sha256
- RELEASE_MANIFEST.json

قواعد:
1. source_commit = HEAD فعلی.
2. RELEASE_FILES.sha256 در همان اجرا بازتولید شود.
3. test_evidence از آخرین اجرای CI همان commit گرفته شود.
4. اسکریپت تأیید: هر فایل باید هش مطابق داشته باشد؛ ۰ مغایر.

معیار پذیرش:
- `python scripts/verify_release.py` → 0 mismatch.
- آمار تست مانیفست با CI برابر باشد.
```

### پرامپت اجرایی P0-5 (مستقل)

```
هدف: فایل بدون جدول/داده نباید «گزارش معتبر» یا exit 0 بگیرد.

فایل‌ها:
- src/local_office_ai/quality/status.py (run_status_from_gate)
- src/local_office_ai/quality/gate.py (can_claim_valid_report)
- src/local_office_ai/app/workflow.py

قواعد:
1. اگر تعداد بلوک‌های استخراج‌شده صفر است یا extraction_completeness/data_quality در FAIL است:
   can_claim_valid_report=False و status=PARTIALLY_COMPLETED (exit 3) یا FAILED (exit 4).
2. هیچ خروجی «معتبر» نوشته نشود؛ در صورت نوشتن، مهر «قابل انتشار نیست» داشته باشد.
3. آزمون‌های موجود را نشکن؛ برای فایل بدون جدول تست جدید اضافه کن.

معیار پذیرش:
- textonly.xlsx → exit 3 یا 4، can_claim_valid_report=False.
- فایل عادی سالم → exit 0.
```

### پرامپت اجرایی P1-1 (مستقل)

```
هدف: مقایسه شاخص‌های مشترک بین دو فایل با دوره‌های متوالی (مثلاً مرداد و شهریور).

فایل: src/local_office_ai/excel/multi_source_engine.py (_cross_source_comparisons)
قواعد:
1. اگر دوره‌ها یکسان نیستند اما مجاور/متوالی‌اند، kind="period_change" با label دوره‌ها بساز.
2. هرگز دو فایل را جمع نکن؛ فقط مقایسه.
3. اگر دوره نامشخص است، WARNING بده و مقایسه نساز.
معیار پذیرش: دو فایل مرداد/شهریور → یک مقایسه با اختلاف و درصد.
```

### پرامپت اجرایی P1-2 (مستقل)

```
هدف: accident_semantics در چیدمان «شاخص در ردیف + یک ستون تعداد» کار کند.

فایل: src/local_office_ai/excel/accident_semantics.py
قواعد:
1. اگر indicator_periods.observations خالی بود، برچسب ردیف‌ها را با classify_indicator بسنج.
2. برای هر برچسب تصادف/فوتی/جرحی/خسارت، metric با kind و آدرس بساز.
3. اگر «فوتی» بدون «تعداد فوتی» بود، ambiguous ثبت کن.
معیار پذیرش: acc.xlsx → metrics غیرخالی و findings شامل missing casualty.
```

### پرامپت اجرایی P1-3 (مستقل)

```
هدف: UI دسکتاپ بتواند Word/قالب/AI الزامی را انتخاب و به workflow پاس دهد.

فایل‌ها:
- src/local_office_ai/ui/desktop/workers.py
- src/local_office_ai/ui/desktop/main_window.py
- src/local_office_ai/app/coordinator.py

قواعد:
1. انتخابگر قالب (XLSX/DOCX) و مسیر قالب اختیاری اضافه شود.
2. چک‌باکس «AI الزامی» به require_ai متصل شود.
3. هیچ کنترل بدون اتصال به workflow نباشد؛ مقدار پیش‌فرض سازگار بماند.
معیار پذیرش: UI → DOCX با قالب؛ require_ai بدون Ollama → وضعیت partial/پیام صریح.
```

### پرامپت اجرایی P1-4 (مستقل)

```
هدف: --folder اسناد Word/PDF/PPTX را بخواند و به‌عنوان supporting/pattern پردازش کند.

فایل‌ها:
- src/local_office_ai/app/folder_workflow.py (scan)
- src/local_office_ai/ui/cli.py

قواعد:
1. scan فقط xlsx/xlsm نباشد؛ docx/pdf/pptx را هم بپذیرد.
2. اسناد غیر Excel از DocumentReader خوانده شوند و در multi_source به‌عنوان supporting/pattern بیایند.
3. هرگز مقدار سند را به جمع Excel اضافه نکن.
معیار پذیرش: folder شامل xlsx+docx+pdf → هر سه در گزارش/شواهد؛ exit مطابق کیفیت.
```

### پرامپت اجرایی P1-5 (مستقل)

```
هدف: جدول «ماه در ردیف» به‌عنوان سری ماهانه شناخته شود.

فایل: src/local_office_ai/excel/period_integration.py (build)
قواعد:
1. اگر برگه یک ستون با برچسب‌های ماه شمسی (فروردین..اسفند) دارد و سال از نام/عنوان/ستون سال معتبر است،
   برای هر ردیف یک MonthCell با month_index بساز.
2. months را پر کن؛ granularity=month.
3. اگر برچسب‌ها ماه نیستند، رفتار قبلی حفظ شود.
معیار پذیرش: monthly.xlsx → months=[فروردین..تیر]؛ «بیشترین ماه» → اردیبهشت 150.
```

### پرامپت اجرایی P1-6 (مستقل)

```
هدف: موتور چندمنبعی شاخص‌های ردیفی تک‌ستونی را ببیند و تعارض را تشخیص دهد.

فایل: src/local_office_ai/excel/multi_source_engine.py (_profile_source)
قواعد:
1. SourceProfile.metrics را از indicator_periods/accident_semantics ردیفی هم بساز.
2. دو فایل با شاخص یکسان و مقدار متفاوت → SourceConflict با دو آدرس سلول.
3. هرگز مقدار دو فایل را جمع نکن؛ فقط مقایسه/تعارض.
معیار پذیرش: a.xlsx=500 و b.xlsx=520 → یک conflict؛ comparisons/decisions ثبت شود.
```

### پرامپت اجرایی P1-7 (مستقل)

```
هدف: درخواست «بیشترین/رتبه‌بندی» برای شاخص‌های ردیفی پاسخ بگیرد.

فایل‌ها:
- src/local_office_ai/excel/data_qa.py (answer_request)
- src/local_office_ai/quality/gate.py (_request_fulfillment)

قواعد:
1. ranking از indicator_periods/generic columns هم ساخته شود.
2. اگر داده کافی نیست، request_fulfillment=FAIL (نه WARNING) تا exit 3 شود.
3. هر رتبه باید منبع/آدرس داشته باشد.
معیار پذیرش: «بیشترین شاخص» → ردیف رتبه‌بندی با منبع؛ یا exit 3.
```

### پرامپت اجرایی P2/P3 (گروهی، مستقل)

```
هدف: بستن P2 (کیفیت/پایداری) و P3 (آینده) بدون تغییر رفتار اصلی.

دامنه:
- P2-1: کاهش except Exception و ثبت زمینه (D-10).
- P2-2: یکسان‌سازی درصد (D-11).
- P2-3: اصلاح نمایش پوشش (D-05).
- P2-4: Prompt Injection (D-15).
- P3-1: ادغام نویسندگان گزارش (D-14).
- P3-2: آزمون واقعی Qwen (سه سناریو).
- P3-3: پذیرش فایل‌های مالک روی ویندوز.

قواعد:
1. هر تغییر با تست regression همراه باشد.
2. خروجی clean/audit/analytical نباید بدون دلیل تغییر کند.
3. هیچ قابلیت جدیدی بدون شاهد اجرایی «تأییدشده» اعلام نشود.
معیار پذیرش: تست‌های عمومی سبز؛ خروجی نمونه‌ها یکسان یا با تغییر مستند.
```

---
