# P3-03 — Final Windows and Real-Data Acceptance Register

- **Readiness:** تأییدنشده — شواهد کافی نیست
- **Status code:** `unverified`
- **Generated:** 2026-12-02T20:00:15
- **Scenarios:** verified 0, partially verified 7, unverified 3, failed 0

## Environment

- `system`: Linux
- `platform`: Linux-6.8.0-1055-gke-x86_64-with-glibc2.41
- `machine`: x86_64
- `python`: 3.13.15
- `is_windows`: False
- `application_version`: 0.7.0
- `release_stage`: Phase 07
- `packages`: {'openpyxl': '3.1.5', 'python-docx': '1.2.0', 'pdfplumber': '0.11.11', 'pytesseract': '0.3.13', 'PySide6': '6.12.1', 'psutil': '7.2.2'}

## Release identity

- `status`: unverified
- `git_head`: a9df0992493c219759fb158eed203d9f3812a928
- `application_version`: 0.7.0
- `release_stage`: Phase 07
- `manifest`: در دسترس نیست
- `manifest_version`: در دسترس نیست
- `manifest_commit`: در دسترس نیست
- `files`: در دسترس نیست
- `reason`: فایل RELEASE_MANIFEST.json در بسته نصب‌شده نیست؛ تطابق نسخه با کامیت انتشار تأیید نشد.

## Scenario register

| # | Scenario | Status | Owner data | Executed |
| --- | --- | --- | --- | --- |
| 1 | کارپوشه‌های پنج‌ماهه تصادفات | PARTIALLY VERIFIED | no | yes |
| 2 | کارپوشه‌های پنج‌ماهه تخلفات | PARTIALLY VERIFIED | no | yes |
| 3 | گزارش/قالب Word تاریخی | PARTIALLY VERIFIED | no | yes |
| 4 | PDF متنی | PARTIALLY VERIFIED | no | yes |
| 5 | PDF اسکن‌شده (OCR) | UNVERIFIED | no | yes |
| 6 | گردش‌کار چندقالبی | PARTIALLY VERIFIED | no | yes |
| 7 | دوره‌های شمسی/جلالی | PARTIALLY VERIFIED | no | yes |
| 8 | استنتاج واقعی Qwen | PARTIALLY VERIFIED | no | no |
| 9 | رابط دسکتاپ و چیدمان RTL | UNVERIFIED | no | no |
| 10 | سخت‌افزار و GPU Offload | UNVERIFIED | no | yes |

### کارپوشه‌های پنج‌ماهه تصادفات

- Status: **PARTIALLY VERIFIED**
- Purpose: استخراج، دوره، تفکیک تصادف/فوتی/مجروح و منبع هر عدد
- Required input: یک یا چند فایل Excel تصادفات
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 1; errors recorded: 0
- `warnings_recorded` [pass]: accidents_synthetic.xlsx: 1 هشدار تحلیل ثبت شد (متن هشدارها برای حفظ محرمانگی ذخیره نمی‌شود).
- `domain` [pass]: accidents_synthetic.xlsx: دامنه «accident» (انتظار «accident»).
- `tables` [pass]: accidents_synthetic.xlsx: 1 جدول شناسایی شد.
- `period_months` [pass]: accidents_synthetic.xlsx: 5 ماه شناسایی شد.
- `accident_semantics` [pass]: accidents_synthetic.xlsx: 3 شاخص تصادف/فوتی/مجروح تفکیک شد.
- `quality_gate` [pass]: accidents_synthetic.xlsx: دروازه باز است (وضعیت: FAIL).
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: در دسترس نیست
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### کارپوشه‌های پنج‌ماهه تخلفات

- Status: **PARTIALLY VERIFIED**
- Purpose: تشخیص دامنه تخلفات، دوره و مقایسه بدون جمع ناسازگار
- Required input: یک یا چند فایل Excel تخلفات
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 1; errors recorded: 0
- `warnings_recorded` [pass]: violations_synthetic.xlsx: 1 هشدار تحلیل ثبت شد (متن هشدارها برای حفظ محرمانگی ذخیره نمی‌شود).
- `domain` [pass]: violations_synthetic.xlsx: دامنه «violation» (انتظار «violation»).
- `tables` [pass]: violations_synthetic.xlsx: 1 جدول شناسایی شد.
- `period_months` [pass]: violations_synthetic.xlsx: 5 ماه شناسایی شد.
- `quality_gate` [pass]: violations_synthetic.xlsx: دروازه باز است (وضعیت: FAIL).
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: در دسترس نیست
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### گزارش/قالب Word تاریخی

- Status: **PARTIALLY VERIFIED**
- Purpose: حذف ارقام و سال‌های منسوخ، حفظ هویت و ساخت گزارش تازه
- Required input: یک قالب DOCX و یک فایل Excel
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 0; errors recorded: 0
- `docx_valid` [pass]: گزارش Word بازگشایی و معتبر شد.
- `rtl_sections` [pass]: 1 بخش راست‌به‌چپ.
- `placeholders` [pass]: 0 جایگاه حل‌نشده.
- `stale_figures` [pass]: 1 رقم ثابت منسوخ حذف شد.
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: `report.docx` sha256=`cce741fd7664359adeb10b5415be8a70caabdcb5fde3cbf68555f9760e3a2766`
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### PDF متنی

- Status: **PARTIALLY VERIFIED**
- Purpose: استخراج لایه متن بدون OCR ساختگی
- Required input: یک PDF دارای لایه متن
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 0; errors recorded: 0
- `text_layer` [pass]: 35 نویسه از لایه متن استخراج شد.
- `no_ocr_needed` [pass]: 0 صفحه با OCR خوانده شد؛ PDF متنی نباید OCR لازم داشته باشد.
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: در دسترس نیست
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### PDF اسکن‌شده (OCR)

- Status: **UNVERIFIED**
- Purpose: OCR واقعی با اطمینان ثبت‌شده؛ نبود موتور هرگز صفر نمی‌شود
- Required input: یک PDF اسکن‌شده واقعی
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 3; errors recorded: 0
- `ocr_used` [unavailable]: موتور OCR یا زبان فارسی در این میزبان در دسترس نیست؛ مقدار صفر ثبت نمی‌شود.
- `ocr_confidence` [unavailable]: اطمینان OCR در دسترس نیست؛ صفر ثبت نمی‌شود.
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: در دسترس نیست
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.

### گردش‌کار چندقالبی

- Status: **PARTIALLY VERIFIED**
- Purpose: پوشه ترکیبی Excel/Word/PDF بدون جمع عددی اسناد و بدون تغییر منبع
- Required input: یک پوشه شامل چند قالب
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 1; errors recorded: 0
- `workbooks_analyzed` [pass]: 1 کارپوشه تحلیل شد.
- `documents_read` [pass]: 2 سند پشتیبان خوانده شد.
- `source_unchanged` [pass]: گردش‌کار تأیید کرد که منبع تغییر نکرد.
- `quality_gate` [pass]: دروازه پوشه باز است (وضعیت: PASS).
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: `report.xlsx` sha256=`75ea0183224600c03de7bb3fdfa4c7d8cd522b2acc46458ef5c7b8135abe2896`
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### دوره‌های شمسی/جلالی

- Status: **PARTIALLY VERIFIED**
- Purpose: تشخیص ماه و سال شمسی و عدم تبدیل به دوره میلادی
- Required input: یک فایل Excel با دوره شمسی
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 1; errors recorded: 0
- `periods` [pass]: 1 دوره شناسایی شد.
- `months` [pass]: 5 ماه شناسایی شد.
- `calendar` [pass]: 1 دوره شمسی و 0 دوره میلادی.
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: در دسترس نیست
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### استنتاج واقعی Qwen

- Status: **PARTIALLY VERIFIED**
- Purpose: سه سناریوی مدل واقعی با ارقام مجاز و عدم تغییر محاسبات Python
- Required input: شاهد JSON از P3-02 یا اجرای زنده
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0, evidence_host=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41
- Warnings recorded: 0; errors recorded: 3
- `model_run` [pass]: وضعیت P3-02: «verified».
- `scenario_count` [pass]: 3 سناریوی مدل ثبت شد.
- `grounded_responses` [pass]: 3 از 3 پاسخ کامل و منطبق بود.
- `python_authority` [pass]: هیچ مقدار Python تغییر نکرد.
- `measured_tokens` [pass]: شمارش توکن خروجی برای همه سناریوها اندازه‌گیری شد.
- `model_identity` [pass]: مدل: qwen3.5:9b؛ هویت مدل تأیید شد.
- `evidence_host` [warning]: میزبان شاهد: Linux-6.8.0-1055-gke-x86_64-with-glibc2.41؛ پذیرش ویندوز فقط با شاهد ویندوز تأیید می‌شود.
- `evidence_date` [pass]: شاهد در 2026-12-02T17:46:40 تولید شده است؛ تازگی آن با تاریخ اجرای ویندوز سنجیده شود.
- evidence: `P3_02_REAL_RUN_2026-12-02.json` sha256=`fe38625ac6e153a0ed6d25eba2939a436a4a0586bd5419d90f3ccf1320fdccca`
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.
- limitation: A synthetic or sanitized workbook only exercises the pipeline; it is not acceptance of the owner's real files.
- limitation: Windows rendering, GPU placement and real Qwen quality remain owner-side checks.
- limitation: An `Unavailable` token count means Ollama did not return it; it is never replaced by an estimate.
- limitation: A model narrative is admitted only when every quoted number is in the Python allow-list.

### رابط دسکتاپ و چیدمان RTL

- Status: **UNVERIFIED**
- Purpose: پنجره واقعی، جهت راست‌به‌چپ، فونت فارسی و نبود جعبه سیاه
- Required input: شاهد JSON از probe رابط کاربری
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 0; errors recorded: 0
- `evidence` [unverified]: شاهد probe رابط کاربری ارائه نشد؛ رندر ویندوز تأییدنشده است.
- evidence: در دسترس نیست
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.

### سخت‌افزار و GPU Offload

- Status: **UNVERIFIED**
- Purpose: گزارش فقط‌خواندنی؛ Offload فقط با size_vram مثبت تأیید می‌شود
- Required input: شاهد JSON از --hardware-status
- Environment: system=Linux, platform=Linux-6.8.0-1055-gke-x86_64-with-glibc2.41, python=3.13.15, is_windows=False, application_version=0.7.0
- Warnings recorded: 4; errors recorded: 0
- `hardware_report` [pass]: گزارش سخت‌افزار جمع‌آوری شد.
- `cpu` [pass]: CPU: مصرف 0.0% / 4 هسته منطقی.
- `ollama` [unavailable]: Ollama در دسترس نیست.
- `gpu_offload` [unavailable]: Offload تأییدنشده است؛ نبود VRAM یا مدل به صفر تبدیل نمی‌شود.
- `vram_not_invented` [pass]: VRAM: در دسترس نیست؛ مقدار ناموجود صفر ثبت نمی‌شود.
- `windows_host` [warning]: میزبان شاهد: .
- evidence: در دسترس نیست
- limitation: این سناریو فقط با شاهد همان میزبان تأیید می‌شود؛ اجرای میزبان دیگر «تا حدی تأییدشده» است.

## Register limitations

- شاهد خارجی (JSON) توسط مالک تولید و ارائه می‌شود؛ این رجیستر آن را بازبینی ساختاری می‌کند، نه امضای رمزنگاری‌شده.
- اجرای ویندوز، رندر Word، OCR، GPU و رابط دسکتاپ فقط با شاهد همان میزبان تأیید می‌شوند.
- فایل‌های خصوصی مالک هرگز در رجیستر کپی نمی‌شوند؛ فقط نام، اندازه/تعداد و SHA-256 ثبت می‌شود.
- مقدار در دسترس نبودن هیچ‌گاه صفر ثبت نمی‌شود.
