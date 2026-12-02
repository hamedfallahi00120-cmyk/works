# P3-03 — Final Windows and Real-Data Acceptance Register

- **Readiness:** تأییدنشده — شواهد کافی نیست
- **Status code:** `unverified`
- **Generated:** 2026-12-02T19:16:15
- **Scenarios:** verified 1, partially verified 6, unverified 3, failed 0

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
- `git_head`: cf072c2b2aae06f31333aaeb069008293523f00e
- `application_version`: 0.7.0
- `release_stage`: Phase 07
- `manifest`: در دسترس نیست
- `manifest_version`: در دسترس نیست
- `manifest_commit`: در دسترس نیست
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
| 8 | استنتاج واقعی Qwen | VERIFIED | no | no |
| 9 | رابط دسکتاپ و چیدمان RTL | UNVERIFIED | no | no |
| 10 | سخت‌افزار و GPU Offload | UNVERIFIED | no | yes |

### کارپوشه‌های پنج‌ماهه تصادفات

- Status: **PARTIALLY VERIFIED**
- `domain` [pass]: accidents_synthetic.xlsx: دامنه «accident» (انتظار «accident»).
- `tables` [pass]: accidents_synthetic.xlsx: 1 جدول شناسایی شد.
- `period_months` [pass]: accidents_synthetic.xlsx: 5 ماه شناسایی شد.
- `accident_semantics` [pass]: accidents_synthetic.xlsx: 3 شاخص تصادف/فوتی/مجروح تفکیک شد.
- `quality_gate` [pass]: accidents_synthetic.xlsx: دروازه باز است (وضعیت: FAIL).
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### کارپوشه‌های پنج‌ماهه تخلفات

- Status: **PARTIALLY VERIFIED**
- `domain` [pass]: violations_synthetic.xlsx: دامنه «violation» (انتظار «violation»).
- `tables` [pass]: violations_synthetic.xlsx: 1 جدول شناسایی شد.
- `period_months` [pass]: violations_synthetic.xlsx: 5 ماه شناسایی شد.
- `quality_gate` [pass]: violations_synthetic.xlsx: دروازه باز است (وضعیت: FAIL).
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### گزارش/قالب Word تاریخی

- Status: **PARTIALLY VERIFIED**
- `docx_valid` [pass]: گزارش Word بازگشایی و معتبر شد.
- `rtl_sections` [pass]: 1 بخش راست‌به‌چپ.
- `placeholders` [pass]: 0 جایگاه حل‌نشده.
- `stale_figures` [pass]: 1 رقم ثابت منسوخ حذف شد.
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: `report.docx` sha256=`6759b7012842945a772149d001003822973a8d0a8d49f009cbbc04373f6ecf38`
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### PDF متنی

- Status: **PARTIALLY VERIFIED**
- `text_layer` [pass]: 35 نویسه از لایه متن استخراج شد.
- `no_ocr_needed` [pass]: 0 صفحه با OCR خوانده شد؛ PDF متنی نباید OCR لازم داشته باشد.
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### PDF اسکن‌شده (OCR)

- Status: **UNVERIFIED**
- `ocr_used` [unavailable]: موتور OCR یا زبان فارسی در این میزبان در دسترس نیست؛ مقدار صفر ثبت نمی‌شود.
- `ocr_confidence` [unavailable]: اطمینان OCR در دسترس نیست؛ صفر ثبت نمی‌شود.
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.

### گردش‌کار چندقالبی

- Status: **PARTIALLY VERIFIED**
- `workbooks_analyzed` [pass]: 1 کارپوشه تحلیل شد.
- `documents_read` [pass]: 2 سند پشتیبان خوانده شد.
- `source_unchanged` [pass]: گردش‌کار تأیید کرد که منبع تغییر نکرد.
- `quality_gate` [pass]: دروازه پوشه باز است (وضعیت: PASS).
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- evidence: `report.xlsx` sha256=`b0fb607032d688d3162ab7092849f36edd14185a1073cdc13c4c0935aa40639a`
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### دوره‌های شمسی/جلالی

- Status: **PARTIALLY VERIFIED**
- `periods` [pass]: 1 دوره شناسایی شد.
- `months` [pass]: 5 ماه شناسایی شد.
- `calendar` [pass]: 1 دوره شمسی و 0 دوره میلادی.
- `sources_unchanged` [pass]: هیچ فایل ورودی تغییر نکرد.
- limitation: ورودی «داده مالک» علامت نخورده است؛ این اجرا فقط سیم‌کشی و محاسبه را اثبات می‌کند، نه پذیرش فایل واقعی.

### استنتاج واقعی Qwen

- Status: **VERIFIED**
- `model_run` [pass]: وضعیت P3-02: «verified».
- `scenario_count` [pass]: 3 سناریوی مدل ثبت شد.
- `grounded_responses` [pass]: 3 از 3 پاسخ کامل و منطبق بود.
- `python_authority` [pass]: هیچ مقدار Python تغییر نکرد.
- `evidence_date` [pass]: شاهد در 2026-12-02T17:46:40 تولید شده است؛ تازگی آن با تاریخ اجرای ویندوز سنجیده شود.
- evidence: `P3_02_REAL_RUN_2026-12-02.json` sha256=`fe38625ac6e153a0ed6d25eba2939a436a4a0586bd5419d90f3ccf1320fdccca`

### رابط دسکتاپ و چیدمان RTL

- Status: **UNVERIFIED**
- `evidence` [unverified]: شاهد probe رابط کاربری ارائه نشد؛ رندر ویندوز تأییدنشده است.

### سخت‌افزار و GPU Offload

- Status: **UNVERIFIED**
- `hardware_report` [pass]: گزارش سخت‌افزار جمع‌آوری شد.
- `cpu` [pass]: CPU: مصرف 0.0% / 4 هسته منطقی.
- `ollama` [unavailable]: Ollama در دسترس نیست.
- `gpu_offload` [unavailable]: Offload تأییدنشده است؛ نبود VRAM یا مدل به صفر تبدیل نمی‌شود.
- `vram_not_invented` [pass]: VRAM: در دسترس نیست؛ مقدار ناموجود صفر ثبت نمی‌شود.
- `windows_host` [warning]: میزبان شاهد: .

## Register limitations

- شاهد خارجی (JSON) توسط مالک تولید و ارائه می‌شود؛ این رجیستر آن را بازبینی ساختاری می‌کند، نه امضای رمزنگاری‌شده.
- اجرای ویندوز، رندر Word، OCR، GPU و رابط دسکتاپ فقط با شاهد همان میزبان تأیید می‌شوند.
- فایل‌های خصوصی مالک هرگز در رجیستر کپی نمی‌شوند؛ فقط نام، اندازه و SHA-256 ثبت می‌شود.
- مقدار در دسترس نبودن هیچ‌گاه صفر ثبت نمی‌شود.
