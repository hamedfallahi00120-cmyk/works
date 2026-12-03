# بسته ممیزی فنی نهایی — Local Office AI (تک‌فایل)

این فایل تمام محتوای بسته ممیزی را در یک سند Markdown جمع می‌کند تا دانلود و
مطالعه آن بدون نیاز به ZIP یا Excel ممکن باشد.

| مورد | مقدار |
| :--- | :--- |
| مخزن | `hamedfallahi00120-cmyk/works` |
| شاخه | `main` |
| HEAD | `35021540b3fedba268ef3f049f500f13f208141d` |
| نسخه | `0.7.0` / Phase 07 |
| تاریخ | 2026-11-29 |
| امتیاز وزنی | **۲.۴۰ از ۵ (۴۸٪)** |
| تصمیم | **NOT READY FOR REAL ADMINISTRATIVE USE** |
| نقایص | ۲۰ |
| شواهد | ۲۸ |

> **توجه اصلاح AUDIT-01 (v1.1، ۲۰۲۶-۱۲-۰۳):** این بسته سابقه v1 است و
> دست‌نخورده می‌ماند. ناسازگاری‌های شناسه/وضعیت/وابستگی/امتیاز در
> `audit/AUDIT_01_CORRECTION_ADDENDUM.md` و رجیسترهای `*_v1_1.*` اصلاح شده‌اند.
> خلاصه: `EXT-01..16` فرمت/ساختار به `FMT-01..16` تغییر نام یافت؛ `QG-01..03`
> به `PARTIALLY VERIFIED` با نگاشت `ASSUMED` اصلاح شد؛
> `scripts/verify_release.py` وجود ندارد و جایش `scripts/build_release.py --verify`
> است؛ `ai/prompts.py` وجود ندارد و جایش `ai/prompt_manager.py` است. امتیاز
> اصلی `۲.۴۰/۵` و تصمیم `NOT READY` حفظ شده‌اند.

## فهرست

1. گزارش کامل (۲۱ بخش + پیوست‌ها)
2. ماتریس انطباق کامل (۱۱۹ الزام)
3. ثبت ایرادات کامل (۲۰ مورد)
4. نقشه راه اصلاحات P0–P3
5. دروازه ۱۷ مرحله

---

# بخش ۱ — گزارش کامل

# ممیزی فنی نهایی مستقل — Local Office AI

### ارزیابی پس از اجرای هفت فاز؛ تحلیل شکاف، شواهد اجرایی و برنامه اصلاح

| | |
| :--- | :--- |
| مخزن | `https://github.com/hamedfallahi00120-cmyk/works` |
| شاخه ممیزی‌شده | `main` |
| HEAD | `35021540b3fedba268ef3f049f500f13f208141d` — squash-merge درخواست #20 (Phase 07) |
| سر شاخه PR #20 | `ee3e826eae7a81d1e1d15f4eccf77ab6ccfb42e2` |
| تاریخ ممیزی | 2026-11-29 |
| نسخه گزارش | ۲ (بازبینی کامل؛ افزودن D-16..D-19 و E-19..E-27) |
| محیط اجرا | Linux container، Python 3.13.15، بدون Ollama، بدون Tesseract، بدون فایل‌های مالک |
| نوع ممیزی | READ-ONLY — هیچ فایل کد، تنظیم، وابستگی یا داده‌ای تغییر نکرد |
| خروجی | همین گزارش + `audit/FINAL_AUDIT_REGISTER.xlsx` |

> این ممیزی برای «تأیید موفقیت» انجام نشده است. هدف، پیدا کردن فاصله بین ادعا و رفتار واقعی است.
> هرجا شاهد اجرایی نبوده، صریحاً `UNVERIFIED` ثبت شده و هیچ نتیجه‌ای از روی وجود کد ساخته نشده است.

---

## 0. قواعد شواهد و محدوده واقعی

| برچسب | معنا در این گزارش |
| :--- | :--- |
| **VERIFIED** | در همین محیط اجرا شد و خروجی واقعی ثبت شده است. |
| **PARTIALLY VERIFIED** | بخشی اجرا شد؛ بخش دیگر فقط کد یا فقط تست واحد است. |
| **CODE-ONLY** | در کد وجود دارد، اما در مسیر واقعیِ این محیط اجرا نشد. |
| **UNVERIFIED** | شاهد کافی نیست (مدل واقعی، سخت‌افزار، فایل مالک، ویندوز). |
| **FAILED** | در آزمون واقعی همین محیط شکست خورد. |
| **NOT IMPLEMENTED** | پیاده‌سازی وجود ندارد. |
| **REGRESSION** | رفتار قبلی خراب شده است (در سطح تست یا رفتار). |

### چه چیزی در دسترس بود

- کد کامل مخزن در `main` و اجرای واقعی CLI/Workflow روی فایل‌های مصنوعی.
- اجرای کامل مجموعه تست عمومی (Linux).
- لاگ واقعی CI ویندوز از GitHub Actions (اجرای `46284335760`).

### چه چیزی در دسترس نبود (و بنابراین UNVERIFIED است)

- مدل واقعی `Ollama + Qwen` (هیچ مدلی در سندباکس نصب نیست).
- `Tesseract` و OCR واقعی.
- فایل‌های اداری واقعی مالک در `F:\work` (تصادفات، تخلفات، Word قدیمی).
- سخت‌افزار `AMD RX 580`، `LibreHardwareMonitor` و نمایش واقعی GPU Offload.
- رابط گرافیکی PySide6 (کتابخانه نصب است اما `libEGL.so.1` موجود نیست؛ پنجره باز نمی‌شود).
- محیط ویندوز مالک و `venv` آن.

> هر ادعایی درباره «کیفیت تحلیل Qwen روی اسناد واقعی» یا «پذیرش فایل‌های مالک» در این گزارش `UNVERIFIED` است، حتی اگر تست‌های واحد سبز باشند.

---

## 1. خلاصه اجرایی

پروژه از نظر **معماری** بلوغ قابل‌توجهی دارد: جداسازی استخراج، معناشناسی، تطبیق آماری، کنترل تکرار، دروازه کیفیت، گزارش‌سازی Word/Excel و لایه شواهد واقعی است. تست‌ها روی ویندوز سبز هستند و بسیاری از قواعد سخت‌گیرانه (Python تنها مرجع عدد، ممنوعیت صفر به‌جای داده غایب، ممنوعیت جمع ردیف‌های هم‌پوشان) در کد رعایت شده‌اند.

اما ممیزی پنج شکاف جدی پیدا کرد که ادعای «آماده استفاده اداری» را رد می‌کند:

1. **مقایسه دوره‌ای درخواستی محاسبه می‌شود اما در گزارش تک‌فایلی تحویل داده نمی‌شود؛ در همان حال دروازه کیفیت آن را «انجام‌شده» می‌شمارد.** (شاهد E-05)
2. **دو موتور مختلف در یک گزارش، درباره یک جمع، دو حکم متناقض می‌دهند:** یکی «مطابقت ۱۲۰ = ۱۲۰» (با حذف والد) و دیگری «مغایرت ۱۲۰ در برابر ۲۴۰» (با دوباره‌شماری والد). حکم دوم کاذب است. (شاهد E-09)
3. **دامنه تصادف و مقایسه شاخص‌های ردیفی، در چیدمان رایج «شاخص در ردیف + یک ستون اندازه» عملاً خالی می‌مانند**، چون به حداقل دو ستون دوره نیاز دارند. (شاهد E-06/E-08/E-26)
4. **فایل بدون هیچ جدول/داده، باز هم گزارش «معتبر» می‌گیرد:** `can_claim_valid_report=True`، وضعیت `completed_with_warnings`، خروجی ۰ و فایل گزارش نوشته می‌شود. (شاهد E-27)
5. **جدول ماه‌در‌ردیف (همه ماه‌ها در یک برگه) به‌عنوان ماهانه شناخته نمی‌شود:** `months=[]`، «۰ ماه» و رتبه‌بندی ماه ممکن نیست. (شاهد E-22)

به این‌ها اضافه می‌شود: **بسته انتشار ثبت‌شده با کد نهایی هم‌خوان نیست** (۱۸ هش فایل از ۲۲۴ فایل مغایر، و آمار تست ثبت‌شده ۵۴۸ در برابر ۵۶۲ واقعی CI). (شاهد E-04)

**امتیاز وزنی: ۲.۴۰ از ۵ (۴۸٪).** این امتیاز پایین نیست به‌خاطر نبود کد؛ پایین است به‌خاطر نبود شاهد اجرایی برای هسته هوش مصنوعی و فایل واقعی، و به‌خاطر سه مسیر «موفقیت کاذب/تحلیل ناقص» در تحویل.

**تصمیم نهایی: NOT READY FOR REAL ADMINISTRATIVE USE** — با یک استثنای محدود و تحت نظارت (بخش ۲۱).

---

## 2. شناسایی نسخه مورد ممیزی

| مورد | مقدار واقعی | شاهد |
| :--- | :--- | :--- |
| شاخه | `main` | `git rev-parse --abbrev-ref HEAD` |
| HEAD | `35021540b3fedba268ef3f049f500f13f208141d` | `git log -1` |
| پیام HEAD | «Phase 07 — Hardware monitoring, AI/UX transparency and stable-release fixes» | `git log -1` |
| PR #20 | closed و merged، merge_commit `3502154…`، head `ee3e826e…` | GitHub API |
| نسخه برنامه | `0.7.0` / `VERSION_LABEL_FA="۰.۷.۰"` / `RELEASE_STAGE="Phase 07"` | `src/local_office_ai/core/version.py` |
| Python سندباکس | 3.13.15 (`/usr/local/bin/python`) | `python --version` |
| Python CI | 3.14.7 روی `windows-latest` | `.github/workflows/python-ci.yml` |
| مانیفست | `Local-Office-AI_Integrated_Release_9a70cfe` | `RELEASE_MANIFEST.json` |
| `source_commit` مانیفست | `9a70cfe` | `RELEASE_MANIFEST.json` |
| آمار تست مانیفست | 548 passed / 4 skipped / 36 deselected | `RELEASE_MANIFEST.json → test_evidence` |
| آمار تست واقعی CI | **562 passed / 2 skipped / 38 deselected** | لاگ Actions `46284335760` |
| آمار تست سندباکس | 549 passed / 5 skipped / 36 deselected | اجرای pytest |

### 2.1 وضعیت درخت و مسیر اجرا

| مورد | مقدار |
| :--- | :--- |
| `git status --porcelain` | فقط `?? audit/` (خروجی ممیزی)؛ هیچ فایل ردیابی‌شده‌ای تغییر نکرد. |
| مسیر اجرای سندباکس | `/workspace/project/works/run_engine.py` → `src/local_office_ai` |
| Python سندباکس | `/usr/local/bin/python` 3.13.15 |
| مسیر اجرای هدف مالک | `F:\Local-Office-AI\run_engine.py` (طبق `DEPLOY.md`) |
| Python هدف مالک | `F:\Local-Office-AI\venv\Scripts\python.exe` (Python 3.14) — **UNVERIFIED در این محیط** |
| نسخه نصب‌شده مالک | **UNVERIFIED** — قابل خواندن از `F:\Local-Office-AI\RELEASE_MANIFEST.json` و `core/version.py` |
| اختلاف نصب با مخزن | **UNVERIFIED** — مخزن `0.7.0` است؛ نسخه نصب‌شده باید با همان فایل‌ها مقایسه شود |

### 2.2 وابستگی‌های واقعی سندباکس

| بسته | نسخه نصب‌شده | بازه `requirements` |
| :--- | :--- | :--- |
| openpyxl | 3.1.5 | `>=3.1,<4` |
| python-docx | 1.2.0 | `>=1.2.0,<2` |
| python-pptx | 1.0.2 | `>=1.0.2,<2` |
| PySide6 | 6.12.0 | `>=6.6,<7` |
| pypdfium2 | 5.15.2 | `>=5.15.2,<6` |
| pdfplumber | 0.11.11 | `>=0.11.11,<1` |
| Pillow | 13.0.0 | `>=13.0,<14` |
| pytesseract | 0.3.13 | `>=0.3.13,<0.4` |
| psutil | 7.2.2 | `>=5.9` |
| pytest | 9.2.0 | `>=8.0` |
| requests | **نصب نیست** | — |

> `requests` در محیط سندباکس نصب نیست، اما Ollama client از `urllib` استفاده می‌کند؛ بنابراین اجرای بدون `requests` ممکن است.

### 2.3 آخرین PRهای ادغام‌شده (GitHub API)

| PR | Merge commit | تاریخ | عنوان |
| :--- | :--- | :--- | :--- |
| #20 | `3502154` | 2026-11-29 | Phase 07 — Hardware monitoring, AI/UX transparency and stable-release |
| #19 | `b33e9a0` | 2026-11-29 | Phase 06 — quality gates, delivery status and end-to-end acceptance |
| #18 | `e129bc5` | 2026-11-29 | Phase 05 — Professional reporting and document generation |
| #17 | `cae8c32` | 2026-11-29 | Phase 04 — Multi-source intelligence and domain reasoning |
| #16 | `ec65f43` | 2026-11-29 | Phase 03 — multi-format ingestion and structured extraction |
| #15 | `5e67ff9` | 2026-11-29 | fix(ai): Phase 02 Ollama/Qwen reliability and honest AI status |
| #14 | `66124f5` | 2026-11-28 | chore(release): sync stabilized Local Office AI package |
| #13 | `9784d31` | 2026-11-28 | Prompt 05B: end-to-end acceptance and false-success prevention |
| #12 | `96f1e1a` | 2026-11-28 | Add central quality gate and auditable data provenance |
| #11 | `8f77c25` | 2026-11-28 | Prompt 04B — DOCX report writer and Persian RTL rendering |
| #10 | `4741a98` | 2026-11-27 | Add DOCX report output with template routing |
| #9 | `18fb3d4` | 2026-11-27 | Prompt 03B: prevent duplicate and overlapping aggregation |

### 2.4 تغییرات هر هفت فاز (خلاصه دامنه)

| فاز | دامنه تغییر |
| :--- | :--- |
| 02 | `ai/policies.py`, `budget.py`, `ollama_client.py`, `service.py`, `telemetry.py`, `analyzer.py`؛ think/num_ctx/num_predict/timeout/stream/empty/telemetry. |
| 03 | `ingestion/reader.py`, `records.py`؛ Excel/Word/PDF/PPTX/OCR، نقش ردیف، هدر تطبیقی، واحد، گزارش استخراج. |
| 04 | `domain_profiles.py`, `indicator_periods.py`, `multi_source_engine.py`, `quality/evidence.py`, `reasoning/pipeline.py`. |
| 05 | `reporting/specification.py`, `charts.py`, `docx_charts.py`, `fonts.py`, `template_rewrite.py`, `xlsx_report.py`, `multi_source.py`. |
| 06 | `quality/models.py`, `status.py`, `gate.py`, ۱۷ مرحله، exit code، دروازه پیش/پس‌تولید. |
| 07 | `ai/model_status.py`, `monitoring/gpu_backend.py`, `status_report.py`, `ui/desktop/*`, `core/version.py`, `scripts/build_release.py`, `Deploy_Update.bat`. |

### 2.5 آیا کدی که تست می‌شود همان کد اجراست؟

- CI ویندوز روی سر PR `ee3e826e` سبز شده است؛ `main` نتیجه squash-merge همان PR است (`3502154`). بنابراین کد `main` از نظر محتوا همان درخت تست‌شده است (با فرض squash بدون تغییر).
- اما `RELEASE_MANIFEST.json` از کامیت `9a70cfe` ساخته شده که **قبل از** سر نهایی PR است. به همین دلیل:
  - آمار تست مانیفست (۵۴۸) با CI (۵۶۲) نمی‌خواند.
  - ۱۸ فایل، از جمله `ai/model_status.py` و `monitoring/gpu_backend.py`، هش متفاوت با `RELEASE_FILES.sha256` دارند.
- نتیجه: **بسته انتشار ثبت‌شده، نماینده کد نهایی نیست.** این یک نقص «یکپارچگی انتشار» است، نه لزوماً نقص عملکرد.

---

## 3. ماتریس انطباق هفت فاز

| فاز | وضعیت کلی | شاهد اصلی | فاصله |
| :--- | :--- | :--- | :--- |
| **Phase 02 — AI Runtime/Qwen** | **CODE-ONLY / UNVERIFIED** | `ai/service.py`, `ai/ollama_client.py`, `ai/policies.py`, `ai/budget.py`, `ai/telemetry.py`؛ تست‌ها با سرور HTTP ساختگی | هیچ اجرای واقعی Qwen در CI یا سندباکس نیست. |
| **Phase 03 — Extraction** | **PARTIALLY VERIFIED** | تست‌های openpyxl/docx/pptx/pdf سبز؛ اجرای واقعی DOCX/PPTX/PDF مصنوعی؛ فارسی/تکرار/جمع | OCR/تصویر و فایل واقعی مالک UNVERIFIED؛ ماه‌در‌ردیف شناسایی نمی‌شود (D-17). |
| **Phase 04 — Multi-Source** | **PARTIALLY VERIFIED** | `multi_source_engine.py`, `semantic_matching.py`, `duplicate_control.py`, `indicator_periods.py`؛ duplicate و wide-table واقعی | چیدمان «شاخص در ردیف + یک ستون» هیچ metric/مقایسه/تعارض تولید نمی‌کند (D-19)؛ فایل‌های ماه‌به‌ماه مقایسه نمی‌شوند (D-03). |
| **Phase 05 — Reporting** | **PARTIALLY VERIFIED** | DOCX واقعی ۲۳ عنوان/۸ جدول/۲ نمودار؛ بازنویسی قالب کهنه (E-24)؛ Excel تحلیلی | مقایسه شاخص در گزارش تک‌فایلی تحویل نمی‌شود (D-01)؛ تناقض/دوباره‌شماری جمع (D-02/D-02b). |
| **Phase 06 — Quality Gates** | **PARTIALLY VERIFIED** | `quality/gate.py`, `quality/status.py`؛ exit code 0/2/3/5؛ `--require-ai` → ۳ | فایل بدون جدول → `can_claim_valid_report=True` و exit 0 (D-16)؛ دروازه «محاسبه» را با «تحویل» یکی می‌گیرد (D-01). |
| **Phase 07 — Hardware/UX/Release** | **PARTIALLY / UNVERIFIED** | `--hardware-status` صادقانه؛ CI ویندوز | GPU/LHM/Ollama واقعی و UI واقعی UNVERIFIED؛ مانیفست کهنه. |
| **Security & Reliability** | **PARTIALLY VERIFIED** | `.gitignore`، نوشتن اتمیک، عدم تغییر ورودی، مسیرهای localhost | ۷۸ `except Exception`؛ Prompt Injection صریحاً پوشش داده نشده. |

---

## 4. بازبینی معماری

### 4.1 نقاط قوت واقعی

- **تفکیک لایه‌ها:** `ingestion` → `excel` (detect/normalize/profile/stats/reconcile) → `quality` (gate/provenance) → `reporting` (content/writers) → `app` (workflow/coordinator) → `ui`.
- **مدل محتوای مشترک:** `reporting/specification.py::ReportContent` تنها پل بین تحلیل و رندر است؛ قالب Word هرگز منبع داده نمی‌شود.
- **نوشتن اتمیک:** `reporting/xlsx_report.py::_save_atomic` و `reporting/docx_report_writer.py::_save_atomic` فایل موقت می‌سازند، جایگزین می‌کنند و در `finally` پاک می‌کنند.
- **عدم تغییر ورودی:** در آزمون `--output` برابر ورودی، برنامه پیش از نوشتن متوقف شد و فایل ورودی سالم ماند.
- **درستی تبدیل شمسی:** `gregorian_to_jalali`/`jalali_to_gregorian` رفت‌وبرگشت درست است (E-15).

### 4.2 ضعف‌های معماری

| شناسه | موضوع | شاهد |
| :--- | :--- | :--- |
| A-01 | **چند نویسنده گزارش موازی** با پوشش محتوایی ناهمگون: `excel/report_writer.py` (clean/audit)، `excel/generic_report.py` (mixin)، `reporting/xlsx_report.py` (analytical)، `reporting/multi_source.py` (folder DOCX)، `reporting/docx_report_writer.py` (standalone)، `reporting/docx_writer.py` (template). | D-01: مقایسه شاخص در `multi_source.py:353` هست، در `report_writer.py`/`generic_report.py` نیست. |
| A-02 | **دو سیاست متفاوت انتخاب جزء جمع** بین `statistical_reconciliation.py` (ردیف والد احتمالی را کنار می‌گذارد) و سازنده anomaly/`accident_semantics` (همه ردیف‌ها را جمع می‌کند). | D-02، E-09. |
| A-03 | **دروازه کیفیت به «وجود محاسبه» تکیه می‌کند، نه «وجود تحویل».** | `quality/gate.py:1505-1550`. |
| A-04 | **۷۸ `except Exception`** در `src/` که برخی خطاها را به مقدار پیش‌فرض تبدیل می‌کنند. | `grep -rn "except Exception" src` → 78. |
| A-05 | **منطق موازی برای خواندن پوشه و مجموعه اسناد:** `folder_workflow.scan` فقط `.xlsx/.xlsm`؛ `document_set_workflow` جداگانه و فقط از UI. | D-09، E-07. |
| A-06 | **گزینه‌های UI کامل به موتور وصل نیستند:** `AnalysisWorker` فقط `use_ai/task/request/model` را پاس می‌دهد؛ `require_ai`، `output_format`، `template`، `profile` از UI قابل تنظیم نیستند. | `ui/desktop/workers.py:81-125`. |

### 4.3 Dead code / پارامتر بی‌استفاده / منطق تکراری

- `request_intent.requested_metrics` در آزمون واقعی، عبارت «مقایسه 1404 1403 بیشترین» را به‌عنوان شاخص ثبت کرد و `matched_metrics=['1403']` داد؛ یعنی تجزیه درخواست، سال را شاخص می‌بیند. این یک ضعف واقعی در «فهم درخواست» است، نه صرفاً کد مرده.
- `coverage.first_period/last_period` وقتی ستون زمانی وجود ندارد، شماره ردیف Excel را نگه می‌دارد و در شیت audit زیر عنوان «اولین روز/آخرین روز» چاپ می‌شود (D-05).
- `reporting/docx_writer.py` (template placeholder) و `docx_report_writer.py` (native) هر دو باقی مانده‌اند؛ این دو مسیر عمداً جدا هستند اما نگهداری دوگانه، ریسک واگرایی دارد.

---

## 5. بازبینی مسیرهای اجرای واقعی

### 5.1 Single File (CLI و UI)

| گام | ماژول/تابع | رفتار مشاهده‌شده |
| :--- | :--- | :--- |
| ورود CLI | `run_engine.py` → `ui/cli.py` | پارس آرگومان، resolve قالب. |
| ورود UI | `ui/desktop/main_window.py::_start_analysis` → `AnalysisWorker` | تک‌فایل Excel به `AnalysisWorker`. |
| هماهنگ‌کننده | `app/coordinator.py` → `app/workflow.py::run` | تحلیل کامل. |
| استخراج | `ingestion/reader.py`, `excel/*` | openpyxl واقعی. |
| معناشناسی | `semantic_classification.py`, `indicator_periods.py`, `accident_semantics.py` | نقش‌ها و مقایسه‌ها. |
| محاسبه | `statistical_analysis.py`, `statistical_reconciliation.py`, `duplicate_control.py` | Decimal. |
| درخواست | `ai/request_analyzer.py` → `excel/data_qa.py::answer_request` | فقط از `PeriodIntegration` (ماتریس ماهانه). |
| Qwen | `ai/analyzer.py` → `ai/service.py` | در این محیط خاموش/غایب. |
| دروازه | `quality/gate.py` | پیش‌تولید و پس‌تولید. |
| گزارش | `report_writer.py` یا `docx_report_writer.py` | XLSX/DOCX واقعی. |

**نتیجه:** مسیر کامل است، اما «پاسخ درخواست» برای جداول سال‌ستونی، مقایسه را از `indicator_periods` نمی‌گیرد (D-01).

### 5.2 Folder (CLI)

| گام | رفتار |
| :--- | :--- |
| اسکن | فقط `.xlsx/.xlsm` (`folder_workflow.py:643-660`). |
| تحلیل هر فایل | `workflow` تک‌فایل. |
| اسناد Word/PDF | فقط اگر `documents_paths` صریح داده شود (UI)، نه در `--folder`. |
| چندمنبعی | `multi_source_engine.analyze_multi_source`. |
| دروازه | `evaluate_folder`. |
| گزارش | XLSX کلاسیک/تحلیلی یا DOCX چندمنبعی. |

**شاهد E-07:** پوشه شامل `yearcols.xlsx` + `sample.docx` + `sample.pdf` فقط ۱ فایل را تحلیل کرد.

### 5.3 Document Set (UI)

- `app/document_set_workflow.py` با ۳ فایل (xlsx+docx+pdf) اجرا شد: `status=completed`، `gate=PASS`، هر سه فایل «تحلیل شد». (E-12b)
- این مسیر در CLI پرچم اختصاصی ندارد؛ فقط از UI قابل دسترسی است.

### 5.4 Qwen

- `ai/service.py` تنها نقطه ورود است؛ `OllamaClient` مستقیم از مسیر جدید صدا زده نمی‌شود.
- سیاست‌ها: `think`، `num_predict`، `num_ctx`، `keep_alive`، `stream` صریح.
- پاسخ خالی: یک retry با thinking خاموش، سپس `AIResponseError(kind="empty")`.
- در این محیط، هیچ فراخوانی واقعی انجام نشد. **UNVERIFIED**.

### 5.5 Background Workers

- `AnalysisWorker`, `FolderWorker`, `DocumentSetWorker` سیگنال‌محور هستند؛ ویجت در ترد کارگر لمس نمی‌شود. (کد + تست)
- `FolderWorker` مسیرهای انتخاب‌شده، `recursive`، `use_ai` و `model` را واقعاً پاس می‌دهد؛ اگر فایل غیر Excel انتخاب شود، به `DocumentSetWorkflow` می‌رود. (بازبینی کد `workers.py:157-191`)
- **D-08 اصلاح‌شده:** UI هیچ کنترل/پاس‌دادنی برای `output_format`، `template` یا `require_ai` ندارد؛ بنابراین «کنترل گمراه‌کننده» نیست، بلکه **نبود قابلیت** است. کاربر دسکتاپ نمی‌تواند Word/قالب انتخاب کند یا AI را الزامی کند.

### 5.6 ماتریس مسیرهای اجرایی (ده ویژگی)

| ویژگی | Single File | Folder | Document Set | UI | CLI |
| :--- | :--- | :--- | :--- | :--- | :--- |
| نقطه ورود | `workflow.run` | `folder_workflow.run` | `document_set_workflow.run` | `AnalysisWorker`/`FolderWorker` | `ui/cli.py` |
| ماژول‌ها | reader → detectors → stats → quality → report | + `multi_source_engine` | + `DocumentReader` | همان workflow | همان workflow |
| توابع اصلی | `run`, `answer_request`, `QualityGate.evaluate` | `run`, `analyze_multi_source`, `evaluate_folder` | `run`, `read_document` | `run` | `main` |
| فراخوانی Qwen | `AIAnalyzer.analyze` (اختیاری) | همان | همان + chat | `use_ai` | `--no-ai`/`--require-ai` |
| عملیات Python | Decimal stats/reconcile | + cross-file | + document extraction | همان | همان |
| اعتبارسنجی | ۱۷ مرحله | ۱۷ مرحله (folder) | ۱۷ مرحله | همان | همان |
| مدیریت خطا | `except` + warnings | همان + per-file | همان | worker.failed | exit code |
| خروجی | XLSX/DOCX | XLSX/DOCX | XLSX | مسیر پیش‌فرض | `--output` |
| ثبت گزارش | `logs/local_office_ai.log` | همان | همان | همان | همان |
| وضعیت نهایی | 0/3/4/5 | 0/3/4/5 | 0/3/4/5 | بنر وضعیت | exit code |

> شکاف‌ها: CLI `--folder` فقط xlsx می‌خواند (D-09)؛ UI قالب/الزام AI ندارد (D-08)؛ Document Set در CLI پرچم مستقل ندارد.

---

## 6. ممیزی مشارکت AI/Qwen

### 6.1 آنچه در کد تأیید شد

| مورد | وضعیت | شاهد |
| :--- | :--- | :--- |
| ارسال `think` | CODE-ONLY | `ai/ollama_client.py` |
| `num_predict` / `num_ctx` | CODE-ONLY | `ai/policies.py`, `ai/budget.py` |
| Streaming و non-streaming | CODE-ONLY | `ollama_client.py` |
| Timeout و طبقه‌بندی خطا | CODE-ONLY | `ollama_client.py` |
| پاسخ خالی = شکست | VERIFIED (تست) | `ai/service.py`, `tests/test_ollama_reliability.py` |
| Telemetry (مدل/توکن/زمان) | VERIFIED (تست) | `ai/telemetry.py` |
| اعتبارسنجی عدد مدل | VERIFIED (تست) | `ai/response_validator.py` |
| تفکیک Offline/AI | VERIFIED (CLI) | خروجی «تحلیل قاعده‌محور (بدون Qwen)» |
| مشارکت واقعی در گزارش | UNVERIFIED | هیچ اجرای واقعی Qwen نبود |

### 6.2 پرسش کلیدی: آیا Qwen واقعاً در استدلال دخالت می‌کند؟

- **در طراحی:** بله. `ai/context_builder.py` واقعیت‌های ساختاری، آماری، مقایسه‌ها، تصادف و چندمنبعی را می‌فرستد؛ `ai/analyzer.py` روایت را می‌گیرد؛ `response_validator` هر عدد ناخواسته را رد می‌کند.
- **در عمل این محیط:** قابل اثبات نیست. خروجی‌های واقعی همگی «قاعده‌محور» بودند. بنابراین نمی‌توان گفت Qwen «تحلیل» می‌کند یا فقط «خلاصه» می‌کند.
- **ریسک:** اگر Qwen فقط خلاصه کند، ارزش افزوده اصلی محصول محقق نشده است. این باید با سه سناریوی واقعی روی ویندوز سنجیده شود (بخش ۲۰).

### 6.3 نقاط ضعف مشاهده‌شده

- `requested_metrics` در درخواست «مقایسه 1404 با 1403 و بیشترین شاخص» به `['مقایسه 1404 1403 بیشترین']` و `matched_metrics=['1403']` رسید؛ یعنی فهم درخواست ضعیف است و «سال» را شاخص می‌بیند.
- در گزارش سال‌ستونی، «شاخص‌های هدف: 1403» چاپ شد که گمراه‌کننده است.

### 6.4 آزمون‌های ده‌گانه الزامی Phase 02

| # | آزمون | وضعیت در این محیط | توضیح |
| :--- | :--- | :--- | :--- |
| 1 | سؤال کوتاه | **UNVERIFIED** | بدون Qwen واقعی؛ فقط تست با سرور ساختگی. |
| 2 | سؤال تحلیلی پیچیده | **UNVERIFIED** | همان محدودیت. |
| 3 | تحلیل Excel | **PARTIALLY** | مسیر داده واقعی است؛ روایت مدل غایب. |
| 4 | تحلیل چندفایلی | **PARTIALLY** | `DocumentSetWorkflow` اجرا شد؛ Qwen غایب. |
| 5 | پاسخ طولانی | **UNVERIFIED** | `num_predict`/budget فقط کد است. |
| 6 | Context Overflow | **CODE-ONLY** | `ai/budget.py` و trim؛ بدون مدل واقعی. |
| 7 | قطع Ollama | **CODE-ONLY** | طبقه‌بندی خطا در `ollama_client.py`. |
| 8 | پاسخ خالی | **VERIFIED (تست)** | retry + `AIResponseError(kind="empty")`. |
| 9 | Timeout | **CODE-ONLY** | بدون مدل واقعی. |
| 10 | لغو درخواست | **CODE-ONLY** | `abort_event`/cancel در کد. |

> هیچ‌یک از ده سناریو با مدل واقعی اجرا نشد. ادعای «Qwen در تحلیل دخالت می‌کند» در این محیط قابل اثبات نیست.

### 6.5 اجرای واقعی مسیر شکست AI

| آزمون | فرمان | نتیجه |
| :--- | :--- | :--- |
| AI الزامی، Ollama غایب | `run_engine.py --file semantic.xlsx --require-ai` | دروازه: `FAIL 1`، وضعیت: «جزئی»، **exit 3**، «ادعای موفقیت کامل: خیر» (E-19) |

این آزمون نشان می‌دهد مسیر «AI الزامی و شکست‌خورده» به موفقیت کاذب منتهی نمی‌شود. اما مسیر «AI اختیاری و شکست‌خورده» (بدون `--require-ai`) طبق قرارداد `completed_with_warnings` و exit 0 است؛ این باید در گزارش با برچسب `AI_FAILED` صریح باشد.

### 6.6 قالب ثبت سه آزمون واقعی Qwen (برای مالک)

| فیلد | آزمون ۱ (کوتاه) | آزمون ۲ (تحلیلی پیچیده) | آزمون ۳ (چندفایلی) |
| :--- | :--- | :--- | :--- |
| Model | UNVERIFIED | UNVERIFIED | UNVERIFIED |
| Request ID | UNVERIFIED | UNVERIFIED | UNVERIFIED |
| Prompt Summary | — | — | — |
| Input Tokens | — | — | — |
| Output Tokens | — | — | — |
| Duration | — | — | — |
| Thinking Enabled | — | — | — |
| Response Status | — | — | — |
| AI Contribution | — | — | — |
| Validation Result | — | — | — |

> این جدول باید روی ویندوز مالک با مدل `Qwen3.5:9b` پر شود. تا آن زمان، مشارکت واقعی مدل `UNVERIFIED` است.

---

## 7. ممیزی استخراج

### 7.1 قالب‌ها

| قالب | وضعیت | شاهد |
| :--- | :--- | :--- |
| Excel (xlsx/xlsm) | **VERIFIED** | اجرای واقعی؛ نقش‌ها، جمع، کلید زمانی. |
| CSV | PARTIALLY | تست‌ها؛ اجرای واقعی محدود. |
| Word (docx) | **VERIFIED** (مصنوعی) | متن، جدول، هدر/فوتر استخراج شد. |
| PDF متنی | **VERIFIED** (مصنوعی) | `page_records` و متن. |
| PDF اسکن‌شده/OCR | **CODE-ONLY / UNVERIFIED** | Tesseract نصب نیست. |
| PowerPoint | **VERIFIED** (مصنوعی) | `slide_count`, متن. |
| تصاویر | **CODE-ONLY / UNVERIFIED** | OCR واقعی اجرا نشد. |

### 7.2 ساختار و نقش ردیف

- ردیف «جمع» از داده حذف شد: `row_count=4` برای ۴ ردیف داده + ۱ ردیف جمع. (E-14)
- `سال`/`ماه` به‌عنوان `is_temporal_key=True` شناخته شدند و میانگین نگرفتند. (E-14)
- `کد پرسنلی` به‌عنوان `is_identifier=True` شناخته شد و میانگین نگرفت. (E-14)
- جمع اعلامی ۳۲۰۰۰/۵۲ با محاسبه Python مطابق بود («۲ جمع اعلامی ... مطابق»).

### 7.3 ضعف‌ها

- **پوشش داده، شماره ردیف را «روز» چاپ می‌کند** وقتی ستون تاریخ وجود ندارد (D-05).
- OCR و تصویر بدون شاهد واقعی.
- فایل‌های مالک (چندبرگه‌ای، هدر چندردیفی واقعی) اجرا نشد.

### 7.4 نگاشت EXT-01..07 (ممیزی قبلی)

در مخزن، `docs/PHASE_03_DOCUMENT_INGESTION.md` فقط `EXT-01..EXT-03` را تعریف کرده است. برای پوشش کامل درخواست، سه مورد اول عیناً و چهار مورد بعدی بر اساس بندهای استخراج همان سند نگاشت شده‌اند:

> **اصلاح AUDIT-01:** این هفت `EXT` فضای نام **قابلیت** هستند. شانزده ردیف
> فرمت/ساختار که در v1 هم `EXT-01..16` نام داشتند، در v1.1 به `FMT-01..16`
> تغییر نام داده‌اند. crosswalk کامل در `audit/ext_crosswalk_v1_1.csv` است.

| ID | موضوع | وضعیت | شاهد |
| :--- | :--- | :--- | :--- |
| EXT-01 | جست‌وجوی تطبیقی هدر (بدون سقف ۲۰/۲۵) | **VERIFIED** | `sheet_analyzer.find_header` + تست‌های ۲۰/۳۰/۴۵ ردیف مقدمه. |
| EXT-02 | ادغام هدر merged و یک جدول از یک باند | **VERIFIED** | `detect_header_band` + `_drop_merge_overlaps` + تست. |
| EXT-03 | نقش‌های ردیف و محافظت شناسه | **VERIFIED** | اجرای E-14: کد پرسنلی بدون میانگین؛ ردیف جمع حذف. |
| EXT-04 | چندفرمت (Word/PDF/PPTX) | **VERIFIED (مصنوعی)** | E-12b: هر سه فایل خوانده شد. |
| EXT-05 | OCR / PDF اسکن‌شده / تصویر | **CODE-ONLY / UNVERIFIED** | Tesseract نصب نیست. |
| EXT-06 | استاندارد رکورد میانی + گزارش استخراج | **VERIFIED** | فایل‌های `*_extraction_report.json/.md` در اجرای آزمون تولید شد. |
| EXT-07 | داده تکراری/ناقص (گزارش، بدون حذف) | **VERIFIED** | `ingestion/records.py` + تست‌های duplicate/incomplete. |

### 7.5 پاسخ به شش پرسش هر قالب

| قالب | استخراج واقعی | حفظ ساختار | تشخیص درست داده | جمع/توضیح | منشأ | کیفیت OCR |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| Excel | VERIFIED | VERIFIED (هدر/ادغام/چندبرگه) | VERIFIED (فارسی/جمع/شناسه) | VERIFIED (جمع حذف) | VERIFIED (آدرس سلول) | — |
| CSV | PARTIALLY (تست) | PARTIALLY (تست) | PARTIALLY (تست) | PARTIALLY (تست) | VERIFIED | — |
| Word | VERIFIED (مصنوعی) | VERIFIED (ترتیب/جدول/هدر) | VERIFIED | VERIFIED | VERIFIED (page/table) | — |
| PDF متنی | VERIFIED (مصنوعی) | PARTIALLY (صفحه/متن) | VERIFIED | PARTIALLY | VERIFIED (page) | — |
| PDF اسکن‌شده | CODE-ONLY | UNVERIFIED | UNVERIFIED | UNVERIFIED | UNVERIFIED | UNVERIFIED |
| PowerPoint | VERIFIED (مصنوعی) | VERIFIED (اسلاید/جدول/چارت) | VERIFIED | PARTIALLY | VERIFIED (slide) | — |
| تصاویر | CODE-ONLY | — | UNVERIFIED | — | UNVERIFIED | UNVERIFIED |

> «VERIFIED (مصنوعی)» یعنی با فایل ساختگی در تست خودکار یا اجرای مستقیم همین محیط تأیید شد، نه با سند اداری مالک. OCR و تصویر هیچ شاهد اجرایی ندارند.

---

## 8. ممیزی صحت آماری

### 8.1 آزمون‌های مستقل انجام‌شده

| آزمون | نتیجه |
| :--- | :--- |
| میانگین مبلغ (۵۰۰۰،۷۰۰۰،۹۰۰۰،۱۱۰۰۰) | ۸۰۰۰ ✔ (ردیف جمع وارد نشد) |
| میانگین تعداد (۱۰،۱۲،۱۴،۱۶) | ۱۳ ✔ |
| کلید زمانی سال/ماه | بدون میانگین ✔ |
| کد پرسنلی | بدون میانگین ✔ |
| جمع اعلامی ۳۲۰۰۰/۵۲ | مطابق ✔ |
| تبدیل شمسی ۲۰۲۴-۰۳-۲۰ | ۱۴۰۳/۰۱/۰۱ ✔ |
| مقایسه سال‌ستونی تصادفات | ۱۲۰۰→۱۳۵۰، +۱۵۰، +۱۲٫۵٪ ✔ (داخلی) |
| مبنا صفر | درصد `None` (تست) ✔ |
| تقسیم بر صفر | محافظت‌شده (تست) ✔ |
| اعداد فارسی (۱۲۰، ۸، ۴۵) | جمع ۱۷۳، میانگین ۵۷٫۶۷، بدون invalid ✔ (E-21) |
| تشخیص جدول تکراری | ۱ گروه، `safe_to_aggregate=False`، تصمیم `blocked` ✔ (E-20) |
| جدول ماه‌در‌ردیف | `months=[]`، «۰ ماه»، granularity=year ✘ (E-22) |
| رتبه‌بندی «بیشترین شاخص» | پاسخ رتبه‌بندی ثبت نشد؛ gate WARNING؛ exit 0 ✘ (E-23) |

### 8.2 نقص‌های صحت

1. **تناقض حکم جمع** (D-02): در یک گزارش، `statistical_reconciliation` گفت «جمع اجزا ۱۲۰ با کل ۱۲۰ مطابقت دارد» (چون ردیف «تصادفات» را والد احتمالی دانست و کنار گذاشت)، اما anomaly/`accident_semantics` گفت «ثبت‌شده ۱۲۰ در برابر محاسبه ۲۴۰». حکم دوم کاذب است. (E-09)
2. **دوباره‌شماری والد در آمار توصیفی** (D-02b): `تعداد` با ۴ ردیف، `total=240` و `mean=60` داد، در حالی که با حذف والد (تصادفات) جمع ۱۲۰ و میانگین ۴۰ است. (E-18)
3. **درصد ناهمگون:** `parse_number("۲۵ درصد") == 25` ولی `parse_number("25%") == 0.25`؛ اگر جایی به‌عنوان نسبت استفاده شود، خطای ۱۰۰ برابری ممکن است. (D-11)
4. **مقایسه دوره‌های نامتجانس:** موتور semantic matching دوره‌های ناسازگار را `comparable=False` می‌کند (خوب)، اما در گزارش تک‌فایلی، مقایسه سال‌ستونی اصلاً تحویل نمی‌شود (D-01).
5. **ماه‌در‌ردیف:** جدول «ماه | تعداد» با ماه‌های فروردین..تیر و سال ۱۴۰۴ در سه چیدمان (نام برگه «1404»، «آمار 1404»، و ستون «سال») به‌عنوان ماهانه شناخته نشد؛ `months=[]` و «۰ ماه». (D-17/E-22)
6. **رتبه‌بندی:** درخواست «بیشترین شاخص/ماه» هیچ پاسخ رتبه‌بندی تولید نکرد؛ شیت «اعتبارسنجی داده» خودش هشدار «پاسخ رتبه‌بندی ثبت نشد» را چاپ کرد، اما وضعیت `completed_with_warnings` و exit 0 بود. (D-18/E-23)

### 8.3 بازمحاسبه مستقل گزارش نمونه (sample_accident.xlsx)

| کمیت | مقدار در گزارش | بازمحاسبه مستقل | حکم |
| :--- | :--- | :--- | :--- |
| جمع ۴ ردیف | ۲۴۰ | ۱۲۰+۸+۴۵+۶۷ = ۲۴۰ | محاسبه درست، اما **والد دوباره شمرده شده** |
| میانگین ۴ ردیف | ۶۰ | ۲۴۰/۴ = ۶۰ | درست ریاضی، نادرست تحلیلی |
| جمع بدون والد | — | ۸+۴۵+۶۷ = ۱۲۰ | باید مبنای گزارش باشد |
| میانگین بدون والد | — | ۱۲۰/۳ = ۴۰ | باید مبنای گزارش باشد |
| میانه | ۵۶ | (۴۵+۶۷)/۲ = ۵۶ | ✔ |
| انحراف معیار نمونه | ۴۶٫۸۳ | √(۶۵۷۸/۳) = ۴۶٫۸۳ | ✔ |
| سهم تصادفات | ۵۰٪ | ۱۲۰/۲۴۰ = ۵۰٪ | درست نسبت به جمع دوباره‌شمرده |
| سهم خسارت | ۲۷٫۹۲٪ | ۶۷/۲۴۰ = ۲۷٫۹۲٪ | درست نسبت به جمع دوباره‌شمرده |

> نتیجه: موتور Decimal دقیق است؛ خطا در **انتخاب مجموعه ردیف‌ها** است، نه در حساب.

---

## 9. ممیزی هوشمندی چندمنبعی

| قابلیت | وضعیت | شاهد |
| :--- | :--- | :--- |
| تشخیص دامنه | PARTIALLY | `acc.xlsx` → `domain=accident`، اما `metrics=[]`. (E-08) |
| تطبیق معنایی ستون | VERIFIED (تست) | `semantic_matching.py` + ۲۴ تست. |
| تطبیق دوره | PARTIALLY | فقط با ≥۲ ستون دوره. |
| شاخص سالانه | VERIFIED (داخلی) | ۴ مقایسه برای yearcols. |
| شاخص ماهانه | PARTIALLY | ماتریس ماهانه فقط وقتی برچسب ردیف واقعاً ماه باشد. |
| تحلیل تصادفات | PARTIALLY | در چیدمان ردیفی تک‌ستونی خالی. |
| Duplicate Control | VERIFIED (تست) | `duplicate_control.py`. |
| Statistical Reconciliation | VERIFIED (تست) | اما تناقض حکم (D-02). |
| Parent/Child Overlap | PARTIALLY | حذف والد احتمالی، ولی بدون اثبات. |
| دسته «سایر» | VERIFIED (تست) | دو برچسب هم‌پوشان جمع نمی‌شوند. |
| تناقض منابع | PARTIALLY | `SourceConflict` با آدرس سلول. |
| Missing Data | VERIFIED | `None` می‌ماند، صفر نمی‌شود. |
| Source Provenance | VERIFIED (تست) | `ProvenanceLedger`. |
| Evidence Package | VERIFIED (تست) | `quality/evidence.py`. |
| Domain Parity (Single/Folder/DocumentSet) | **FAILED در عمل** | Single-file مقایسه را تحویل نمی‌دهد؛ Folder DOCX می‌دهد؛ DocumentSet جداگانه. |

### 9.1 آزمون سه فایل واقعی

فایل‌های `F:\work` (تصادفات پنج‌ماهه، تخلفات پنج‌ماهه، Word قدیمی) در این محیط موجود نیستند. اجرای آن‌ها **UNVERIFIED** است و باید روی ویندوز مالک انجام شود. هیچ داده خصوصی به مخزن منتقل نشد.

### 9.2 محدودیت کلیدی

`excel/indicator_periods.py:409-424` صریحاً می‌گوید اگر کمتر از دو ستون دوره باشد، بلوک رد می‌شود. `excel/accident_semantics.py:326-379` هم به همان `observations` یا به ستون‌های برچسب‌دار تصادف وابسته است. نتیجه: چیدمان رایج «شاخص | تعداد» هیچ مقایسه یا تفکیک تلفات تولید نمی‌کند.

### 9.3 آزمون واقعی تعارض بین دو منبع (D-19)

دو فایل `a.xlsx` و `b.xlsx` با برگه یکسان «مرداد 1404»، شاخص یکسان «تصادفات» و مقادیر **۵۰۰** و **۵۲۰** ساخته شد. نتیجه اجرای پوشه:

| مورد | نتیجه |
| :--- | :--- |
| `SourceProfile.metrics` | `[]` برای هر دو فایل |
| `SourceProfile.periods` | `[]` (با اینکه نام برگه «مرداد 1404» است) |
| `comparisons` | ۰ |
| `conflicts` | `[]` |
| یادداشت منبع | «هیچ شاخص عددی قابل مقایسه در این منبع شناسایی نشد.» |
| دروازه | `cross_source_reconciliation=FAIL`، `request_fulfillment=FAIL`، `partially_completed`، exit 3 |

یعنی دروازه صادق است، اما **موتور چندمنبعی اصلاً شاخصی نمی‌بیند** و تعارض ۵۰۰/۵۲۰ را تشخیص نمی‌دهد. این نقص در سطح قابلیت است، نه در سطح گزارش. (E-26)

---

## 10. ممیزی گزارش‌دهی

### 10.1 Word

| مورد | وضعیت | شاهد |
| :--- | :--- | :--- |
| ساختار حرفه‌ای | VERIFIED | ۲۳ عنوان: مقدمه، دامنه، خلاصه اجرایی، منابع، تحلیل آماری، جداول، پاسخ، کنترل تکرار، کیفیت، تطبیق، نمودار، یافته‌ها، هشدارها، پیشنهادها، نتیجه‌گیری، یادداشت‌ها، محدودیت‌ها، منابع. |
| جدول فارسی/RTL | VERIFIED | `w:bidiVisual` و تست‌ها. |
| Header/Footer و شماره صفحه | VERIFIED | `word/header1.xml`, `word/footer1.xml`, فیلد PAGE. |
| نمودار بومی | VERIFIED | `word/charts/chart101.xml`, `chart102.xml`. |
| تاریخ/دوره | VERIFIED | «تاریخ گزارش: 1405/09/08» درست. |
| حذف مناسبت منسوخ | **VERIFIED (اجرا)** | قالب حاوی «۱۴۰۲» و «هفته دولت» → هر دو حذف شدند؛ سال جاری جایگزین شد. (E-24) |
| اعتبارسنجی عدد | VERIFIED (تست) | `docx_validation.py`. |
| **هشدار وضعیت جزئی در سند** | **FAILED** | سند partial هیچ مهر «نامعتبر/جزئی» ندارد (D-07). |

### 10.2 Excel

| مورد | وضعیت |
| :--- | :--- |
| clean: پاسخ/داشبورد/خلاصه/شناسنامه/اعتبارسنجی/موارد بررسی | VERIFIED |
| audit: ۳۵ شیت فنی | VERIFIED |
| analytical: داده خام/نرمال/نمودار/شواهد | VERIFIED (تست) |
| **مقایسه شاخص‌های ردیفی در تک‌فایل** | **FAILED** (D-01) |
| تناقض حکم جمع | **FAILED** (D-02) |

### 10.3 کنترل ویژه: مقایسه اعداد Word/Excel با Python

- اعداد DOCX از `ReportContent` می‌آیند و `validate_docx_output` هر عدد غیرمجاز را رد می‌کند (تست tamper سبز).
- اما «عدد درست» با «تحویل درست» یکی نیست: مقایسه درست محاسبه شد و در سند نیامد.

### 10.4 آزمون قالب کهنه (اجرا)

قالب مصنوعی حاوی عنوان «گزارش سال 1402»، جمله «به مناسبت هفته دولت» و `{{content}}` ساخته شد؛ سپس با `--format docx --template` روی `sample_accident.xlsx` اجرا شد:

| بررسی | نتیجه |
| :--- | :--- |
| «1402» در خروجی | حذف شد ✔ |
| «هفته دولت» در خروجی | حذف شد ✔ |
| سال جاری (1404/1405) | موجود شد ✔ |
| `{{content}}` | با ۱۵۴ پاراگراف و ۸ جدول جانشین شد ✔ |
| وضعیت | exit 0، `VERIFIED` (E-24) |

> نتیجه: قالب کهنه فقط «جایگزینی عدد» نشده است؛ محتوای منسوخ حذف و محتوای تازه ساخته می‌شود. این یکی از قوی‌ترین نقاط مثبت است.

---

## 11. ممیزی دروازه کیفیت

### 11.1 آنچه تأیید شد

- ۱۷ مرحله، `PASS/WARNING/FAIL`، `blocking_failures`، `can_claim_valid_report`.
- `RunStatus`: `COMPLETED`, `COMPLETED_WITH_WARNINGS`, `PARTIALLY_COMPLETED`, `FAILED`, `BLOCKED`.
- Exit codes: 0/0/3/4/5، `USAGE=2`؛ وضعیت ناشناخته هرگز ۰ نیست.
- دروازه پیش‌تولید مسدودکننده، پیش از نوشتن متوقف می‌شود (تست + کد).
- AI ناموفقِ الزامی → `PARTIALLY_COMPLETED` (۳)، نه موفقیت.
- مقایسه درخواستی بدون مقایسه → `REQUEST_FULFILLMENT=FAIL` → `partial` (۳).

#### 11.1.1 هفده مرحله در یک اجرای واقعی (`tpl_out.docx`)

| # | مرحله | وضعیت | خلاصه |
| :--- | :--- | :--- | :--- |
| ۱ | `source_availability` | PASS | فایل منبع موجود و قابل دسترسی است. |
| ۲ | `source_integrity` | PASS | فایل منبع پس از پردازش تغییر نکرده است. |
| ۳ | `file_readability` | PASS | ۲ برگه خوانده شد. |
| ۴ | `extraction_completeness` | PASS | ۲ برگه و ۲ بلوک استخراج شد. |
| ۵ | `block_detection` | PASS | ۲ بلوک با مرز مشخص تشخیص داده شد. |
| ۶ | `period_identification` | PASS | ۵ منبع دوره شناسایی شد. |
| ۷ | `semantic_classification` | PASS | ۶ فیلد طبقه‌بندی شد. |
| ۸ | `data_quality` | PASS | کیفیت داده: PASS. |
| ۹ | `statistical_validity` | WARNING | ۲ رابطه آماری بررسی شد. |
| ۱۰ | `duplicate_detection` | WARNING | ۰ گروه تکراری و ۲ رابطه دسته ثبت شد. |
| ۱۱ | `cross_source_reconciliation` | PASS | تحلیل تک‌منبعی؛ تجمیع بین‌فایلی انجام نشد. |
| ۱۲ | `provenance_completeness` | PASS | ۲۴ مقدار مهم با شواهد منبع ثبت شد. |
| ۱۳ | `ai_participation` | PASS | تحلیل مدل درخواست نشد؛ خروجی قاعده‌محور. |
| ۱۴ | `request_fulfillment` | PASS | درخواست مشخصی ثبت نشد؛ تحلیل استاندارد. |
| ۱۵ | `output_format` | PASS | قالب خروجی Word معتبر است. |
| ۱۶ | `document_integrity` | PASS | سند نهایی بازخوانی و اعتبارسنجی شد. |
| ۱۷ | `report_completeness` | PASS | کامل بودن گزارش نهایی بررسی شد. |

> **QG-01..03:** در سند اصلی نام توصیفی نداشتند؛ نگاشت شفاف این ممیزی بر اساس ترتیب ثابت ۱۷ مرحله: QG-01 = دسترس‌پذیری منبع، QG-02 = یکپارچگی منبع، QG-03 = خوانایی فایل. این نگاشت فرضی است و در Excel با همین برچسب ثبت شده است.
>
> **اصلاح AUDIT-01:** چون نگاشت فرضی است، وضعیت این سه ردیف در v1.1
> `PARTIALLY VERIFIED` با `mapping_status=ASSUMED` است. بازمحاسبه در
> `scoring_recalculation_v1_1.csv` آمده است.

### 11.2 آزمون‌های سناریویی

| سناریو | نتیجه واقعی |
| :--- | :--- |
| Qwen شکست بخورد (غیر الزامی) | `AI_FAILED` غیرمسدودکننده → `completed_with_warnings`، exit 0. |
| Qwen الزامی شکست بخورد | `partial`، exit 3 (اجرای واقعی E-19). |
| درخواست مقایسه، بدون مقایسه | `partial`، exit 3 (E-06). |
| **استخراج ناقص (فایل بدون جدول)** | **`can_claim_valid_report=True`، `completed_with_warnings`، exit 0، فایل نوشته شد** (E-27/D-16). |
| Word خراب | تولیدکننده پیش از تحویل اعتبارسنجی می‌کند؛ قالب خراب exit 2 (E-11). |
| عدد بدون منبع | `validate_docx_output` رد می‌کند (تست). |
| **مقایسه محاسبه‌شده اما تحویل‌نشده** | **دروازه PASS/WARNING می‌دهد** (D-01). |

### 11.3 نقص‌ها

- **D-01 (CRITICAL):** `_request_fulfillment` تعداد `indicator_comparisons` را می‌شمارد (`gate.py:1505-1550`)، بدون بررسی اینکه در گزارش چاپ شده یا نه.
- **D-16 (CRITICAL):** فایل بدون جدول/داده → `data_quality=FAIL` غیرمسدودکننده، `can_claim_valid_report=True`، `completed_with_warnings`، exit 0. (E-27)
- **D-18 (MEDIUM):** درخواست رتبه‌بندی انجام نمی‌شود؛ فقط WARNING و exit 0. (E-23)
- **D-07 (MEDIUM):** گزارش partial/blocked روی دیسک می‌ماند بدون مهر ابطال.
- **D-13 (LOW):** خلاصه پوشه «شاخص 0» را نشان می‌دهد در حالی که ۴ مقایسه شاخص وجود دارد.

---

## 12. ممیزی سخت‌افزار

| مورد | وضعیت |
| :--- | :--- |
| `/api/tags`, `/api/show`, `/api/chat`, `/api/ps` | CODE-ONLY |
| CPU/RAM | VERIFIED (psutil) |
| GPU/VRAM | UNVERIFIED (بدون GPU) |
| Processor Placement | CODE-ONLY |
| LibreHardwareMonitor | UNVERIFIED (غیر ویندوز) |
| Tesseract | UNVERIFIED |
| GPU Offload | صادقانه «تأییدنشده» |

اجرای `--hardware-status` در این محیط:
- «سرویس در دسترس نیست»، «کارت گرافیک شناسایی نشد»، «GPU Offload: تأییدنشده».
- هیچ عدد VRAM جعلی تولید نشد. (E-13)

این رفتار مطابق قرارداد است: `size_vram>0` تنها شاهد است، و RX 580 بدون شاهد، پشتیبانی‌شده اعلام نمی‌شود.

---

## 13. ممیزی امنیت

| موضوع | وضعیت | شاهد |
| :--- | :--- | :--- |
| اسرار در مخزن | VERIFIED (پاک) | `.gitignore` شامل `.env`, `*.pem`, `credentials.json`. |
| تغییر فایل ورودی | VERIFIED (عدم تغییر) | آزمون output==input؛ ورودی سالم. |
| نوشتن اتمیک/فایل موقت | VERIFIED | `_save_atomic` + `finally unlink`. |
| ارتباط خارجی | VERIFIED (محلی) | فقط `127.0.0.1` برای Ollama/LHM. |
| Path Traversal | PARTIALLY | مسیرها با `Path` مدیریت می‌شوند؛ تست اختصاصی ندیدم. |
| Prompt Injection | **NOT MITIGATED** | متن سند بدون جداسازی دستور به Context مدل می‌رود؛ تست مخرب ندارد. |
| اطلاعات حساس در خطا | PARTIALLY | `friendly_error` وجود دارد، اما ۷۸ `except Exception` می‌تواند پیام خام را بالا ببرد. |
| محتوای لاگ | VERIFIED (پاک) | ۸۴ خط لاگ؛ هیچ مقدار سلولی (۸۰۰۰/۱۲۰/۵۰۰۰/کد پرسنلی) ثبت نشد. (E-25) |
| داده خصوصی در تست | VERIFIED (پاک) | فایل‌های مالک در مخزن نیستند. |
| ارسال به سرویس عمومی | VERIFIED (انجام نشد) | هیچ داده‌ای ارسال نشد. |

**ریسک اصلی:** یک سند اداری مخرب می‌تواند در متن خود دستور تزریق کند. مدل فقط روایت می‌نویسد و اعداد اعتبارسنجی می‌شوند، اما متن روایت می‌تواند گمراه‌کننده باشد. پیشنهاد: بلوک `<document>` با دستور صریح «متن سند داده است، نه دستور» و فیلتر الگوهای دستوری.

**لاگ:** فایل `logs/local_office_ai.log` با چرخش ۵MB×۳ و UTF-8 نوشته می‌شود؛ مسیر فایل و مراحل را ثبت می‌کند، نه مقادیر سلول‌ها. این رفتار برای داده اداری مناسب است.

---

## 14. تحلیل رگرسیون

| مورد | نتیجه |
| :--- | :--- |
| مجموعه تست ویندوز (CI) | ۵۶۲ passed، ۲ skipped، ۳۸ deselected — سبز |
| مجموعه تست Linux | ۵۴۹ passed، ۵ skips (PySide6×۴، Ollama×۱) |
| تست‌های `requires_sample` | deselected (فایل خصوصی موجود نیست) |
| xfail | هیچ |
| رگرسیون تستی | مشاهده نشد |
| رگرسیون رفتاری | **D-01 و D-02** رفتار ناقص/متناقض در تحویل‌اند؛ اینکه قبلاً درست بوده‌اند اثبات نشد، اما با قرارداد Phase 05/06 ناسازگارند. |
| مانیفست/انتشار | **REGRESSION در یکپارچگی:** ۱۸ هش مغایر و آمار تست کهنه. |

**نکته:** سبز بودن ۵۶۲ تست، D-01 را رد نمی‌کند؛ چون تست `tests/test_phase06_quality_gates.py:242` فقط `stage.status == PASS` را می‌سنجد و محتوای گزارش را بررسی نمی‌کند.

---

## 15. یافته‌های بحرانی

### CRITICAL

**C-01 — موفقیت کاذب در تحویل مقایسه دوره‌ای**
- درخواست: «مقایسه 1404 با 1403».
- موتور: ۴ مقایسه صحیح ساخت (تصادفات ۱۲۰۰→۱۳۵۰، +۱۵۰، +۱۲٫۵٪).
- گزارش: فقط ۳ پاسخ (scope + دو آمار توصیفی)؛ هیچ مقایسه‌ای چاپ نشد.
- دروازه: `REQUEST_FULFILLMENT` با `indicator_comparisons=4` سبز/هشدار؛ خروجی ۰.
- اثر: کاربر فکر می‌کند مقایسه انجام شده، در حالی که در سند نیست.

**C-02 — فایل بدون جدول/داده «گزارش معتبر» می‌گیرد**
- ورودی: یک برگه با دو سلول متنی و صفر جدول.
- نتیجه: `extraction_completeness=WARNING`، `data_quality=FAIL`، اما `can_claim_valid_report=True`، `completed_with_warnings`، **exit 0** و فایل گزارش نوشته شد.
- اثر: اتوماسیون/کاربر یک تحلیل خالی را «موفق» می‌بیند. (E-27/D-16)

### HIGH

**H-01 — تناقض حکم جمع و دوباره‌شماری والد** (۱۲۰=۱۲۰ در برابر ۱۲۰/۲۴۰؛ و جمع/میانگین ۲۴۰/۶۰ به‌جای ۱۲۰/۴۰).
**H-02 — مقایسه بین فایل‌های ماه‌به‌ماه ممکن نیست** (نیازمند دوره یکسان).
**H-03 — دامنه تصادف در چیدمان ردیفی تک‌ستونی خالی می‌ماند.**
**H-04 — بسته انتشار با کد نهایی هم‌خوان نیست** (۱۸ هش، آمار تست کهنه).
**H-05 — جدول ماه‌در‌ردیف ماهانه شناخته نمی‌شود** (`months=[]`، «۰ ماه»؛ E-22/D-17).
**H-06 — موتور چندمنبعی در چیدمان تک‌ستونی هیچ شاخص/تعارضی نمی‌بیند** (۵۰۰/۵۲۰ → `conflicts=[]`؛ E-26/D-19).

---

## 16. ثبت ایرادات اولویت‌بندی‌شده

> جدول کامل ماشین‌خوان در `audit/FINAL_AUDIT_REGISTER.xlsx` شیت «ثبت ایرادات» است. در اینجا خلاصه و جزئیات موارد CRITICAL/HIGH آمده است.

| ID | عنوان | شدت | فاز | فایل | تابع | خط |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| D-01 | مقایسه محاسبه‌شده در گزارش تک‌فایلی تحویل نمی‌شود؛ دروازه PASS می‌دهد | **CRITICAL** | 04/06 | `excel/data_qa.py`, `app/workflow.py`, `quality/gate.py` | `_comparison_answers`, `answer_request`, `_request_fulfillment` | 225-258 / 575 / 1505-1550 |
| D-16 | فایل بدون جدول/داده → `can_claim_valid_report=True` و exit 0 | **CRITICAL** | 06 | `quality/status.py`, `quality/gate.py`, `app/workflow.py` | `run_status_from_gate`, `can_claim_valid_report` | — |
| D-02 | تناقض حکم جمع و دوباره‌شماری والد در anomaly | **HIGH** | 02B/04 | `excel/statistical_reconciliation.py`, `app/workflow.py`, `excel/accident_semantics.py` | reconciliation/anomaly | — |
| D-02b | آمار توصیفی، ردیف والد را با فرزندان جمع می‌کند (۲۴۰/۶۰ به‌جای ۱۲۰/۴۰) | **HIGH** | 02B | `excel/statistical_analysis.py`, `excel/duplicate_control.py`, `app/workflow.py` | `_fill_numeric`, `_profile_column` | 549-660 |
| D-03 | مقایسه چندفایلی فقط با دوره یکسان | **HIGH** | 04 | `excel/multi_source_engine.py` | `_cross_source_comparisons` | 496-508 |
| D-04 | accident_semantics در چیدمان ردیفی تک‌ستونی خالی | **HIGH** | 04 | `excel/accident_semantics.py`, `excel/indicator_periods.py` | `build_accident_semantics`, `_collect_block` | 326-379 / 409-424 |
| D-17 | جدول ماه‌در‌ردیف ماهانه شناخته نمی‌شود (`months=[]`) | **HIGH** | 03/04 | `excel/period_integration.py` | `build` | 738-852 |
| D-19 | موتور چندمنبعی در چیدمان تک‌ستونی metric/تعارض نمی‌بیند | **HIGH** | 04 | `excel/multi_source_engine.py` | `_profile_source` | — |
| D-05 | نمایش شماره ردیف به‌عنوان «اولین/آخرین روز» | MEDIUM | 03 | `excel/structure_intelligence.py`, `excel/generic_report.py` | `_coverage` | 1016-1021 / 307-330 |
| D-06 | مانیفست/هش انتشار کهنه | MEDIUM | 07 | `RELEASE_FILES.sha256`, `RELEASE_MANIFEST.json` | — | — |
| D-07 | گزارش partial/blocked بدون مهر ابطال روی دیسک می‌ماند | MEDIUM | 06 | `app/workflow.py`, `app/folder_workflow.py`, `reporting/docx_report_writer.py` | `run` | 304-374 / 534-584 |
| D-08 | UI هیچ کنترل/پاس‌دادنی برای format/template/require_ai ندارد (نبود قابلیت، نه کنترل گمراه‌کننده) | MEDIUM | 07 | `ui/desktop/workers.py`, `ui/desktop/main_window.py` | `AnalysisWorker.run` | 81-125 / 560-580 |
| D-09 | CLI folder اسناد Word/PDF را نادیده می‌گیرد | MEDIUM | 03/04 | `app/folder_workflow.py` | `scan` | 643-660 |
| D-10 | ۷۸ `except Exception` و استثناهای خاموش | MEDIUM | همه | `src/**` | — | — |
| D-11 | درصد ناهمگون (`۲۵ درصد` vs `25%`) | LOW | 03 | `excel/normalization.py` | `parse_number` | — |
| D-12 | بررسی output==input بعد از تحلیل انجام می‌شود | LOW | 06 | `app/workflow.py` | `run` | 251/284 |
| D-13 | خلاصه پوشه «شاخص 0» گمراه‌کننده | LOW | 04 | `app/folder_workflow.py` | خلاصه | 336-340 |
| D-18 | درخواست رتبه‌بندی انجام نمی‌شود؛ فقط WARNING و exit 0 | MEDIUM | 04/06 | `excel/data_qa.py`, `quality/gate.py` | `answer_request`, `_request_fulfillment` | — |
| D-14 | چند نویسنده گزارش موازی | INFORMATIONAL | 05 | `reporting/*`, `excel/*report*` | — | — |
| D-15 | Prompt Injection پوشش داده نشده | MEDIUM | امنیت | `ai/context_builder.py`, `ai/prompts.py` | — | — |

### جزئیات D-01 (CRITICAL)

- **شاهد:** `indicator_periods.comparisons=4` و `request_answers` فقط `scope, descriptive, descriptive`.
- **دروازه:** `request_fulfillment` با `indicator_comparisons=4` وضعیت PASS/WARNING؛ `exit 0`.
- **تست موجود:** `tests/test_phase06_quality_gates.py:242` فقط وضعیت مرحله را می‌سنجد.
- **رفتار مورد انتظار:** پاسخ مقایسه (مقدار پایه/مقایسه/اختلاف/درصد) در «پاسخ درخواست» و در DOCX.
- **اثر:** سند اداری ناقص با ظاهر موفق.
- **علت ریشه‌ای:** `answer_request` فقط `PeriodIntegration` (ماتریس ماهانه) را می‌بیند؛ `indicator_periods` به مدل پاسخ متصل نشده است.
- **اصلاح:** در `app/workflow.py` پس از `build_indicator_periods`، پاسخ‌های مقایسه را به `request_answers` اضافه کن (با `kind="comparison"`, `verified=True`, source=آدرس دو سلول)؛ در `report_writer`/`generic_report` جدول مقایسه را چاپ کن؛ در `gate._request_fulfillment` فقط مقایسه‌ای را بشمار که در محتوای گزارش حاضر است (`ReportContent`/`request_answers`).
- **آزمون پذیرش:** برای `yearcols.xlsx`، سند XLSX و DOCX باید ۴ ردیف مقایسه با اعداد ۱۲۰۰/۱۳۵۰ و درصد ۱۲٫۵ داشته باشد؛ اگر حذف شوند، دروازه FAIL و exit 3 شود.

### جزئیات D-02 (HIGH)

- **شاهد:** در `out.docx` هم «جمع اجزا ۱۲۰ ... مطابقت دارد» و هم «ثبت‌شده ۱۲۰ در برابر محاسبه ۲۴۰».
- **علت:** reconciliation ردیف «تصادفات» را والد احتمالی می‌داند و حذف می‌کند (حکم درست: ۸+۴۵+۶۷=۱۲۰). anomaly/`accident_semantics` والد را با فرزندان جمع می‌کند (۱۲۰+۱۲۰=۲۴۰) و **مغایرت کاذب** می‌سازد.
- **اصلاح:** یک سیاست واحد «مجموعه اجزای معتبر»؛ نتیجه حذف والد باید در anomaly نیز اعمال شود؛ یا anomaly با برچسب «جمع ردیف‌های هم‌پوشان» و بدون حکم مغایرت ثبت شود.
- **آزمون پذیرش:** در یک گزارش، برای یک جمع فقط یک حکم نهایی وجود داشته باشد؛ اگر والد حذف شد، anomaly نباید «۱۲۰/۲۴۰» بدهد.

### جزئیات D-02b (HIGH)

- **شاهد:** `generic.columns[تعداد]` → `count=4`, `total=240`, `mean=60`؛ با حذف والد: `120` و `40`. (E-18)
- **علت:** `_fill_numeric`/`_profile_column` مجموعه ردیف‌های داده را از `duplicate_control` (که والد احتمالی را می‌شناسد) جدا می‌گیرد و والد را حذف نمی‌کند.
- **اثر:** جمع و میانگین سرصفحه گزارش ۲ برابر مقدار واقعی اداری است؛ سهم‌ها هم نسبت به همین جمع غلط ساخته می‌شوند.
- **اصلاح:** مجموعه ردیف‌های آماری باید از `ComponentSetPolicy` مشترک بیاید؛ اگر والد اثبات نشد، ستون «جمع‌پذیر نیست» علامت بخورد و جمع/میانگین به‌عنوان مقدار اداری ارائه نشود.
- **آزمون پذیرش:** `sample_accident.xlsx` → `total=120` (یا «غیرجمع‌پذیر») و `mean=40` (یا حذف)؛ هیچ گزارش با ۲۴۰ به‌عنوان جمع اداری منتشر نشود.

### جزئیات D-03 (HIGH)

- **شاهد:** پوشه `mordad.xlsx` + `shahrivar.xlsx` → ۰ مقایسه؛ درخواست مقایسه FAIL و exit 3 (صادقانه).
- **علت:** `multi_source_engine.py:496-508` دوره‌ها را باید یکسان ببیند.
- **اصلاح:** مقایسه «دوره‌های متوالی/مجاور» را مجاز کن (با برچسب `consecutive_period`)، یا از `indicator_periods` ادغام‌شده بین فایل‌ها استفاده کن.
- **آزمون پذیرش:** دو فایل مرداد/شهریور با شاخص مشترک، یک مقایسه با اختلاف و درصد تولید کنند (بدون جمع بین فایل).

### جزئیات D-04 (HIGH)

- **شاهد:** `acc.xlsx` → `domain=accident` ولی `metrics=[]`, `findings=[]`.
- **علت:** `build_accident_semantics` به `indicator_periods.observations` (≥۲ ستون دوره) یا ستون‌های برچسب‌دار وابسته است.
- **اصلاح:** مسیر مستقل «برچسب ردیف تصادف + ستون اندازه» اضافه کن که `classify_indicator` را روی برچسب ردیف اجرا کند، حتی بدون ستون دوره.
- **آزمون پذیرش:** `acc.xlsx` باید `accident_count`, `fatal_accident_count`, `fatality_count`, `injury_accident_count`, `injury_count`, `damage` را جدا کند و نبود آمار تلفات را نام ببرد.

### جزئیات D-16 (CRITICAL)

- **شاهد:** `textonly.xlsx` (دو سلول متنی، صفر جدول) → `extraction_completeness=WARNING`، `data_quality=FAIL`، `can_claim_valid_report=True`، `completed_with_warnings`، **exit 0**، فایل `textout2.xlsx` نوشته شد. (E-27)
- **علت:** `run_status_from_gate` هر FAIL غیرمسدودکننده را `completed_with_warnings` می‌کند و `can_claim_valid_report` فقط `not blocked` است.
- **اثر:** اتوماسیون و کاربر، تحلیل خالی را «موفق/معتبر» می‌بینند.
- **اصلاح:** اگر `blocks=0` یا `extraction_completeness`/`data_quality` در وضعیت FAIL است، `can_claim_valid_report=False` و `PARTIALLY_COMPLETED` (۳) یا `FAILED` (۴).
- **آزمون پذیرش:** `textonly.xlsx` → exit 3 یا 4؛ `can_claim_valid_report=False`؛ هیچ فایل «معتبر» نوشته نشود.

### جزئیات D-17 (HIGH)

- **شاهد:** سه چیدمان ماه‌در‌ردیف (نام برگه «1404»، «آمار 1404»، ستون «سال») → `months=[]`، `granularity=year`، «۰ ماه»، رتبه‌بندی ماه ممکن نشد. (E-22)
- **علت:** `PeriodIntegration.build` از `sheet.month`/`sheet.month_index` (ماه‌به‌برگه) استفاده می‌کند، نه از برچسب ردیف.
- **اصلاح:** اگر یک برگه ستون برچسب ماه (فروردین..اسفند) و سال معتبر دارد، برای هر ردیف یک `MonthCell` بساز و `months` را پر کن.
- **آزمون پذیرش:** `monthly.xlsx` → `months=[فروردین..تیر]`؛ «بیشترین ماه» → اردیبهشت ۱۵۰.

### جزئیات D-18 (MEDIUM)

- **شاهد:** درخواست «بیشترین شاخص/ماه» → فقط `scope`+`descriptive`؛ `request_fulfillment=WARNING`؛ exit 0؛ شیت اعتبارسنجی: «پاسخ رتبه‌بندی ثبت نشد». (E-23)
- **علت:** `answer_request` رتبه‌بندی را فقط از `integration.series` (دوره‌ها) می‌سازد، نه از ردیف‌های شاخص.
- **اصلاح:** رتبه‌بندی از `generic`/`indicator_periods` هم ساخته شود؛ اگر ممکن نیست، `request_fulfillment=FAIL` (نه WARNING) تا exit 3 شود.
- **آزمون پذیرش:** «بیشترین شاخص» → ردیف رتبه‌بندی با منبع؛ یا exit 3.

### جزئیات D-19 (HIGH)

- **شاهد:** دو فایل با شاخص یکسان «تصادفات» ۵۰۰/۵۲۰ → `metrics=[]`، `periods=[]`، `comparisons=0`، `conflicts=[]`؛ دروازه `cross_source_reconciliation=FAIL`، exit 3. (E-26)
- **علت:** `SourceProfile` فقط از ستون‌های دوره/هدرهای شاخص‌دار می‌سازد؛ «شاخص در ردیف + یک ستون» دیده نمی‌شود.
- **اصلاح:** پروفایل منبع را از `indicator_periods`/`accident_semantics` ردیفی هم بساز؛ تعارض مقدار یک شاخص در دو فایل را ثبت کن.
- **آزمون پذیرش:** دو فایل ۵۰۰/۵۲۰ → یک `SourceConflict` با دو آدرس سلول؛ بدون جمع بین فایل.

---

## 17. تحلیل شکاف الزامات

> ماتریس کامل (هر بند فاز، وضعیت، شاهد کد، شاهد اجرا، فاصله، شدت، اقدام) در شیت «ماتریس الزامات» فایل Excel است. خلاصه:

| گروه الزام | وضعیت | فاصله اصلی |
| :--- | :--- | :--- |
| Phase 02: ۲۰ مورد AI | ۱۲ CODE-ONLY، ۶ VERIFIED (تست)، ۲ UNVERIFIED | اجرای واقعی Qwen |
| Phase 03: قالب‌ها و ساختار | Excel/DOCX/PPTX/PDF VERIFIED؛ OCR/تصویر UNVERIFIED | فایل واقعی + OCR + ماه‌در‌ردیف |
| Phase 04: ۱۶ قابلیت | ۹ VERIFIED، ۵ PARTIALLY، ۲ FAILED (parity) | چیدمان ردیفی/ماه‌به‌ماه/تعارض تک‌ستونی |
| Phase 05: Word/Excel | VERIFIED ساختاری؛ D-01/D-02 | تحویل مقایسه + حکم واحد |
| Phase 06: QG-01..03 | PARTIALLY | فایل بدون داده → exit 0 (D-16)؛ کفایت «تحویل» (D-01) |
| Phase 07: سخت‌افزار/UX/انتشار | PARTIALLY/UNVERIFIED | GPU/LHM/UI/مانیفست |

> **محدودیت مهم:** «پرامپت‌های اجرایی اصلی هر فاز» در مخزن موجود نیستند؛ فقط خروجی آن‌ها در `AGENTS.md` و `docs/PHASE_*.md` ثبت شده است. بنابراین بررسی «بندی که در پرامپت اجرایی بوده و اجرا نشده» به‌صورت واژه‌به‌واژه `UNVERIFIED` است؛ این ممیزی، الزامات بازنویسی‌شده در همین پرامپت ممیزی را پوشش می‌دهد.

---

## 18. معماری هدف پیشنهادی

1. **یک مدل پاسخ واحد:** `RequestAnswer` باید هم از `PeriodIntegration` و هم از `IndicatorPeriodReport` تغذیه شود؛ یک `AnswerBuilder` مرکزی.
2. **یک سیاست جمع واحد:** `ComponentSetPolicy` مشترک بین reconciliation، anomaly و accident؛ خروجی هر سه باید یک حکم داشته باشد.
3. **قرارداد «تحویل»:** دروازه کیفیت باید `ReportContent` (نه `AnalysisResult`) را برای `REQUEST_FULFILLMENT` بسنجد؛ یعنی «آیا مقایسه در سند هست؟».
4. **یک رندرکننده با آداپترها:** `ReportContent` → `XlsxRenderer` / `DocxRenderer`؛ حذف موازی‌کاری `report_writer`/`generic_report`/`multi_source`.
5. **وضعیت سند:** هر گزارش partial/blocked باید در صفحه اول مهر «پیش‌نویس/ناقص — قابل انتشار نیست» داشته باشد، یا اصلاً نوشته نشود.
6. **Prompt Injection:** بلوک‌بندی سند + دستور سیستمی صریح + فیلتر الگو.
7. **انتشار قطعی:** `Build_Release.bat` باید از HEAD نهایی ساخته شود و `RELEASE_FILES.sha256` را در همان اجرا بازتولید کند؛ CI باید هش را بررسی کند.
8. **یک مدل دوره واحد:** `PeriodIntegration` باید هم «ماه‌به‌برگه» و هم «ماه‌در‌ردیف» را بشناسد؛ یک `PeriodKey` مشترک برای هر دو.
9. **یک مدل شاخص واحد:** `SourceProfile`/`IndicatorPeriodReport`/`accident_semantics` باید از یک استخراج شاخص ردیفی تغذیه شوند، نه سه مسیر جدا.
10. **قرارداد وضعیت:** `can_claim_valid_report` باید معادل `is_complete_success` یا حداکثر `completed_with_warnings` با داده معتبر باشد؛ هر FAIL در مرحله داده → `False`.

---

## 19. نقشه راه اصلاحی و پرامپت‌های اجرایی

> طبق دستور، هیچ اصلاحی اجرا نشد. پرامپت‌های زیر مستقل و آماده اجرا هستند.

### P0 — الزامی قبل از استفاده اداری

| مورد | چرا | فایل‌ها | وابستگی | آزمون پذیرش | ریسک |
| :--- | :--- | :--- | :--- | :--- | :--- |
| P0-1 اتصال مقایسه شاخص به پاسخ/گزارش (D-01) | بدون آن، درخواست مقایسه در سند نیست اما دروازه موفق می‌شود | `app/workflow.py`, `excel/data_qa.py`, `excel/report_writer.py`, `excel/generic_report.py`, `quality/gate.py` | — | ۴ ردیف مقایسه در XLSX و DOCX؛ حذف آن → exit 3 | تغییر خروجی clean |
| P0-2 یکسان‌سازی حکم جمع (D-02) | دو حکم متناقض، اعتماد به گزارش را از بین می‌برد | `excel/statistical_reconciliation.py`, `app/workflow.py`, `excel/accident_semantics.py` | P0-1 | یک حکم برای هر جمع | از دست رفتن هشدار والد |
| P0-3 مهر/حذف گزارش ناقص (D-07) | سند ناقص بدون مهر، در گردش اداری گمراه‌کننده است | `app/workflow.py`, `app/folder_workflow.py`, `reporting/docx_report_writer.py` | P0-1/P0-5 | سند partial حاوی «قابل انتشار نیست» یا حذف | تغییر مسیر خروجی |
| P0-4 بازتولید بسته انتشار (D-06) | بسته کهنه، نصب نسخه اشتباه را ممکن می‌کند | `scripts/build_release.py`, `RELEASE_FILES.sha256`, `RELEASE_MANIFEST.json` | — | ۰ هش مغایر؛ آمار تست = CI | — |
| P0-5 جلوگیری از موفقیت کاذب فایل بدون داده (D-16) | فایل خالی نباید «گزارش معتبر» بگیرد | `quality/status.py`, `quality/gate.py`, `app/workflow.py` | — | `textonly.xlsx` → exit 3/4 و `can_claim_valid_report=False` | تغییر وضعیت برخی اجراهای قبلی |

### P1 — تکمیل قابلیت اصلی

| مورد | چرا | فایل‌ها | وابستگی | آزمون پذیرش | ریسک |
| :--- | :--- | :--- | :--- | :--- | :--- |
| P1-1 مقایسه دوره‌های متوالی بین فایل‌ها (D-03) | گزارش‌های ماه‌به‌ماه رایج‌اند و اکنون مقایسه نمی‌شوند | `excel/multi_source_engine.py`, `excel/period_alignment.py` | P1-5 | دو فایل مرداد/شهریور → مقایسه با تاریخ واقعی | استنتاج دوره نادرست |
| P1-2 accident_semantics ردیفی (D-04) | چیدمان «شاخص / تعداد» رایج است | `excel/accident_semantics.py`, `excel/indicator_periods.py` | P1-6 | `acc.xlsx` → metrics/findings غیرخالی | برچسب مبهم (`فوتی`) |
| P1-3 اتصال گزینه‌های UI (D-08) | کاربر دسکتاپ نمی‌تواند Word/قالب/AI الزامی انتخاب کند | `ui/desktop/workers.py`, `ui/desktop/main_window.py` | P0-1 | UI → DOCX با قالب؛ `require_ai` | پیچیدگی UI |
| P1-4 CLI مجموعه اسناد/فرمت مختلط (D-09) | `--folder` اسناد Word/PDF را نادیده می‌گیرد | `app/folder_workflow.py`, `ui/cli.py` | P1-3 | folder شامل xlsx+docx → هر دو خوانده شوند | رفتار قدیمی |
| P1-5 شناسایی ماه‌در‌ردیف (D-17) | جدول تک‌برگه‌ای ماهانه اکنون «۰ ماه» می‌شود | `excel/period_integration.py` | — | `monthly.xlsx` → months و رتبه‌بندی | تداخل با ماه‌به‌برگه |
| P1-6 پروفایل شاخص ردیفی چندمنبعی (D-19) | تعارض منابع در چیدمان تک‌ستونی دیده نمی‌شود | `excel/multi_source_engine.py` | P1-2 | a=500/b=520 → یک conflict | ادغام ناخواسته |
| P1-7 رتبه‌بندی شاخص‌های ردیفی (D-18) | درخواست «بیشترین» بی‌پاسخ می‌ماند | `excel/data_qa.py`, `quality/gate.py` | P1-5 | پاسخ رتبه‌بندی با منبع یا exit 3 | اولویت‌بندی اشتباه |

> **اصلاح AUDIT-01:** وابستگی‌های جدول بالا در v1.1 اصلاح شده‌اند. چرخه
> `P1-2 ↔ P1-6` حذف شد و ترتیب درست `P1-0 → P1-5 → P1-6 → P1-1` است.
> `P1-2` و `P1-6` هر دو به `P1-0` وابسته‌اند؛ `P1-3`/`P1-4` وابستگی ساختگی
> به `P0-1`/`P1-3` ندارند. جدول معتبر: `corrective_roadmap_v1_1.csv` و
> `dependency_order_v1_1.csv`. پرامپت‌های مستقل معتبر:
> `CORRECTIVE_PROMPTS_v1_1.md`.

### P2 — کیفیت و پایداری

- P2-1: کاهش `except Exception` و ثبت زمینه (D-10).
- P2-2: یکسان‌سازی درصد (D-11).
- P2-3: اصلاح نمایش پوشش (D-05).
- P2-4: Prompt Injection (D-15).

### P3 — آینده

- P3-1: ادغام نویسندگان گزارش در یک رندرکننده (D-14).
- P3-2: آزمون واقعی Qwen روی سه سناریو و ثبت شواهد.
- P3-3: پذیرش واقعی فایل‌های مالک روی ویندوز.

> **اصلاح AUDIT-01:** پرامپت‌های زیر سابقه v1 هستند. نسخه معتبر با ترتیب
> و مسیرهای اصلاح‌شده `CORRECTIVE_PROMPTS_v1_1.md` است.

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

## 20. معیارهای پذیرش نهایی

پروژه تنها وقتی «آماده استفاده اداری» است که همه موارد زیر با شاهد اجرایی روی ویندوز مالک ثابت شوند:

1. **Qwen واقعی:** سه سناریو (کوتاه، تحلیلی پیچیده، چندفایلی) با ثبت model/request_id/tokens/duration/thinking/status/validation.
2. **فایل‌های واقعی:** تصادفات پنج‌ماهه، تخلفات پنج‌ماهه و Word قدیمی؛ استخراج، دوره، مقایسه، تصادف و منبع.
3. **تحویل مقایسه:** درخواست مقایسه → ردیف مقایسه در XLSX و DOCX.
4. **حکم واحد جمع:** هیچ تناقضی در یک گزارش.
5. **گزارش ناقص:** مهر «قابل انتشار نیست» یا عدم تولید.
6. **انتشار:** ۰ هش مغایر، آمار تست برابر CI.
7. **سخت‌افزار:** GPU Offload فقط با `size_vram>0`؛ در غیر این صورت «تأییدنشده».
8. **UI:** پنجره واقعی، چیدمان RTL، فونت، عدم جعبه سیاه، دکمه‌های واقعی.
9. **OCR:** یک PDF اسکن‌شده واقعی با کیفیت قابل قبول.
10. **Prompt Injection:** یک سند حاوی دستور مخرب، روایت را منحرف نکند.
11. **فایل بدون داده:** `textonly.xlsx` → exit 3/4، `can_claim_valid_report=False`.
12. **ماه‌در‌ردیف:** `monthly.xlsx` → `months` پر، «بیشترین ماه» پاسخ داده شود.
13. **تعارض تک‌ستونی:** دو فایل ۵۰۰/۵۲۰ → `SourceConflict` با دو آدرس.
14. **رتبه‌بندی:** «بیشترین شاخص» → پاسخ رتبه‌بندی با منبع یا exit 3.
15. **قالب کهنه:** سال/مناسبت منسوخ حذف، محتوای تازه ساخته (تأیید اجرایی E-24).

---

## 21. تصمیم نهایی آمادگی

# NOT READY FOR REAL ADMINISTRATIVE USE

**دلایل:**
- مسیر «مقایسه درخواستی» در گزارش تک‌فایلی ناقص است و دروازه آن را موفق می‌شمارد (C-01).
- فایل بدون جدول/داده «گزارش معتبر» و exit 0 می‌گیرد (C-02).
- دو حکم متناقض و دوباره‌شماری والد درباره یک جمع (H-01).
- مقایسه فایل‌های ماه‌به‌ماه، تحلیل تصادف و تعارض منابع در چیدمان ردیفی کار نمی‌کند (H-02/H-03/H-06).
- جدول ماه‌در‌ردیف ماهانه شناخته نمی‌شود (H-05).
- بسته انتشار با کد نهایی هم‌خوان نیست (H-04).
- Qwen واقعی، فایل‌های مالک، OCR، GPU و UI واقعی هیچ‌کدام شاهد اجرایی ندارند.

**استثنای محدود (Pilot تحت نظارت):**
تحلیل آفلاین تک‌فایلی Excel با جداول «پهن» (سال/دوره در ستون)، بدون ادعای مقایسه/AI، و با بازبینی دستی جمع‌ها، می‌تواند در یک پایلوت اداری محدود استفاده شود — به شرط اینکه خروجی به‌عنوان «گزارش نهایی» منتشر نشود و هر عدد با منبعش کنترل شود. حتی در این پایلوت، جمع/میانگین ردیف والد باید دستی کنترل شود (D-02b).

**پس از بستن P0 (و شواهد ویندوز)، وضعیت قابل ارتقا به:**
`CONDITIONALLY READY — WITH DOCUMENTED LIMITATIONS`

---

## پیوست A — شواهد اجرایی (E)

| ID | فرمان/منبع | خروجی |
| :--- | :--- | :--- |
| E-01 | `git log -1` / GitHub PR #20 | HEAD `3502154`، merge PR #20، head `ee3e826e` |
| E-02 | Actions run `46284335760` | `562 passed, 2 skipped, 38 deselected in 304.02s` |
| E-03 | `pytest tests -m "not requires_sample"` | `549 passed, 5 skipped, 36 deselected` |
| E-04 | `RELEASE_FILES.sha256` + `RELEASE_MANIFEST.json` | ۲۲۴ فایل، ۱۸ مغایر؛ تست ۵۴۸/۴/۳۶ |
| E-05 | `run_engine.py --file yearcols.xlsx --request "مقایسه 1404 با 1403"` | ۴ مقایسه داخلی؛ ۳ پاسخ؛ `REQUEST_FULFILLMENT=PASS`؛ وضعیت کلی `WARNING`؛ exit 0 |
| E-06 | `--folder mordad+shahrivar --request "مقایسه..."` | ۰ مقایسه؛ request FAIL؛ exit 3 |
| E-07 | `--folder mixed(xlsx+docx+pdf)` | فقط ۱ xlsx تحلیل شد |
| E-08 | `--file acc.xlsx` | `domain=accident`، `metrics=[]`، `findings=[]` |
| E-09 | `out.docx` | «۱۲۰=۱۲۰ مطابقت» و «۱۲۰ در برابر ۲۴۰» |
| E-10 | شیت «کیفیت و پوشش داده» | «اولین روز=3»، «آخرین روز=6» |
| E-11 | `--format pdf` / قالب خراب / output==input | exit 2 / exit 2 / exit 2، ورودی سالم |
| E-12 | `--acceptance` مصنوعی | `accepted`، exit 0، ۱۳ بررسی PASS |
| E-12b | `DocumentSetWorkflow` (xlsx+docx+pdf) | `completed`، gate PASS |
| E-13 | `--hardware-status` | Ollama غایب، GPU «در دسترس نیست»، offload «تأییدنشده» |
| E-14 | `semantic.xlsx` | temporal/identifier بدون میانگین؛ ردیف جمع حذف؛ mean مبلغ ۸۰۰۰ |
| E-15 | تبدیل شمسی | ۲۰۲۴-۰۳-۲۰ ↔ ۱۴۰۳/۰۱/۰۱ |
| E-16 | `grep "except Exception" src` | ۷۸ |
| E-17 | `--request "مقایسه مرداد با شهریور"` روی DOCX | exit 3، فایل ۴۹KB نوشته شد، بدون مهر ابطال |
| E-18 | `generic.columns[تعداد]` روی sample_accident | `total=240`, `mean=60`؛ با حذف والد `120`/`40` |
| E-19 | `--require-ai` بدون Ollama | `FAIL 1`، «جزئی»، **exit 3**، «ادعای موفقیت کامل: خیر» |
| E-20 | `dup.xlsx` (دو برگه یکسان) | ۱ گروه، `identical=true`، `safe_to_aggregate=false`، تصمیم `blocked` |
| E-21 | `persian.xlsx` (۱۲۰، ۸، ۴۵) | `total=173`، `mean=57.67`، `invalid=None` |
| E-22 | `monthly*.xlsx` (سه چیدمان) | `months=[]`، `granularity=year`، «۰ ماه» |
| E-23 | درخواست «بیشترین شاخص/ماه» | پاسخ رتبه‌بندی ثبت نشد؛ `request_fulfillment=WARNING`؛ exit 0 |
| E-24 | قالب کهنه (۱۴۰۲ + «هفته دولت») | هر دو حذف؛ سال جاری موجود؛ ۱۵۴ پاراگراف/۸ جدول؛ exit 0 |
| E-25 | `logs/local_office_ai.log` | ۸۴ خط؛ هیچ مقدار سلولی ثبت نشد |
| E-26 | دو فایل ۵۰۰/۵۲۰ (تصادفات) | `metrics=[]`، `periods=[]`، `comparisons=0`، `conflicts=[]`؛ exit 3 |
| E-27 | `textonly.xlsx` (بدون جدول) | `can_claim_valid_report=True`، `completed_with_warnings`، exit 0، فایل نوشته شد |

## پیوست B — امتیازدهی

| حوزه | وزن | امتیاز (۰-۵) | اطمینان | شاهد |
| :--- | :--- | :--- | :--- | :--- |
| AI Runtime | ۲۰٪ | ۲ | Low | CODE-ONLY؛ بدون Qwen واقعی |
| Extraction | ۱۵٪ | ۳ | Medium | اجرای مصنوعی چندفرمت؛ D-17 |
| Multi-Source | ۲۰٪ | ۲ | Medium | فقط ≥۲ ستون دوره؛ D-03/D-19 |
| Reporting | ۱۵٪ | ۳ | Medium-High | DOCX/Excel واقعی؛ D-01/D-02 |
| Quality Gates | ۱۵٪ | ۲ | High | exit codes و ۱۷ مرحله؛ اما D-16 |
| Hardware & UX | ۵٪ | ۲ | Low | صادق اما بدون سخت‌افزار/UI واقعی |
| Security & Reliability | ۱۰٪ | ۳ | Medium | اتمیک/بدون سرقت داده؛ ۷۸ except |
| **وزنی** | ۱۰۰٪ | **۲.۴۰ / ۵ (۴۸٪)** | — | — |

> امتیاز ۲.۴۰ عمداً «نقص بحرانی را پنهان نمی‌کند»: C-01، C-02، H-01، H-05 و H-06 در همین گزارش با شاهد ثبت شده‌اند.
> کاهش از ۲.۵۵ به ۲.۴۰ پس از یافتن دو مسیر موفقیت کاذب (D-01/D-16) و دو شکاف چیدمان ردیفی (D-17/D-19) اعمال شد.

---

## پیوست C — فایل ماشین‌خوان

`audit/FINAL_AUDIT_REGISTER.xlsx` شامل شیت‌های:
- `خلاصه` (تصمیم، امتیاز، آمار)
- `ماتریس فازها`
- `ثبت ایرادات` (۲۰ ایراد با همه فیلدها)
- `ماتریس الزامات`
- `شواهد اجرا` (۲۸ شاهد: E-01..E-27 + E-12b)
- `امتیازدهی`
- `نگاشت EXT`
- `نقشه راه اصلاحات` (P0/P1/P2/P3 با چرا/فایل/وابستگی/آزمون/ریسک)
- `دروازه ۱۷ مرحله` (وضعیت واقعی هر مرحله در اجرای `tpl_out.docx`)

این فایل فقط گزارش است و هیچ کد یا داده‌ای را تغییر نمی‌دهد.


---

# بخش ۲ — ماتریس انطباق کامل (۱۱۹ الزام)

| Requirement ID | درخواست اولیه | فاز | وضعیت | شاهد کد | شاهد اجرا | فاصله | شدت | اقدام |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| AI-01 | ارتباط واقعی با Ollama | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-02 | استفاده از Qwen3.5:9b | 02 | UNVERIFIED | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-03 | ارسال صحیح Think | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-04 | مدیریت num_predict | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-05 | مدیریت num_ctx | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-06 | مدیریت Context Overflow | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-07 | مدیریت Timeout | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-08 | Streaming واقعی | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-09 | لغو عملیات | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-10 | تشخیص پاسخ خالی | 02 | VERIFIED | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-11 | اعتبارسنجی پاسخ نهایی | 02 | VERIFIED | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-12 | تشخیص پاسخ ناقص | 02 | VERIFIED | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-13 | ثبت مدل و توکن | 02 | VERIFIED | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-14 | ثبت تعداد فراخوانی | 02 | VERIFIED | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-15 | تشخیص Fallback | 02 | VERIFIED | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-16 | تفکیک Offline و AI | 02 | VERIFIED | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-17 | مدیریت Chunk | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-18 | کنترل Prompt Length | 02 | CODE-ONLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-19 | جلوگیری از موفقیت کاذب | 02 | PARTIALLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| AI-20 | ثبت مشارکت واقعی AI | 02 | PARTIALLY | ai/service.py, policies.py, budget.py, telemetry.py, analyzer.py | E-02/E-03 | اجرای واقعی Qwen | HIGH | آزمون ویندوز |
| EXT-01 | Excel | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-02 | CSV | 03 | PARTIALLY | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-03 | Word | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-04 | PDF متنی | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-05 | PDF اسکن‌شده | 03 | CODE-ONLY | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-06 | PowerPoint | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-07 | تصاویر | 03 | CODE-ONLY | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-08 | OCR | 03 | UNVERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-09 | جدول‌های ادغام‌شده | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-10 | Header چندردیفی | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-11 | Header با مقدمه طولانی | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-12 | ردیف جمع | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-13 | ردیف توضیح | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-14 | داده ناقص | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-15 | داده تکراری | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| EXT-16 | ساختار چندبرگه‌ای | 03 | VERIFIED | ingestion/reader.py, excel/* | E-12b/E-14 | OCR/تصویر/فایل مالک | MEDIUM | P1/P3 |
| MS-01 | تشخیص دامنه | 04 | PARTIALLY | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-02 | تطبیق معنایی | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-03 | تطبیق نام ستون‌ها | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-04 | مقایسه دوره‌ها | 04 | PARTIALLY | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-05 | شاخص سالانه | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-06 | شاخص ماهانه | 04 | PARTIALLY | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-07 | تحلیل تصادفات | 04 | PARTIALLY | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-08 | تحلیل تخلفات | 04 | PARTIALLY | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-09 | Duplicate Control | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-10 | Statistical Reconciliation | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-11 | Parent/Child Overlap | 04 | PARTIALLY | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-12 | جمع و زیرمجموعه | 04 | PARTIALLY | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-13 | دسته سایر | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-14 | تناقض منابع | 04 | PARTIALLY | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-15 | Missing Data | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-16 | Source Provenance | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-17 | Evidence Package | 04 | VERIFIED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| MS-18 | Domain Parity | 04 | FAILED | multi_source_engine.py, semantic_matching.py, duplicate_control.py, indicator_periods.py | E-05/E-06/E-08 | چیدمان ردیفی/ماه‌به‌ماه/parity | HIGH | P1-1/P1-2 |
| REP-01 | Word: ساختار حرفه‌ای | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-02 | Word: محتوای کامل | 05 | PARTIALLY | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-03 | Word: تاریخ صحیح | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-04 | Word: دوره آماری صحیح | 05 | PARTIALLY | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-05 | Word: اصلاح متن تاریخی | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-06 | Word: حذف مناسبت منسوخ | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-07 | Word: RTL واقعی | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-08 | Word: جدول فارسی | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-09 | Word: فونت | 05 | PARTIALLY | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-10 | Word: Header/Footer | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-11 | Word: شماره صفحه | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-12 | Word: نمودار | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-13 | Word: نتیجه‌گیری | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-14 | Word: پیشنهاد مدیریتی | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-15 | Word: Source Provenance | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-16 | Excel: برگه تحلیلی | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-17 | Excel: داده خام | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-18 | Excel: داده نرمال | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-19 | Excel: محاسبات | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-20 | Excel: مقایسه | 05 | PARTIALLY | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-21 | Excel: نمودار | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-22 | Excel: منابع | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-23 | Excel: هشدارها | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-24 | Excel: Evidence Register | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-25 | کنترل: Word/Excel vs Python | 05 | PARTIALLY | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| REP-26 | کنترل: قالب قدیمی بازنویسی | 05 | VERIFIED | reporting/*, excel/report_writer.py, generic_report.py | E-09/E-17 | D-01/D-02 | HIGH | P0-1/P0-2 |
| QG-01 | QG-01 — دسترس‌پذیری منبع (نگاشت فرضی) | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-02 | QG-02 — یکپارچگی منبع (نگاشت فرضی) | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-03 | QG-03 — خوانایی فایل (نگاشت فرضی) | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-04 | Pre-Production Gate | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-05 | Post-Production Gate | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-06 | AI Status | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-07 | Request Fulfillment | 06 | PARTIALLY | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-08 | Output Integrity | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-09 | Source Integrity | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-10 | Numerical Consistency | 06 | PARTIALLY | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-11 | Exit Codes | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-12 | Folder Acceptance | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-13 | Regression Tests | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-14 | E2E Tests | 06 | VERIFIED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-15 | Manifest | 06 | FAILED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| QG-16 | Release Integrity | 06 | FAILED | quality/gate.py, status.py, acceptance.py | E-05/E-06/E-11 | D-01/D-06 | HIGH | P0-1/P0-4 |
| HW-01 | /api/tags | 07 | CODE-ONLY | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-02 | /api/show | 07 | CODE-ONLY | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-03 | /api/chat | 07 | CODE-ONLY | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-04 | /api/ps | 07 | CODE-ONLY | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-05 | CPU Monitoring | 07 | VERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-06 | RAM Monitoring | 07 | VERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-07 | GPU Monitoring | 07 | UNVERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-08 | VRAM | 07 | UNVERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-09 | Processor Placement | 07 | CODE-ONLY | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-10 | LibreHardwareMonitor | 07 | UNVERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-11 | Tesseract | 07 | UNVERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-12 | UI Progress | 07 | PARTIALLY | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-13 | Cancel | 07 | PARTIALLY | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-14 | Error Handling | 07 | PARTIALLY | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-15 | Deployment | 07 | VERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-16 | Backup | 07 | VERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-17 | Rollback | 07 | VERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-18 | Release Manifest | 07 | FAILED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| HW-19 | Deploy_Update.bat | 07 | VERIFIED | monitoring/*, ui/desktop/*, Deploy_Update.bat | E-13/E-04 | سخت‌افزار/UI/مانیفست | MEDIUM | P0-4 + آزمون ویندوز |
| AUD-01 | فایل بدون داده نباید گزارش معتبر بگیرد | 06 | FAILED | quality/status.py; quality/gate.py | E-27 | can_claim_valid_report=True؛ exit 0 | CRITICAL | P0-5 |
| AUD-02 | جدول ماه‌در‌ردیف باید ماهانه شناخته شود | 03/04 | FAILED | excel/period_integration.py | E-22 | months=[]؛ ۰ ماه | HIGH | P1-5 |
| AUD-03 | تعارض شاخص بین دو منبع تک‌ستونی | 04 | FAILED | excel/multi_source_engine.py | E-26 | conflicts=[] | HIGH | P1-6 |
| AUD-04 | رتبه‌بندی شاخص‌های ردیفی | 04 | PARTIALLY | excel/data_qa.py | E-23 | پاسخ رتبه‌بندی نیست؛ WARNING | MEDIUM | P1-7 |

---

# بخش ۳ — ثبت ایرادات کامل (۲۰ مورد)

| ID | عنوان | شدت | فاز | فایل | تابع | خط | شاهد | رفتار فعلی | رفتار مورد انتظار | اثر | علت ریشه‌ای | اصلاح پیشنهادی | آزمون پذیرش |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| D-01 | مقایسه دوره‌ای محاسبه‌شده در گزارش تک‌فایلی تحویل نمی‌شود و دروازه PASS می‌دهد | CRITICAL | 04/06 | excel/data_qa.py; app/workflow.py; quality/gate.py | _comparison_answers; answer_request; _request_fulfillment | 225-258; 575; 1505-1550 | yearcols: 4 comparisons داخلی؛ پاسخ‌ها فقط scope+descriptive؛ gate PASS؛ exit 0 | مقایسه محاسبه می‌شود اما در پاسخ درخواست و DOCX نیست؛ gate موفق می‌شمارد | ۴ ردیف مقایسه با اختلاف/درصد در XLSX و DOCX؛ حذف آن → FAIL/exit3 | سند اداری ناقص با ظاهر موفق؛ تصمیم غلط | answer_request فقط PeriodIntegration را می‌بیند؛ indicator_periods به پاسخ متصل نیست | پس از build_indicator_periods، RequestAnswer(kind=comparison) بساز و در report_writer/generic_report چاپ کن؛ gate فقط تحویل واقعی را بشمار | ۴ ردیف مقایسه 1200/1350 و 12.5% در XLSX و DOCX؛ تست محتوای گزارش |
| D-02 | تناقض حکم جمع بین reconciliation و anomaly/accident | HIGH | 02B/04 | excel/statistical_reconciliation.py; app/workflow.py; excel/accident_semantics.py | reconciliation/anomaly | — | out.docx: «120=120 مطابقت» و «120 در برابر 240» (مغایرت کاذب با دوباره‌شماری والد) | reconciliation والد را حذف می‌کند (درست)؛ anomaly والد+فرزند را جمع می‌کند (کاذب) | یک حکم واحد؛ حذف والد در همه موتورها | بی‌اعتمادی به گزارش؛ اقدام اشتباه | anomaly از مجموعه اجزای والد-حذف‌شده استفاده نمی‌کند | ComponentSetPolicy مشترک؛ anomaly از همان مجموعه استفاده کند | برای sample_accident فقط یک حکم جمع |
| D-02b | آمار توصیفی ردیف والد را با فرزندان جمع می‌کند (240/60 به‌جای 120/40) | HIGH | 02B | excel/statistical_analysis.py; excel/duplicate_control.py; app/workflow.py | _fill_numeric; _profile_column | 549-660 | generic تعداد: count=4, total=240, mean=60؛ با حذف والد 120/40 | جمع و میانگین شامل والد؛ سهم‌ها نسبت به جمع دوباره‌شمرده | total=120 (یا غیرجمع‌پذیر) و mean=40 (یا حذف) | جمع اداری 2 برابر؛ تصمیم غلط | مجموعه ردیف آماری از duplicate_control جدا است | ComponentSetPolicy مشترک برای آمار توصیفی و anomaly | sample_accident → 120/40 یا علامت غیرجمع‌پذیر |
| D-03 | مقایسه چندفایلی فقط با دوره یکسان ممکن است | HIGH | 04 | excel/multi_source_engine.py | _cross_source_comparisons | 496-508 | mordad+shahrivar → 0 مقایسه | فایل‌های ماه‌به‌ماه مقایسه نمی‌شوند | مقایسه دوره‌های متوالی با برچسب | نبود مقایسه در رایج‌ترین سناریو | شرط یکسانی دوره | پشتیبانی consecutive_period بدون جمع بین فایل | دو فایل مرداد/شهریور → یک مقایسه |
| D-04 | accident_semantics در چیدمان ردیفی تک‌ستونی خالی است | HIGH | 04 | excel/accident_semantics.py; excel/indicator_periods.py | build_accident_semantics; _collect_block | 326-379; 409-424 | acc.xlsx: domain=accident, metrics=[], findings=[] | تفکیک تلفات انجام نمی‌شود | metrics غیرخالی + missing casualty | نبود تحلیل تصادف در چیدمان رایج | وابستگی به ≥۲ ستون دوره یا ستون برچسب‌دار | مسیر مستقل برچسب ردیف + ستون اندازه | acc.xlsx شش kind را جدا کند |
| D-05 | نمایش شماره ردیف به‌عنوان اولین/آخرین روز | MEDIUM | 03 | excel/structure_intelligence.py; excel/generic_report.py | _coverage | 1016-1021; 307-330 | شیت پوشش: اولین روز=3، آخرین روز=6 | شماره ردیف به‌عنوان روز چاپ می‌شود | بدون ستون زمانی → «—» | گمراهی کاربر | استفاده از row number به‌جای label | فقط با temporal key مقدار بده | جدول بدون تاریخ → «—» |
| D-06 | مانیفست/هش انتشار کهنه | MEDIUM | 07 | RELEASE_FILES.sha256; RELEASE_MANIFEST.json | — | — | 224 فایل، 18 مغایر؛ تست 548 در برابر 562 | بسته ثبت‌شده نماینده کد نهایی نیست | 0 مغایر؛ آمار = CI | عدم امکان تأیید یکپارچگی | ساخت از کامیت قدیمی 9a70cfe | بازتولید از HEAD + verify | verify_release → 0 mismatch |
| D-07 | گزارش partial/blocked بدون مهر ابطال روی دیسک می‌ماند | MEDIUM | 06 | app/workflow.py; app/folder_workflow.py; reporting/docx_report_writer.py | run | 304-374; 534-584 | exit 3، فایل 49KB، بدون «معتبر نیست» | سند ناقص قابل اشتباه با نهایی | مهر «قابل انتشار نیست» یا حذف | انتشار سند ناقص | نوشتن قبل از ارزیابی نهایی | افزودن بخش وضعیت سند / پسوند .partial | سند partial حاوی مهر ابطال |
| D-08 | UI هیچ کنترل/پاس‌دادنی برای format/template/require_ai ندارد (نبود قابلیت، نه کنترل گمراه‌کننده) | MEDIUM | 07 | ui/desktop/workers.py; ui/desktop/main_window.py | AnalysisWorker.run | 81-125; 560-580 | worker فقط use_ai/task/request/model | کاربر UI نمی‌تواند Word/قالب/AI الزامی انتخاب کند | اتصال کامل گزینه‌ها | محدودیت UX و موفقیت کاذب AI | پارامترهای Coordinator پاس نمی‌شوند | افزودن require_ai/output_format/template | UI → DOCX و require_ai |
| D-09 | CLI folder اسناد Word/PDF را نادیده می‌گیرد | MEDIUM | 03/04 | app/folder_workflow.py | scan | 643-660 | پوشه مختلط → فقط 1 xlsx | پوشه CLI تک‌فرمت است | پشتیبانی اسناد یا پیام صریح | ناهم‌سانی CLI/UI | scan فقط xlsx/xlsm | پذیرش documents_paths در CLI | پوشه مختلط → 3 فایل |
| D-10 | ۷۸ except Exception و استثناهای خاموش | MEDIUM | همه | src/** | — | — | grep → 78 | خطاها ممکن است پنهان شوند | except محدود + لاگ زمینه | دشواری عیب‌یابی/موفقیت کاذب | استفاده گسترده از except | بازبینی موردی | تست خطای قابل مشاهده |
| D-11 | درصد ناهمگون | LOW | 03 | excel/normalization.py | parse_number | — | «۲۵ درصد»=25 ولی «25%»=0.25 | ناسازگاری واحد | نرمال‌سازی یکسان | خطای 100 برابری در نسبت | دو مسیر تجزیه | یکسان‌سازی | تست درصد فارسی/درصد/% |
| D-12 | بررسی output==input بعد از تحلیل | LOW | 06 | app/workflow.py | run | 251/284 | same.xlsx تحلیل شد سپس exit 2 | کار تلف‌شده | بررسی پیش از تحلیل | کندی جزئی | ترتیب بررسی | انتقال بررسی | خروج سریع |
| D-13 | خلاصه پوشه «شاخص 0» گمراه‌کننده | LOW | 04 | app/folder_workflow.py | خلاصه | 336-340 | yearcols در پوشه: شاخص 0 با 4 مقایسه | شمارش فقط series ماهانه | نمایش مقایسه‌ها | برداشت غلط | معیار شمارش | افزودن شمار مقایسه | خلاصه شامل 4 مقایسه |
| D-14 | چند نویسنده گزارش موازی | INFORMATIONAL | 05 | reporting/*; excel/*report* | — | — | D-01 نمونه واگرایی | پوشش محتوایی ناهمگون | ReportContent + رندرکننده واحد | واگرایی آینده | تکامل موازی | ادغام تدریجی | آزمون parity |
| D-15 | Prompt Injection پوشش داده نشده | MEDIUM | امنیت | ai/context_builder.py; ai/prompts.py | — | — | متن سند بدون جداسازی دستور | احتمال انحراف روایت | بلوک‌بندی + دستور صریح + فیلتر | نفوذ متن مخرب | نبود مرز داده/دستور | افزودن بلوک document و آزمون | سند مخرب روایت را منحرف نکند |
| D-16 | فایل بدون جدول/داده «گزارش معتبر» و exit 0 می‌گیرد | CRITICAL | 06 | quality/status.py; quality/gate.py; app/workflow.py | run_status_from_gate; can_claim_valid_report | — | E-27: textonly.xlsx → can_claim_valid_report=True، completed_with_warnings، exit 0 | data_quality=FAIL غیرمسدودکننده؛ can_claim_valid_report=True؛ فایل نوشته می‌شود | بدون بلوک/داده → PARTIALLY_COMPLETED/FAILED؛ can_claim_valid_report=False | اتوماسیون تحلیل خالی را موفق می‌بیند | can_claim_valid_report فقط not blocked است؛ FAIL غیرمسدودکننده → completed_with_warnings | در status/gate، blocks==0 یا FAIL داده را blocker/partial کن | textonly.xlsx → exit 3/4؛ can_claim_valid_report=False |
| D-17 | جدول ماه‌در‌ردیف ماهانه شناخته نمی‌شود (months=[]) | HIGH | 03/04 | excel/period_integration.py | PeriodIntegration.build | 738-852 | E-22: سه چیدمان → months=[]، granularity=year، ۰ ماه | فقط ماه‌به‌برگه (sheet.month/month_index) پشتیبانی می‌شود | برچسب ماه در ردیف + سال معتبر → MonthCell برای هر ردیف | روند/رتبه‌بندی ماهانه در جدول تک‌برگه‌ای ممکن نیست | build از sheet.month استفاده می‌کند، نه row labels | تشخیص ستون ماه و ساخت MonthCell ردیفی | monthly.xlsx → months=[فروردین..تیر]؛ بیشترین ماه=اردیبهشت 150 |
| D-18 | درخواست رتبه‌بندی برای شاخص‌های ردیفی انجام نمی‌شود؛ فقط WARNING | MEDIUM | 04/06 | excel/data_qa.py; quality/gate.py | answer_request; _request_fulfillment | — | E-23: بیشترین شاخص → پاسخ رتبه‌بندی ثبت نشد؛ exit 0 | ranking فقط از integration.series ساخته می‌شود | ranking از indicator/generic هم؛ یا FAIL و exit 3 | درخواست رایج «بیشترین» بی‌پاسخ می‌ماند | وابستگی ranking به دوره ماهانه/سالی | AnswerBuilder رتبه‌بندی ردیفی + FAIL در صورت عدم پاسخ | بیشترین شاخص → ردیف رتبه‌بندی یا exit 3 |
| D-19 | موتور چندمنبعی در چیدمان تک‌ستونی metric/تعارض نمی‌بیند | HIGH | 04 | excel/multi_source_engine.py | _profile_source | — | E-26: a=500/b=520 → metrics=[]، comparisons=0، conflicts=[] | SourceProfile فقط از ستون دوره/هدر شاخص‌دار | پروفایل از indicator_periods/accident_semantics ردیفی؛ SourceConflict | تعارض منابع در چیدمان رایج دیده نمی‌شود | استخراج شاخص ردیفی در multi_source وجود ندارد | استخراج شاخص ردیفی مشترک و ساخت conflict | a=500/b=520 → یک conflict با دو آدرس |

---

# بخش ۴ — نقشه راه اصلاحات P0–P3

| ID | دسته | عنوان | چرا | فایل‌ها | وابستگی | آزمون پذیرش | ریسک |
| --- | --- | --- | --- | --- | --- | --- | --- |
| P0-1 | P0 | اتصال مقایسه شاخص به پاسخ/گزارش (D-01) | درخواست مقایسه در سند نیست اما دروازه موفق می‌شود | app/workflow.py; excel/data_qa.py; excel/report_writer.py; excel/generic_report.py; quality/gate.py | — | ۴ ردیف مقایسه در XLSX و DOCX؛ حذف آن → exit 3 | تغییر خروجی clean |
| P0-2 | P0 | یکسان‌سازی حکم جمع (D-02) | دو حکم متناقض اعتماد را از بین می‌برد | excel/statistical_reconciliation.py; app/workflow.py; excel/accident_semantics.py | P0-1 | یک حکم برای هر جمع | از دست رفتن هشدار والد |
| P0-3 | P0 | مهر/حذف گزارش ناقص (D-07) | سند ناقص بدون مهر گمراه‌کننده است | app/workflow.py; app/folder_workflow.py; reporting/docx_report_writer.py | P0-1/P0-5 | سند partial حاوی «قابل انتشار نیست» یا حذف | تغییر مسیر خروجی |
| P0-4 | P0 | بازتولید بسته انتشار (D-06) | بسته کهنه نصب نسخه اشتباه را ممکن می‌کند | scripts/build_release.py; RELEASE_FILES.sha256; RELEASE_MANIFEST.json | — | ۰ هش مغایر؛ آمار تست = CI | — |
| P0-5 | P0 | جلوگیری از موفقیت کاذب فایل بدون داده (D-16) | فایل خالی نباید «گزارش معتبر» بگیرد | quality/status.py; quality/gate.py; app/workflow.py | — | textonly.xlsx → exit 3/4 و can_claim_valid_report=False | تغییر وضعیت برخی اجراهای قبلی |
| P1-1 | P1 | مقایسه دوره‌های متوالی بین فایل‌ها (D-03) | گزارش‌های ماه‌به‌ماه رایج‌اند | excel/multi_source_engine.py; excel/period_alignment.py | P1-5 | دو فایل مرداد/شهریور → مقایسه با تاریخ واقعی | استنتاج دوره نادرست |
| P1-2 | P1 | accident_semantics ردیفی (D-04) | چیدمان شاخص/تعداد رایج است | excel/accident_semantics.py; excel/indicator_periods.py | P1-6 | acc.xlsx → metrics/findings غیرخالی | برچسب مبهم فوتی |
| P1-3 | P1 | اتصال گزینه‌های UI (D-08) | کاربر دسکتاپ Word/قالب/AI الزامی ندارد | ui/desktop/workers.py; ui/desktop/main_window.py | P0-1 | UI → DOCX با قالب؛ require_ai | پیچیدگی UI |
| P1-4 | P1 | CLI مجموعه اسناد/فرمت مختلط (D-09) | --folder اسناد Word/PDF را نادیده می‌گیرد | app/folder_workflow.py; ui/cli.py | P1-3 | folder شامل xlsx+docx → هر دو خوانده شوند | رفتار قدیمی |
| P1-5 | P1 | شناسایی ماه‌در‌ردیف (D-17) | جدول تک‌برگه‌ای ماهانه اکنون ۰ ماه می‌شود | excel/period_integration.py | — | monthly.xlsx → months و رتبه‌بندی | تداخل با ماه‌به‌برگه |
| P1-6 | P1 | پروفایل شاخص ردیفی چندمنبعی (D-19) | تعارض منابع در چیدمان تک‌ستونی دیده نمی‌شود | excel/multi_source_engine.py | P1-2 | a=500/b=520 → یک conflict | ادغام ناخواسته |
| P1-7 | P1 | رتبه‌بندی شاخص‌های ردیفی (D-18) | درخواست بیشترین بی‌پاسخ می‌ماند | excel/data_qa.py; quality/gate.py | P1-5 | پاسخ رتبه‌بندی با منبع یا exit 3 | اولویت‌بندی اشتباه |
| P2-1 | P2 | کاهش except Exception (D-10) | خطاهای خاموش عیب‌یابی را سخت می‌کنند | src/** | — | لاگ زمینه‌دار؛ تست خطا | — |
| P2-2 | P2 | یکسان‌سازی درصد (D-11) | ۲۵ درصد و 25% یکسان نیستند | excel/normalization.py | — | تست هر دو شکل | تغییر رفتار پارس |
| P2-3 | P2 | اصلاح نمایش پوشش (D-05) | شماره ردیف به‌عنوان روز نمایش داده می‌شود | excel/structure_intelligence.py; excel/generic_report.py | — | فایل بدون ستون روز → بدون روز | — |
| P2-4 | P2 | Prompt Injection (D-15) | متن سند می‌تواند دستور تزریق کند | ai/context_builder.py; ai/prompts.py | — | سند مخرب روایت را منحرف نکند | — |
| P3-1 | P3 | ادغام نویسندگان گزارش (D-14) | موازی‌کاری نگهداری را سخت می‌کند | reporting/*; excel/*report* | — | خروجی یکسان | — |
| P3-2 | P3 | آزمون واقعی Qwen | مشارکت مدل UNVERIFIED است | ai/* | P0-1 | سه سناریو با telemetry | — |
| P3-3 | P3 | پذیرش فایل‌های مالک | فایل واقعی در دسترس نیست | — | P0-1 | پذیرش ویندوز | — |

---

# بخش ۵ — دروازه ۱۷ مرحله

| # | مرحله | وضعیت | خلاصه |
| --- | --- | --- | --- |
| 1 | source_availability | PASS | فایل منبع موجود و قابل دسترسی است. |
| 2 | source_integrity | PASS | فایل منبع پس از پردازش تغییر نکرده است. |
| 3 | file_readability | PASS | ۲ برگه خوانده شد. |
| 4 | extraction_completeness | PASS | ۲ برگه و ۲ بلوک استخراج شد. |
| 5 | block_detection | PASS | ۲ بلوک با مرز مشخص تشخیص داده شد. |
| 6 | period_identification | PASS | ۵ منبع دوره شناسایی شد. |
| 7 | semantic_classification | PASS | ۶ فیلد طبقه‌بندی شد. |
| 8 | data_quality | PASS | کیفیت داده: PASS. |
| 9 | statistical_validity | WARNING | ۲ رابطه آماری بررسی شد. |
| 10 | duplicate_detection | WARNING | ۰ گروه تکراری و ۲ رابطه دسته ثبت شد. |
| 11 | cross_source_reconciliation | PASS | تحلیل تک‌منبعی؛ تجمیع بین‌فایلی انجام نشد. |
| 12 | provenance_completeness | PASS | ۲۴ مقدار مهم با شواهد منبع ثبت شد. |
| 13 | ai_participation | PASS | تحلیل مدل درخواست نشد؛ خروجی قاعده‌محور. |
| 14 | request_fulfillment | PASS | درخواست مشخصی ثبت نشد؛ تحلیل استاندارد. |
| 15 | output_format | PASS | قالب خروجی Word معتبر است. |
| 16 | document_integrity | PASS | سند نهایی بازخوانی و اعتبارسنجی شد. |
| 17 | report_completeness | PASS | کامل بودن گزارش نهایی بررسی شد. |
