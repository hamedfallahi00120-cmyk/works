# پیوست اصلاح ممیزی — AUDIT-01

**هم‌راستاسازی رجیستر ممیزی، تفکیک محورها، رفع چرخه وابستگی و بازتولیدپذیری امتیاز**

| مورد | مقدار |
| :--- | :--- |
| وظیفه | `AUDIT-01` — Independent Audit Register Consistency and Traceability |
| مرجع | Pull Request #21 — `audit/final-independent-audit` |
| شاخه کاری | `audit/audit-01-register-consistency` |
| مبنای ممیزی‌شده | `35021540b3fedba268ef3f049f500f13f208141d` (Phase 07 / PR #20) |
| سر شاخه ممیزی v1 | `df8f66d11c59059f9ca9b1187e1990340294bab7` (v1 = baseline + `audit/`) |
| نوع تغییر | فقط مستندات و رجیسترهای `audit/` — هیچ فایل `src/`، `tests/`، `config/`، `requirements*` یا `run_engine.py` تغییر نکرد |
| تصمیم اصلی | **NOT READY FOR REAL ADMINISTRATIVE USE** — حفظ شد |
| امتیاز اصلی (v1) | **۲.۴۰ از ۵ (۴۸٪)** — حفظ شد |

> این سند **جایگزین** ممیزی اصلی نیست. سابقه v1 دست‌نخورده می‌ماند و این
> پیوست، اصلاح‌های شناسه/وضعیت/وابستگی/امتیاز را جداگانه ثبت می‌کند. هیچ
> یافته‌ای حذف یا پنهان نشده است.

---

## 0. هدف و روش

ممیزی v1 از نظر دامنه و شواهد کامل است، اما چهار ناسازگاری داخلی داشت که
قابل ردیابی بودن و بازتولیدپذیری آن را تضعیف می‌کرد:

1. شناسه `EXT` در سه فایل سه معنی متفاوت داشت.
2. `QG-01..03` با برچسب «نگاشت فرضی» اما وضعیت `VERIFIED` ثبت شده بود.
3. شدت ایراد، اولویت اصلاح، مسدودکنندگی انتشار و وضعیت تأیید در یک ستون
   مخلوط شده بود.
4. گراف وابستگی یک چرخه (`P1-2 ↔ P1-6`) و چند ترتیب متناقض داشت.

روش کار:

- همه فایل‌های v1 خوانده شد (گزارش ۱۱۸۴ خطی، سه CSV، دو کارپوشه Excel،
  `CORRECTIVE_PROMPTS.md` و `EVIDENCE_INDEX.md`).
- هر مسیر و لنگر تابع در مبنای `3502154` دوباره بررسی شد.
- رجیسترهای v1.1 به‌صورت ماشین‌خوان و قابل بازتولید ساخته شدند
  (`build_registers_v1_1.py`) و با یک اعتبارسنج مستقل
  (`validate_registers_v1_1.py`، ۲۶۰۷ بررسی) تأیید شدند.
- هیچ یافته اصلی، شاهد، یا تصمیمی حذف نشد؛ هر تغییر در ستون
  `original_note` / بخش ۱۳ ثبت شده است.

---

## 1. تأیید وضعیت مبنا

| بررسی | نتیجه |
| :--- | :--- |
| `git rev-parse HEAD` در شاخه ممیزی | `df8f66d` |
| والد شاخه ممیزی | `3502154` — همان مبنای اعلام‌شده |
| `3502154` جد ممیزی است؟ | بله (`git merge-base --is-ancestor`) |
| درخت کاری در شروع | پاک؛ فقط `audit/` اضافه شده بود |
| `scripts/verify_release.py` | **وجود ندارد** |
| `scripts/build_release.py::verify` | وجود دارد (L392) |
| `src/local_office_ai/ai/prompts.py` | **وجود ندارد** |
| `src/local_office_ai/ai/prompt_manager.py` | وجود دارد |

---

## 2. خلاصه یافته‌های اصلاحی

| # | یافته v1 | اصلاح v1.1 | فایل‌های متأثر |
| :--- | :--- | :--- | :--- |
| A-01 | `EXT-01..07` در گزارش، `EXT-01..16` در ماتریس، `EXT-01..03` در docs | `FMT-01..16` برای فرمت/ساختار + `EXT-01..07` به‌عنوان فضای نام قابلیت با crosswalk | `requirement_register_v1_1.csv`, `ext_crosswalk_v1_1.csv`, هر دو Excel |
| A-02 | `QG-01..03` = `VERIFIED` با نگاشت فرضی | `PARTIALLY VERIFIED` + `mapping_status=ASSUMED` | رجیستر الزامات |
| A-03 | شدت/اولویت/مسدودکنندگی/تأیید مخلوط | چهار ستون مستقل برای ۲۰ ایراد | `defect_register_v1_1.csv` |
| A-04 | D-02b بدون پرامپت/آزمون اختصاصی | وظیفه `P0-2b` + آزمون پذیرش | `corrective_roadmap_v1_1.csv`, `CORRECTIVE_PROMPTS_v1_1.md` |
| A-05 | D-12/D-13 بدون ردیابی اصلاح | وظایف `P2-5` و `P2-6` | همان |
| A-06 | چرخه `P1-2 ↔ P1-6` و ترتیب متناقض | گراف بدون چرخه + ترتیب topological | `dependency_graph_v1_1.csv`, `dependency_order_v1_1.csv` |
| A-07 | ترتیب «شاخص ردیفی / ماه‌در‌ردیف / چندمنبعی / مقایسه زمانی» مبهم | `P1-0 → P1-5 → P1-6 → P1-1` | گراف وابستگی |
| A-08 | `scripts/verify_release.py` ناموجود | `python scripts/build_release.py --verify …` | `CORRECTIVE_PROMPTS_v1_1.md`, D-06 |
| A-09 | `ai/prompts.py` ناموجود | `ai/prompt_manager.py` | D-15 |
| A-10 | چند لنگر خطی کهنه/جابه‌جا | لنگرهای واقعی + نام تابع | `defect_register_v1_1.csv` |
| A-11 | فرمول امتیاز صریح نبود | فرمول + بازمحاسبه شفاف | `scoring_recalculation_v1_1.csv`, `scoring_summary_v1_1.csv` |
| A-12 | شواهد مصنوعی بازتولیدپذیر نبود | مولد fixture امن + راهنمای بازتولید | `audit/fixtures/`, `REPRODUCIBILITY.md` |

---

## 3. یکسان‌سازی شناسه `EXT`

### 3.1 وضعیت v1

| منبع | بازه | معنی |
| :--- | :--- | :--- |
| `FINAL_INDEPENDENT_AUDIT_FA.md` §7.4 | `EXT-01..07` | قابلیت‌های استخراج (هدر تطبیقی، ادغام، نقش ردیف، چندفرمت، OCR، استاندارد رکورد، تکرار/ناقص) |
| `compliance_matrix.csv` و شیت «ماتریس الزامات» | `EXT-01..16` | فرمت/ساختار (Excel، CSV، Word، PDF، …) |
| `docs/PHASE_03_DOCUMENT_INGESTION.md` | `EXT-01..03` | مرجع اصلی: هدر تطبیقی، ادغام هدر، نقش ردیف |

سه معنی متفاوت برای یک پیشوند، ردیابی «الزام → شاهد → آزمون» را غیرممکن
می‌کرد. `EXT-05` در گزارش یعنی «OCR» و در ماتریس یعنی «PDF اسکن‌شده»؛
`EXT-04` در گزارش یعنی «چندفرمت» و در ماتریس یعنی «PDF متنی».

### 3.2 اصلاح v1.1

- **`EXT-01..03`** دقیقاً همان تعریف مستند `docs/PHASE_03_DOCUMENT_INGESTION.md`
  می‌ماند (منشأ: `docs`).
- **`EXT-04..07`** به‌عنوان توسعه‌های ممیزی نگه داشته می‌شوند و صریحاً
  `origin=audit-defined` علامت می‌خورند.
- **۱۶ ردیف فرمت/ساختار** از `EXT-01..16` به **`FMT-01..16`** تغییر نام
  می‌دهند. `original_id` هر ردیف مقدار قدیمی را نگه می‌دارد، بنابراین
  ارجاع‌های تاریخی گم نمی‌شوند.
- یک **crosswalk** صریح (`ext_crosswalk_v1_1.csv`) هر `EXT` را به `FMT`،
  منبع کد، شاهد/آزمون و وضعیت وصل می‌کند.

| EXT | موضوع | منشأ | نگاشت به FMT | وضعیت |
| :--- | :--- | :--- | :--- | :--- |
| EXT-01 | جست‌وجوی تطبیقی هدر | docs | FMT-10, FMT-11 | VERIFIED |
| EXT-02 | ادغام هدر merged | docs | FMT-09, FMT-10 | VERIFIED |
| EXT-03 | نقش‌های ردیف و شناسه | docs | FMT-12, FMT-13, FMT-14 | VERIFIED |
| EXT-04 | چندفرمت Word/PDF/PPTX | audit-defined | FMT-03, FMT-04, FMT-06 | VERIFIED (synthetic) |
| EXT-05 | OCR / PDF اسکن‌شده / تصویر | audit-defined | FMT-05, FMT-07, FMT-08 | CODE-ONLY / UNVERIFIED |
| EXT-06 | استاندارد رکورد + گزارش استخراج | audit-defined | — (cross-cutting) | VERIFIED |
| EXT-07 | داده تکراری/ناقص | audit-defined | FMT-14, FMT-15 | VERIFIED |

> تعداد ردیف‌های الزامات تغییر نکرد: **۱۱۹** ردیف. ۱۶ ردیف `EXT` فقط
> تغییر نام دادند؛ `EXT-01..07` یک نمای قابلیت (crosswalk) است، نه ۷ ردیف
> الزام تازه. این تصمیم عمدی است تا شمارش «۱۱۹ الزام» v1 معتبر بماند.

---

## 4. اصلاح `QG-01..03` و بازمحاسبه امتیاز

### 4.1 چرا `VERIFIED` نادرست بود

گزارش v1 در §11.1.1 صریح می‌گوید:

> «QG-01..03 در سند اصلی نام توصیفی نداشتند؛ نگاشت … **فرضی** است.»

اما ماتریس الزامات همان سه ردیف را `VERIFIED` ثبت کرده بود. رفتار مرحله
(دسترس‌پذیری منبع، یکپارچگی منبع، خوانایی فایل) در اجرای واقعی
`tpl_out.docx` با `PASS` دیده شده است؛ آنچه شاهد ندارد، **شناسه الزام**
است، نه رفتار. بنابراین:

- `verification_status` = **`PARTIALLY VERIFIED`**
- `mapping_status` = **`ASSUMED`**
- `release_blocking` = `NO` (این یک نقص provenance است، نه مسدودکننده انتشار)
- `notes` = توضیح تفکیک «رفتار تأییدشده / شناسه فرضی»

### 4.2 بازمحاسبه شمارش

| وضعیت | v1 | v1.1 | تغییر |
| :--- | ---: | ---: | ---: |
| VERIFIED | ۶۷ | ۶۴ | −۳ |
| PARTIALLY VERIFIED | ۲۲ | ۲۵ | +۳ |
| CODE-ONLY | ۱۷ | ۱۷ | ۰ |
| UNVERIFIED | ۶ | ۶ | ۰ |
| FAILED | ۷ | ۷ | ۰ |
| **جمع** | **۱۱۹** | **۱۱۹** | **۰** |

### 4.3 اثر بر امتیاز

- **امتیاز اصلی v1 (Method A):** `۲.۴۰ / ۵` — **حفظ شد** (داوری کیفی هفت حوزه).
- **حساسیت یک‌به‌یک QG:** پوشش الزامات QG از `۰.۸۱۲۵` به `۰.۷۱۸۸` می‌رسد
  (`Δ = −۰.۴۶۸۸` امتیاز در مقیاس ۰–۵). با اعمال یک‌به‌یک روی امتیاز کیفی
  QG (۲.۰) و وزن ۱۵٪:
  - امتیاز QG: `۲.۰ − ۰.۴۶۸۸ = ۱.۵۳۱۲`
  - امتیاز کل: `۲.۴۰ − ۰.۱۵ × ۰.۴۶۸۸ = ۲.۳۲۹۷ ≈ ۲.۳۳ / ۵`
- **شاخص پوشش قابل‌بازتولید (Method B):** `۳.۴۸۸۷ / ۵` — این یک
  **معیار پوشش الزامات** است، نه «آمادگی». بالاتر بودن آن فقط نشان می‌دهد
  بسیاری از الزامات `VERIFIED`/`CODE-ONLY` هستند؛ تصمیم را تغییر نمی‌دهد.

> **تصمیم تغییر نکرد.** ۷ الزام `FAILED`، ۶ الزام `UNVERIFIED` و ۶ ایراد
> مسدودکننده انتشار (P0) وجود دارند. امتیاز تجمیعی هرگز بر شکست مسدودکننده
> غلبه نمی‌کند.

فرمول کامل در بخش ۱۰.

---

## 5. تفکیک چهار محور ایراد

v1 یک ستون «شدت» داشت و اولویت را فقط از پیشوند `P0..P3` در فایل نقشه راه
می‌شد فهمید. v1.1 چهار محور مستقل دارد:

| محور | مقادیر | معنی |
| :--- | :--- | :--- |
| `severity` | `CRITICAL` / `HIGH` / `MEDIUM` / `LOW` / `INFORMATIONAL` | شدت اثر اگر ایراد رخ دهد |
| `priority` | `P0` / `P1` / `P2` / `P3` | ترتیب اصلاح |
| `release_blocking` | `YES` / `NO` | آیا انتشار اداری را مسدود می‌کند |
| `verification_status` | `VERIFIED` / `PARTIALLY VERIFIED` / `CODE-ONLY` / `UNVERIFIED` / `FAILED` | آیا خود ایراد با شاهد اجرایی تأیید شده است |

نتیجه: ۶ ایراد `release_blocking=YES` (همه `P0`): `D-01`, `D-02`, `D-02b`,
`D-06`, `D-07`, `D-16`. بقیه `NO` هستند حتی اگر شدت `HIGH` داشته باشند.

نمونه تفکیک:

| ایراد | severity | priority | release_blocking | verification_status |
| :--- | :--- | :--- | :--- | :--- |
| D-01 | CRITICAL | P0 | YES | FAILED |
| D-02b | HIGH | P0 | YES | FAILED |
| D-03 | HIGH | P1 | NO | FAILED |
| D-09 | MEDIUM | P1 | NO | PARTIALLY VERIFIED |
| D-12 | LOW | P2 | NO | VERIFIED |
| D-14 | INFORMATIONAL | P3 | NO | PARTIALLY VERIFIED |

`D-09` در v1 «FAILED» ثبت شده بود. در مبنای ممیزی، `scan()` فقط
`xlsx/xlsm` برمی‌گرداند، اما `FolderWorkflow.run()` آرگومان `documents` و
منابع صریح غیر-Excel را می‌پذیرد. بنابراین وضعیت به `PARTIALLY VERIFIED`
اصلاح شد، نه `FAILED` کامل.

---

## 6. نگاشت `D-02b` به پرامپت و آزمون

v1 ایراد `D-02b` را ثبت کرده بود اما هیچ وظیفه/پرامپت/آزمون اختصاصی نداشت؛
فقط `P0-2` برای `D-02` وجود داشت.

v1.1 اضافه می‌کند:

- **وظیفه:** `P0-2b` — «حذف ردیف والد از آمار توصیفی»
- **وابستگی:** `P0-2` (سیاست مشترک `ComponentSetPolicy`)
- **فایل‌ها:** `excel/statistical_analysis.py` (`_profile_column` L549،
  `_fill_numeric` L660)، `app/workflow.py`
- **آزمون پذیرش:** `sample_accident.xlsx` → `total=120` و `mean=40`
  (یا علامت «غیرجمع‌پذیر»)؛ هیچ گزارش با `۲۴۰` به‌عنوان جمع اداری منتشر نشود.
- **آزمون پیشنهادی:**
  `tests/test_generic_statistics.py::test_descriptive_stats_exclude_probable_parent`
- **پرامپت:** بخش `P0-2b` در `CORRECTIVE_PROMPTS_v1_1.md`

**اصلاح مسیر:** v1 فایل `excel/duplicate_control.py` و تابع
`_profile_column` را به آن نسبت داده بود. بررسی مبنای `3502154` نشان می‌دهد
`_profile_column` در `statistical_analysis.py:549` است و `_fill_numeric` در
همان فایل L660. `duplicate_control.py` روابط والد/فرزند را فراهم می‌کند اما
مسیر کد آمار توصیفی نیست. این تصحیح در `original_note` ثبت شده است.

---

## 7. ردیابی اصلاح `D-12` و `D-13`

| ایراد | وظیفه | فایل | آزمون پذیرش |
| :--- | :--- | :--- | :--- |
| D-12 — بررسی `output==input` بعد از تحلیل | `P2-5` | `app/workflow.py:run` (L250 و L283) | `same.xlsx` → exit 2 **پیش از** تحلیل؛ هیچ JSON پردازش نوشته نشود |
| D-13 — خلاصه پوشه «شاخص 0» | `P2-6` | `app/folder_workflow.py` (شمارش L335؛ `_folder_summary` L807) | پوشه با ۴ مقایسه شاخص → خلاصه عدد ۴ را نشان دهد |

هر دو وظیفه در نقشه راه، گراف وابستگی و ماتریس ردیابی ثبت شده‌اند.
`D-12` در v1 بدون وظیفه بود؛ `D-13` هم همین‌طور.

---

## 8. گراف وابستگی بدون چرخه

### 8.1 چرخه و تناقض v1

| مشکل | جزئیات |
| :--- | :--- |
| چرخه | `P1-2` (accident ردیفی) وابسته به `P1-6` (پروفایل چندمنبعی) بود؛ `P1-6` هم وابسته به `P1-2` |
| ترتیب متناقض | `CORRECTIVE_PROMPTS.md` ترتیب `P1-1 → P1-2 → P1-5 → P1-6` را پیشنهاد می‌داد، در حالی که `P1-1` به `P1-5` و `P1-2` به `P1-6` وابسته بود |
| وابستگی غیرواقعی | `P0-2 → P0-1`، `P1-3 → P0-1`، `P1-4 → P1-3`، `P3-2 → P0-1` بدون رابطه واقعی |

### 8.2 گراف v1.1

وابستگی‌های واقعی:

```
P0-2b → P0-2
P0-3  → P0-5
P1-2  → P1-0
P1-5  → P1-0
P1-6  → P1-0
P1-1  → P1-5, P1-6
P1-7  → P1-5, P1-0
P3-3  → P0-1, P0-2, P0-2b, P0-3, P0-4, P0-5, P3-2
```

`P1-0` یک وظیفه پایه تازه است: **استخراج مشترک شاخص ردیفی**. سه مسیر
`indicator_periods`، `accident_semantics` و `multi_source_engine` نباید سه
استخراج جدا داشته باشند.

### 8.3 ترتیب اجرا (topological، بدون چرخه)

```
P0-1 → P0-2 → P0-2b → P0-4 → P0-5 → P0-3
→ P1-0 → P1-2 → P1-3 → P1-4 → P1-5 → P1-6 → P1-1 → P1-7
→ P2-1 → P2-2 → P2-3 → P2-4 → P2-5 → P2-6
→ P3-1 → P3-2 → P3-3
```

### 8.4 ترتیب خواسته‌شده بین چهار قابلیت

| گام | وظیفه | چرا قبل است |
| :--- | :--- | :--- |
| ۱ | `P1-0` شاخص ردیفی مشترک | پایه استخراج برای accident، ranking و multi-source |
| ۲ | `P1-5` ماه‌در‌ردیف | مدل دوره را از برچسب ردیف می‌سازد |
| ۳ | `P1-6` پروفایل چندمنبعی | از شاخص ردیفی و دوره استفاده می‌کند |
| ۴ | `P1-1` مقایسه زمانی | به دوره (`P1-5`) و پروفایل منبع (`P1-6`) نیاز دارد |

`P1-2` (accident ردیفی) و `P1-7` (رتبه‌بندی ردیفی) به‌ترتیب بعد از `P1-0`
و `P1-5` می‌آیند.

---

## 9. اعتبارسنجی مسیرها و لنگرها

### 9.1 مسیرهای نادرست v1

| ارجاع v1 | واقعیت در `3502154` | اصلاح |
| :--- | :--- | :--- |
| `python scripts/verify_release.py` | فایل وجود ندارد | `python scripts/build_release.py --verify <archive> --expect-commit <sha>` (`verify` در L392) |
| `ai/prompts.py` (D-15) | فایل وجود ندارد | `ai/prompt_manager.py` |
| `excel/duplicate_control.py` + `_profile_column` (D-02b) | `_profile_column` در `statistical_analysis.py:549` | فایل/تابع تصحیح شد |

### 9.2 لنگرهای خطی کهنه

| ایراد | لنگر v1 | لنگر واقعی v1.1 |
| :--- | :--- | :--- |
| D-01 | `gate.py:1505-1550` | `gate.py:_request_fulfillment` (L1464) |
| D-02b | `_fill_numeric 549-660` | `_profile_column` L549؛ `_fill_numeric` L660 |
| D-03 | `496-508` | `_cross_source_comparisons` L541 |
| D-05 | `1016-1021` | `_coverage` L981 |
| D-08 | `81-125` | `AnalysisWorker` L81؛ `run` L110 |
| D-12 | `251/284` | `run` L250 و L283 |
| D-13 | `336-340` | شمارش L335؛ `_folder_summary` L807 |
| D-17 | `738-852` | `PeriodIntegration.build` L738 (تأیید شد) |

> لنگرهای خطی با گذشت زمان جابه‌جا می‌شوند. v1.1 نام تابع/کلاس را به‌عنوان
> لنگر پایدار ثبت می‌کند و شماره خط فقط راهنماست.

### 9.3 بررسی خودکار

`validate_registers_v1_1.py` وجود این مسیرها/توابع را بررسی می‌کند:

- `scripts/build_release.py::verify` موجود؛ `scripts/verify_release.py` ناموجود.
- `ai/prompt_manager.py` موجود؛ `ai/prompts.py` ناموجود.
- `_comparison_answers`, `_request_fulfillment`, `_profile_column`,
  `_fill_numeric`, `_cross_source_comparisons`, `build_accident_semantics`,
  `_collect_block`, `_coverage`, `PeriodIntegration.build`,
  `run_status_from_gate`, `scan`, `AnalysisWorker`.
- هیچ مسیر مفقودی در `defect_register_v1_1.csv` وجود ندارد (به‌جز
  `RELEASE_FILES.sha256` و `RELEASE_MANIFEST.json` که artifact تولیدی و
  git-ignored هستند).

---

## 10. فرمول امتیازدهی (صریح و قابل بازتولید)

### 10.1 Method A — امتیاز کیفی اصلی (حفظ‌شده)

هفت حوزه، وزن‌ها جمعاً ۱۰۰٪:

`Score_A = Σ (w_i × s_i)` با `s_i ∈ [0,5]`.

| حوزه | وزن | امتیاز v1 | سهم |
| :--- | ---: | ---: | ---: |
| AI Runtime | ۲۰٪ | ۲ | ۰.۴۰ |
| Extraction | ۱۵٪ | ۳ | ۰.۴۵ |
| Multi-Source | ۲۰٪ | ۲ | ۰.۴۰ |
| Reporting | ۱۵٪ | ۳ | ۰.۴۵ |
| Quality Gates | ۱۵٪ | ۲ | ۰.۳۰ |
| Hardware & UX | ۵٪ | ۲ | ۰.۱۰ |
| Security & Reliability | ۱۰٪ | ۳ | ۰.۳۰ |
| **جمع** | **۱۰۰٪** | — | **۲.۴۰** |

درصد: `۲.۴۰ / ۵ = ۴۸٪`. این امتیاز حفظ شد.

### 10.2 Method A′ — حساسیت اصلاح `QG-01..03`

اعتبار هر الزام: `VERIFIED=1.0`, `PARTIALLY VERIFIED=0.5`,
`CODE-ONLY=0.25`, `UNVERIFIED=0`, `FAILED=0`.

```
QG_before = (12×1.0 + 2×0.5) / 16 = 0.8125
QG_after  = ( 9×1.0 + 5×0.5) / 16 = 0.71875
Δ_points  = 5 × (0.71875 − 0.8125) = −0.46875
Score_A′  = 2.40 + 0.15 × (−0.46875) = 2.3297 ≈ 2.33 / 5 (46.6%)
```

### 10.3 Method B — شاخص پوشش الزامات (مکمل، نه آمادگی)

```
coverage_domain = (V + 0.5·P + 0.25·C) / N
Score_B = 5 × [ Σ_domains (w_i × coverage_i) + 0.10 × 0.60 ]
```

`0.60` برای Security است که در ماتریس الزامات ردیف ندارد و امتیاز کیفی
اصلی `۳/۵` حفظ می‌شود.

| حوزه | N | V | P | C | U | F | پوشش | امتیاز ۰–۵ |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| AI | ۲۰ | ۷ | ۲ | ۱۰ | ۱ | ۰ | ۰.۵۲۵۰ | ۲.۶۲۵ |
| FMT (Extraction) | ۱۶ | ۱۲ | ۱ | ۲ | ۱ | ۰ | ۰.۸۱۲۵ | ۴.۰۶۳ |
| MS (Multi-Source) | ۱۸ | ۹ | ۸ | ۰ | ۰ | ۱ | ۰.۷۲۲۲ | ۳.۶۱۱ |
| REP (Reporting) | ۲۶ | ۲۱ | ۵ | ۰ | ۰ | ۰ | ۰.۹۰۳۸ | ۴.۵۱۹ |
| QG (Quality Gates) | ۱۶ | ۹ | ۵ | ۰ | ۰ | ۲ | ۰.۷۱۸۸ | ۳.۵۹۴ |
| HW (Hardware & UX) | ۱۹ | ۶ | ۳ | ۵ | ۴ | ۱ | ۰.۴۶۰۵ | ۲.۳۰۳ |
| Security | — | — | — | — | — | — | ۰.۶۰۰۰ | ۳.۰۰۰ |
| **وزنی** | ۱۱۵ | ۶۴ | ۲۴ | ۱۷ | ۶ | ۴ | **۰.۶۹۷۷** | **۳.۴۸۹** |

> `N=۱۱۵` چهار ردیف `AUD-01..04` (یافته‌های ممیزی، نه حوزه وزنی) را کنار
> می‌گذارد. شمارش کل ۱۱۹ در بخش ۴.۲ گزارش شده است.
>
> تفاوت ستون‌ها با شمارش کل، دقیقاً همان چهار ردیف `AUD` است:
> `AUD-01/02/03 = FAILED` و `AUD-04 = PARTIALLY VERIFIED`. بنابراین
> `P` جدول ۲۴ + ۱ = ۲۵ و `F` جدول ۴ + ۳ = ۷ می‌شود و با بخش ۴.۲
> سازگار است. `V` و `C` و `U` بین دو شمارش یکسان‌اند.

### 10.4 تفسیر

- `۲.۴۰` (Method A) امتیاز رسمی و مبنای تصمیم است.
- `۲.۳۳` (Method A′) نشان می‌دهد اصلاح `QG-01..03` چقدر امتیاز را جابه‌جا
  می‌کند.
- `۳.۴۹` (Method B) یک **شاخص پوشش** است و نباید «آمادگی» خوانده شود.
  تصمیم `NOT READY` است چون ۷ الزام `FAILED` و ۶ ایراد مسدودکننده (P0)
  وجود دارد.

فایل‌های بازتولید: `scoring_recalculation_v1_1.csv`،
`scoring_summary_v1_1.csv`، و بخش `build_scoring` در
`build_registers_v1_1.py`.

---

## 11. ماتریس ردیابی

`traceability_matrix_v1_1.csv` برای هر ۱۱۹ الزام این زنجیره را ثبت می‌کند:

`requirement_id → defect_id → evidence_ids → source_location → remediation_task → acceptance_test → verification_status`

نمونه:

| الزام | ایراد | شاهد | منبع | وظیفه | آزمون |
| :--- | :--- | :--- | :--- | :--- | :--- |
| REP-02 | D-01 | E-05 | `reporting/*` | P0-1 | `tests/test_phase06_quality_gates.py` + proposed |
| QG-07 | D-01 | E-05 | `quality/gate.py` | P0-1 | همان |
| QG-15 | D-06 | E-04 | `RELEASE_FILES.sha256` | P0-4 | `scripts/build_release.py --verify` |
| AUD-01 | D-16 | E-27 | `quality/status.py` | P0-5 | proposed `test_text_only_workbook_not_valid` |
| AUD-02 | D-17 | E-22 | `excel/period_integration.py` | P1-5 | proposed `test_month_in_row_periods.py` |
| AUD-03 | D-19 | E-26 | `excel/multi_source_engine.py` | P1-6 | proposed `test_single_column_source_conflict` |
| AUD-04 | D-18 | E-23 | `excel/data_qa.py` | P1-7 | proposed `test_row_indicator_ranking.py` |

> آزمون‌هایی که با `proposed` علامت خورده‌اند هنوز نوشته نشده‌اند؛ این
> ممیزی فقط مستندات را اصلاح می‌کند و هیچ آزمون/کدی اضافه نمی‌کند.

---

## 12. بازتولیدپذیری شواهد مصنوعی

### 12.1 ارزیابی صادقانه

| شاهد | ورودی | وضعیت بازتولید |
| :--- | :--- | :--- |
| E-03، E-05..E-27 | فایل‌های `/tmp/audit/*.xlsx` | **قابل بازتولید ساختاری** با fixture تازه؛ هش یکسان ممکن نیست |
| E-02 | GitHub Actions run `46284335760` | خارجی؛ فقط با دسترسی به CI |
| E-04 | `RELEASE_MANIFEST.json` از کامیت `9a70cfe` | خارجی/تاریخی؛ artifact در مخزن نیست |
| E-13، GPU/OCR/UI | سخت‌افزار/ویندوز مالک | فقط owner-side |

فایل‌های JSON در `audit/evidence/processed/` مسیر `/tmp/audit/...` و
`source_sha256` را ثبت می‌کنند، اما خود ورودی‌ها در مخزن نیستند. بنابراین
v1 «مستقل قابل بازتولید» نبود.

### 12.2 اصلاح

- مولد امن: `audit/fixtures/generate_audit_fixtures.py`
- ۱۱ fixture مصنوعی برای D-01، D-02b، D-03، D-04، D-16، D-17، D-19، E-20، E-21
- خروجی پیش‌فرض `audit/fixtures/generated/` و git-ignored
- هیچ داده مالک، نام سازمان یا رکورد واقعی در fixture نیست

### 12.3 محدودیت

بازتولید **بایت‌به‌بایت** ممکن نیست: فایل‌های `/tmp/audit` از بین رفته‌اند و
openpyxl فراداده‌ی workbook را تغییر می‌دهد. بازتولید **معنایی/ساختاری**
(همان چیدمان، همان یافته) ممکن است. راهنمای کامل: `REPRODUCIBILITY.md`.

---

## 13. حفظ سابقه اصلی

هیچ فایل v1 حذف نشد و هیچ یافته/شاهدی بازنویسی نشد. سه فایل فقط یک
**یادداشت اصلاح قابل‌مشاهده** گرفتند تا خواننده از وجود v1.1 باخبر شود:

| فایل | تغییر |
| :--- | :--- |
| `FINAL_INDEPENDENT_AUDIT_FA.md` | بنر اصلاح در ابتدا؛ یادداشت در §7.4 و §11.1.1؛ تصحیح مسیر `ai/prompts.py` → `ai/prompt_manager.py`؛ تصحیح فرمان `verify_release.py` |
| `AUDIT_PACKAGE.md` | بنر اصلاح در ابتدا |
| `README.md` | بخش «اصلاح AUDIT-01» در انتها |

فایل‌های زیر **کاملاً دست‌نخورده** ماندند:

- `FINAL_AUDIT_REGISTER.xlsx`
- `COMPLIANCE_MATRIX.xlsx`
- `compliance_matrix.csv`
- `defect_register.csv`
- `corrective_roadmap.csv`
- `CORRECTIVE_PROMPTS.md`
- `EVIDENCE_INDEX.md`
- `ACCEPTANCE_AND_DECISION.md`
- `evidence/`

اصلاح‌ها در فایل‌های `*_v1_1.*` و همین پیوست ثبت شده‌اند. هر تغییر در ستون
`original_note` رجیستر ایرادات یا در بخش ۲ همین سند قابل ردیابی است.
تصمیم اصلی `NOT READY FOR REAL ADMINISTRATIVE USE` و امتیاز `۲.۴۰` حفظ شد.

---

## 14. فایل‌های تحویلی v1.1

| فایل | نقش |
| :--- | :--- |
| `AUDIT_01_CORRECTION_ADDENDUM.md` | همین پیوست |
| `requirement_register_v1_1.csv` | ۱۱۹ الزام با شناسه/وضعیت اصلاح‌شده |
| `compliance_matrix_v1_1.csv` | ماتریس انطباق اصلاح‌شده با شمای اصلی + ستون‌های اصلاح (`FMT`/`EXT`) |
| `defect_register_v1_1.csv` | ۲۰ ایراد با چهار محور و وظیفه/آزمون |
| `corrective_roadmap_v1_1.csv` | ۲۳ وظیفه با وابستگی اصلاح‌شده |
| `dependency_graph_v1_1.csv` | یال‌های گراف |
| `dependency_order_v1_1.csv` | ترتیب topological |
| `ext_crosswalk_v1_1.csv` | نگاشت `EXT-01..07` ↔ `FMT-01..16` |
| `scoring_recalculation_v1_1.csv` | امتیاز هر حوزه + پوشش |
| `scoring_summary_v1_1.csv` | خلاصه محاسبه امتیاز |
| `traceability_matrix_v1_1.csv` | زنجیره الزام → ایراد → شاهد → وظیفه → آزمون |
| `FINAL_AUDIT_REGISTER_v1_1.xlsx` | کارپوشه اصلاح‌شده ۱۲ شیت |
| `COMPLIANCE_MATRIX_v1_1.xlsx` | ماتریس انطباق اصلاح‌شده ۷ شیت |
| `CORRECTIVE_PROMPTS_v1_1.md` | پرامپت‌های مستقل با ترتیب/مسیر اصلاح‌شده |
| `REPRODUCIBILITY.md` | دستور بازتولید شواهد و امتیاز |
| `fixtures/generate_audit_fixtures.py` | مولد fixture امن |
| `validate_registers_v1_1.py` | اعتبارسنج اجرایی رجیسترها (۲۶۰۷ بررسی) |
| `build_registers_v1_1.py` | مولد قطعی رجیسترها |

---

## 14.1 ماتریس پاسخ به ۱۴ الزام وظیفه

| # | الزام | محل پاسخ | وضعیت |
| :--- | :--- | :--- | :--- |
| ۱ | یکسان‌سازی شناسه و معنای الزامات | §۳؛ `requirement_register_v1_1.csv`؛ `compliance_matrix_v1_1.csv` | PASS |
| ۲ | رفع ناسازگاری `EXT` بین گزارش/CSV/Excel | §۳؛ `ext_crosswalk_v1_1.csv`؛ `COMPLIANCE_MATRIX_v1_1.xlsx`؛ `FINAL_AUDIT_REGISTER_v1_1.xlsx` | PASS |
| ۳ | `QG-01..03` نباید `VERIFIED` باشند | §۴؛ `scoring_recalculation_v1_1.csv` | PASS |
| ۴ | تفکیک شدت/اولویت/مسدودکنندگی/تأیید | §۵؛ `defect_register_v1_1.csv` (چهار ستون مستقل) | PASS |
| ۵ | نگاشت `D-02b` به پرامپت و آزمون | §۶؛ وظیفه `P0-2b`؛ `CORRECTIVE_PROMPTS_v1_1.md` | PASS |
| ۶ | ردیابی اصلاح `D-12` و `D-13` | §۷؛ وظایف `P2-5` و `P2-6` | PASS |
| ۷ | رفع وابستگی چرخه‌ای/متناقض | §۸.۱–۸.۲؛ `dependency_graph_v1_1.csv` | PASS |
| ۸ | ترتیب شاخص ردیفی → ماه‌در‌ردیف → چندمنبعی → مقایسه زمانی | §۸.۴؛ `dependency_order_v1_1.csv` | PASS |
| ۹ | بررسی اسکریپت‌ها و مسیرها | §۹؛ `validate_registers_v1_1.py` (۲۶۰۷ بررسی شامل همه مسیرها) | PASS |
| ۱۰ | فرمول امتیاز صریح و بازتولیدپذیر | §۱۰؛ `scoring_recalculation_v1_1.csv`؛ `scoring_summary_v1_1.csv` | PASS |
| ۱۱ | ردیابی الزام → ایراد → شاهد → منبع → وظیفه → آزمون | §۱۱؛ `traceability_matrix_v1_1.csv` | PASS |
| ۱۲ | ارزیابی بازتولیدپذیری شواهد مصنوعی | §۱۲؛ `REPRODUCIBILITY.md` | PASS |
| ۱۳ | مولد fixture امن بدون داده مالک | §۱۲؛ `audit/fixtures/generate_audit_fixtures.py` | PASS |
| ۱۴ | حفظ تصمیم/یافته‌های اصلی و توضیح جداگانه امتیاز | §۱۳؛ بنرهای اصلاح؛ امتیاز `۲.۴۰` حفظ شد | PASS |

---

## 15. محدودیت‌ها

- این وظیفه **هیچ کد برنامه را تغییر نداد**؛ همه یافته‌های v1 درباره رفتار
  نرم‌افزار همچنان باز هستند.
- آزمون‌های `proposed` هنوز نوشته نشده‌اند؛ فقط مشخصات پذیرش آن‌ها ثبت شده است.
- `D-09` به `PARTIALLY VERIFIED` اصلاح شد، اما شاهد اجرایی تازه‌ای برای
  مسیر خودکار `scan()` تولید نشد.
- Method B یک شاخص پوشش است؛ نباید به‌عنوان «آمادگی ۷۰٪» تفسیر شود.
- شواهد واقعی Qwen، فایل‌های مالک، OCR، GPU و UI همچنان `UNVERIFIED` و
  owner-side هستند.
- بازتولید بایت‌به‌بایت شواهد v1 ممکن نیست؛ فقط بازتولید ساختاری.
