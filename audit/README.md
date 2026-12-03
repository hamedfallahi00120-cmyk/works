# ممیزی فنی نهایی مستقل — Local Office AI

این پوشه خروجی ممیزی مستقل، خواندنی و مبتنی بر شواهد پروژه Local Office AI است.
ممیزی **READ-ONLY** بوده و هیچ فایل کد، تنظیم، وابستگی، داده یا Release را تغییر نداده است.

| مورد | مقدار |
| :--- | :--- |
| مخزن | `hamedfallahi00120-cmyk/works` |
| شاخه ممیزی‌شده | `main` |
| HEAD | `35021540b3fedba268ef3f049f500f13f208141d` — squash-merge PR #20 (Phase 07) |
| نسخه | `0.7.0` / Phase 07 |
| تاریخ ممیزی | 2026-11-29 |
| امتیاز وزنی | **۲.۴۰ از ۵ (۴۸٪)** |
| تصمیم | **NOT READY FOR REAL ADMINISTRATIVE USE** |
| تعداد نقایص | ۲۰ |
| تعداد شواهد | ۲۸ |

## فایل‌ها

| فایل | توضیح |
| :--- | :--- |
| `FINAL_INDEPENDENT_AUDIT_FA.md` | گزارش کامل ۲۱ بخش + پیوست‌های شواهد، امتیازدهی و نگاشت EXT |
| `FINAL_AUDIT_REGISTER.xlsx` | رجیستر کامل ۹ شیت: خلاصه، ماتریس فازها، ۲۰ ایراد، ۱۱۹ الزام، ۲۸ شاهد، امتیازدهی، نگاشت EXT، نقشه راه، دروازه ۱۷ مرحله |
| `COMPLIANCE_MATRIX.xlsx` | ماتریس انطباق ۵ شیت: خلاصه، ثبت ایرادات، ماتریس الزامات، نقشه راه، دروازه ۱۷ مرحله |
| `DEFECT_REGISTER_P0_P3.md` | فهرست نقایص و اولویت‌بندی P0/P1/P2/P3 |
| `TARGET_ARCHITECTURE.md` | معماری هدف اصلاح‌شده برای جلوگیری از Patchهای پراکنده |
| `CORRECTIVE_PROMPTS.md` | پرامپت‌های اصلاحی مستقل P0-1 تا P2/P3 |
| `EVIDENCE_INDEX.md` | فهرست شواهد E-01..E-27 + E-12b |
| `ACCEPTANCE_AND_DECISION.md` | معیارهای پذیرش و تصمیم نهایی |
| `AUDIT_PACKAGE.md` | همان محتوای گزارش + ماتریس‌ها در یک فایل Markdown |
| `compliance_matrix.csv` | ماتریس الزامات برای Excel |
| `defect_register.csv` | فهرست ایرادات برای Excel |
| `corrective_roadmap.csv` | نقشه راه اصلاحات برای Excel |
| `evidence/` | شواهد خام آزمون‌های مصنوعی (JSON/MD) |

> فایل‌های ZIP و لینک‌های دانلود موقت در این PR ثبت نشده‌اند. منبع حقیقت،
> همین فایل‌های متنی/Excel و پوشه `evidence/` است.

## ترتیب مطالعه

1. `FINAL_INDEPENDENT_AUDIT_FA.md` — تصویر کامل وضعیت.
2. `COMPLIANCE_MATRIX.xlsx` — فاصله هر الزام از هدف.
3. `DEFECT_REGISTER_P0_P3.md` — اولویت اصلاحات.
4. `TARGET_ARCHITECTURE.md` — قبل از هر اصلاح.
5. `CORRECTIVE_PROMPTS.md` — اجرای کنترل‌شده و مستقل هر گروه.
6. `ACCEPTANCE_AND_DECISION.md` — شرط ارتقا به وضعیت مشروط.

## یافته‌های بحرانی

- **C-01:** مقایسه درخواستی محاسبه می‌شود اما در گزارش تک‌فایلی تحویل نمی‌شود؛ دروازه آن را موفق می‌شمارد.
- **C-02:** فایل بدون جدول/داده `can_claim_valid_report=True` و exit 0 می‌گیرد.
- **H-01:** تناقض حکم جمع و دوباره‌شماری والد (۱۲۰=۱۲۰ در برابر ۱۲۰/۲۴۰؛ ۲۴۰/۶۰ به‌جای ۱۲۰/۴۰).
- **H-02/H-03/H-06:** مقایسه ماه‌به‌ماه، تحلیل تصادف ردیفی و تعارض منابع تک‌ستونی کار نمی‌کند.
- **H-04:** بسته انتشار با کد نهایی هم‌خوان نیست (۱۸ هش مغایر، آمار تست کهنه).
- **H-05:** جدول ماه‌در‌ردیف ماهانه شناخته نمی‌شود.

## آنچه تغییر نکرده است

- هیچ فایل `src/`، `tests/`، `config/`، `requirements*` یا `run_engine.py` تغییر نکرده است.
- هیچ داده ورودی/خروجی مالک تغییر نکرده یا به مخزن اضافه نشده است.
- هیچ PR، Merge یا Release توسط ممیزی ایجاد نشده است.
- شواهد `evidence/processed` فقط از فایل‌های مصنوعی ساخته شده‌اند و داده خصوصی مالک نیستند.

## محدودیت‌ها و موارد UNVERIFIED

- اجرای واقعی `Qwen3.5:9b` روی Ollama
- سه فایل اداری واقعی `F:\work` (تصادفات، تخلفات، Word قدیمی)
- OCR/Tesseract و PDF اسکن‌شده واقعی
- GPU `RX 580` / LibreHardwareMonitor / GPU Offload
- پنجره واقعی PySide6 و فونت/RTL ویندوز
- تطابق نسخه نصب‌شده مالک با مخزن

این موارد باید روی ویندوز مالک با شاهد اجرایی ثبت شوند؛ تا آن زمان «تأییدشده» نیستند.

## بازتولید شواهد

فرمان‌های اصلی در `EVIDENCE_INDEX.md` و بخش ۲ گزارش آمده‌اند. آزمون‌های عمومی:

```bash
python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
python run_engine.py --file <xlsx> --no-ai --yes
```

> این PR فقط مستندات ممیزی را اضافه می‌کند و هیچ رفتاری از برنامه را تغییر نمی‌دهد.

---

## اصلاح AUDIT-01 (v1.1) — هم‌راستاسازی رجیستر

فایل‌های v1 بالا **دست‌نخورده** می‌مانند. اصلاح‌های شناسه/وضعیت/وابستگی/امتیاز
در فایل‌های زیر ثبت شده‌اند:

| فایل | نقش |
| :--- | :--- |
| `AUDIT_01_CORRECTION_ADDENDUM.md` | پیوست کامل اصلاح (شناسه EXT، QG-01..03، چهار محور، D-02b/D-12/D-13، گراف، امتیاز) |
| `requirement_register_v1_1.csv` | ۱۱۹ الزام با `FMT-01..16` و وضعیت اصلاح‌شده |
| `compliance_matrix_v1_1.csv` | ماتریس انطباق اصلاح‌شده با شمای اصلی + ستون‌های اصلاح |
| `defect_register_v1_1.csv` | ۲۰ ایراد با چهار محور مستقل |
| `corrective_roadmap_v1_1.csv` | ۲۳ وظیفه با وابستگی اصلاح‌شده |
| `dependency_graph_v1_1.csv` / `dependency_order_v1_1.csv` | گراف بدون چرخه + ترتیب اجرا |
| `ext_crosswalk_v1_1.csv` | نگاشت `EXT-01..07` ↔ `FMT-01..16` |
| `scoring_recalculation_v1_1.csv` / `scoring_summary_v1_1.csv` | بازمحاسبه شفاف امتیاز |
| `traceability_matrix_v1_1.csv` | زنجیره الزام → ایراد → شاهد → وظیفه → آزمون |
| `FINAL_AUDIT_REGISTER_v1_1.xlsx` / `COMPLIANCE_MATRIX_v1_1.xlsx` | کارپوشه‌های اصلاح‌شده |
| `CORRECTIVE_PROMPTS_v1_1.md` | پرامپت‌های مستقل با ترتیب/مسیر اصلاح‌شده |
| `REPRODUCIBILITY.md` | دستور بازتولید شواهد و امتیاز |
| `fixtures/generate_audit_fixtures.py` | مولد fixture امن (بدون داده مالک) |
| `validate_registers_v1_1.py` | اعتبارسنج اجرایی (۲۶۰۷ بررسی) |
| `build_registers_v1_1.py` | مولد قطعی رجیسترها |

خلاصه اصلاح‌ها:

- `EXT-01..16` فرمت/ساختار به `FMT-01..16` تغییر نام داد؛ `EXT-01..07`
  فضای نام قابلیت شد. سه EXT اول مطابق `docs/PHASE_03_DOCUMENT_INGESTION.md`.
- `QG-01..03` از `VERIFIED` به `PARTIALLY VERIFIED` با `mapping_status=ASSUMED`.
- شدت، اولویت، مسدودکنندگی انتشار و وضعیت تأیید از هم جدا شدند.
- `D-02b → P0-2b`، `D-12 → P2-5`، `D-13 → P2-6`.
- چرخه `P1-2 ↔ P1-6` حذف شد؛ ترتیب `P1-0 → P1-5 → P1-6 → P1-1`.
- `scripts/verify_release.py` (ناموجود) → `scripts/build_release.py --verify`.
- `ai/prompts.py` (ناموجود) → `ai/prompt_manager.py`.

امتیاز اصلی `۲.۴۰ / ۵` و تصمیم `NOT READY FOR REAL ADMINISTRATIVE USE`
حفظ شده‌اند. با اعمال یک‌به‌یک اصلاح QG، امتیاز حساسیت `۲.۳۳ / ۵` می‌شود؛
شاخص پوشش قابل‌بازتولید `۳.۴۹ / ۵` است (معیار پوشش، نه آمادگی).
