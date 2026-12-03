# بازتولیدپذیری شواهد و رجیسترها — AUDIT-01

این سند دقیقاً می‌گوید کدام بخش از ممیزی v1 در این مخزن قابل بازتولید است،
کدام نیاز به fixture تازه دارد، و کدام فقط owner-side/خارجی است.

---

## 1. محیط تأییدشده

| مورد | مقدار |
| :--- | :--- |
| Python | 3.13.15 (`/usr/local/bin/python`) |
| openpyxl | 3.1.5 |
| بسته‌های نصب‌نشده | `python-docx`, `python-pptx`, `pypdfium2`, `pdfplumber`, `Pillow`, `pytesseract`, `psutil`, `requests`, `PySide6` |
| Ollama / Qwen | نصب نیست |
| Tesseract / OCR | نصب نیست |
| GPU / LHM | در دسترس نیست |
| فایل‌های مالک | در مخزن نیست |

> اعتبارسنج رجیسترها (`validate_registers_v1_1.py`) فقط به کتابخانه استاندارد
> نیاز دارد و در همین محیط اجرا شد. اجرای کامل workflow به بسته‌های runtime
> نیاز دارد که در این سندباکس نصب نیستند.

---

## 2. نصب محیط کامل (اختیاری، برای بازتولید رفتار)

```bash
python -m pip install -r requirements.txt -r requirements-documents.txt -r requirements-dev.txt
```

> روی ویندوز مالک از `F:\Local-Office-AI\venv\Scripts\python.exe` استفاده کن؛
> venv تازه نساز و Python را ارتقا نده.

---

## 3. ساخت fixtureهای امن

```bash
python audit/fixtures/generate_audit_fixtures.py
# یا:
python audit/fixtures/generate_audit_fixtures.py --out /tmp/audit-fixtures
```

خروجی پیش‌فرض: `audit/fixtures/generated/` (git-ignored). این فایل‌ها مصنوعی
هستند و هیچ داده مالک/سازمانی ندارند.

---

## 4. بازتولید هر یافته

| یافته | فرمان | مشاهده مورد انتظار در v1 |
| :--- | :--- | :--- |
| D-01 | `python run_engine.py --file audit/fixtures/generated/yearcols.xlsx --request "مقایسه 1404 با 1403" --no-ai --yes --output /tmp/y.xlsx` | ۴ مقایسه داخلی؛ پاسخ‌ها فقط scope+descriptive؛ gate PASS؛ exit 0 |
| D-02b | `python run_engine.py --file audit/fixtures/generated/sample_accident.xlsx --no-ai --yes --output /tmp/a.xlsx --audit` | `generic.columns[تعداد]` → `total=240`, `mean=60` |
| D-03 | `python run_engine.py --folder <dir with mordad.xlsx+shahrivar.xlsx> --request "مقایسه" --no-ai` | ۰ مقایسه؛ request FAIL؛ exit 3 |
| D-04 | `python run_engine.py --file audit/fixtures/generated/acc.xlsx --no-ai --yes --output /tmp/acc.xlsx --audit` | `domain=accident`, `metrics=[]`, `findings=[]` |
| D-16 | `python run_engine.py --file audit/fixtures/generated/textonly.xlsx --no-ai --yes --output /tmp/t.xlsx` | `can_claim_valid_report=True`, `completed_with_warnings`, exit 0 |
| D-17 | `python run_engine.py --file audit/fixtures/generated/monthly.xlsx --no-ai --yes --output /tmp/m.xlsx --audit` | `months=[]`, `granularity=year`, «۰ ماه» |
| D-19 | `python run_engine.py --folder <dir with a.xlsx+b.xlsx> --no-ai` | `metrics=[]`, `comparisons=0`, `conflicts=[]` |

> این فرمان‌ها همان رفتار v1 را بازتولید می‌کنند؛ چون AUDIT-01 هیچ کد برنامه
> را تغییر نداده است، انتظار می‌رود یافته‌ها همچنان بازتولید شوند.

---

## 5. اجرای دروازه عمومی تست

```bash
python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
```

38 آزمون `requires_sample` به workbook خصوصی مالک وابسته‌اند و در مخزن نیستند؛
آن‌ها را به‌عنوان موفقیت حساب نکن.

---

## 6. بازتولید رجیسترها و امتیاز

```bash
python audit/build_registers_v1_1.py
python audit/validate_registers_v1_1.py
```

خروجی مورد انتظار:

```
checks run: 2607
PASS: all register consistency checks passed
```

`build_registers_v1_1.py` این فایل‌ها را بازمی‌سازد:

- `requirement_register_v1_1.csv`
- `compliance_matrix_v1_1.csv`
- `defect_register_v1_1.csv`
- `corrective_roadmap_v1_1.csv`
- `dependency_graph_v1_1.csv`
- `dependency_order_v1_1.csv`
- `ext_crosswalk_v1_1.csv`
- `scoring_recalculation_v1_1.csv`
- `scoring_summary_v1_1.csv`
- `traceability_matrix_v1_1.csv`
- `FINAL_AUDIT_REGISTER_v1_1.xlsx`
- `COMPLIANCE_MATRIX_v1_1.xlsx`

---

## 7. طبقه‌بندی شواهد v1

| شاهد | منبع | بازتولیدپذیری |
| :--- | :--- | :--- |
| E-01 | `git log -1` / GitHub PR #20 | بله (مخزن/تاریخ) |
| E-02 | GitHub Actions run `46284335760` | خارجی؛ فقط با دسترسی CI |
| E-03 | pytest عمومی | بله پس از نصب runtime |
| E-04 | `RELEASE_MANIFEST.json` از `9a70cfe` | خارجی/تاریخی؛ artifact در مخزن نیست |
| E-05..E-12، E-14..E-27 | fixtureهای `/tmp/audit` | **ساختاری** با مولد fixture؛ هش یکسان نه |
| E-13 | `--hardware-status` | فقط owner-side |
| E-19 | `--require-ai` بدون Ollama | بله (بدون مدل) |
| E-22 | `monthly*.xlsx` | بله با `monthly.xlsx` |
| E-24 | قالب کهنه | نیاز به قالب مصنوعی تازه |
| E-25 | `logs/local_office_ai.log` | بله پس از اجرا |
| E-27 | `textonly.xlsx` | بله با fixture |

---

## 8. محدودیت‌های صادقانه

1. **بازتولید بایت‌به‌بایت ممکن نیست.** فایل‌های `/tmp/audit` از بین رفته‌اند و
   openpyxl فراداده workbook را تغییر می‌دهد. `source_sha256` در شواهد v1
   با fixture تازه یکسان نخواهد بود.
2. **E-02 و E-04 خارجی‌اند.** یک اجرای مشخص CI و یک مانیفست از کامیت قدیمی
   را نمی‌توان فقط از این مخزن بازساخت.
3. **Qwen/OCR/GPU/UI واقعی** در این سندباکس نیستند و `UNVERIFIED` می‌مانند.
4. **Method B یک شاخص پوشش است، نه آمادگی.** تصمیم `NOT READY` بر پایه
   ۷ الزام `FAILED` و ۶ ایراد مسدودکننده است.
5. **آزمون‌های `proposed`** هنوز نوشته نشده‌اند؛ این وظیفه فقط مستندات را
   اصلاح می‌کند.
