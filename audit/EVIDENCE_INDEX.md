# فهرست شواهد اجرایی

هر شاهد با فرمان/منبع و خروجی واقعی ثبت شده است. شواهد E-19 تا E-27 در بازبینی
نهایی اضافه شده‌اند.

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
