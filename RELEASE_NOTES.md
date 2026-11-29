# Local-Office-AI_Integrated_Release_51e541e9b9b0

## این بسته چیست

بستهٔ یکپارچه و قابل انتقال **Local Office AI** است. این نسخه ادامهٔ مستقیم مراحل
01A تا 05B و همچنین Phase 03، Phase 04 و Phase 05 است و هیچ مرحله‌ای بازنویسی نشده است.
Phase 05 مدل محتوای مشترک `ReportContent`، نمودار بومی Word و Excel، مدیریت فونت و RTL،
بازنویسی ساختاری قالب قدیمی و کارپوشه تحلیلی را اضافه می‌کند. تثبیت انتشار، ممیزی
یکپارچگی، اصلاح مستندات ناسازگار، ایمن‌سازی استقرار و ساخت همین بسته نیز در همین
نسخه انجام شده است.

| مورد | مقدار |
| :--- | :--- |
| مخزن | `https://github.com/hamedfallahi00120-cmyk/works` |
| شاخه | `chore/release-stabilization-and-package` |
| commit مبنا | `51e541e9b9b0a03c9a21b23af0c69cf966206c82` |
| زمان ساخت | `2026-11-28T14:25:43+00:00` |
| تعداد فایل کد و مستند | 185 |
| متادیتای بسته | `RELEASE_MANIFEST.json`، `RELEASE_NOTES.md`، `RELEASE_FILES.sha256` |

## نصب و استقرار

1. ZIP را در یک پوشهٔ موقت باز کنید (مثلاً `F:\_update`).
2. از همان پوشه: `Deploy_Update.bat F:\Local-Office-AI`
3. برای اجرای gate عمومی تست: `Deploy_Update.bat F:\Local-Office-AI --test`

اسکریپت ابتدا فایل‌ها را در `%TEMP%` آماده و بررسی می‌کند، سپس از فایل‌های فعلی مقصد در
`F:\Local-Office-AI\backups\deploy_<تاریخ>` پشتیبان می‌گیرد، کپی می‌کند، بایت‌های
فایل‌های کلیدی را مقایسه می‌کند و در صورت خطا همان پشتیبان را برمی‌گرداند. گزارش در
`F:\Local-Office-AI\logs\deploy_<تاریخ>.log` نوشته می‌شود. هیچ فایلی حذف نمی‌شود و
`venv`، `tools`، `data`، `logs`، `reports`، `reference` و مقادیر فعلی `config` دست
نمی‌خورند.

## تست

```bat
Run_Tests.bat
venv\Scripts\python.exe -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
```

`requires_sample` (وابسته به Workbook خصوصی مالک) در gate عمومی **deselected** است و
موفقیت شمرده نمی‌شود. اجرای کامل فقط با وجود همان فایل و با `Run_Tests.bat --all`
یا `Deploy_Update.bat F:\Local-Office-AI --all-tests` مجاز است.

## آنچه در بسته نیست

`venv`، `tools`، `data/input` واقعی، `data/output`، `data/processed`، `data/temp`،
`logs`، `reports`، `reference`، `backups`، `.git`، `__pycache__`، `.env` و هر توکن یا
کلید، و آرشیو قدیمی `Local-Office-AI_UI_UX_Refined.zip`.

## محدودیت صریح

پذیرش با فایل‌های واقعی مالک انجام نشده است:

`NOT VERIFIED — OWNER WINDOWS TARGET ACCEPTANCE REQUIRED`

روش اجرا: `docs/PROMPT_05B_ACCEPTANCE.md`. هیچ عدد یا نتیجهٔ نمونه به‌عنوان پذیرش واقعی
گزارش نمی‌شود.
