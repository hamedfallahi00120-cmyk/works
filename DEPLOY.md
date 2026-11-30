# استقرار نسخهٔ یکپارچه روی `F:\Local-Office-AI`

این سند **تنها** سیاست استقرار این پروژه است و `Deploy_Update.bat` دقیقاً همان را اجرا
می‌کند. اگر متن این سند و رفتار اسکریپت با هم اختلاف داشتند، رفتار اسکریپت مرجع است و
باید اصلاح شود؛ `tests/test_deploy_manifest.py` همین هم‌خوانی را بررسی می‌کند.

این بسته فقط **کد، تست، مستندات و لانچرها** را جایگزین می‌کند. محیط مجازی، داده‌ها،
تنظیمات فعلی کاربر، ابزارهای محلی و فایل‌های اصلی ورودی دست نمی‌خورند.

## ۱. پیش‌نیاز

- فایل ZIP نسخهٔ یکپارچه را در یک پوشهٔ موقت باز کنید (مثلاً `F:\_update`).
- مطمئن شوید `F:\Local-Office-AI\venv\Scripts\python.exe` وجود دارد. اسکریپت هیچ
  venv‌ی نمی‌سازد، Python را نصب یا ارتقا نمی‌دهد و هیچ وابستگی‌ای را نصب نمی‌کند.
- فضای آزاد کافی برای پشتیبان داشته باشید؛ پشتیبان در `F:\Local-Office-AI\backups\`
  ساخته می‌شود.

## ۲. استقرار خودکار (روش توصیه‌شده)

از پوشهٔ موقت:

```bat
Deploy_Update.bat F:\Local-Office-AI
Deploy_Update.bat F:\Local-Office-AI --test
```

مراحل واقعی اسکریپت:

1. **آماده‌سازی موقت:** همهٔ فایل‌های نسخهٔ جدید ابتدا در `%TEMP%\loa_deploy_stage_*`
   کپی و بررسی می‌شوند. اگر بستهٔ مبدأ ناقص باشد، مقصد اصلاً دست نمی‌خورد.
2. **پشتیبان‌گیری:** پیش از هر جایگزینی، از فایل‌های مدیریت‌شدهٔ مقصد
   (`src`، `tests`، `docs`، `legacy`، `scripts`، فایل‌های ریشه و لانچرها) در
   `F:\Local-Office-AI\backups\deploy_<تاریخ>` نسخهٔ پشتیبان گرفته می‌شود. اگر
   پشتیبان‌گیری کامل نشود، اسکریپت متوقف می‌شود.
3. **کپی:** فقط مانیفست زیر روی مقصد کپی می‌شود.
4. **تشخیص خطا:** هر خطای کپی گزارش می‌شود و اسکریپت به مرحلهٔ بازگردانی می‌رود.
5. **بررسی پس از کپی:** وجود `run_ui.py`، `run_engine.py`،
   `Run_Local_Office_AI_Modern.bat`، `Run_Tests.bat`، `src\local_office_ai\ui\desktop\app.py`،
   `src\local_office_ai\ui\desktop\main_window.py`، `requirements.txt` و `pytest.ini`
   بررسی می‌شود؛ سپس بایت‌های چند فایل کلیدی با نسخهٔ آماده‌شده مقایسه می‌شوند
   (`fc /b`). هر اختلاف باعث بازگردانی پشتیبان می‌شود.
6. **فایل‌های اضافی مقصد:** هر فایل یا پوشهٔ سطح‌اولی که این نسخه آن را نمی‌فرستد
   **با نام** در گزارش ثبت می‌شود؛ هیچ فایل اضافی حذف نمی‌شود.
7. **گزارش:** نتیجه در `F:\Local-Office-AI\logs\deploy_<تاریخ>.log` نوشته می‌شود
   (زمان، مسیر مبدأ و مقصد، مسیر پشتیبان، فهرست نام موارد اضافی مقصد و تعداد آن‌ها،
   نتیجه، وضعیت تست).

اسکریپت هیچ‌گاه از `robocopy /MIR`، `del`، `rmdir` یا `rd /s` استفاده نمی‌کند و چیزی را
پاک نمی‌کند.

### موارد کپی‌شده

- پوشه‌های `src\`، `tests\`، `docs\`، `legacy\`، `scripts\`
- فایل‌های `run_engine.py`، `run_ui.py`، `pytest.ini`، `requirements.txt`،
  `requirements-documents.txt`، `requirements-dev.txt`، `README.md`، `AGENTS.md`،
  `DEPLOY.md`، `.gitignore`، `PHASE0_BASELINE_AUDIT.md`،
  `MASTER_PROJECT_HANDOVER_PUBLIC.txt`، `RELEASE_NOTES.md`
- لانچرهای `Run_Local_Office_AI.bat`، `Run_Local_Office_AI_GUI.bat`،
  `Run_Local_Office_AI_Modern.bat`، `Run_Tests.bat` و `Build_Release.bat`
- خود `Deploy_Update.bat` (به‌روزرسانی می‌شود، مگر اینکه مستقیماً از داخل مقصد اجرا شود)
- پیش‌فرض‌های `config\settings.json`، `config\synonyms.json`، `config\ui_settings.json`
  **فقط اگر روی مقصد وجود نداشته باشند**؛ تنظیمات فعلی کاربر هرگز بازنویسی نمی‌شود.

### مسیرهایی که باید حفظ شوند

`venv`، `tools`، `data` (به‌ویژه `data\input`، `data\output`، `data\processed`،
`data\temp`)، `logs`، `reports`، `reference`، `config` (محتوای فعلی)، `backups` و
`F:\work`. پوشهٔ `legacy` هم کپی می‌شود اما بدون دلیل تغییر نمی‌کند و حذف نمی‌شود.

## ۳. استقرار دستی

اگر ترجیح می‌دهید فایل‌ها را دستی کپی کنید، دقیقاً همین فهرست را روی پروژه کپی کنید:

```
src\  tests\  docs\  legacy\  scripts\  .github\
config\settings.json  config\synonyms.json  config\ui_settings.json
run_engine.py  run_ui.py  pytest.ini  requirements.txt
requirements-documents.txt  requirements-dev.txt  RELEASE_NOTES.md
RELEASE_MANIFEST.json  RELEASE_FILES.sha256
README.md  AGENTS.md  DEPLOY.md  .gitignore
PHASE0_BASELINE_AUDIT.md  MASTER_PROJECT_HANDOVER_PUBLIC.txt
Run_Local_Office_AI.bat  Run_Local_Office_AI_GUI.bat
Run_Local_Office_AI_Modern.bat  Run_Tests.bat  Build_Release.bat  Deploy_Update.bat
```

فایل‌های `config\` را فقط وقتی کپی کنید که روی مقصد وجود ندارند.

این‌ها را کپی نکنید: `venv\`، `tools\`، `data\`، `logs\`، `reports\`، `reference\`،
`backups\`. این‌ها محیط، ابزار، داده، خروجی یا مرجع شخصی هستند.

## ۴. بررسی پس از استقرار

Gate عمومی (بدون فایل مرجع خصوصی):

```bat
cd /d F:\Local-Office-AI
venv\Scripts\python.exe -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
Run_Tests.bat
```

قواعد واقعی این مرحله:

- تست‌های وابسته به Workbook خصوصی (`Book2_AI_V4_2_Monitored.xlsx`) نشان
  `requires_sample` دارند و در این gate با `deselected` کنار گذاشته می‌شوند.
  **`deselected` موفقیت نیست** و در گزارش سبز شمرده نمی‌شود.
- اجرای کامل مجموعه فقط وقتی مجاز است که آن فایل واقعاً روی مقصد موجود باشد:
  `Run_Tests.bat --all` یا `Deploy_Update.bat F:\Local-Office-AI --all-tests`.
  اگر فایل نباشد، اسکریپت با پیام صریح متوقف می‌شود (کد ۳ یا ۷) و چیزی را
  skip/xfail نمی‌کند تا گزارش سبز شود.
- تست فقط در صورتی اجرا می‌شود که `pytest` در همان venv نصب باشد. نصب خودکار وجود
  ندارد؛ در صورت نیاز:
  `venv\Scripts\python.exe -m pip install -r requirements-dev.txt`
- هیچ ادعای «تمام تست‌ها موفق‌اند» صادر نمی‌شود. عدد واقعی همان است که خروجی دستور
  نشان می‌دهد.

سپس رابط مدرن را اجرا کنید:

```bat
Run_Local_Office_AI_Modern.bat
```

یک اجرای واقعی روی فایل خودتان:

```bat
"F:\Local-Office-AI\venv\Scripts\python.exe" run_engine.py ^
  --file "F:\Local-Office-AI\data\input\آمار روزانه 1404.xlsx" ^
  --request "تحلیل ماهانه شاخص‌های راهور، مقایسه 1404 با 1403 و بیشترین و کمترین ماه" ^
  --no-ai --yes
```

خروجی پیش‌فرض فقط برگه‌های موردنیاز درخواست را دارد و فایل ورودی تغییر نمی‌کند (هش پیش
و پس از پردازش مقایسه می‌شود). اگر Ollama در حال اجراست، `--no-ai` را بردارید تا متن
مدیریتی با Qwen نوشته شود؛ همهٔ اعداد همچنان از Python می‌آید.

## ۵. اجرای خودکار ویجت هنگام شروع ویندوز

در صفحهٔ تنظیمات، بخش «ویجت شناور سخت‌افزار»، گزینهٔ «اجرای خودکار هنگام ورود به ویندوز»
را فعال کنید. این گزینه فقط یک مقدار در کلید
`HKCU\Software\Microsoft\Windows\CurrentVersion\Run` ثبت می‌کند و برنامه را با حالت
`--floating-only` اجرا می‌کند. با برداشتن تیک، همان مقدار حذف می‌شود. این گزینه روی
ویندوز اعمال می‌شود و در سیستم‌های دیگر بی‌اثر است.

## ۶. بازگشت به نسخهٔ قبل

دو راه امن:

1. **بازگردانی خودکار:** اگر کپی یا بررسی پس از کپی شکست بخورد، `Deploy_Update.bat`
   خودش فایل‌های قبلی را از `backups\deploy_<تاریخ>` برمی‌گرداند و با کد ۸ خارج می‌شود.
2. **بازگردانی دستی:** پوشهٔ `F:\Local-Office-AI\backups\deploy_<تاریخ>` را با همان
   ترتیب روی مقصد کپی کنید (محتویات `src`، `tests`، `docs`، `legacy`، `scripts` و
   فایل‌های ریشه).

محدودیت صریح: فایل‌هایی که در این اجرا **تازه** ساخته شده‌اند و در نسخهٔ قبلی وجود
نداشتند، در بازگردانی پاک نمی‌شوند (چون سیاست این اسکریپت حذف نکردن است). نام آن‌ها در
گزارش استقرار می‌آید تا خودتان تصمیم بگیرید.

## ۷. تفاوت‌های این نسخه

- استقرار ایمن: آماده‌سازی موقت، پشتیبان تاریخ‌دار، تشخیص خطای کپی، بازگردانی، بررسی
  بایت‌به‌بایت فایل‌های کلیدی، گزارش استقرار و فهرست فایل‌های اضافی مقصد.
- اجرای پیش‌فرض تست با gate عمومی و جدا کردن صریح `deselected` از موفقیت؛ اجرای کامل
  فقط با وجود فایل مرجع خصوصی.
- `requirements-dev.txt` در بسته و در فهرست کپی است، اما نصب خودکار انجام نمی‌شود.
- بستهٔ یکپارچهٔ انتشار با `RELEASE_MANIFEST.json`، `RELEASE_NOTES.md` و SHA-256
  (ساخت مجدد با `Build_Release.bat`). ساخت فقط از HEAD تمیز و با شواهد تست همان
  commit انجام می‌شود و بازبینی بسته با
  `venv\Scripts\python.exe scripts\build_release.py --verify dist\<archive>.zip --expect-commit <sha> --require-ci-evidence`
  صورت می‌گیرد؛ جزئیات در `docs/RELEASE_INTEGRITY.md`.
- خروجی پیش‌فرض تمیز است: هیچ برگهٔ پایش منابع، GPU، RAM، گزارش فنی یا اطلاعات اجرای
  داخلی در فایل تحویلی نیست. `--audit` همان برگه‌های فنی و ردیابی منبع را برمی‌گرداند.
- `--request` درخواست فارسی را تفسیر می‌کند و برگهٔ «پاسخ درخواست» را با پاسخ هر شاخص و
  منبع هر عدد می‌سازد. `--folder` همهٔ فایل‌های Excel یک پوشه را تحلیل و مقایسه می‌کند
  و خروجی Word چندمنبعی هم پشتیبانی می‌شود.

## ۸. ورودی چندفرمتی (Excel، CSV، Word، PowerPoint، PDF و تصویر)

برای فعال‌سازی خواندن Word/PPTX/PDF و OCR، در همان venv موجود یک‌بار اجرا کنید:

```powershell
& "F:\Local-Office-AI\venv\Scripts\python.exe" -m pip install -r "F:\Local-Office-AI\requirements-documents.txt"
```

این کار اختیاری است و اسکریپت استقرار آن را خودکار انجام نمی‌دهد. راهنمای فرمت‌ها،
انتخاب هم‌زمان فایل و پوشه، زیرپوشه‌ها و پیش‌نیاز OCR فارسی در
`docs\MULTIFORMAT_INPUTS.md` است. OCR تصویر و PDF اسکن‌شده علاوه بر بسته‌های Python به
موتور Tesseract و زبان فارسی `fas.traineddata` نیاز دارد.

## ۹. وضعیت پذیرش فایل‌های واقعی

فایل‌های اداری واقعی مالک در مخزن و در بستهٔ انتقال نیستند. هر عددی که در مستندات نمونه
دیده می‌شود از فایل مصنوعی آزمون آمده است، نه از دادهٔ واقعی کاربر. پذیرش نهایی:

`NOT VERIFIED — OWNER WINDOWS TARGET ACCEPTANCE REQUIRED`

روش اجرا در `docs/PROMPT_05B_ACCEPTANCE.md` آمده است. تا وقتی آن اجرا روی
`F:\Local-Office-AI` ثبت نشود، هیچ پذیرش واقعی ادعا نمی‌شود.
