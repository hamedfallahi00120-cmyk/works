# Phase 07 — سخت‌افزار، تجربه کاربری و انتشار پایدار

این سند گزارش رسمی Phase 07 است. هر ادعا به کد و تست همان مرحله متصل است. هیچ نتیجه
سخت‌افزاری ویندوز در این محیط Linux به‌عنوان تأییدشده گزارش نمی‌شود.

## ۱. وضعیت نسخه

| مورد | مقدار |
| :--- | :--- |
| شاخه | `phase-07-hardware-ux-stable-release` |
| نسخه پایه | Phase 06 روی `main` (`b33e9a0`، PR #19) |
| نسخه برنامه | `0.7.0` (تنها منبع: `src/local_office_ai/core/version.py`) |
| وضعیت پذیرش | **NOT APPROVED — OWNER WINDOWS ACCEPTANCE REQUIRED** |
| دلیل | آزمون واقعی RX 580، LibreHardwareMonitor، Ollama/Qwen و رابط ویندوز در این محیط انجام نشده است |

اجرای رابط یا موفقیت Build به‌تنهایی آمادگی کار اداری نیست. نسخه جدید تنها با تأیید
صریح مالک جایگزین نسخه نصب‌شده می‌شود.

## ۲. گزارش پایش سخت‌افزار

- CPU/RAM: `psutil`.
- GPU انویدیا: `nvidia-smi` در صورت وجود.
- GPU AMD و دمای CPU/GPU: REST محلی LibreHardwareMonitor روی `127.0.0.1:8085`.
- نمونه‌برداری CPU/RAM/GPU اکنون **به‌صورت پیش‌فرض فعال** است
  (`enable_resource_monitoring=True`).
- پروفایل `clean` هیچ برگه فنی پایش در کارپوشه نمی‌نویسد؛ داده‌ها در
  `RunResult.performance` و JSON کنار گزارش ثبت می‌شوند.
- پروفایل `audit` برگه «پایش عملکرد» را با آمار کامل می‌نویسد.
- درصد GPU Engine هرگز «مصرف کل کارت» نامیده نمی‌شود.
- مقدار ناموجود `None` و در رابط «در دسترس نیست» است.
- LibreHardwareMonitor فقط خواندنی است؛ زمان آخرین نمونه، تعداد سنسور و علت قطع
  ثبت و در پنل/گزارش وضعیت نمایش داده می‌شود.
- اگر LHM پاسخ ندهد هیچ مقدار جایگزینی ساخته نمی‌شود.

فایل‌های مرتبط: `monitoring/resource_monitor.py`،
`monitoring/performance_report.py`، `ui/desktop/hardware.py`.

## ۳. گزارش GPU Offload (AMD RX 580 / Polaris)

- کارت شناسایی‌شده: `Radeon RX 580 Series` (در صورت وجود سنسور LHM).
- بک‌اند واقعی Ollama از API قابل خواندن نیست.
- `gpu_offload` فقط وقتی «تأییدشده» است که `size_vram > 0` در `/api/ps` دیده شود.
- مدل بارگذاری‌شده با `size_vram == 0` یعنی «Offload مشاهده نشد (CPU)».
- بدون آزمون واقعی، وضعیت `unverified` است و RX 580/Polaris به‌عنوان GPU-supported
  اعلام نمی‌شود.
- هیچ درایور، Runtime یا ابزار جدیدی نصب یا جایگزین نشده است.
- Vulkan فقط با ابزار واقعی و آزمون مالک قابل تأیید است.
- انتخاب بک‌اند جایگزین (ROCm/Vulkan/CPU) فقط با آزمون واقعی مجاز است؛ ابزار
  هیچ درایور یا Runtime نصب نمی‌کند.

فایل: `monitoring/gpu_backend.py`. تست: `tests/test_phase07_hardware_ux.py`.

## ۴. گزارش Ollama

اتصال فقط به `/api/tags` محدود نیست:

- `/api/tags` — مدل‌های نصب‌شده
- `/api/show` — جزئیات مدل و `context_length`
- `/api/chat` و `/api/generate` — استنتاج (از Phase 02)
- `/api/ps` — مدل بارگذاری‌شده، `size`، `size_vram`، `expires_at`

نمایش‌داده‌ها:

- نام مدل، اندازه، خانواده، پارامترها، quantization
- Processor Placement: GPU / ترکیبی / CPU / نامشخص
- Context Length از `model_info.*.context_length`
- VRAM Allocation از `size_vram` (بدون مقدار ساختگی)
- Model Loading: «بارگذاری‌شده» / «بارگذاری نشده» / «نامشخص» (از `/api/ps`)
- Inference State: `inference` فقط وقتی درخواست فعال وجود دارد
- `model_loading_label` و `inference_state_label` هر دو در JSON وضعیت هستند

فایل: `ai/model_status.py`، `ai/ollama_client.py`، `ui/desktop/chrome.py`.

## ۵. گزارش تجربه کاربری

- مراحل واقعی اجرا نمایش داده می‌شوند: در انتظار، استخراج، پردازش، فراخوانی Qwen،
  استدلال مدل، دریافت پاسخ، اعتبارسنجی، ثبت نتایج، تکمیل/جزئی/ناموفق.
- «Thinking» فقط وضعیت پردازش است؛ محتوای زنجیره استدلال نمایش داده نمی‌شود.
- کارت «اجرای هوش مصنوعی» در نتیجه نشان می‌دهد Qwen فراخوانی شد یا نه، پاسخ نهایی
  دریافت شد یا نه، اعتبارسنجی انجام شد یا نه، Python چه کرد، مدت استنتاج چقدر بود و زمان پایان چه بود.
- پنل سخت‌افزار سه کاشی جدید دارد: مدل فعال Ollama، VRAM مدل، پردازنده مدل.
- وضعیت LibreHardwareMonitor («متصل/قطع/بررسی نشده») و علت قطع در پنل دیده می‌شود.
- «گزارش‌های قبلی» اکنون xlsx و docx را فهرست می‌کند و پیش‌نمایش Word دارد.
- دکمه‌ها و برچسب‌هایی که ادعای نادرست داشتند اصلاح شدند (مثلاً «بازکردن در Excel»
  برای فایل Word به «بازکردن فایل» تغییر کرد).

## ۶. گزارش عملکرد

- نمونه‌برداری پیش‌فرض CPU/RAM/GPU بدون نوشتن برگه فنی در گزارش عادی.
- `build_performance_report(include_environment=False)` از فراخوانی‌های سنگین
  `nvidia-smi`/`ollama --version` در اجرای عادی جلوگیری می‌کند؛ این اطلاعات فقط در
  پروفایل audit جمع می‌شوند.
- پایش GPU در ویندوز با Windows Performance Counters انجام می‌شود؛ روی Linux
  «در دسترس نیست» گزارش می‌شود.
- زمان‌های مدل (load/prompt/eval/total) از پاسخ واقعی Ollama خوانده می‌شوند.

## ۷. اصلاح `Deploy_Update.bat`

- پوشه `.github` (شامل Workflow) اکنون stage، backup، copy و rollback می‌شود.
- پوشه `config` برای ایجاد فایل‌های پیش‌فرض جدید stage می‌شود، اما مقادیر موجود
  هرگز بازنویسی نمی‌شوند.
- `RELEASE_MANIFEST.json` و `RELEASE_FILES.sha256` همراه بسته منتقل و در rollback
  بازگردانده می‌شوند.
- بررسی وجود `.github/workflows/python-ci.yml`، `config/settings.json` و متادیتای
  انتشار به مرحله verify اضافه شد.
- هیچ فایل مقصد حذف نمی‌شود؛ `venv`، `tools`، `data`، `logs`، `reports`،
  `reference` و مقادیر محلی دست نمی‌خورند.
- ترتیب stage → backup → apply → verify → report → rollback حفظ شده است.

## ۸. Manifest جدید

`scripts/build_release.py` هنگام ساخت، `RELEASE_MANIFEST.json`،
`RELEASE_NOTES.md` و `RELEASE_FILES.sha256` را از محتوای واقعی بسته می‌سازد.
Manifest شامل `application_version` (`0.7.0`)، `release_stage`، SHA-256 فایل‌های
وابستگی (`requirements*.txt`)، سیاست backup/rollback و مسیرهای داده است.
فایل‌های جدید Phase 07 در بسته حاضرند و `tests/test_release_package.py` آن‌ها را
بررسی می‌کند.

## ۹. Backup و Rollback

- پشتیبان در `backups/deploy_<stamp>` ساخته می‌شود.
- `.github`، `src`، `tests`، `docs`، `legacy`، `scripts`، فایل‌های راه‌انداز،
  متادیتای انتشار و `Deploy_Update.bat` پشتیبان می‌شوند.
- خطای کپی یا عدم تطابق بایت‌ها به `:rollback` می‌رود و فایل‌های قبلی برمی‌گردند.
- فایل‌هایی که پیش از اجرا وجود نداشتند، حذف نمی‌شوند و در گزارش فهرست می‌شوند.

## ۱۰. راهنمای کاربری فارسی

در `docs/USER_GUIDE_FA.md` قرار دارد: انتخاب فایل/پوشه، اتصال منابع، درخواست آزاد،
مشاهده روند، لغو، خطا، بازکردن خروجی و گزارش‌های قبلی.

## ۱۱. راهنمای نصب

در `docs/INSTALL_GUIDE_FA.md` قرار دارد: پیش‌نیازها، نصب در محیط آزمایشی مستقل،
اجرای gate عمومی، استقرار با `Deploy_Update.bat` و بازگشت به نسخه قبل.

## ۱۲. Regression و End-to-End

- تست‌های متمرکز Phase 07: `tests/test_phase07_hardware_ux.py`.
- gate عمومی پروژه: `python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"`.
- تست‌های واقعی ویندوز (Ollama، Qwen، LHM، RX 580، رابط) باید توسط مالک اجرا شوند.

## ۱۳. Pull Request

PR مستقل Phase 07 از شاخه `phase-07-hardware-ux-stable-release` به `main` ساخته
می‌شود و تا تأیید مالک merge نمی‌شود.

## ۱۴. شرط نهایی پذیرش

**NOT APPROVED** تا زمانی که مالک سناریوهای زیر را روی سیستم واقعی اجرا و تأیید کند:

- پرسش کوتاه Qwen
- تحلیل یک Excel
- تحلیل سه منبع
- تحلیل طولانی با Thinking
- اجرای چندمرحله‌ای
- مشاهده VRAM و CPU/RAM در حین عملیات
- قطع و اتصال مجدد Ollama
- لغو عملیات
- گزارش سلامت LHM
- تولید Word و Excel

پس از آن، وضعیت باید یکی از این سه باشد:

- `APPROVED FOR REAL ADMINISTRATIVE USE`
- `APPROVED WITH DOCUMENTED LIMITATIONS`
- `NOT APPROVED`

## ۱۵. پوشه‌های قدیمی و منابع محلی

پوشه‌های `LHM_Update`، `MultiFormat_Update` و `UI_UX_Update` در این مخزن وجود ندارند؛
هیچ‌کدام حذف، جابه‌جا یا بازنویسی نشدند. اگر روی سیستم مالک موجود باشند، فقط با تأیید
صریح مالک و پس از بررسی وابستگی‌ها قابل حذف هستند. هیچ منبع محلی، سند خصوصی، فایل
ورودی اصلی یا نسخه پشتیبان در این مرحله حذف یا عمومی نشد.

## محدودیت‌های صریح این محیط

- Linux sandbox؛ شمارنده‌های GPU ویندوز، LHM، RX 580 و Ollama/Qwen واقعی در دسترس نیستند.
- تست‌های Phase 07 فقط منطق، قرارداد API و شاخه‌های «در دسترس نیست» را اثبات می‌کنند.
- هیچ درایور/Runtime/مدل جدیدی نصب نشده و هیچ سند خصوصی حذف یا عمومی نشده است.
