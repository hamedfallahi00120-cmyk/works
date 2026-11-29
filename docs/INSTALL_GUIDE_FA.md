# راهنمای نصب و استقرار Local Office AI

## پیش‌نیازها

- ویندوز با Python 3.14 در `F:\Local-Office-AI\venv` (محیط مالک دست نمی‌خورد).
- Ollama و مدل Qwen نصب‌شده (اختیاری برای تحلیل قاعده‌محور).
- LibreHardwareMonitor اختیاری برای دما/VRAM.
- Tesseract فقط برای OCR اسناد تصویری.

هیچ درایور، Runtime یا مدل جدیدی به‌صورت خودکار نصب نمی‌شود.

## نصب آزمایشی مستقل (توصیه‌شده)

1. ZIP انتشار را در یک مسیر مستقل باز کنید، مثلاً `F:\_phase07_trial`.
2. یک پوشه مقصد آزمایشی بسازید، مثلاً `F:\Local-Office-AI-Trial`.
3. از پوشه بازشده اجرا کنید:

```bat
Deploy_Update.bat F:\Local-Office-AI-Trial
```

4. gate عمومی را اجرا کنید:

```bat
Deploy_Update.bat F:\Local-Office-AI-Trial --test
```

5. برنامه را با `Run_Local_Office_AI_Modern.bat` از مسیر آزمایشی اجرا کنید.
6. سناریوهای سخت‌افزاری/UX را طبق `docs/PHASE_07_HARDWARE_UX_RELEASE.md` بگذرانید.

## استقرار روی نسخه اصلی (فقط با تأیید مالک)

```bat
Deploy_Update.bat F:\Local-Office-AI
```

اسکریپت ابتدا stage، سپس backup در `backups\deploy_<تاریخ>`، سپس copy و verify انجام
می‌دهد و در صورت خطا rollback می‌کند. گزارش در `logs\deploy_<تاریخ>.log` است.

موارد حفظ‌شده:

- `venv` و پکیج‌های نصب‌شده
- Ollama/Qwen
- LibreHardwareMonitor و Tesseract
- `tools`، `data`، `logs`، `reports`، `reference`
- مقادیر فعلی `config`

## بازگشت به نسخه قبل

- پوشه `backups\deploy_<تاریخ>` را نگه دارید.
- برای بازگشت دستی، محتویات همان پوشه را روی مقصد کپی کنید.
- اسکریپت در خطا خودش rollback می‌کند و فایل‌های تازه‌ساخته‌شده را حذف نمی‌کند.

## بررسی سلامت

```bat
venv\Scripts\python.exe run_engine.py --hardware-status
venv\Scripts\python.exe run_engine.py --hardware-status --json data\processed\hardware.json
```

خروجی، وضعیت CPU/RAM/GPU، LHM، Ollama، VRAM مدل و GPU Offload را نشان می‌دهد.
مقدار «در دسترس نیست» به معنای صفر نیست.

## تست

```bat
Run_Tests.bat
```

`requires_sample` (وابسته به Workbook خصوصی) در gate عمومی deselected است و موفقیت
شمرده نمی‌شود.
