# معماری هدف پیشنهادی

این فایل از بخش ۱۸ گزارش اصلی استخراج شده است. هدف: جلوگیری از Patchهای پراکنده
و ایجاد یک قرارداد واحد برای دوره، شاخص، جمع، وضعیت و تحویل گزارش.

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
