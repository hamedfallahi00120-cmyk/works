# ثبت نقایص و نقشه راه P0–P3

این فایل خلاصه اجرایی نقایص و اولویت‌بندی اصلاحات است. جزئیات کامل در
`01_FINAL_AUDIT_REPORT_FA.md` و `02_COMPLIANCE_MATRIX.xlsx` آمده است.

## خلاصه اولویت‌ها

| دسته | تعداد | موارد |
| :--- | :--- | :--- |
| **P0 — الزامی قبل از استفاده اداری** | ۵ | D-01، D-02، D-07، D-06، D-16 |
| **P1 — تکمیل قابلیت اصلی** | ۷ | D-03، D-04، D-08، D-09، D-17، D-19، D-18 |
| **P2 — کیفیت و پایداری** | ۴ | D-10، D-11، D-05، D-15 |
| **P3 — آینده** | ۳ | D-14، آزمون واقعی Qwen، پذیرش فایل‌های مالک |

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

### P2 — کیفیت و پایداری

- P2-1: کاهش `except Exception` و ثبت زمینه (D-10).
- P2-2: یکسان‌سازی درصد (D-11).
- P2-3: اصلاح نمایش پوشش (D-05).
- P2-4: Prompt Injection (D-15).

### P3 — آینده

- P3-1: ادغام نویسندگان گزارش در یک رندرکننده (D-14).
- P3-2: آزمون واقعی Qwen روی سه سناریو و ثبت شواهد.
- P3-3: پذیرش واقعی فایل‌های مالک روی ویندوز.
