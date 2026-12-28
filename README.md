# Codalytics

مجموعه ابزارهای تحلیل بنیادی، تابلوخوانی، غربالگری چندفاکتوره و داشبورد تحلیلی برای بازار سرمایه ایران (**کدال**، **TSETMC** و **بورس کالای ایران / IME**).

## ماژول‌ها

- **`daily_update.py`** — دریافت و پارس خودکار گزارش‌های کدال، برآورد سود تحلیلی (Forward EPS)، ارزش‌گذاری بر مبنای P/E صنایع و تولید گزارش `Top30_Forward_Latest.xlsx`.
- **`strategy_screener.py`** — غربالگر و سیستم امتیازدهی چندلایه سهام (فیلترهای سلامت مالی و نقدشوندگی، ارزندگی و رشد، کیفیت سود و ترازنامه، سود نقدی هوشمند و پتانسیل افزایش سرمایه) با خروجی `Strategy_Portfolio_Report.xlsx`.
- **`strategy_dashboard.py`** — تولید داشبورد تعاملی `Strategy_Dashboard.html` شامل ماتریس کانسلیم فصلی، روند سودآوری ۴ فصل غلتان (TTM)، حاشیه سود ۴دوره‌ای، فروش ماهانه، نمایه کف/سقف P/E و جریان پول حقیقی.
- **`stock_card/`** (`stock_card_analyzer.py` و `stock_card_template.py`) — پوشه مستقل کارت تحلیلی جامع هر نماد (مشابه StockArk) و جدول مقایسه سریع چند نماد در `stock_card/Stock_Comparison_Dashboard.html` با دریافت زنده از کدال و TSETMC (شامل Forward P/E، کارت‌های ۳×۳ KPI، موجودی کالا و مواد اولیه، وزن واردات، ترکیب سود ناخالص محصولات، نمودار ۸ فصله و جدول کامل سود و زیان ۵ فصل اخیر).
- **`tape_reading.py`** — ماژول تابلوخوانی و جریان پول (`tape-reading-and-money-flow.md`) شامل سرانه خرید/فروش، قدرت خریدار حقیقی، ورود/خروج پول هوشمند، نسبت حجم به میانگین ماهانه و موتور تأییدیه چهارگانه.
- **`cement_ranker.py`** و **`ime_cement_scanner.py`** — اسکنر و تحلیلگر معاملات تالار سیمان بورس کالای ایران (`ime.co.ir`) و رتبه‌بندی شرکت‌های سیمانی.

## پیش‌نیازها

- Python 3.10+
- کتابخانه‌های اصلی:
  ```bash
  pip install requests pandas numpy beautifulsoup4 openpyxl
  ```

## نحوه اجرای سریع

```bash
# ۱. به‌روزرسانی داده‌های کدال و برآورد سود
python daily_update.py

# ۲. اجرای غربالگر و امتیازدهی استراتژی
python strategy_screener.py

# ۳. ساخت داشبورد تحلیلی (حالت آفلاین از کش محلی)
python strategy_dashboard.py

# یا دریافت داده‌های جدید برای ۵۰ نماد برتر
python strategy_dashboard.py --fetch-top 50

# ۴. اسکن معاملات سیمان بورس کالا (۳۰ روز اخیر)
python ime_cement_scanner.py

# ۵. ساخت کارت تحلیلی و جدول مقایسه سریع برای نمادهای دلخواه (در پوشه stock_card/)
python stock_card/stock_card_analyzer.py --symbols بموتو فملی فولاد خراسان
# یا خواندن خودکار از stock_card/watchlist.txt (در حالت آفلاین از کش محلی: --offline)
python stock_card/stock_card_analyzer.py
```

## نکته امنیتی

فایل‌های کش سنگین و خروجی‌های اکسل/CSV از طریق `.gitignore` از ریپازیتوری حذف شده‌اند. برای استفاده از ربات تلگرام در `daily_update.py`، توکن‌ها را در فایل تنظیمات محلی نگه دارید و کامیت نکنید.
