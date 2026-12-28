# Stock Card & Fast Comparison (`stock_card`)

ابزار مستقل تولید **کارت تحلیلی بنیادی نماد (مشابه StockArk)** و **جدول مقایسه سریع چند نماد** بر مبنای اطلاعات کدال و TSETMC.

## فایل‌ها

- `stock_card_analyzer.py` — دریافت و پارس صورت سود و زیان کامل، ترازنامه، جریان نقد عملیاتی، موجودی کالا و مواد اولیه، وزن واردات و ترکیب سود ناخالص محصولات از کدال و قیمت/ارزش بازار از TSETMC (با کش محلی `stock_card_cache/`).
- `stock_card_template.py` — قالب HTML/CSS/JS تعاملی خروجی (`Stock_Comparison_Dashboard.html`).
- `watchlist.txt` — لیست پیش‌فرض نمادهای دلخواه (هر خط یک نماد).

## نحوه اجرا

از داخل همین پوشه (`stock_card/`) یا از ریشه مخزن:

```powershell
# اجرا برای نمادهای دلخواه (دریافت آنلاین از کدال و TSETMC)
python stock_card/stock_card_analyzer.py --symbols بموتو فملی فولاد خراسان

# اجرا بر اساس watchlist.txt
python stock_card/stock_card_analyzer.py

# اجبار به دریافت مجدد از کدال (بدون استفاده از کش)
python stock_card/stock_card_analyzer.py --symbols بموتو فملی --force

# اجرای سریع آفلاین از کش محلی
python stock_card/stock_card_analyzer.py --offline
```

فایل خروجی در مسیر `stock_card/Stock_Comparison_Dashboard.html` ساخته می‌شود.
