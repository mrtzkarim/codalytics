import csv
import os
import statistics

CSV_PATH = "Codal_Parsed_Numbers_Latest.csv"
OUT_CSV = "Cement_Ranking_Latest.csv"


def to_float(row, key):
    val = row.get(key)
    if val in (None, ""):
        return None
    try:
        return float(val)
    except Exception:
        return None


def main():
    if not os.path.exists(CSV_PATH):
        print(f"فایل {CSV_PATH} پیدا نشد. ابتدا daily_update.py را اجرا کنید.")
        return

    with open(CSV_PATH, encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))

    items = []
    for r in rows:
        sym = (r.get("نماد") or "").strip()
        name = (r.get("نام") or "").strip()
        grp = to_float(r, "کد_گروه_بورس")
        mkt = to_float(r, "کد_بازار")

        # فقط بورس (1) و فرابورس اصلی (2) — حذف کامل بازار پایه
        if mkt not in (1.0, 2.0):
            continue

        # فقط تولیدکنندگان گروه سیمان (حذف هلدینگ‌های بدون فروش مستقیم ماهانه)
        is_cement = (grp == 53.0) or ("سیمان" in name) or ("سيمان" in name)
        if not is_cement:
            continue

        p = to_float(r, "قیمت_پایانی_0908")
        sh = to_float(r, "تعداد_سهام_تابلو")
        tval = to_float(r, "ارزش_معاملات") or 0.0
        months = to_float(r, "طول_دوره_ماه")
        rev = to_float(r, "درآمد_عملیاتی_دوره")
        rev_p = to_float(r, "درآمد_عملیاتی_پارسال")
        op = to_float(r, "سود_عملیاتی_دوره")
        op_p = to_float(r, "سود_عملیاتی_پارسال")
        ni = to_float(r, "سود_خالص_دوره")
        cfo = to_float(r, "جریان_نقد_عملیاتی")
        fin_exp = to_float(r, "هزینه_مالی") or 0.0
        s_aban = to_float(r, "فروش_آبان_1405")
        s_cur = to_float(r, "فروش_تجمعی_1405")
        s_prev = to_float(r, "فروش_تجمعی_پارسال")
        eps_tab = to_float(r, "EPS_تابلو")

        # حذف هلدینگ‌های سیمانی (بدون فروش ماهانه تولیدی) یا نمادهای بدون قیمت/دوره
        if not (p and sh and months and months >= 3 and p > 0 and sh > 0):
            continue
        if not (rev and rev > 0 and s_cur and s_cur > 0):
            continue

        mcap_h = (p * sh) / 1e13  # همت
        tval_bt = tval / 1e10     # میلیارد تومان

        # نسبت P/E سالانه‌شده بر اساس سود خالص آخرین صورت مالی
        pe_ann = None
        if ni and ni > 0:
            ann_ni = ni * (12.0 / months) * 1e6
            pe_ann = (p * sh) / ann_ni
        pe_tab = (p / eps_tab) if (eps_tab and eps_tab > 0) else None

        # نرخ‌های رشد
        sales_g = ((s_cur - s_prev) / abs(s_prev) * 100.0) if (s_prev and s_prev > 0) else None
        op_g = ((op - op_p) / abs(op_p) * 100.0) if (op is not None and op_p and op_p > 0) else None
        op_margin = (op / rev * 100.0) if (op is not None and rev > 0) else None

        # شتاب فروش اخیر (آبان در برابر میانگین ماهانه کل دوره تجمعی)
        # اگر فروش آبان > میانگین ماهانه باشد، یعنی نرخ/مقدار اخیر در بورس کالا رو به رشد بوده
        sales_accel = None
        if s_aban and s_aban > 0 and s_cur > 0:
            avg_monthly = s_cur / 8.0
            sales_accel = ((s_aban - avg_monthly) / avg_monthly) * 100.0

        cfo_ratio = (cfo / ni) if (cfo is not None and ni and ni > 0) else None
        fin_ratio = (fin_exp / op) if (op and op > 0) else None

        # ===== امتیازدهی ترکیبی (از 100) =====
        score = 0.0

        # 1) ارزندگی P/E سالانه‌شده (حداکثر 25 امتیاز)
        if pe_ann is not None and pe_ann > 0:
            score += max(0.0, min(25.0, (12.0 - pe_ann) / 7.0 * 25.0))

        # 2) رشد فروش تجمعی 8 ماهه (حداکثر 20 امتیاز)
        if sales_g is not None:
            score += max(0.0, min(20.0, sales_g / 120.0 * 20.0))

        # 3) رشد سود عملیاتی (حداکثر 15 امتیاز)
        if op_g is not None:
            score += max(0.0, min(15.0, op_g / 150.0 * 15.0))

        # 4) حاشیه سود عملیاتی — نشان‌دهنده قدرت قیمت‌گذاری/رقابت (حداکثر 15 امتیاز)
        if op_margin is not None:
            score += max(0.0, min(15.0, op_margin / 55.0 * 15.0))

        # 5) شتاب فروش آبان نسبت به میانگین ماهانه (حداکثر 10 امتیاز)
        if sales_accel is not None:
            score += max(0.0, min(10.0, (sales_accel + 10.0) / 40.0 * 10.0))

        # 6) کیفیت نقدی CFO/NI (حداکثر 10 امتیاز)
        if cfo_ratio is not None:
            score += max(0.0, min(10.0, cfo_ratio / 1.0 * 10.0))

        # 7) نقدشوندگی (حداکثر 5 امتیاز)
        score += max(0.0, min(5.0, tval_bt / 25.0 * 5.0))

        # جریمه ملایم برای هزینه مالی سنگین
        if fin_ratio is not None and fin_ratio > 0.4:
            score -= 5.0

        items.append({
            "نماد": sym,
            "نام": name,
            "بازار": "بورس" if mkt == 1.0 else "فرابورس",
            "قیمت_پایانی_ریال": int(round(p)),
            "ارزش_بازار_همت": round(mcap_h, 2),
            "ارزش_معاملات_مت": round(tval_bt, 1),
            "PE_سالانه": round(pe_ann, 2) if pe_ann else "",
            "PE_تابلو": round(pe_tab, 2) if pe_tab else "",
            "رشد_فروش_8ماهه_%": round(sales_g, 1) if sales_g is not None else "",
            "شتاب_فروش_آبان_%": round(sales_accel, 1) if sales_accel is not None else "",
            "رشد_سود_عملیاتی_%": round(op_g, 1) if op_g is not None else "",
            "حاشیه_سود_عملیاتی_%": round(op_margin, 1) if op_margin is not None else "",
            "کیفیت_نقد_CFO_NI": round(cfo_ratio, 2) if cfo_ratio is not None else "",
            "امتیاز_کل": round(score, 1),
        })

    items.sort(key=lambda x: x["امتیاز_کل"], reverse=True)

    # ذخیره خروجی کامل در فایل CSV اکسل‌پسند
    if items:
        with open(OUT_CSV, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=list(items[0].keys()))
            writer.writeheader()
            writer.writerows(items)

    print(f"Total active cement producers ranked (no Bazaar Payeh): {len(items)}")
    print(f"Saved full table to: {OUT_CSV}\n")
    print("رتبه | نماد | بازار | قیمت | ارزش_بازار | ارزش_معاملات | PE_سالانه | PE_تابلو | رشد_فروش | شتاب_آبان | حاشیه_عملیاتی | رشد_عملیاتی | CFO/NI | امتیاز")
    print("-" * 135)
    for i, x in enumerate(items[:15], 1):
        print(
            f"{i:2d} | {x['نماد']:7s} | {x['بازار']:7s} | {x['قیمت_پایانی_ریال']:7,} | "
            f"{x['ارزش_بازار_همت']:5.1f}H | {x['ارزش_معاملات_مت']:6.1f}BT | "
            f"{str(x['PE_سالانه']):>6s} | {str(x['PE_تابلو']):>6s} | "
            f"{str(x['رشد_فروش_8ماهه_%']):>6s}% | {str(x['شتاب_فروش_آبان_%']):>6s}% | "
            f"{str(x['حاشیه_سود_عملیاتی_%']):>6s}% | {str(x['رشد_سود_عملیاتی_%']):>7s}% | "
            f"{str(x['کیفیت_نقد_CFO_NI']):>5s} | {x['امتیاز_کل']:5.1f}"
        )


if __name__ == "__main__":
    main()
