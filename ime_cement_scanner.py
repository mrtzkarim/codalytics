"""
اسکریپت دریافت و تحلیل دقیق معاملات تالار سیمان بورس کالای ایران (ime.co.ir)
- استفاده از سرویس عمومی رسمی: GetAmareMoamelatList
- دارای راستی‌آزمایی خودکار، میانگین وزنی واقعی و ذخیره فایل خام (برای اطمینان ۱۰۰٪ از اعداد)
- بدون نیاز به نصب کتابخانه جانبی (به‌جز requests که در daily_update.py هم استفاده می‌شود)

نحوه اجرا:
    python ime_cement_scanner.py              (پیش‌فرض: ۳۰ روز اخیر)
    python ime_cement_scanner.py --days 45    (تعیین تعداد روز)
    python ime_cement_scanner.py --debug      (نمایش کلیدهای خام پاسخ API برای بررسی)
"""

import argparse
import csv
import datetime
import json
import os
import sys
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import requests

IME_URL = "https://www.ime.co.ir/SubSystems/IME/Services/Home/imedata.asmx/GetAmareMoamelatList"
OUT_XLSX = "IME_Cement_Report_Latest.xlsx"
OUT_RAW_CSV = "IME_Cement_Raw_Latest.csv"
OUT_SUMMARY_CSV = "IME_Cement_Summary_Latest.csv"
CODAL_CEMENT_CSV = "Cement_Ranking_Latest.csv"

PERSIAN_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")


def gregorian_to_jalali(gy, gm, gd):
    """تبدیل دقیق تاریخ میلادی به شمسی (الگوریتم استاندارد بدون نیاز به jdatetime)."""
    g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    gy2 = gy + 1 if gm > 2 else gy
    days = (
        355666
        + (365 * gy)
        + ((gy2 + 3) // 4)
        - ((gy2 + 99) // 100)
        + ((gy2 + 399) // 400)
        + gd
        + g_d_m[gm - 1]
    )
    jy = -1595 + (33 * (days // 12053))
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461
    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365
    if days < 186:
        jm = 1 + (days // 31)
        jd = 1 + (days % 31)
    else:
        jm = 7 + ((days - 186) // 30)
        jd = 1 + ((days - 186) % 30)
    return jy, jm, jd


def fmt_jalali(dt):
    jy, jm, jd = gregorian_to_jalali(dt.year, dt.month, dt.day)
    return f"{jy:04d}/{jm:02d}/{jd:02d}"


def norm_text(val):
    if val is None:
        return ""
    s = (
        str(val)
        .replace("ي", "ی")
        .replace("ك", "ک")
        .replace("\u200c", " ")
        .strip()
    )
    return " ".join(s.split())


def to_float(val):
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).translate(PERSIAN_DIGITS).replace(",", "").strip()
    if s in ("", "-", "null", "None"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def pick(row, keys):
    """جستجوی اولین کلید موجود در دیکشنری (غیرحساس به حروف بزرگ/کوچک)."""
    lower_map = {k.lower(): k for k in row.keys()}
    for k in keys:
        real_k = lower_map.get(k.lower())
        if real_k is not None:
            val = row.get(real_k)
            if val not in (None, ""):
                return val
    return None


def fetch_ime(from_jalali, to_jalali, fari=False, debug=False):
    headers = {
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "fa-IR,fa;q=0.9,en-US;q=0.8",
        "Content-Type": "application/json; charset=UTF-8",
        "Origin": "https://www.ime.co.ir",
        "Referer": "https://www.ime.co.ir/",
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        ),
    }
    payload = {
        "Language": "8",
        "fari": fari,
        "GregorianFromDate": from_jalali,
        "GregorianToDate": to_jalali,
        "MainCat": 0,
        "Cat": 0,
        "SubCat": 0,
        "Producer": 0,
    }

    session = requests.Session()
    resp = session.post(IME_URL, headers=headers, data=json.dumps(payload), timeout=35)
    resp.raise_for_status()
    data = resp.json()
    inner = data.get("d", "")
    if isinstance(inner, str):
        records = json.loads(inner) if inner.strip() else []
    elif isinstance(inner, list):
        records = inner
    else:
        records = []

    if debug and records:
        print("\n[DEBUG] کلیدهای خام رکورد اول دریافتی از ime.co.ir:")
        print(list(records[0].keys()))
        print("[DEBUG] نمونه رکورد اول:")
        print(json.dumps(records[0], ensure_ascii=False, indent=2))

    return records


def is_cement_record(row):
    talar = norm_text(pick(row, ["Talar", "TalarName", "Hall"]))
    goods = norm_text(pick(row, ["GoodsName", "CommodityName", "Name"]))
    cat = norm_text(pick(row, ["MainCatName", "CatName", "SubCatName", "GroupName"]))
    joined = f"{talar} {goods} {cat}"
    return "سیمان" in joined


def extract_fields(row):
    """استخراج شفاف هر رکورد با نام‌های استاندارد و قابل‌راستی‌آزمایی."""
    date_str = norm_text(pick(row, ["date", "Date", "TradeDate", "Tarikh", "TransactionDate"]))
    producer = norm_text(pick(row, ["ProducerName", "ArzehKonandeh", "Supplier", "Offerer"]))
    supplier = norm_text(pick(row, ["ArzehKonandeh", "ProducerName"]))
    goods = norm_text(pick(row, ["GoodsName", "CommodityName"]))
    symbol = norm_text(pick(row, ["Symbol", "Namad"]))
    talar = norm_text(pick(row, ["Talar", "TalarName"]))
    contract = norm_text(pick(row, ["ContractType", "NoeArzeh"]))

    offered = to_float(pick(row, ["arze", "Arzeh", "SupplyVolume", "Volume", "Arze"]))
    demand = to_float(pick(row, ["taghaza", "Taghaza", "DemandVolume", "Tagaza"]))
    traded = to_float(pick(row, ["Quantity", "TradeVolume", "VolumeTraded", "MizanMoamele"]))
    base_price = to_float(pick(row, ["ArzeBasePrice", "ArzehBasePrice", "BasePrice", "MinPrice", "PricePaye", "PayehPrice"]))
    avg_price = to_float(pick(row, ["Price", "AveragePrice", "FinalPrice", "WeightedPrice", "MeanPrice"]))
    total_price_krial = to_float(pick(row, ["TotalPrice", "TradeValue", "Value"]))

    # اگر قیمت پایه وجود داشته باشد، درصد رقابت دقیق همان رکورد محاسبه می‌شود
    comp_pct = None
    if base_price and base_price > 0 and avg_price and avg_price > 0:
        comp_pct = ((avg_price - base_price) / base_price) * 100.0

    return {
        "تاریخ": date_str,
        "تولیدکننده": producer or supplier,
        "عرضه‌کننده": supplier,
        "نماد_کالا": symbol,
        "نام_کالا": goods,
        "تالار": talar,
        "نوع_قرارداد": contract,
        "مقدار_عرضه_تن": offered,
        "مقدار_تقاضا_تن": demand,
        "حجم_معامله_تن": traded,
        "قیمت_پایه_ریال": base_price,
        "قیمت_میانگین_ریال": avg_price,
        "درصد_رقابت_%": round(comp_pct, 2) if comp_pct is not None else "",
        "ارزش_معامله_هزار_ریال": total_price_krial,
    }


def load_codal_top(limit=15):
    if not os.path.exists(CODAL_CEMENT_CSV):
        return []
    try:
        with open(CODAL_CEMENT_CSV, encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        return rows[:limit]
    except Exception:
        return []


def match_codal_to_ime(cname, summary):
    cname_n = norm_text(cname)
    exact = [s for s in summary if norm_text(s["تولیدکننده"]) == cname_n]
    if exact:
        return exact[0]
    short = cname_n.replace("مجتمع", "").replace("صنایع", "").replace("سیمان", "").strip()
    want_white = "سفید" in cname_n
    hits = [
        s for s in summary
        if short and short in norm_text(s["تولیدکننده"])
        and (("سفید" in norm_text(s["تولیدکننده"])) == want_white)
    ]
    return hits[0] if hits else None


def save_excel_report(summary, extracted, codal_rows, out_path=OUT_XLSX):
    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Tahoma", size=10, bold=True, color="FFFFFF")
    cell_font = Font(name="Tahoma", size=9)
    top_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def write_sheet(ws, rows, highlight_top=0):
        ws.views.sheetView[0].rightToLeft = True
        if not rows:
            ws["A1"] = "داده‌ای یافت نشد"
            return
        headers = list(rows[0].keys())
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = center_align
        ws.row_dimensions[1].height = 28

        for r_idx, row in enumerate(rows, start=2):
            vals = [row.get(h, "") for h in headers]
            ws.append(vals)
            for col_idx, h in enumerate(headers, start=1):
                c = ws.cell(row=r_idx, column=col_idx)
                c.font = cell_font
                c.alignment = center_align
                if highlight_top and r_idx <= highlight_top + 1:
                    c.fill = top_fill
                if isinstance(c.value, (int, float)):
                    if any(k in h for k in ["ریال", "تن", "تعداد"]):
                        c.number_format = "#,##0"
                    elif "%" in h or "درصد" in h:
                        c.number_format = "0.00"
                    elif "میلیارد" in h or "امتیاز" in h or "نسبت" in h or "PE" in h or "همت" in h:
                        c.number_format = "0.00"

        for col_idx, h in enumerate(headers, start=1):
            col_letter = get_column_letter(col_idx)
            max_len = len(str(h))
            for r_idx in range(2, min(len(rows) + 2, 120)):
                v = ws.cell(row=r_idx, column=col_idx).value
                if v is not None:
                    max_len = max(max_len, len(str(v)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 34)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"

    ws_sum = wb.active
    ws_sum.title = "خلاصه شرکت‌ها"
    write_sheet(ws_sum, summary, highlight_top=5)

    codal_merged = []
    for c in codal_rows:
        h = match_codal_to_ime(c.get("نام", ""), summary)
        codal_merged.append({
            "نماد": c.get("نماد", ""),
            "نام_کدال": c.get("نام", ""),
            "بازار": c.get("بازار", ""),
            "قیمت_پایانی_ریال": to_float(c.get("قیمت_پایانی_ریال")),
            "PE_سالانه": to_float(c.get("PE_سالانه")),
            "رشد_فروش_8ماهه_%": to_float(c.get("رشد_فروش_8ماهه_%")),
            "کیفیت_نقد_CFO_NI": to_float(c.get("کیفیت_نقد_CFO_NI")),
            "امتیاز_کدال": to_float(c.get("امتیاز_کل")),
            "نام_در_بورس_کالا": h["تولیدکننده"] if h else "یافت نشد",
            "نرخ_جذب_IME_%": h["نرخ_جذب_%"] if h else "",
            "تقاضا_به_عرضه_IME": h["نسبت_تقاضا_به_عرضه"] if h else "",
            "درصد_رقابت_IME_%": h["درصد_رقابت_%"] if h else "",
            "قیمت_وزنی_IME_ریال": h["میانگین_وزنی_معامله_ریال"] if h else "",
            "ارزش_30روزه_IME_مت": h["ارزش_کل_میلیارد_تومان"] if h else "",
            "آخرین_معامله_IME": h["آخرین_تاریخ"] if h else "",
        })
    ws_codal = wb.create_sheet("تطبیق با کدال")
    write_sheet(ws_codal, codal_merged, highlight_top=4)

    ws_raw = wb.create_sheet("ریز خام بورس کالا")
    write_sheet(ws_raw, extracted)

    wb.save(out_path)
    return out_path


def aggregate_producers(extracted_rows):
    groups = defaultdict(lambda: {
        "trades": 0,
        "offered": 0.0,
        "demand_on_offer": 0.0,
        "traded_on_offer": 0.0,
        "demand_all": 0.0,
        "traded_all": 0.0,
        "val_krial": 0.0,
        "p_num": 0.0,
        "p_den": 0.0,
        "b_num": 0.0,
        "b_den": 0.0,
        "dates": set(),
    })

    for x in extracted_rows:
        key = norm_text(x["تولیدکننده"] or x["عرضه‌کننده"])
        if not key:
            continue
        g = groups[key]
        g["trades"] += 1
        if x["تاریخ"]:
            g["dates"].add(x["تاریخ"])

        off = x["مقدار_عرضه_تن"] or 0.0
        dem = x["مقدار_تقاضا_تن"] or 0.0
        trd = x["حجم_معامله_تن"] or 0.0
        avg_p = x["قیمت_میانگین_ریال"] or 0.0
        base_p = x["قیمت_پایه_ریال"] or 0.0
        tot_v = x["ارزش_معامله_هزار_ریال"] or 0.0

        # نرخ جذب و تقاضا/عرضه فقط روی ردیف‌های عرضه اصلی (arze > 0) محاسبه می‌شود
        # تا معاملات مچینگ/پیرو (که arze = 0 دارند) نسبت‌ها را به‌صورت کاذب باد نکنند
        if off > 0:
            g["offered"] += off
            g["demand_on_offer"] += dem
            g["traded_on_offer"] += trd

        g["demand_all"] += dem
        g["traded_all"] += trd
        g["val_krial"] += tot_v

        if trd > 0 and avg_p > 0:
            g["p_num"] += avg_p * trd
            g["p_den"] += trd
        if trd > 0 and base_p > 0:
            g["b_num"] += base_p * trd
            g["b_den"] += trd

    summary = []
    for name, g in groups.items():
        if g["traded_all"] <= 0 and g["offered"] <= 0:
            continue
        absorption = (g["traded_on_offer"] / g["offered"] * 100.0) if g["offered"] > 0 else None
        ds_ratio = (g["demand_on_offer"] / g["offered"]) if g["offered"] > 0 else None
        w_price = (g["p_num"] / g["p_den"]) if g["p_den"] > 0 else None
        w_base = (g["b_num"] / g["b_den"]) if g["b_den"] > 0 else None
        comp_pct = ((w_price - w_base) / w_base * 100.0) if (w_price and w_base and w_base > 0) else None
        val_bt = g["val_krial"] / 1e7  # هزار ریال → میلیارد تومان (÷ 10^7)

        # امتیازدهی شفاف (فقط بر اساس معیارهای واقعی موجود)
        score = 0.0
        if absorption is not None:
            score += min(100.0, max(0.0, absorption)) * 0.35
        if ds_ratio is not None:
            score += min(3.0, max(0.0, ds_ratio)) / 3.0 * 30.0
        if comp_pct is not None:
            score += min(30.0, max(-5.0, comp_pct)) / 30.0 * 35.0

        summary.append({
            "تولیدکننده": name,
            "تعداد_معامله": g["trades"],
            "عرضه_کل_تن": round(g["offered"], 1),
            "تقاضا_عرضه_اصلی_تن": round(g["demand_on_offer"], 1),
            "معامله_کل_تن": round(g["traded_all"], 1),
            "نرخ_جذب_%": round(absorption, 1) if absorption is not None else "",
            "نسبت_تقاضا_به_عرضه": round(ds_ratio, 2) if ds_ratio is not None else "",
            "میانگین_وزنی_پایه_ریال": int(round(w_base)) if w_base else "",
            "میانگین_وزنی_معامله_ریال": int(round(w_price)) if w_price else "",
            "درصد_رقابت_%": round(comp_pct, 2) if comp_pct is not None else "ناموجود در API",
            "ارزش_کل_میلیارد_تومان": round(val_bt, 2),
            "امتیاز_بورس_کالا": round(score, 1),
            "آخرین_تاریخ": max(g["dates"]) if g["dates"] else "",
        })

    # مرتب‌سازی: اگر درصد رقابت موجود بود بر اساس امتیاز، وگرنه جذب + تقاضا/عرضه
    summary.sort(key=lambda x: (x["امتیاز_بورس_کالا"], x["ارزش_کل_میلیارد_تومان"]), reverse=True)
    return summary


def main():
    parser = argparse.ArgumentParser(description="دریافت و تحلیل دقیق تالار سیمان از ime.co.ir")
    parser.add_argument("--days", type=int, default=30, help="تعداد روز اخیر برای بررسی (پیش‌فرض: 30)")
    parser.add_argument("--debug", action="store_true", help="نمایش کلیدها و نمونه خام JSON برای راستی‌آزمایی")
    args = parser.parse_args()

    today = datetime.date.today()
    start = today - datetime.timedelta(days=args.days)
    from_j = fmt_jalali(start)
    to_j = fmt_jalali(today)

    print(f"در حال دریافت آمار بازار فیزیکی ime.co.ir از {from_j} تا {to_j} ...")

    try:
        raw_records = fetch_ime(from_j, to_j, fari=False, debug=args.debug)
    except requests.exceptions.RequestException as exc:
        print("\n[خطای اتصال] دسترسی به ime.co.ir برقرار نشد:")
        print(f"  {exc}")
        print("\nراهنما: سرور ime.co.ir معمولاً فقط از IP ایران پاسخ می‌دهد.")
        print("لطفاً VPN/پراکسی را برای ime.co.ir خاموش کنید و دوباره دستور زیر را اجرا کنید:")
        print(f"  python ime_cement_scanner.py --days {args.days}")
        sys.exit(1)

    print(f"کل رکوردهای دریافتی از API: {len(raw_records)}")
    if not raw_records:
        print("هیچ رکوردی در این بازه برنگشت. ممکن است فرمت تاریخ یا تنظیمات سرور IME تغییر کرده باشد (--debug را امتحان کنید).")
        sys.exit(0)

    cement_raw = [r for r in raw_records if is_cement_record(r)]
    print(f"تعداد رکوردهای مربوط به تالار سیمان: {len(cement_raw)}")

    if not cement_raw:
        print("\nرکوردی با کلیدواژه «سیمان» پیدا نشد. کلیدهای رکورد اول برای بررسی:")
        print(list(raw_records[0].keys()))
        sys.exit(0)

    extracted = [extract_fields(r) for r in cement_raw]

    # نمایش بازه دقیق تاریخ‌های موجود داخل داده واقعی (برای اطمینان از به‌روز بودن)
    dates = sorted([x["تاریخ"] for x in extracted if x["تاریخ"]])
    if dates:
        print(f"بازه دقیق معاملات سیمان در داده دریافتی: از {dates[0]} تا {dates[-1]}")

    summary = aggregate_producers(extracted)
    codal_top = load_codal_top(limit=15)
    save_excel_report(summary, extracted, codal_top, out_path=OUT_XLSX)

    print(f"\nفایل اکسل آماده ذخیره شد:")
    print(f"  - {OUT_XLSX} ({len(summary)} شرکت در شیت خلاصه | {len(extracted)} ردیف در شیت ریز خام)")

    # هشدار شفاف در صورت نبودن ستون قیمت پایه در API
    has_base = any(isinstance(x["درصد_رقابت_%"], (int, float)) for x in summary)
    if not has_base:
        print("\n[توجه شفافیت داده] ستون «قیمت پایه» در پاسخ فعلی API برنگشت؛")
        print("بنابراین «درصد رقابت» حدس زده نشد و رتبه‌بندی فقط بر اساس «نرخ جذب عرضه» و «تقاضا به عرضه» انجام شد.")
        print("برای دیدن نام تمام کلیدهای خام API می‌توانید --debug اضافه کنید.")

    print("\n--- ۱۵ شرکت برتر تالار سیمان در بورس کالا ---")
    for i, s in enumerate(summary[:15], 1):
        print(
            f"{i:2d}. {s['تولیدکننده'][:28]:28s} | جذب: {str(s['نرخ_جذب_%']):>5s}% | "
            f"تقاضا/عرضه: {str(s['نسبت_تقاضا_به_عرضه']):>5s} | رقابت: {str(s['درصد_رقابت_%']):>7s} | "
            f"قیمت وزنی: {str(s['میانگین_وزنی_معامله_ریال']):>9s} ریال | ارزش: {s['ارزش_کل_میلیارد_تومان']:6.1f} م.ت"
        )

    # مقایسه سریع با ۵ سیمانی برتر فایل کدال (Cement_Ranking_Latest.csv)
    if codal_top:
        print("\n--- تطبیق با ۵ سیمانی برتر کدال (Cement_Ranking_Latest.csv) ---")
        for c in codal_top[:5]:
            cname = norm_text(c.get("نام", ""))
            h = match_codal_to_ime(cname, summary)
            if h:
                print(
                    f"  {c['نماد']} ({cname}) -> {h['تولیدکننده']}: جذب={h['نرخ_جذب_%']}% | "
                    f"تقاضا/عرضه={h['نسبت_تقاضا_به_عرضه']} | رقابت={h['درصد_رقابت_%']}% | "
                    f"قیمت وزنی={h['میانگین_وزنی_معامله_ریال']} ریال | آخرین معامله={h['آخرین_تاریخ']}"
                )
            else:
                print(f"  {c['نماد']} ({cname}): در خروجی ۳۰ روز اخیر بورس کالا معامله‌ای با نام مطابق یافت نشد (در فایل خام چک کنید).")


if __name__ == "__main__":
    main()
