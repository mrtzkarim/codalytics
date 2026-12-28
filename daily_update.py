import os, io, re, glob, json, time, random, socket, zipfile, datetime, argparse, requests
from concurrent.futures import ThreadPoolExecutor, as_completed
import pandas as pd
import numpy as np
from bs4 import BeautifulSoup
from urllib.parse import urljoin
import urllib3.util.connection as urllib3_cn
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, FormulaRule
import tape_reading as tr

urllib3_cn.allowed_gai_family = lambda: socket.AF_INET

CACHE_DIR = "excel_cache"
os.makedirs(CACHE_DIR, exist_ok=True)
SEEN_FILE, SNAPSHOT_FILE = "seen_tracing.json", "prev_top_snapshot.json"
HISTORY_FILE = "eps_forecast_history.csv"
MASTER_LATEST, INITIAL_MASTER = "Codal_Parsed_Numbers_Latest.csv", "Codal_Parsed_Numbers_1405_09_08.csv"
TOP30_EXCEL = "Top30_Forward_Latest.xlsx"

MAX_PER_INDUSTRY = 3
MIN_DAILY_TURNOVER_RIALS = 5_000_000_000  # حداقل ۵۰۰ میلیون تومان ارزش معاملات روزانه
TELEGRAM_BOT_TOKEN = ""  # اختیاری: توکن ربات تلگرام
TELEGRAM_CHAT_ID = ""    # اختیاری: آی‌دی عددی چت تلگرام

TARGET_INDUSTRIES = [
    "پالایشی", "روانکار و قیر", "پتروشیمی", "فلزات اساسی", "کانه‌های فلزی و معدن", "سیمانی",
    "کاشی و کانی غیرفلزی", "دارویی و پخش", "خودرو و قطعات", "غذایی و زراعت",
    "لاستیکی", "شیمیایی", "انبوه‌سازی", "بانکی", "بیمه و لیزینگ",
    "سرمایه‌گذاری", "برق و تجهیزات", "حمل‌ونقل", "رایانه و مخابرات",
    "ماشین‌آلات و تجهیزات", "سایر",
]
# (fair_pe, bear_pe, default_payout)
INDUSTRY_VALUATION = {
    "پالایشی": (3.80, 2.40, 0.85),
    "روانکار و قیر": (6.20, 4.20, 0.80),
    "پتروشیمی": (5.50, 3.80, 0.80),
    "فلزات اساسی": (5.20, 3.50, 0.75),
    "کانه‌های فلزی و معدن": (5.50, 3.80, 0.80),
    "سیمانی": (6.00, 4.00, 0.85),
    "کاشی و کانی غیرفلزی": (6.20, 4.20, 0.75),
    "دارویی و پخش": (7.50, 5.00, 0.75),
    "خودرو و قطعات": (5.50, 3.50, 0.50),
    "غذایی و زراعت": (7.50, 5.00, 0.75),
    "لاستیکی": (6.00, 4.00, 0.70),
    "شیمیایی": (6.20, 4.20, 0.75),
    "انبوه‌سازی": (6.00, 3.80, 0.65),
    "بانکی": (5.00, 3.20, 0.25),
    "بیمه و لیزینگ": (6.00, 4.00, 0.60),
    "برق و تجهیزات": (6.50, 4.30, 0.75),
    "حمل‌ونقل": (6.50, 4.30, 0.75),
    "رایانه و مخابرات": (8.00, 5.50, 0.80),
    "ماشین‌آلات و تجهیزات": (6.50, 4.30, 0.70),
    "سایر": (6.00, 4.00, 0.70),
}
# ضریب حساسیت سود صنایع دلاری نسبت به تغییر نرخ ارز (برای تحلیل حساسیت زنده در اکسل)
INDUSTRY_FX_BETA = {
    "پتروشیمی": 0.85,
    "فلزات اساسی": 0.85,
    "کانه‌های فلزی و معدن": 0.85,
    "پالایشی": 0.65,
    "روانکار و قیر": 0.65,
    "شیمیایی": 0.50,
}
BASE_MARKET_SYMBOLS = {"فوکا", "کسرا", "کطبس", "قچار", "غگلپا", "غیوان", "شپترو", "تکشا", "غپآذر", "ثتوسا", "ثنور", "بکام", "شسینا", "کصدف", "فلامی", "فتوسا", "قتربت", "بمیلا", "شگامرن", "خریخت", "ومشان", "ثپردیس", "قشیر"}
UNADJUSTED_SPLITS = {"سصفها", "سهرمز", "غزنجان", "رپویا"}
# نگاشت نمادهای TSETMC که در کدال با فاصله یا بدون کلاه (آ/ا) ثبت شده‌اند
CODAL_SYMBOL_ALIASES = {
    "نیروترانسفو": "نیرو ترانسفو",
    "غپآذر": "غپاذر",
}
REVERSE_CODAL_ALIASES = {v: k for k, v in CODAL_SYMBOL_ALIASES.items()}

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "fa-IR,fa;q=0.9,en-US;q=0.8,en;q=0.7",
    "Referer": "https://codal.ir/",
    "Origin": "https://codal.ir",
}
session = requests.Session()
session.trust_env = False
session.headers.update(HEADERS)

def norm(s) -> str:
    if pd.isna(s):
        return ""
    text = str(s).replace("ي", "ی").replace("ى", "ی").replace("ك", "ک").replace("\u200c", " ").replace("\u200f", "").replace("\xad", "")
    return re.sub(r"\s+", " ", text).strip()

def to_num(val) -> float:
    if pd.isna(val): return np.nan
    if isinstance(val, (int, float, np.number)):
        fv = float(val)
        return fv if np.isfinite(fv) else np.nan
    s = str(val).strip()
    if not s or s in {"-", "--", "nan", "None", "—"} or "inf" in s.lower(): return np.nan
    s = s.translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789"))
    neg = "(" in s and ")" in s
    s = re.sub(r"[^\d.\-]", "", s)
    try:
        fv = -abs(float(s)) if neg else float(s)
        return fv if np.isfinite(fv) else np.nan
    except ValueError: return np.nan

def _extract_jalali_ym(title) -> tuple:
    if pd.isna(title):
        return (np.nan, np.nan)
    s = str(title).translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789"))
    m = re.search(r"(13\d{2}|14\d{2})[/\-](1[0-2]|0?[1-9])(?![0-9])", s)
    if not m:
        return (np.nan, np.nan)
    return (int(m.group(1)), int(m.group(2)))

def _report_priority(title: str, is_monthly: bool) -> tuple:
    t = norm(title)
    ym = _extract_jalali_ym(t)
    ym_key = (int(ym[0]), int(ym[1])) if (pd.notna(ym[0]) and pd.notna(ym[1])) else (0, 0)
    is_amend = 1 if "اصلاحیه" in t else 0
    if is_monthly:
        return (ym_key, is_amend)
    is_aud = 1 if "حسابرسی شده" in t else 0
    is_solo = 0 if "تلفیقی" in t else 1
    return (ym_key, is_aud, is_amend, is_solo)

def _should_replace_report(new_title: str, old_title: str, is_monthly: bool) -> bool:
    new_ym = _extract_jalali_ym(new_title)
    if pd.isna(new_ym[0]) or pd.isna(new_ym[1]):
        return False
    old_ym = _extract_jalali_ym(old_title)
    if pd.isna(old_ym[0]) or pd.isna(old_ym[1]):
        return True
    new_key = (int(new_ym[0]), int(new_ym[1]))
    old_key = (int(old_ym[0]), int(old_ym[1]))
    if new_key < old_key:
        return False
    if new_key > old_key:
        return True
    return _report_priority(new_title, is_monthly) >= _report_priority(old_title, is_monthly)

def gregorian_to_jalali(gy: int, gm: int, gd: int) -> str:
    g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    gy2 = gy + 1 if gm > 2 else gy
    days = 355666 + (365 * gy) + ((gy2 + 3) // 4) - ((gy2 + 99) // 100) + ((gy2 + 399) // 400) + gd + g_d_m[gm - 1]
    jy = -1595 + (33 * (days // 12053))
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461
    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365
    jm = 1 + (days // 31) if days < 186 else 7 + ((days - 186) // 30)
    jd = 1 + (days % 31) if days < 186 else 1 + ((days - 186) % 30)
    return f"{jy:04d}/{jm:02d}/{jd:02d}"

def get_date_window(days_back: int = 2) -> tuple[str, str]:
    t = datetime.date.today()
    s = t - datetime.timedelta(days=days_back)
    return gregorian_to_jalali(s.year, s.month, s.day), gregorian_to_jalali(t.year, t.month, t.day)

FUND_NAME_PAT = re.compile(
    r"^ص\.س|^ص\.ج|^ص\.خ|^ص\.خصوصی|^ص\.ساحل|^س\.خ|^س\.ج|^س\.س|"
    r"درآمد\s*ثابت|د\.ثابت|دثابت|جسورانه|اهرمی|املاک\s*و\s*م|تادیه|"
    r"-(د|س|ب|ط|ز|م|ا|ک)$|صندوق\s*سرمایه|صندوق\s*طلا|صندوق\s*بخشی|"
    r"پشتوانه\s*طلا|سکه\s*طلا|شاخصی|نیکوکاری|بازارگردانی|مختلط"
)

def is_fund_symbol(sym: str, name: str, sec_code="") -> bool:
    s, n = norm(sym), norm(name)
    sc = str(sec_code or "").strip().replace(".0", "")
    if sc == "68":
        return True
    if s in {"وصندوق"}:
        return False
    return bool(FUND_NAME_PAT.search(n))

PURE_HOLDING_SYMBOLS = {
    "فارس", "پترول", "تاپیکو", "پارسان", "وپترو", "تابان", "ونفت",
    "وتوکا", "وسدید", "میدکو", "ومعادن", "وامیر", "تاصیکو", "تجلی",
    "وهور", "ومپنا", "ونیرو", "نیرو", "وپخش", "والبر", "تیپیکو", "شفا", "دسبحا", "برکت",
    "وسکاب", "وتوشه", "وپسا", "سمگا", "وملی", "وهنر", "سغدیر", "سیتا", "سیدکو",
    "وبشهر", "تادیکو", "زکوثر", "ورنا", "خگستر",
    "وصندوق", "ونیکی", "وغدیر", "شستا", "وبانک", "وکغدیر", "وامید", "وسپهر",
}

KNOWN_SECTOR_CODES = {
    "دماوند": "40", "مارون": "44", "شگویا": "44", "کگل": "13", "کزغال": "10",
    "فولاژ": "27", "کاوه": "27", "فصبا": "27", "فپردیس": "28", "پلوله": "25",
    "البرز": "66", "ومعلم": "66", "وسین": "66", "وکار": "57",
    "دیران": "43", "دعبید": "43", "دسینا": "43", "دکوثر": "43", "فجام": "43",
    "سکرما": "53", "سغرب": "53", "ثشرق": "70", "آ س پ": "70",
    "ریشمک": "42", "غشهد": "42", "کسعدی": "49", "چفیبر": "20",
    "وصندوق": "56", "ونیکی": "56",
}

PETRO_SYMBOLS = {
    "جم", "مارون", "نوری", "بوعلی", "زاگرس", "آریا", "پارس", "اروند",
    "کرماشا", "خراسان", "شیراز", "جم پیلن", "شارپیلن", "شپدیس", "شتبریز",
    "شاراک", "شخارک", "شاروم", "شفن", "شکبیر", "شگویا", "شغدیر", "شبصیر",
    "شجم", "شپترو", "شفارا", "شلرد",
}

def classify_industry(row) -> str:
    sym, name = norm(row.get("نماد", "")), norm(row.get("نام", ""))
    raw_sec = row.get("کد_گروه_بورس", "")
    sec = "" if pd.isna(raw_sec) else str(raw_sec).strip().replace(".0", "")
    if sec in {"", "nan", "None"}:
        sec = KNOWN_SECTOR_CODES.get(sym, "")

    if sym in PURE_HOLDING_SYMBOLS or sec in {"39", "56"}:
        return "سرمایه‌گذاری"
    if sym in {"حپترو", "حفاری"}:
        return "حمل‌ونقل"
    if sym == "فنفت":
        return "ماشین‌آلات و تجهیزات"
    if sym == "زشک":
        return "سایر"
    if sym in {"رمپنا", "آکو"}:
        return "برق و تجهیزات"

    LUBE_BITUMEN_SYMBOLS = {"شنفت", "شبهرن", "شسپا", "شرانل", "شپاس", "شزنگ", "شجی"}
    LUBE_BITUMEN_NAMES = ["نفت بهران", "نفت سپاهان", "نفت پارس", "نفت ایرانول", "نفت پاسارگاد", "روانکار", "قیر"]

    if sec:
        if sec == "23":
            if sym in LUBE_BITUMEN_SYMBOLS or any(k in name for k in LUBE_BITUMEN_NAMES):
                return "روانکار و قیر"
            return "پالایشی"
        if sec == "44":
            if "پتروشیمی" in name or "اوره" in name or sym in PETRO_SYMBOLS:
                return "پتروشیمی"
            return "شیمیایی"
        if sec == "27":
            if sym in {"فرآور", "فزرین", "کیمیا"}:
                return "کانه‌های فلزی و معدن"
            return "فلزات اساسی"
        if sec in {"10", "13", "14"}:
            return "کانه‌های فلزی و معدن"
        if sec == "53":
            return "سیمانی"
        if sec in {"49", "54"}:
            return "کاشی و کانی غیرفلزی"
        if sec == "43":
            return "دارویی و پخش"
        if sec in {"01", "1", "38", "42"}:
            return "غذایی و زراعت"
        if sec == "57":
            return "بانکی"
        if sec in {"58", "66", "67"}:
            return "بیمه و لیزینگ"
        if sec == "34":
            return "خودرو و قطعات"
        if sec == "25":
            return "لاستیکی"
        if sec in {"31", "40"}:
            return "برق و تجهیزات"
        if sec in {"28", "29", "32"}:
            return "ماشین‌آلات و تجهیزات"
        if sec == "70":
            return "انبوه‌سازی"
        if sec in {"60", "61"}:
            return "حمل‌ونقل"
        if sec in {"64", "72", "73"}:
            return "رایانه و مخابرات"
        return "سایر"

    # مسیر پشتیبان متنی (بدون تداخل کلمات و بدون حدس کورکورانه از روی حرف اول نماد)
    if any(k in name for k in ["نیروگاه", "نیروی برق", "انرژی برق", "تولید برق", "مسیر برق", "مولد نیروگاهی", "ترانسفو", "نیروترانس", "سیم و کابل", "کابل ", "پارس سویچ", "باتری", "مبین انرژی", "مپنا"]):
        return "برق و تجهیزات"
    if any(k in name for k in ["حمل و نقل", "حمل ونقل", "کشتیرانی", "ترابر", "ریل پرداز", "توکاریل", "حفاری"]):
        return "حمل‌ونقل"
    if sym in LUBE_BITUMEN_SYMBOLS or any(k in name for k in LUBE_BITUMEN_NAMES):
        return "روانکار و قیر"
    if "پالایش نفت" in name:
        return "پالایشی"
    if "پتروشیمی" in name or sym in PETRO_SYMBOLS:
        return "پتروشیمی"
    if (any(k in name for k in ["بانک ", "پست بانک"]) and "سرمایه" not in name and "بازنشستگی" not in name) or sym in {"وبملت", "وبصادر", "وتجارت", "وپارس", "ونوین", "وشهر", "وسینا", "وکار", "وخاور", "وپست", "سامان", "دی"}:
        return "بانکی"
    if any(k in name for k in ["بیمه ", "لیزینگ", "واسپاری", "تامین سرمایه", "تأمین سرمایه"]):
        return "بیمه و لیزینگ"
    if any(k in name for k in ["سرمایه گذاری مسکن", "توسعه ساختمان", "نوسازی و ساختمان", "نوسازی وساختمان", "شهرسازی"]):
        return "انبوه‌سازی"
    if any(k in name for k in ["سرمایه گذاری", "گروه توسعه مالی", "گروه مالی", "مدیریت سرمایه"]):
        return "سرمایه‌گذاری"
    if "سیمان" in name:
        return "سیمانی"
    if any(k in name for k in ["کاشی ", "سرامیک", "شیشه ", "نسوز", "چینی "]):
        return "کاشی و کانی غیرفلزی"
    if any(k in name for k in ["سنگ آهن", "گل گهر", "چادرملو", "گهرزمین", "زغال سنگ", "ذغال سنگ", "معادن ", "معدنی "]):
        return "کانه‌های فلزی و معدن"
    if any(k in name for k in ["فولاد", "آلومینیوم", "آلومینا", "آلومراد", "ذوب آهن", "ذوب روی", "سرب وروی", "سرب و روی", "صنعت روی", "گسترش صنایع روی", "مس ایران", "مس شهید", "فروسیلیس", "فروآلیاژ", "غلتک سازان", "درپاد"]):
        return "فلزات اساسی"
    if any(k in name for k in ["تایر", "لاستیک", "پلاستیران", "پلاسکوکار", "بارز"]):
        return "لاستیکی"
    if any(k in name for k in ["داروسازی", "دارویی", "داروپخش", "پخش البرز", "پخش هجرت", "پخش رازی", "ژلاتین کپسول", "فرآورده های تزریقی", "آنتی بیوتیک", "فارمد"]):
        return "دارویی و پخش"
    if any(k in name for k in ["غذایی", "لبنیات", "لبنی", "پگاه ", "پاستوریزه", "کشت و صنعت", "کشت وصنعت", "کشت و دام", "دامپروری", "دامداری", "خوراک دام", "قند ", "قنداصفهان", "قندهکمتان", "شکر", "ماکارون", "بیسکویت", "نشاسته", "گلوکز", "بهنوش", "نوش مازندران", "مینو", "مهرام", "بهپاک", "ویتانا", "سالمین", "تبرک"]):
        return "غذایی و زراعت"
    if any(k in name for k in ["خودرو", "سایپا", "زامیاد", "بهمن دیزل", "رینگ سازی", "فنرسازی", "کمک فنر", "لنت ترمز", "رادیاتور ایران", "چرخشگر", "مهرکام پارس", "نیرو محرکه", "قطعات اتومبیل"]):
        return "خودرو و قطعات"
    if any(k in name for k in ["مخابرات", "ارتباطات سیار", "پرداخت الکترونیک", "آسان پرداخت", "همکاران سیستم", "داده پرداز", "داده گستر", "انتقال داده"]):
        return "رایانه و مخابرات"
    if any(k in name for k in ["تراکتورسازی", "ماشین سازی", "آذرآب", "تجهیزات نفت", "پارس خزر", "سرما آفرین", "تکنوتار", "صنعتی آما"]):
        return "ماشین‌آلات و تجهیزات"
    if any(k in name for k in ["شیمیایی", "پاکسان", "پاکشو", "گلتاش", "ساینا", "پدیده شیمی", "دوده صنعتی", "کربن ایران", "نیروکلر", "کلر پارس"]):
        return "شیمیایی"
    return "سایر"

def get_audit_badge(title: str) -> str:
    t = norm(title)
    a, m = "حسابرسی شده" in t, "اصلاحیه" in t
    return "حسابرسی‌شده (اصلاحیه)" if (a and m) else ("حسابرسی‌شده" if a else ("حسابرسی‌نشده (اصلاحیه)" if m else "حسابرسی‌نشده"))

def detect_report_month(title: str) -> int | None:
    t = norm(title)
    t_en = t.translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789"))
    m = re.search(r"1[34]\d{2}/(\d{1,2})/\d{1,2}", t_en)
    if m:
        month = int(m.group(1))
        if 1 <= month <= 12:
            return month
    return None

def _is_jalali_date_num(v: float) -> bool:
    if pd.isna(v) or not np.isfinite(v):
        return False
    iv = int(round(abs(v)))
    if abs(v - iv) > 1e-6:
        return False
    if 13800101 <= iv <= 14991231:
        mm, dd = (iv // 100) % 100, iv % 100
        return 1 <= mm <= 12 and 1 <= dd <= 31
    return False

def get_sales_momentum_pct(row) -> float:
    m_last, m_cum = row.get("فروش_آبان_1405", np.nan), row.get("فروش_تجمعی_1405", np.nan)
    if pd.isna(m_last) or pd.isna(m_cum) or m_last <= 0 or m_cum <= m_last:
        return np.nan
    if _is_jalali_date_num(m_last) or _is_jalali_date_num(m_cum):
        return np.nan
    month = detect_report_month(row.get("عنوان_ماهانه", ""))
    prior_months = (month - 1) if (month and month > 1) else 7
    if prior_months <= 0 or m_cum > (prior_months + 8) * m_last:
        return np.nan
    if prior_months >= 2 and m_cum < m_last * 1.15:
        return np.nan
    prior_avg = (m_cum - m_last) / float(prior_months)
    if prior_avg <= 0:
        return np.nan
    chg = round(((m_last - prior_avg) / prior_avg) * 100.0, 1)
    if chg > 500.0 or chg < -95.0:
        return np.nan
    return chg

def get_sales_momentum(row) -> str:
    chg = get_sales_momentum_pct(row)
    if pd.isna(chg):
        return "—"
    if chg >= 10:
        return f"🟢 +{chg:.1f}%"
    if chg >= 0:
        return f"🟡 +{chg:.1f}%"
    if chg > -10:
        return f"🟠 {chg:.1f}%"
    return f"🔴 {chg:.1f}%"

def fetch_latest_prices(allow_local_fallback: bool = False) -> pd.DataFrame:
    tse_h = {"User-Agent": HEADERS["User-Agent"], "Accept": "application/json, text/plain, */*", "Accept-Encoding": "gzip, deflate", "Referer": "https://www.tsetmc.com/", "Origin": "https://www.tsetmc.com"}
    for trust_env in [False, True]:
        s = requests.Session()
        s.trust_env = trust_env
        try:
            r1 = s.get("https://cdn.tsetmc.com/api/ClosingPrice/GetMarketWatch?market=0&paperTypes%5B0%5D=1&paperTypes%5B1%5D=2&paperTypes%5B2%5D=8&showTraded=false&withBestLimits=true", headers=tse_h, timeout=(15, 35))
            if r1.status_code == 200:
                rows = []
                for it in r1.json().get("closingPriceDaily", []):
                    sym_it = norm(it.get("lVal18AFC"))
                    if not sym_it or re.search(r"\d$|ح$", sym_it):
                        continue
                    pc_v = to_num(it.get("pClosing"))
                    py_v = to_num(it.get("priceYesterday"))
                    pct_v = round((pc_v - py_v) / py_v * 100.0, 2) if (pd.notna(pc_v) and pd.notna(py_v) and py_v > 0) else np.nan
                    rows.append({
                        "نماد": sym_it,
                        "نام_جدید": norm(it.get("lVal30")),
                        "قیمت_پایانی_جدید": pc_v,
                        "درصد_پایانی_امروز_جدید": pct_v,
                        "ارزش_معاملات_جدید": to_num(it.get("qTotCap")),
                        "EPS_تابلو_جدید": to_num(it.get("eps")),
                        "کد_بازار_جدید": to_num(it.get("flow")),
                        "تعداد_سهام_تابلو_جدید": to_num(it.get("zTitad")),
                        "کد_گروه_بورس_جدید": to_num(it.get("cSecVal")),
                    })
                df_p = pd.DataFrame(rows).drop_duplicates("نماد")
                if len(df_p) > 300:
                    print(f"قیمت‌های روز و کد بازار از TSETMC دریافت شد ({len(df_p)} نماد).")
                    return df_p
        except Exception:
            pass
        try:
            r2 = s.get("http://old.tsetmc.com/tsev2/data/MarketWatchPlus.aspx?h=0&r=0", headers={"User-Agent": HEADERS["User-Agent"], "Accept-Encoding": "gzip, deflate"}, timeout=(15, 35))
            if r2.status_code == 200 and "@" in r2.text:
                parts = r2.text.split("@")
                if len(parts) >= 3 and ";" in parts[2]:
                    rows = []
                    for ln in parts[2].split(";"):
                        c = ln.split(",")
                        if len(c) < 18:
                            continue
                        sym_c = norm(c[2])
                        if not sym_c or re.search(r"\d$|ح$", sym_c):
                            continue
                        pc_v = to_num(c[6])
                        py_v = to_num(c[13]) if len(c) > 13 else np.nan
                        pct_v = round((pc_v - py_v) / py_v * 100.0, 2) if (pd.notna(pc_v) and pd.notna(py_v) and py_v > 0) else np.nan
                        rows.append({
                            "نماد": sym_c,
                            "نام_جدید": norm(c[3]),
                            "قیمت_پایانی_جدید": pc_v,
                            "درصد_پایانی_امروز_جدید": pct_v,
                            "ارزش_معاملات_جدید": to_num(c[10]),
                            "EPS_تابلو_جدید": to_num(c[14]),
                            "کد_بازار_جدید": to_num(c[17]),
                            "تعداد_سهام_تابلو_جدید": to_num(c[21]) if len(c) > 21 else np.nan,
                            "کد_گروه_بورس_جدید": to_num(c[18]) if len(c) > 18 else np.nan,
                        })
                    df_p = pd.DataFrame(rows).drop_duplicates("نماد")
                    if len(df_p) > 300:
                        print(f"قیمت‌ها از سرور پشتیبان TSETMC دریافت شد ({len(df_p)} نماد).")
                        return df_p
        except Exception:
            pass
    if allow_local_fallback:
        mw_files = sorted(glob.glob("MarketWatchPlus-*.csv"), key=os.path.getmtime, reverse=True)
        if mw_files:
            mw = pd.read_csv(mw_files[0], skiprows=2)
            mw.columns = [norm(c) for c in mw.columns]
            mw["نماد"] = mw["نماد"].apply(norm)
            mw = mw[~mw["نماد"].str.contains(r"\d$|ح$", regex=True)].copy()
            print(f"قیمت‌ها از فایل محلی ({mw_files[0]}) بارگذاری شد.")
            return pd.DataFrame({
                "نماد": mw["نماد"],
                "نام_جدید": mw["نام"].apply(norm) if "نام" in mw.columns else "",
                "قیمت_پایانی_جدید": mw["قیمت پایانی - مقدار"].apply(to_num),
                "درصد_پایانی_امروز_جدید": mw["قیمت پایانی - درصد"].apply(to_num) if "قیمت پایانی - درصد" in mw.columns else np.nan,
                "ارزش_معاملات_جدید": mw["ارزش"].apply(to_num),
                "EPS_تابلو_جدید": mw["EPS"].apply(to_num) if "EPS" in mw.columns else np.nan,
                "کد_بازار_جدید": np.nan,
                "تعداد_سهام_تابلو_جدید": np.nan,
            }).drop_duplicates("نماد")
    print("⚠️ هشدار: اتصال به TSETMC برقرار نشد؛ قیمت‌های موجود در فایل داده حفظ شدند.")
    return pd.DataFrame()

def extract_rows_from_bin(bin_path: str) -> list:
    if not os.path.exists(bin_path) or os.path.getsize(bin_path) < 100: return []
    content = open(bin_path, "rb").read()
    if content.startswith(b"CODAL_ROWS_JSON:"):
        try:
            data = json.loads(content[len(b"CODAL_ROWS_JSON:"):].decode("utf-8"))
            return data if isinstance(data, list) else []
        except Exception:
            return []
    def parse_bytes(raw):
        out, head = [], raw[:2000].lower()
        if b"<table" in head or b"<html" in head or b"<tr" in head:
            for enc in ["utf-8", "utf-8-sig", "cp1256", "utf-16"]:
                try:
                    soup = BeautifulSoup(raw.decode(enc), "html.parser")
                    for tr in soup.find_all("tr"):
                        cells = [c.get_text(" ", strip=True) for c in tr.find_all(["td", "th"])]
                        if any(cells): out.append(cells)
                    if out: return out
                except Exception: continue
        for sig, eng in [(b"PK\x03\x04", "openpyxl"), (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1", "xlrd")]:
            if raw.startswith(sig):
                try:
                    xls = pd.ExcelFile(io.BytesIO(raw), engine=eng)
                    for sh in xls.sheet_names: out.extend(pd.read_excel(xls, sheet_name=sh, header=None).values.tolist())
                    return out
                except Exception: pass
        return out
    all_rows = []
    if zipfile.is_zipfile(io.BytesIO(content)):
        with zipfile.ZipFile(io.BytesIO(content), "r") as zf:
            for m in zf.namelist(): all_rows.extend(parse_bytes(zf.read(m)))
    else: all_rows.extend(parse_bytes(content))
    return all_rows


def fetch_codal_html_interim_rows(letter_url: str, session_obj=None) -> list:
    """استخراج جدول‌های صورت سود و زیان، وضعیت مالی و جریان نقد از صفحه HTML کدال (var datasource).
    در گزارش‌های تلفیقی/میاندوره‌ای جدید کدال (V9) که لینک اکسل فقط فریم‌ست خالی برمی‌گرداند،
    ابتدا شیت‌های شرکت اصلی (1=سودوزیان، 0=ترازنامه، 9=جریان‌نقد) و در نبود آن شیت‌های تلفیقی (13، 14، 15) خوانده می‌شود.
    """
    if not letter_url:
        return []
    s = session_obj or session
    base = letter_url if str(letter_url).startswith("http") else urljoin("https://codal.ir", str(letter_url))
    html_headers = {
        "User-Agent": HEADERS["User-Agent"],
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": HEADERS["Accept-Language"],
        "Referer": "https://codal.ir/",
    }

    def _fetch_sheet_rows(sheet_id: int) -> list:
        sep = "&" if "?" in base else "?"
        url = f"{base}{sep}sheetId={sheet_id}"
        for attempt in range(2):
            try:
                r = s.get(url, headers=html_headers, timeout=(15, 30))
                if r.status_code != 200:
                    time.sleep(0.8)
                    continue
                idx = r.text.find("var datasource = ")
                if idx < 0:
                    if attempt == 0:
                        time.sleep(1.0)
                        continue
                    return []
                ds, _ = json.JSONDecoder().raw_decode(r.text[idx + len("var datasource = "):])
                out_rows = []
                for sh in ds.get("sheets", []):
                    for tb in sh.get("tables", []):
                        by_row = {}
                        for c in tb.get("cells", []):
                            by_row.setdefault(c.get("rowSequence"), []).append((c.get("columnSequence"), c.get("value")))
                        for rk in sorted(by_row.keys()):
                            vals = [str(v) if v is not None else "" for _, v in sorted(by_row[rk])]
                            if any(norm(x) for x in vals):
                                out_rows.append(vals)
                return out_rows
            except Exception:
                if attempt == 0:
                    time.sleep(0.8)
                    continue
                return []
        return []

    solo_is = _fetch_sheet_rows(1)
    if solo_is:
        return solo_is + _fetch_sheet_rows(0) + _fetch_sheet_rows(9)
    cons_is = _fetch_sheet_rows(13)
    if cons_is:
        return cons_is + _fetch_sheet_rows(14) + _fetch_sheet_rows(15)
    return []

def fetch_codal_html_monthly_rows(letter_url: str, session_obj=None) -> list:
    """استخراج جدول‌های گزارش فعالیت ماهانه از صفحه HTML کدال (var datasource) برای شرکت‌هایی
    مانند زراعت و دامپروری که فایل اکسل آن‌ها فریم‌ست خالی برمی‌گرداند."""
    if not letter_url:
        return []
    s = session_obj or session
    base = letter_url if str(letter_url).startswith("http") else urljoin("https://codal.ir", str(letter_url))
    html_headers = {
        "User-Agent": HEADERS["User-Agent"],
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": HEADERS["Accept-Language"],
        "Referer": "https://codal.ir/",
    }
    for attempt in range(2):
        try:
            r = s.get(base, headers=html_headers, timeout=(15, 30))
            if r.status_code != 200:
                time.sleep(0.8)
                continue
            idx = r.text.find("var datasource = ")
            if idx < 0:
                if attempt == 0:
                    time.sleep(1.0)
                    continue
                return []
            ds, _ = json.JSONDecoder().raw_decode(r.text[idx + len("var datasource = "):])
            out_rows = []
            for sh in ds.get("sheets", []):
                for tb in sh.get("tables", []):
                    by_row = {}
                    for c in tb.get("cells", []):
                        by_row.setdefault(c.get("rowSequence"), []).append((c.get("columnSequence"), c.get("value")))
                    for rk in sorted(by_row.keys()):
                        vals = [str(v) if v is not None else "" for _, v in sorted(by_row[rk])]
                        if any(norm(x) for x in vals):
                            out_rows.append(vals)
            return out_rows
        except Exception:
            if attempt == 0:
                time.sleep(0.8)
                continue
            return []
    return []

def parse_monthly_rows(rows: list) -> dict:
    res = {
        "فروش_آبان_1405": np.nan, "فروش_تجمعی_1405": np.nan, "فروش_تجمعی_پارسال": np.nan,
        "بهای_تمام_شده_پرتفوی": np.nan, "ارزش_بازار_پرتفوی": np.nan,
        "بهای_تمام_شده_غیربورسی": np.nan, "NAV_مستقیم": np.nan,
        "بهای_تمام_شده_صندوق_شفاف": np.nan, "ارزش_بازار_صندوق_شفاف": np.nan,
        "سپرده_بانکی_پرتفوی": np.nan, "جمع_بهای_تمام_شده_سرمایه_گذاری": np.nan,
        "سود_تغییر_ارزش_ماهانه": np.nan,
    }
    seen_sales_sub = False
    p_state = "init"  # init -> listed_main -> listed_base -> after_listed -> unlisted -> done
    sec_sum = {"main": [0.0, 0.0, False], "base": [0.0, 0.0, False]}
    sec_items = {"main": [0.0, 0.0, 0], "base": [0.0, 0.0, 0]}
    total_row = [0.0, 0.0, False]
    unlisted_cost = np.nan
    unlisted_items_cost = 0.0
    n_unlisted_items = 0

    # جدول خلاصه سرمایه‌گذاری‌ها و جدول صندوق‌ها/اوراق دارای ارزش بازار
    in_sum = False
    sum_unlisted = np.nan
    sum_deposits = 0.0
    sum_provision = 0.0
    sum_total_cost = np.nan
    sub_sec = None  # "funds" | "derivs" | None
    p_fund_cost, p_fund_mv, n_fi = 0.0, 0.0, 0
    p_deriv_cost, p_deriv_mv, n_di = 0.0, 0.0, 0

    for row in rows:
        ne = [norm(x) for x in row if norm(x)]
        if not ne:
            continue
        first_cell = ne[0]
        lbl = re.sub(r"\s+", "", " ".join(ne[:3]))
        full_lbl = re.sub(r"\s+", "", " ".join(ne))
        all_nums = [to_num(x) for x in row if pd.notna(to_num(x)) and not _is_jalali_date_num(to_num(x))]

        if any(k in first_cell for k in ["جمع فروش داخلی", "جمع فروش صادراتی", "جمع درآمد ارائه خدمات", "جمع برگشت از فروش"]) or any(k in full_lbl for k in ["شرحخدماتیافروش", "درآمدشناساییشده", "درآمدمحققشده"]):
            seen_sales_sub = True

        # ردیف جمع کل فروش در جداول ماهانه کدال (بدون ستون تعداد)
        if pd.isna(res["فروش_آبان_1405"]) and (
            (seen_sales_sub and first_cell == "جمع")
            or (
                any(k in first_cell for k in ["جمع فروش", "جمع درآمد", "فروش کل", "مجموع فروش"])
                and not any(ex in first_cell for ex in ["داخلی", "صادراتی", "خدمات", "برگشت", "تخفیفات"])
            )
        ):
            if len(all_nums) >= 4 and all_nums[-2] > 0:
                # ساختار استاندارد: [تجمعی_قبل، تعدیل، تجمعی_اصلاح_شده، ماه_جاری، تجمعی_فعلی، تجمعی_پارسال]
                if len(all_nums) >= 6 and abs((all_nums[-4] + all_nums[-3]) - all_nums[-2]) <= max(100.0, abs(all_nums[-2]) * 0.02):
                    res["فروش_آبان_1405"], res["فروش_تجمعی_1405"], res["فروش_تجمعی_پارسال"] = all_nums[-3], all_nums[-2], all_nums[-1]
                    seen_sales_sub = False
                elif abs((all_nums[-3] + all_nums[-2]) - all_nums[-1]) <= max(100.0, abs(all_nums[-1]) * 0.02):
                    res["فروش_آبان_1405"], res["فروش_تجمعی_1405"] = all_nums[-2], all_nums[-1]
                    seen_sales_sub = False
                elif all(abs(x) > 0 for x in all_nums[-3:]):
                    res["فروش_آبان_1405"], res["فروش_تجمعی_1405"], res["فروش_تجمعی_پارسال"] = all_nums[-3], all_nums[-2], all_nums[-1]
                    seen_sales_sub = False
            elif seen_sales_sub and len(all_nums) == 2 and all_nums[1] > 0 and abs(all_nums[0] - all_nums[1]) <= max(100.0, abs(all_nums[1]) * 0.02):
                res["فروش_آبان_1405"], res["فروش_تجمعی_1405"] = all_nums[0], all_nums[1]
                seen_sales_sub = False

        # پرتفوی سرمایه‌گذاری‌ها: تفکیک دقیق بخش بورس/فرابورس، بازار پایه و غیربورسی (با جمع ردیف‌های جزئی در صورت صفر بودن ردیف جمع)
        if p_state == "init" and len(all_nums) == 0 and "سهامپذیرفتهشدهدربورسوفرابورس" in lbl and not lbl.startswith("جمع"):
            p_state = "listed_main"
        elif p_state == "listed_main" and "جمعسهامپذیرفتهشدهدربورسوفرابورس" in lbl:
            if len(all_nums) >= 3 and abs((all_nums[-2] - all_nums[-3]) - all_nums[-1]) <= max(100.0, abs(all_nums[-2]) * 0.02):
                if all_nums[-2] > 0 or all_nums[-3] > 0:
                    sec_sum["main"] = [all_nums[-3], all_nums[-2], True]
        elif p_state in {"init", "listed_main"} and len(all_nums) == 0 and "سهامدرجشدهدربازارهایپایه" in lbl and not lbl.startswith("جمع"):
            p_state = "listed_base"
        elif p_state == "listed_base" and "جمعسهامدرجشدهدربازارهایپایه" in lbl:
            if len(all_nums) >= 3 and abs((all_nums[-2] - all_nums[-3]) - all_nums[-1]) <= max(100.0, abs(all_nums[-2]) * 0.02):
                if all_nums[-2] > 0 or all_nums[-3] > 0:
                    sec_sum["base"] = [all_nums[-3], all_nums[-2], True]
        elif p_state in {"listed_main", "listed_base"} and first_cell == "جمع":
            if len(all_nums) >= 3 and abs((all_nums[-2] - all_nums[-3]) - all_nums[-1]) <= max(100.0, abs(all_nums[-2]) * 0.02):
                if all_nums[-2] > 0 or all_nums[-3] > 0:
                    total_row = [all_nums[-3], all_nums[-2], True]
            p_state = "after_listed"
        elif p_state in {"listed_main", "listed_base"}:
            if any(k in full_lbl for k in ["توضیحات", "تشریحآخرینوضعیت", "صورتخرید", "صورتفروش"]):
                p_state = "after_listed"
            elif len(all_nums) >= 6 and not first_cell.startswith("جمع") and "نام شرکت" not in first_cell and "تعداد سهام" not in first_cell:
                surplus = all_nums[-1]
                key = "main" if p_state == "listed_main" else "base"
                for ci, mi in [(-4, -3), (-5, -4), (-3, -2)]:
                    if len(all_nums) >= abs(ci):
                        c_val, m_val = all_nums[ci], all_nums[mi]
                        if c_val >= 0 and m_val >= 0 and abs((m_val - c_val) - surplus) <= max(5.0, abs(m_val) * 0.005):
                            sec_items[key][0] += c_val
                            sec_items[key][1] += m_val
                            sec_items[key][2] += 1
                            break
        elif p_state == "after_listed":
            if any(k in full_lbl for k in ["تشریحآخرینوضعیت", "سهامشرکتهایخارجازبورس", "شرکتهایغیربورسی"]):
                p_state = "unlisted"
        elif p_state == "unlisted":
            if first_cell == "جمع":
                if len(all_nums) >= 3 and abs((all_nums[-3] + all_nums[-2]) - all_nums[-1]) <= max(100.0, abs(all_nums[-1]) * 0.02):
                    if all_nums[-1] > 0:
                        unlisted_cost = all_nums[-1]
                elif len(all_nums) >= 1 and all_nums[-1] > 0:
                    unlisted_cost = all_nums[-1]
                p_state = "done"
            elif any(k in full_lbl for k in ["صورتخرید", "صورتفروش", "درآمدحاصلازسودسهام", "کل مبلغ بهای تمام شده قابل معامله".replace(" ", "")]):
                p_state = "done"
            elif len(all_nums) >= 6 and not first_cell.startswith("جمع") and "نام شرکت" not in first_cell and "تعداد سهام" not in first_cell:
                for si, chi, ei in [(3, 5, 7), (3, 5, 6), (-5, -3, -2), (-4, -3, -2), (-4, -3, -1)]:
                    if len(all_nums) > max(abs(si), abs(chi), abs(ei)):
                        s_v, ch_v, e_v = all_nums[si], all_nums[chi], all_nums[ei]
                        if e_v >= 0 and abs((s_v + ch_v) - e_v) <= max(5.0, abs(e_v) * 0.005):
                            unlisted_items_cost += e_v
                            n_unlisted_items += 1
                            break

        # سود (زیان) تغییر ارزش سرمایه‌گذاری‌ها تجمعی در گزارش ماهانه (برای تطبیق دقیق شرکت‌های با روش ارزش منصفانه)
        if "سود (زیان) تغییر ارزش سرمایه گذاری" in first_cell and len(all_nums) >= 5:
            res["سود_تغییر_ارزش_ماهانه"] = all_nums[-2]

        # جدول خلاصه کل سرمایه‌گذاری‌ها (شامل سهام بورسی، صندوق‌ها، اوراق، سهام غیربورسی، سپرده، املاک و سایر)
        if "سهام شرکت های قابل معامله در بازار سرمایه" in first_cell and len(all_nums) >= 1:
            in_sum = True
        elif in_sum:
            if "سهام سایر شرکت" in first_cell and all_nums:
                sum_unlisted = all_nums[0]
            elif "سپرده های سرمایه" in first_cell and all_nums:
                sum_deposits = max(all_nums[0], 0.0)
            elif "ذخیره کاهش ارزش" in first_cell and all_nums:
                sum_provision = all_nums[0]
            elif first_cell == "جمع" and all_nums:
                sum_total_cost = all_nums[0]
                in_sum = False

        # جدول جزئیات صندوق‌های سرمایه‌گذاری و اوراق مشتقه/گواهی سپرده (فقط اقلام دارای ارزش بازار معتبر)
        if "سرمایه گذاری در واحدهای صندوق های سرمایه گذاری" in first_cell:
            sub_sec = "funds"
        elif "جمع واحدهای صندوق های سرمایه گذاری" in first_cell:
            if n_fi == 0 and len(all_nums) >= 4:
                ec, em, es = all_nums[-3], all_nums[-2], all_nums[-1]
                if ec > 0 and em > 0 and abs((em - ec) - es) <= max(50.0, abs(em) * 0.02):
                    p_fund_cost, p_fund_mv = ec, em
            sub_sec = None
        elif "سرمایه گذاری در اوراق مشتقه" in first_cell:
            sub_sec = "derivs"
        elif "جمع اوراق مشتقه" in first_cell:
            if n_di == 0 and len(all_nums) >= 4:
                ec, em, es = all_nums[-3], all_nums[-2], all_nums[-1]
                if ec > 0 and em > 0 and abs((em - ec) - es) <= max(50.0, abs(em) * 0.02):
                    p_deriv_cost, p_deriv_mv = ec, em
            sub_sec = None
        elif sub_sec in {"funds", "derivs"} and len(all_nums) >= 7 and not first_cell.startswith("جمع") and "تعداد" not in first_cell:
            ec, em, es = all_nums[-3], all_nums[-2], all_nums[-1]
            if ec >= 0 and em >= 0 and abs((em - ec) - es) <= max(20.0, max(ec, em) * 0.01):
                if sub_sec == "funds":
                    n_fi += 1
                    if em > 0:
                        p_fund_cost += ec
                        p_fund_mv += em
                else:
                    n_di += 1
                    if em > 0:
                        p_deriv_cost += ec
                        p_deriv_mv += em

        if any(k in lbl for k in ["خالصارزشدارایی", "خالصارزشدارائی", "ارزشخالصدارایی"]):
            big = [n for n in all_nums if abs(n) > 500]
            if big:
                res["NAV_مستقیم"] = big[-1]

    final_cost, final_mv, used_any = 0.0, 0.0, False
    for key in ("main", "base"):
        sc, sm, has_s = sec_sum[key]
        ic, im, ni = sec_items[key]
        if has_s and (ni == 0 or abs(sm - im) <= max(500.0, max(sm, im) * 0.03)):
            final_cost += sc
            final_mv += sm
            used_any = True
        elif ni > 0 and (im > 0 or ic > 0):
            if has_s and sm > im * 1.03:
                final_cost += sc
                final_mv += sm
            else:
                final_cost += ic
                final_mv += im
            used_any = True
        elif has_s:
            final_cost += sc
            final_mv += sm
            used_any = True

    if not used_any and total_row[2]:
        final_cost, final_mv, used_any = total_row[0], total_row[1], True

    if used_any and (final_mv > 0 or final_cost > 0):
        res["بهای_تمام_شده_پرتفوی"], res["ارزش_بازار_پرتفوی"] = final_cost, final_mv
    if pd.isna(unlisted_cost) and n_unlisted_items > 0:
        unlisted_cost = unlisted_items_cost
    if pd.isna(unlisted_cost) and pd.notna(sum_unlisted) and sum_unlisted > 0:
        unlisted_cost = sum_unlisted
    if pd.notna(unlisted_cost) and unlisted_cost > 0:
        res["بهای_تمام_شده_غیربورسی"] = unlisted_cost
    if (p_fund_mv + p_deriv_mv) > 0:
        res["بهای_تمام_شده_صندوق_شفاف"] = p_fund_cost + p_deriv_cost
        res["ارزش_بازار_صندوق_شفاف"] = p_fund_mv + p_deriv_mv
    if sum_deposits > 0:
        res["سپرده_بانکی_پرتفوی"] = sum_deposits
    if pd.notna(sum_total_cost) and sum_total_cost > 0:
        res["جمع_بهای_تمام_شده_سرمایه_گذاری"] = sum_total_cost - min(sum_provision, 0.0)
    return res

def parse_interim_rows(rows: list) -> dict:
    res = {
        "درآمد_عملیاتی_دوره": np.nan, "درآمد_عملیاتی_پارسال": np.nan, "درآمد_عملیاتی_سال_قبل": np.nan,
        "سود_عملیاتی_دوره": np.nan, "سود_عملیاتی_پارسال": np.nan,
        "سود_خالص_دوره": np.nan, "سود_خالص_پارسال": np.nan,
        "سود_غیرتکرارشونده": np.nan, "سرمایه_میلیون_ریال": np.nan, "EPS_دوره_گزارش": np.nan,
        "حقوق_مالکانه": np.nan, "سود_انباشته": np.nan, "درصد_تقسیم_سود_واقعی": np.nan,
        "جریان_نقد_عملیاتی": np.nan, "دارایی_جاری": np.nan, "بدهی_جاری": np.nan,
        "جمع_بدهی": np.nan, "هزینه_مالی": np.nan,
        "جمع_دارایی": np.nan, "سود_تغییر_ارزش_دوره": np.nan, "حقوق_مالکانه_شرکت_اصلی": np.nan,
    }
    seen_nci_sec = False
    has_nci_is = False
    eps_basic = np.nan
    eps_net = np.nan
    sec_tot_assets = np.nan
    for row_i, row in enumerate(rows):
        ne = [norm(x) for x in row if norm(x)]
        if not ne: continue
        first_lbl = re.sub(r"\s+", "", ne[0])
        lbl = re.sub(r"\s+", "", " ".join(ne[:2]))
        all_nums = [n for n in (to_num(x) for x in row) if pd.notna(n) and abs(n) < 1e11]
        valid = [n for n in all_nums if n != 0]
        if "فاقدحقکنترل" in first_lbl:
            seen_nci_sec = True
        if row_i < 80 and ("فاقدحقکنترل" in first_lbl or "سهممنافعفاقد" in lbl) and any(abs(x) > 0 for x in all_nums[:2]):
            has_nci_is = True
        if pd.isna(res["سود_تغییر_ارزش_دوره"]) and "تغییرارزشسرمایهگذاری" in first_lbl and row_i < 160:
            all_v = [n for n in (to_num(x) for x in row) if pd.notna(n) and abs(n) < 1e11]
            if all_v:
                res["سود_تغییر_ارزش_دوره"] = all_v[0]
        if pd.isna(res["درآمد_عملیاتی_دوره"]) and (
            (any(k in lbl for k in ["درآمدهایعملیاتی", "فروشخالص", "درآمدعملیاتی"]) and "بهایتمامشده" not in lbl)
            or first_lbl in {"درآمدهایبیمهای", "جمعدرآمدهایبیمهای"}
        ) and len(all_nums) >= 2 and all_nums[0] > 0:
            res["درآمد_عملیاتی_دوره"], res["درآمد_عملیاتی_پارسال"] = all_nums[0], all_nums[1]
            if len(all_nums) >= 3 and all_nums[1] > 0 and all_nums[2] >= all_nums[1] * 0.95:
                res["درآمد_عملیاتی_سال_قبل"] = all_nums[2]
        if pd.isna(res["سود_عملیاتی_دوره"]) and any(k in lbl for k in ["سود(زیان)عملیاتی", "سودعملیاتی", "سود(زیان)فعالیتهایعملیاتی", "سودناشیازعملیات", "سود(زیان)عملیاتدرحالتداوم"]) and len(all_nums) >= 2 and any(x != 0 for x in all_nums[:2]):
            res["سود_عملیاتی_دوره"], res["سود_عملیاتی_پارسال"] = all_nums[0], all_nums[1]
        if pd.isna(res["سود_خالص_دوره"]) and any(k in lbl for k in ["سود(زیان)خالص", "سودخالص"]) and "سهم" not in lbl and len(all_nums) >= 2 and any(x != 0 for x in all_nums[:2]):
            res["سود_خالص_دوره"], res["سود_خالص_پارسال"] = all_nums[0], all_nums[1]
        if pd.isna(res["هزینه_مالی"]) and first_lbl in {"هزینههایمالی", "هزینهمالی", "جمعهزینههایمالی"} and valid:
            res["هزینه_مالی"] = abs(valid[0])
        if first_lbl in {"جمعداراییها", "مجموعداراییها"} and valid and valid[0] > 0:
            sec_tot_assets = valid[0]
            if pd.isna(res["جمع_دارایی"]):
                res["جمع_دارایی"] = valid[0]
        if pd.isna(res["دارایی_جاری"]) and first_lbl in {"جمعداراییهایجاری", "مجموعداراییهایجاری"} and valid and valid[0] > 0:
            res["دارایی_جاری"] = valid[0]
        if pd.isna(res["بدهی_جاری"]) and first_lbl in {"جمعبدهیهایجاری", "مجموعبدهیهایجاری"} and valid and valid[0] > 0:
            res["بدهی_جاری"] = valid[0]
        if pd.isna(res["جمع_بدهی"]) and first_lbl in {"جمعبدهیها", "مجموعبدهیها"} and valid and valid[0] > 0:
            res["جمع_بدهی"] = valid[0]
        if pd.isna(res["جریان_نقد_عملیاتی"]) and any(k in first_lbl for k in ["جریانخالصورود(خروج)نقدحاصلازفعالیتهایعملیاتی", "خالصوجوهنقدحاصلازفعالیتهایعملیاتی", "جریانخالصنقدحاصلازفعالیتهایعملیاتی"]) and valid:
            res["جریان_نقد_عملیاتی"] = valid[0]
        if pd.isna(res["سود_غیرتکرارشونده"]) and "تعدیلذخیرهکاهش" in lbl and valid:
            res["سود_غیرتکرارشونده"] = valid[0]
        if pd.isna(eps_net) and any(k in lbl for k in ["سود(زیان)خالصهرسهم", "سودخالصهرسهم"]) and all_nums and all_nums[0] != 0:
            eps_net = all_nums[0]
        elif pd.isna(eps_basic) and any(k in lbl for k in ["سود(زیان)پایههرسهم", "سودپایههرسهم", "سودهرسهم"]) and all_nums and all_nums[0] != 0:
            eps_basic = all_nums[0]
        if pd.isna(res["سرمایه_میلیون_ریال"]) and (
            first_lbl in {"سرمایه", "سرمایه-میلیونریال", "سرمایه(میلیونریال)", "سرمایهثبتشده"}
            or (
                first_lbl.startswith("سرمایه")
                and not any(bad in first_lbl for bad in ["گذاری", "گذاري", "کفایت", "افزایش", "کاهش", "اجاره", "فروش", "درگردش", "صرف", "سهام", "اندوخته", "پیشنهادی", "ناشیاز"])
            )
        ) and valid and valid[0] >= 1000:
            res["سرمایه_میلیون_ریال"] = valid[0]
        if any(k in first_lbl for k in ["جمعحقوقمالکانه", "جمعحقوقصاحبانسهام", "مجموعحقوقمالکانه"]) and "بدهی" not in first_lbl and valid and abs(valid[0]) > 1000:
            is_parent_now = 0.0 if seen_nci_sec else 1.0
            if pd.isna(res["حقوق_مالکانه"]) or (res["حقوق_مالکانه_شرکت_اصلی"] == 0.0 and is_parent_now == 1.0):
                res["حقوق_مالکانه"] = valid[0]
                res["حقوق_مالکانه_شرکت_اصلی"] = is_parent_now
                if pd.notna(sec_tot_assets):
                    res["جمع_دارایی"] = sec_tot_assets
            seen_nci_sec = False
            sec_tot_assets = np.nan
        if pd.isna(res["سود_انباشته"]) and any(k in lbl for k in ["سود(زیان)انباشته", "سودانباشته", "زیانانباشته"]) and valid:
            res["سود_انباشته"] = valid[0]
        if pd.isna(res["درصد_تقسیم_سود_واقعی"]) and any("سود سهام مصوب مجمع" in c for c in ne):
            idx_net = next((ci for ci, cell in enumerate(row) if "سود" in norm(cell) and "خالص" in norm(cell) and "گذشته" in norm(cell)), None)
            idx_div = next((ci for ci, cell in enumerate(row) if "سود سهام مصوب مجمع" in norm(cell)), None)
            idx_prop = next((ci for ci, cell in enumerate(row) if "پیشنهاد" in norm(cell) and ("درصد" in norm(cell) or "سال مالی جاری" in norm(cell))), None)
            if row_i + 1 < len(rows):
                nxt = rows[row_i + 1]
                prev_net = to_num(nxt[idx_net]) if (idx_net is not None and idx_net < len(nxt)) else np.nan
                prev_div = abs(to_num(nxt[idx_div])) if (idx_div is not None and idx_div < len(nxt) and pd.notna(to_num(nxt[idx_div]))) else np.nan
                prop_pct = to_num(nxt[idx_prop]) if (idx_prop is not None and idx_prop < len(nxt)) else np.nan
                if pd.notna(prev_net) and prev_net > 0 and pd.notna(prev_div) and 0 <= prev_div <= prev_net * 1.5:
                    res["درصد_تقسیم_سود_واقعی"] = round(min((prev_div / prev_net) * 100.0, 100.0), 1)
                elif pd.notna(prop_pct) and 0 < prop_pct <= 100:
                    res["درصد_تقسیم_سود_واقعی"] = round(float(prop_pct), 1)
    # در صورت‌های مالی تلفیقی با منافع فاقد حق کنترل، EPS پایه (سهم شرکت اصلی) ارجح است؛
    # در صورت‌های مالی شرکت اصلی (بدون NCI)، «سود خالص هر سهم» بر مبنای سرمایه پایان دوره دقیق‌تر است و خطای ردیف صفر را حذف می‌کند.
    if has_nci_is:
        res["EPS_دوره_گزارش"] = eps_basic if pd.notna(eps_basic) else eps_net
    else:
        res["EPS_دوره_گزارش"] = eps_net if pd.notna(eps_net) else eps_basic
    return res

def compute_nav_per_share(row) -> float:
    cap = row.get("سرمایه_واقعی_میلیون_ریال", np.nan)
    if pd.isna(cap) or cap <= 0:
        return np.nan
    nd = row.get("NAV_مستقیم", np.nan)
    if pd.notna(nd) and nd > 0:
        return (nd / cap) * 1000.0 if nd > cap * 0.2 else (nd if nd > 500 else np.nan)
    eq = row.get("حقوق_مالکانه", np.nan)
    mv = row.get("ارزش_بازار_پرتفوی", np.nan)
    cost = row.get("بهای_تمام_شده_پرتفوی", np.nan)
    pf_mv = row.get("ارزش_بازار_صندوق_شفاف", np.nan)
    pf_cost = row.get("بهای_تمام_شده_صندوق_شفاف", np.nan)
    mkt_mv = (0.0 if pd.isna(mv) else float(mv)) + (0.0 if pd.isna(pf_mv) else float(pf_mv))
    mkt_cost = (0.0 if pd.isna(cost) else float(cost)) + (0.0 if pd.isna(pf_cost) else float(pf_cost))
    delta_fv = row.get("_delta_fv", 0.0)
    if pd.isna(delta_fv):
        delta_fv = 0.0
    if pd.notna(eq) and eq > 0 and mkt_mv > 0:
        surplus = (mkt_mv - mkt_cost) + float(delta_fv)
        return ((eq + surplus) / cap) * 1000.0 if (eq + surplus) > 0 else np.nan
    return np.nan

def detect_months(title: str) -> float:
    t = norm(title)
    for m, pat in [(3.0, "3 ماهه"), (3.0, "۳ ماهه"), (6.0, "6 ماهه"), (6.0, "۶ ماهه"), (9.0, "9 ماهه"), (9.0, "۹ ماهه"), (12.0, "سال مالی")]:
        if pat in t: return m
    return np.nan

def fetch_all_recent_codal(from_date: str, to_date: str, seen_tracing: set | None = None, stop_on_seen: bool = False) -> list:
    try:
        session.get("https://codal.ir/", timeout=(15, 25))
        time.sleep(1.5)
    except Exception: pass
    items = []
    seen_set = seen_tracing or set()
    consecutive_seen = 0
    for page in range(1, 31):
        params = {"Audited": "true", "AuditorRef": "-1", "Category": "-1", "Childs": "false", "CompanyState": "-1", "CompanyType": "-1", "Consolidatable": "true", "FromDate": from_date, "ToDate": to_date, "IsNotAudited": "false", "Length": "-1", "LetterType": "-1", "Mains": "true", "NotAudited": "true", "NotConsolidatable": "true", "PageNumber": str(page), "Publisher": "false", "TracingNo": "-1", "search": "true"}
        for attempt in range(1, 4):
            try:
                resp = session.get("https://search.codal.ir/api/search/v2/q", params=params, timeout=(20, 35))
                if resp.status_code == 429:
                    if attempt < 3:
                        wait_s = 15 * attempt
                        print(f"محدودیت موقت کدال (429) — مکث {wait_s} ثانیه‌ای...")
                        time.sleep(wait_s)
                        continue
                    print("سرور کدال محدودیت نرخ دارد؛ اسکریپت با داده‌های موجود ادامه می‌دهد.")
                    return items
                resp.raise_for_status()
                data = resp.json()
                letters = data.get("Letters", [])
                if not letters: return items
                new_on_page = 0
                reached_prev_run = False
                for lt in letters:
                    tno = str(lt.get("TracingNo") or "")
                    if stop_on_seen and tno and tno in seen_set:
                        consecutive_seen += 1
                        if consecutive_seen >= 5:
                            reached_prev_run = True
                            break
                        continue
                    consecutive_seen = 0
                    items.append(lt)
                    new_on_page += 1
                print(f"کدال صفحه {page}/{data.get('Page', 1)} دریافت شد ({new_on_page} اطلاعیه جدید از {len(letters)}).")
                if reached_prev_run:
                    print("به نقطه اجرای قبلی کدال رسیدیم؛ بررسی صفحات قدیمی‌تر متوقف شد.")
                    return items
                if page >= data.get("Page", 1): return items
                break
            except Exception as e:
                print(f"خطای ارتباط با کدال ({type(e).__name__})؛ ادامه با داده‌های موجود...")
                return items
        time.sleep(random.uniform(2.0, 3.0))
    return items

def backfill_cache_metrics(df_all: pd.DataFrame, force_reparse: bool = False) -> pd.DataFrame:
    if force_reparse:
        need = df_all
    else:
        inds_s = df_all.apply(classify_industry, axis=1)
        is_inv_s = inds_s.eq("سرمایه‌گذاری")
        is_fin_s = inds_s.isin(["بانکی", "بیمه و لیزینگ"])
        need = df_all[
            df_all["درآمد_عملیاتی_دوره"].isna()
            | df_all["سود_عملیاتی_دوره"].isna()
            | df_all["سود_انباشته"].isna()
            | df_all["حقوق_مالکانه"].isna()
            | df_all["درصد_تقسیم_سود_واقعی"].isna()
            | ((~is_inv_s) & (~is_fin_s) & df_all["فروش_تجمعی_1405"].isna())
            | (
                is_inv_s
                & (
                    df_all["ارزش_بازار_پرتفوی"].isna()
                    | df_all["جمع_بهای_تمام_شده_سرمایه_گذاری"].isna()
                    | df_all["جمع_دارایی"].isna()
                    | df_all["حقوق_مالکانه_شرکت_اصلی"].isna()
                )
            )
        ]
    if len(need) > 0:
        print(f"استخراج آفلاین داده‌های کدال برای {len(need)} نماد از {CACHE_DIR}...")
        m_keys = [
            "فروش_آبان_1405", "فروش_تجمعی_1405", "فروش_تجمعی_پارسال",
            "بهای_تمام_شده_پرتفوی", "ارزش_بازار_پرتفوی", "بهای_تمام_شده_غیربورسی", "NAV_مستقیم",
            "بهای_تمام_شده_صندوق_شفاف", "ارزش_بازار_صندوق_شفاف",
            "سپرده_بانکی_پرتفوی", "جمع_بهای_تمام_شده_سرمایه_گذاری", "سود_تغییر_ارزش_ماهانه",
        ]
        m_reset = {
            "بهای_تمام_شده_پرتفوی", "ارزش_بازار_پرتفوی", "بهای_تمام_شده_غیربورسی",
            "بهای_تمام_شده_صندوق_شفاف", "ارزش_بازار_صندوق_شفاف",
            "سپرده_بانکی_پرتفوی", "جمع_بهای_تمام_شده_سرمایه_گذاری", "سود_تغییر_ارزش_ماهانه",
        }
        i_keys = [
            "درآمد_عملیاتی_دوره", "درآمد_عملیاتی_پارسال", "درآمد_عملیاتی_سال_قبل",
            "سود_عملیاتی_دوره", "سود_عملیاتی_پارسال", "سود_خالص_دوره", "سود_خالص_پارسال",
            "سود_غیرتکرارشونده", "سرمایه_میلیون_ریال", "EPS_دوره_گزارش", "حقوق_مالکانه",
            "سود_انباشته", "درصد_تقسیم_سود_واقعی", "جریان_نقد_عملیاتی", "دارایی_جاری",
            "بدهی_جاری", "جمع_بدهی", "هزینه_مالی", "جمع_دارایی", "سود_تغییر_ارزش_دوره", "حقوق_مالکانه_شرکت_اصلی",
        ]
        def _parse_pair(item):
            idx_i, sym_i = item
            safe_sym = re.sub(r"[^\w\-]", "_", norm(sym_i))
            mp = parse_monthly_rows(extract_rows_from_bin(os.path.join(CACHE_DIR, f"{safe_sym}_m.bin")))
            ip = parse_interim_rows(extract_rows_from_bin(os.path.join(CACHE_DIR, f"{safe_sym}_i.bin")))
            return idx_i, mp, ip
        with ThreadPoolExecutor(max_workers=8) as ex:
            results = list(ex.map(_parse_pair, [(idx, r["نماد"]) for idx, r in need.iterrows()]))
        for idx, m_p, i_p in results:
            for k in m_keys:
                if pd.notna(m_p[k]):
                    df_all.at[idx, k] = m_p[k]
                elif force_reparse and k in m_reset:
                    df_all.at[idx, k] = np.nan
            for k in i_keys:
                if pd.notna(i_p[k]):
                    df_all.at[idx, k] = i_p[k]
                elif force_reparse and k in {"سود_غیرتکرارشونده", "سود_تغییر_ارزش_دوره"}:
                    df_all.at[idx, k] = np.nan
    return df_all

def _fetch_one_codal_missing(sym: str, need_i: bool, need_m: bool, is_inv: bool, direct_i=None, direct_m=None, session_obj=None) -> dict:
    out = {"sym": sym, "updates": {}}
    if session_obj is not None:
        s_loc = session_obj
    else:
        s_loc = requests.Session()
        s_loc.trust_env = False
        s_loc.headers.update(HEADERS)
        try:
            s_loc.get("https://codal.ir/", timeout=(10, 15))
        except Exception:
            pass
    safe_sym = re.sub(r"[^\w\-]", "_", norm(sym))

    def _download_and_parse(excel_url: str, title: str, is_monthly: bool, letter_url: str = "") -> bool:
        try:
            bin_path = os.path.join(CACHE_DIR, f"{safe_sym}_{'m' if is_monthly else 'i'}.bin")
            rows = []
            if excel_url:
                full_url = excel_url if excel_url.startswith("http") else urljoin("https://codal.ir", excel_url)
                resp = s_loc.get(full_url, timeout=(20, 45))
                if resp.status_code == 200 and len(resp.content) > 5000:
                    with open(bin_path, "wb") as f:
                        f.write(resp.content)
                    rows = extract_rows_from_bin(bin_path)
            if not rows and letter_url:
                rows = fetch_codal_html_monthly_rows(letter_url, session_obj=s_loc) if is_monthly else fetch_codal_html_interim_rows(letter_url, session_obj=s_loc)
                if rows:
                    with open(bin_path, "wb") as f:
                        f.write(b"CODAL_ROWS_JSON:" + json.dumps(rows, ensure_ascii=False).encode("utf-8"))
            if not rows:
                return False
            parsed = parse_monthly_rows(rows) if is_monthly else parse_interim_rows(rows)
            # اگر فایل اکسل صورت مالی فاقد شیت سود و زیان بود (مثل فجام)، از نسخه HTML تکمیل شود
            if (not is_monthly) and pd.isna(parsed.get("درآمد_عملیاتی_دوره")) and letter_url:
                html_rows = fetch_codal_html_interim_rows(letter_url, session_obj=s_loc)
                if html_rows:
                    parsed_h = parse_interim_rows(html_rows)
                    if pd.notna(parsed_h.get("درآمد_عملیاتی_دوره")):
                        rows = html_rows + rows
                        with open(bin_path, "wb") as f:
                            f.write(b"CODAL_ROWS_JSON:" + json.dumps(rows, ensure_ascii=False).encode("utf-8"))
                        for k, v in parsed_h.items():
                            if pd.isna(parsed.get(k)) and pd.notna(v):
                                parsed[k] = v
            is_valid = (
                (pd.notna(parsed.get("ارزش_بازار_پرتفوی")) or pd.notna(parsed.get("فروش_آبان_1405")) or pd.notna(parsed.get("بهای_تمام_شده_غیربورسی")))
                if is_monthly
                else (pd.notna(parsed.get("حقوق_مالکانه")) if is_inv else (pd.notna(parsed.get("سود_خالص_دوره")) or pd.notna(parsed.get("حقوق_مالکانه"))))
            )
            if is_valid:
                out["updates"]["عنوان_ماهانه" if is_monthly else "عنوان_صورت_مالی"] = norm(title)
                if not is_monthly and pd.notna(detect_months(title)):
                    out["updates"]["طول_دوره_ماه"] = detect_months(title)
                for k, v in parsed.items():
                    if pd.notna(v):
                        out["updates"][k] = v
                return True
        except Exception:
            return False
        return False

    def _query_and_download(letter_type: int, is_monthly: bool):
        try:
            q_cands = [CODAL_SYMBOL_ALIASES.get(sym, sym)]
            if "آ" in q_cands[0]:
                q_cands.append(q_cands[0].replace("آ", "ا"))
            letters = []
            for q_sym in q_cands:
                r = None
                for attempt in range(3):
                    time.sleep(random.uniform(0.6, 1.1))
                    r = s_loc.get(
                        "https://search.codal.ir/api/search/v2/q",
                        params={"Symbol": q_sym, "LetterType": letter_type, "Mains": "true", "PageNumber": 1, "Audited": "true", "NotAudited": "true"},
                        timeout=(12, 25),
                    )
                    if r.status_code == 429:
                        time.sleep(10 * (attempt + 1))
                        continue
                    break
                if r is not None and r.status_code == 200:
                    letters = r.json().get("Letters", [])
                    if letters:
                        break
            if not letters:
                return
            cands = [it for it in letters if (it.get("HasExcel") and it.get("ExcelUrl")) or (it.get("HasHtml") and it.get("Url"))]
            cands.sort(key=lambda it: _report_priority(it.get("Title", ""), is_monthly), reverse=True)
            for it in cands[:(5 if not is_monthly else 3)]:
                if _download_and_parse(it.get("ExcelUrl") or "", it.get("Title", ""), is_monthly, letter_url=it.get("Url") or ""):
                    return
        except Exception:
            return

    if need_i:
        ok = False
        if direct_i:
            ok = _download_and_parse(direct_i[0], direct_i[1], is_monthly=False)
        if not ok:
            _query_and_download(6, is_monthly=False)
    if need_m:
        ok = False
        if direct_m:
            ok = _download_and_parse(direct_m[0], direct_m[1], is_monthly=True)
        if not ok:
            _query_and_download(58, is_monthly=True)
    return out

def _load_local_codal_links() -> tuple[dict, dict]:
    links_m, links_i = {}, {}
    for fn in sorted(glob.glob("Codal_Market_*a.csv")):
        try:
            df_l = pd.read_csv(fn, encoding="utf-8-sig")
            for _, r in df_l.iterrows():
                s, u, t = norm(r.get("نماد", "")), str(r.get("لینک_اکسل", "")), str(r.get("عنوان_گزارش", ""))
                if s and u.startswith("http") and s not in links_m:
                    links_m[s] = (u, t)
        except Exception:
            pass
    for fn in sorted(glob.glob("Codal_Market_*b.csv")):
        try:
            df_l = pd.read_csv(fn, encoding="utf-8-sig")
            for _, r in df_l.iterrows():
                s, u, t = norm(r.get("نماد", "")), str(r.get("لینک_اکسل", "")), str(r.get("عنوان_گزارش", ""))
                if s and u.startswith("http") and s not in links_i:
                    links_i[s] = (u, t)
        except Exception:
            pass
    return links_m, links_i

def fetch_missing_codal_reports(df_all: pd.DataFrame, refresh_all: bool = False) -> pd.DataFrame:
    is_base = (
        (df_all["کد_بازار"].notna() & (~df_all["کد_بازار"].isin([1.0, 2.0])))
        | df_all["نماد"].isin(BASE_MARKET_SYMBOLS)
    )
    inds = df_all.apply(classify_industry, axis=1)
    links_m, links_i = _load_local_codal_links()
    tasks = []
    for idx, r in df_all[~is_base].iterrows():
        sym = norm(r["نماد"])
        ind = inds.loc[idx]
        if refresh_all:
            need_i = True
            need_m = ind not in {"بانکی", "بیمه و لیزینگ"}
        else:
            need_i = pd.isna(r.get("سود_خالص_دوره")) or pd.isna(r.get("حقوق_مالکانه"))
            need_m = (ind == "سرمایه‌گذاری" and pd.isna(r.get("ارزش_بازار_پرتفوی"))) or (
                ind not in {"سرمایه‌گذاری", "بانکی", "بیمه و لیزینگ"} and pd.isna(r.get("فروش_تجمعی_1405"))
            )
        if need_i or need_m:
            tasks.append((idx, sym, need_i, need_m, ind == "سرمایه‌گذاری", links_i.get(sym), links_m.get(sym)))
    if not tasks:
        return df_all
    mode_lbl = "بازخوانی کامل آخرین گزارش‌ها" if refresh_all else "نمادهای دارای اطلاعات ناقص"
    print(f"دریافت خودکار گزارش‌های کدال برای {len(tasks)} نماد ({mode_lbl})...")
    filled, done_cnt = 0, 0
    with ThreadPoolExecutor(max_workers=2) as ex:
        fut_map = {ex.submit(_fetch_one_codal_missing, sym, ni, nm, inv, di, dm): (idx, sym) for idx, sym, ni, nm, inv, di, dm in tasks}
        for fut in as_completed(fut_map):
            idx, sym = fut_map[fut]
            done_cnt += 1
            try:
                res = fut.result()
                if res["updates"]:
                    for k, v in res["updates"].items():
                        df_all.at[idx, k] = v
                    filled += 1
            except Exception:
                pass
            if done_cnt % 25 == 0 or done_cnt == len(tasks):
                df_all.to_csv(MASTER_LATEST, index=False, encoding="utf-8-sig")
                print(f"  پیشرفت کدال: {done_cnt}/{len(tasks)} بررسی شد | {filled} نماد تکمیل و ذخیره شد.")
    print(f"تکمیل اطلاعات کدال برای {filled} نماد از {len(tasks)} نماد انجام شد.")
    return df_all

def send_to_telegram(file_path: str, caption: str):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID: return
    try:
        with open(file_path, "rb") as f:
            r = requests.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument", data={"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000]}, files={"document": f}, timeout=30)
        if r.status_code == 200: print("فایل اکسل نهایی به تلگرام ارسال شد.")
    except Exception as e: print("خطا در ارسال به تلگرام:", e)

def save_final_workbook(df_ops_top: pd.DataFrame, df_inv_all: pd.DataFrame, df_ops_all: pd.DataFrame, output_path: str, jalali_today: str, updated_syms: list, df_tape: pd.DataFrame | None = None):
    wb = Workbook()
    ind_colors = {"پالایشی": "FCE4D6", "روانکار و قیر": "FBE5D6", "پتروشیمی": "DDEBF7", "فلزات اساسی": "EDEDED", "سیمانی": "FFF2CC", "غذایی": "E2EFDA", "لاستیکی": "F2DCDB", "سرمایه‌گذاری": "E4DFEC", "بانکی": "D9E1F2"}
    thin, med, dbl = Side(border_style="thin", color="BFBFBF"), Side(border_style="medium", color="1B365D"), Side(border_style="double", color="1B365D")
    b_cell, b_head = Border(left=thin, right=thin, top=thin, bottom=thin), Border(left=thin, right=thin, top=med, bottom=dbl)
    f_title, f_sub, f_head = Font(name="Tahoma", size=12, bold=True, color="FFFFFF"), Font(name="Tahoma", size=9, italic=True, color="1B365D"), Font(name="Tahoma", size=10, bold=True, color="FFFFFF")
    f_data, f_bold, f_link = Font(name="Tahoma", size=10, color="111111"), Font(name="Tahoma", size=10, bold=True, color="111111"), Font(name="Tahoma", size=10, bold=True, color="0563C1", underline="single")
    f_green, f_red = Font(name="Tahoma", size=11, bold=True, color="006B2E"), Font(name="Tahoma", size=11, bold=True, color="C00000")
    f_pos, f_neg = Font(name="Tahoma", size=11, bold=True, color="008000"), Font(name="Tahoma", size=11, bold=True, color="CC0000")
    f_yellow, f_orange = Font(name="Tahoma", size=10, bold=True, color="7F6000"), Font(name="Tahoma", size=10, bold=True, color="C65911")
    fill_navy, fill_head, fill_sub = PatternFill("solid", fgColor="1B365D"), PatternFill("solid", fgColor="244062"), PatternFill("solid", fgColor="E9EDF4")
    fill_zebra, fill_white = PatternFill("solid", fgColor="F5F8FC"), PatternFill("solid", fgColor="FFFFFF")
    fill_green, fill_red, fill_yellow, fill_orange = PatternFill("solid", fgColor="E2EFDA"), PatternFill("solid", fgColor="FFC7CE"), PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="FCE4D6")

    SIGNED_COLS = {
        "فاصله_تا_سقف_%", "پتانسیل_رشد_%", "RR", "شتاب_فروش", "شتاب_فروش_%",
        "تخفیف_به_NAV_%", "مازاد_بورسی_همت", "تخفیف_به_صنعت_%",
        "ROE_%", "حاشیه_سود_عملیاتی_%", "کیفیت_سود",
        "رشد_فروش_ماهانه_%", "رشد_درآمد_عملیاتی_%", "رشد_سود_خالص_%",
        "نسبت_انباشته_به_سرمایه_%", "نسبت_نقد_به_سود", "پوشش_هزینه_مالی",
        "خالص_ورود_پول_میلیارد", "نسبت_ورود_پول_%", "بازدهی_۶۰_روزه_%",
    }

    def apply_signed_font(cell, hn: str, val):
        if isinstance(val, (int, float, np.number)) and pd.notna(val):
            fv = float(val)
            if fv < 0:
                cell.font = f_neg
            elif fv > 0 and hn in SIGNED_COLS:
                cell.font = f_pos

    def add_signed_cf(ws, col_letter: str, last_row: int, with_fill: bool = False):
        if last_row < 4:
            return
        rng = f"{col_letter}4:{col_letter}{last_row}"
        if with_fill:
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({col_letter}4),{col_letter}4>0)"], fill=fill_green, font=f_pos))
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({col_letter}4),{col_letter}4<0)"], fill=fill_red, font=f_neg))
        else:
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({col_letter}4),{col_letter}4>0)"], font=f_pos))
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({col_letter}4),{col_letter}4<0)"], font=f_neg))

    def clean_header(h: str) -> str:
        mapping = {
            "Forward_PE": "Forward P/E",
            "Forward_PD": "Forward P/D",
            "RR": "R/R",
            "P_B": "P/B",
            "P_S": "P/S",
            "P_NAV": "P/NAV",
            "امتیاز_کل_P_NAV": "امتیاز کل P/NAV",
        }
        if h in mapping:
            return mapping[h]
        return h.replace("P_NAV", "P/NAV").replace("P/E", "P/E").replace("_", " ")

    def style_momentum_cell(cell, val):
        if isinstance(val, (int, float, np.number)) and pd.notna(val):
            fv = float(val)
            if fv >= 10.0:
                cell.number_format, cell.font, cell.fill = '"🟢 +"0.0"%"', f_pos, fill_green
            elif fv > 0.0:
                cell.number_format, cell.font, cell.fill = '"🟢 +"0.0"%"', f_pos, fill_green
            elif fv == 0.0:
                cell.number_format, cell.font, cell.fill = '"🟡 "0.0"%"', f_yellow, fill_yellow
            else:
                cell.number_format, cell.font, cell.fill = '"🔴 "0.0"%"', f_neg, fill_red

    def style_tape_cell(cell, hn: str, val):
        if hn == "قدرت_خریدار_حقیقی" and isinstance(val, (int, float, np.number)) and pd.notna(val):
            fv = float(val)
            if fv >= 1.5:
                cell.fill, cell.font = fill_green, f_green
            elif fv < 0.85:
                cell.fill, cell.font = fill_red, f_red
        elif hn == "امتیاز_تاییدیه_۴گانه" and isinstance(val, (int, float, np.number)) and pd.notna(val):
            iv = int(val)
            if iv >= 4:
                cell.fill, cell.font = fill_green, f_green
            elif iv == 3:
                cell.fill, cell.font = fill_yellow, f_yellow
        elif hn == "وضعیت_تابلوخوانی":
            sv = str(val)
            if "طلایی" in sv or "تأیید قوی" in sv:
                cell.fill, cell.font = fill_green, f_green
            elif "تله گاوی" in sv or "خروج پول" in sv:
                cell.fill, cell.font = fill_red, f_red
            elif "تأیید نسبی" in sv or "نیازمند" in sv:
                cell.fill, cell.font = fill_yellow, f_yellow
        elif hn == "هشدار_تله_گاوی":
            sv = str(val)
            if "🚨" in sv:
                cell.fill, cell.font = fill_red, f_red
            elif "⚠️" in sv:
                cell.fill, cell.font = fill_orange, f_orange

    def setup_banner(ws, headers, title, subtitle, widths, freeze="C4", hidden_cols=None):
        ws.views.sheetView[0].rightToLeft = True
        lc = get_column_letter(len(headers))
        ws.merge_cells(f"A1:{lc}1")
        ws["A1"], ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = title, f_title, fill_navy, Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 30
        if subtitle:
            ws.merge_cells(f"A2:{lc}2")
            ws["A2"], ws["A2"].font, ws["A2"].fill, ws["A2"].alignment = subtitle, f_sub, fill_sub, Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[2].height = 22
        ws.row_dimensions[3].height = 38
        hidden_set = set(hidden_cols or [])
        for idx, h in enumerate(headers, 1):
            c = ws.cell(row=3, column=idx, value=clean_header(h))
            c.font, c.fill, c.border, c.alignment = f_head, fill_head, b_head, Alignment(horizontal="center", vertical="center", wrap_text=True)
            col_l = get_column_letter(idx)
            ws.column_dimensions[col_l].width = widths.get(h, 12)
            if h in hidden_set:
                ws.column_dimensions[col_l].hidden = True
        ws.freeze_panes = freeze
        return lc

    # شیت ۱: سبد منتخب تولیدی و بانکی (سقف ۳ سهم در صنعت — کاملاً جدا از سرمایه‌گذاری)
    ws1 = wb.active
    ws1.title = "سبد منتخب تولیدی و بانکی"
    h1_tape = ["سرانه_خرید_میلیون", "قدرت_خریدار_حقیقی", "خالص_ورود_پول_میلیارد", "نسبت_حجم_به_ماهانه", "امتیاز_تاییدیه_۴گانه", "وضعیت_تابلوخوانی"]
    h1 = ["رتبه", "نماد", "نام", "صنعت", "ارزش_بازار_همت", "قیمت_پایانی", "سقف_خرید_مجاز", "فاصله_تا_سقف_%", "EPS_Forward", "EPS_دستی", "Forward_PE", "Forward_DPS", "Forward_PD", "بازده_نقدی_%", "ارزش_منصفانه_پایه", "کف_بدبینانه", "پتانسیل_رشد_%", "ریسک_افت_%", "RR", "شتاب_فروش", "وضعیت_گزارش", "روش_برآورد_EPS", "اطمینان_برآورد", "امتیاز_کل"] + h1_tape
    w1 = {
        "رتبه": 7, "نماد": 10, "نام": 22, "صنعت": 14, "ارزش_بازار_همت": 11, "قیمت_پایانی": 11, "سقف_خرید_مجاز": 12, "فاصله_تا_سقف_%": 11, "EPS_Forward": 11, "EPS_دستی": 11, "Forward_PE": 10, "Forward_DPS": 11, "Forward_PD": 10, "بازده_نقدی_%": 10, "ارزش_منصفانه_پایه": 12, "کف_بدبینانه": 11, "پتانسیل_رشد_%": 11, "ریسک_افت_%": 10, "RR": 9, "شتاب_فروش": 16, "وضعیت_گزارش": 16, "روش_برآورد_EPS": 24, "اطمینان_برآورد": 12, "امتیاز_کل": 10,
        "سرانه_خرید_میلیون": 13, "سرانه_فروش_میلیون": 13, "قدرت_خریدار_حقیقی": 13, "خالص_ورود_پول_میلیارد": 14, "نسبت_حجم_به_ماهانه": 13, "جایگاه_قیمتی_%": 12, "امتیاز_تاییدیه_۴گانه": 13, "وضعیت_تابلوخوانی": 22, "هشدار_تله_گاوی": 22,
    }
    h1_hidden = {"Forward_DPS", "کف_بدبینانه", "پتانسیل_رشد_%", "ریسک_افت_%", "وضعیت_گزارش", "سقف_خرید_مجاز", "ارزش_منصفانه_پایه", "روش_برآورد_EPS", "اطمینان_برآورد"}
    lc1 = setup_banner(ws1, h1, f"سبد منتخب شرکت‌های تولیدی و بانکی (سقف حداکثر {MAX_PER_INDUSTRY} نماد از هر صنعت — جدا از سرمایه‌گذاری‌ها) — {jalali_today}", "فیلتر: Forward P/E ≤ 6.5 ، Forward P/D ≤ 7 و تقسیم سود ≥ 70% | سلول زرد «EPS دستی» یا «تغییر دلار» را تغییر دهید تا P/E زنده به‌روز شود", w1, freeze="C4", hidden_cols=h1_hidden)
    # سلول زنده تحلیل حساسیت نرخ ارز در ردیف ۲ (فاز ۳)
    ws1.unmerge_cells(f"A2:{lc1}2")
    ws1.merge_cells("A2:U2")
    ws1.merge_cells("V2:W2")
    ws1["V2"], ws1["V2"].font, ws1["V2"].fill, ws1["V2"].alignment = "تغییر نرخ دلار (حساسیت):", f_bold, fill_sub, Alignment(horizontal="center", vertical="center")
    ws1["X2"], ws1["X2"].font, ws1["X2"].fill, ws1["X2"].border, ws1["X2"].alignment = 0.0, f_bold, fill_yellow, b_cell, Alignment(horizontal="center", vertical="center")
    ws1["X2"].number_format = '+0.0%;-0.0%;0.0%'
    ws1.merge_cells(f"Y2:{lc1}2")
    ws1["Y2"], ws1["Y2"].font, ws1["Y2"].fill, ws1["Y2"].alignment = "لایه تأییدیه مستقل تابلوخوانی و جریان پول (بدون تغییر در امتیاز بنیادی)", f_sub, fill_sub, Alignment(horizontal="center", vertical="center")

    for i, (_, rd) in enumerate(df_ops_top.iterrows()):
        r = 4 + i
        ws1.row_dimensions[r].height = 25
        bg, sym = (fill_zebra if i % 2 else fill_white), rd["نماد"]
        mom_v = float(rd["شتاب_فروش_%"]) if pd.notna(rd.get("شتاب_فروش_%")) else "—"
        fx_beta = INDUSTRY_FX_BETA.get(str(rd["صنعت"]), 0.0)
        eff_e = f"IF(ISNUMBER(J{r}),J{r},ROUND(I{r}*(1+$X$2*{fx_beta}),0))" if fx_beta > 0 else f"IF(ISNUMBER(J{r}),J{r},I{r})"
        f_pe = round(float(rd["ضریب_منصفانه_پویا"]), 2) if pd.notna(rd.get("ضریب_منصفانه_پویا")) else INDUSTRY_VALUATION.get(str(rd["صنعت"]), (6.0, 4.0, 0.70))[0]
        b_pe = round(float(rd["ضریب_بدبینانه_پویا"]), 2) if pd.notna(rd.get("ضریب_بدبینانه_پویا")) else INDUSTRY_VALUATION.get(str(rd["صنعت"]), (6.0, 4.0, 0.70))[1]
        payout_r = round(float(rd["درصد_تقسیم_سود_%"]) / 100.0, 4) if pd.notna(rd.get("درصد_تقسیم_سود_%")) else 0.7
        fair_base_v = float(rd["ارزش_منصفانه_پایه"])
        fair_formula = f"=IF(ISNUMBER(J{r}),ROUND(J{r}*{f_pe},0),{fair_base_v})" if str(rd["صنعت"]) == "بانکی" else f"=ROUND({eff_e}*{f_pe},0)"
        vals = [
            int(rd["رتبه"]), sym, rd["نام"], rd["صنعت"], float(rd["ارزش_بازار_همت"]), float(rd["قیمت_پایانی"]),
            f"=ROUND(MIN((O{r}+3*P{r})/4,{eff_e}*4.95),0)", f"=ROUND((G{r}-F{r})/F{r}*100, 1)",
            float(rd["EPS_Forward"]), None, f"=ROUND(F{r}/{eff_e}, 2)",
            f"=ROUND({eff_e}*{payout_r},0)", f"=ROUND(F{r}/L{r}, 2)", f"=ROUND(L{r}/F{r}*100, 1)",
            fair_formula, f"=ROUND({eff_e}*0.85*{b_pe},0)",
            f"=ROUND((O{r}-F{r})/F{r}*100, 1)", f"=ROUND(MAX((F{r}-P{r})/F{r}*100, 5), 1)", f"=ROUND(Q{r}/R{r}, 2)",
            mom_v, rd["وضعیت_گزارش"], rd.get("روش_برآورد_EPS", "—"), rd.get("اطمینان_برآورد", "—"), float(rd["امتیاز_کل"]),
        ] + [rd.get(tc, "—") if pd.notna(rd.get(tc, np.nan)) else "—" for tc in h1_tape]
        for ci, v in enumerate(vals, 1):
            hn = h1[ci - 1]
            c = ws1.cell(row=r, column=ci, value=v)
            if hn == "نماد":
                c.hyperlink = f"https://codal.ir/ReportList.aspx?search&Symbol={sym}"
            c.border, c.fill = b_cell, (fill_yellow if hn == "EPS_دستی" else bg)
            c.font = f_link if hn == "نماد" else (f_bold if hn in {"رتبه", "امتیاز_کل", "سقف_خرید_مجاز", "EPS_دستی", "امتیاز_تاییدیه_۴گانه"} else f_data)
            c.alignment = Alignment(horizontal="right" if hn == "نام" else "center", vertical="center")
            if hn in {"رتبه", "قیمت_پایانی", "سقف_خرید_مجاز", "EPS_Forward", "EPS_دستی", "Forward_DPS", "ارزش_منصفانه_پایه", "کف_بدبینانه", "امتیاز_تاییدیه_۴گانه"} and isinstance(v, (int, float, np.number)): c.number_format = "#,##0"
            elif hn in {"ارزش_بازار_همت", "Forward_PE", "Forward_PD", "RR", "قدرت_خریدار_حقیقی", "خالص_ورود_پول_میلیارد", "نسبت_حجم_به_ماهانه"} and isinstance(v, (int, float, np.number)): c.number_format = "#,##0.00"
            elif hn in {"فاصله_تا_سقف_%", "بازده_نقدی_%", "پتانسیل_رشد_%", "ریسک_افت_%", "امتیاز_کل", "سرانه_خرید_میلیون"} and isinstance(v, (int, float, np.number)): c.number_format = "#,##0.0"
            elif hn == "شتاب_فروش": style_momentum_cell(c, v)
            if hn == "صنعت" and str(v) in ind_colors: c.fill, c.font = PatternFill("solid", fgColor=ind_colors[str(v)]), f_bold
            if hn == "امتیاز_کل" and float(rd["امتیاز_کل"]) >= 70.0: c.fill, c.font = fill_green, f_green
            apply_signed_font(c, hn, v)
            style_tape_cell(c, hn, v)

    if len(df_ops_top) > 0:
        last_r1 = 3 + len(df_ops_top)
        ws1.auto_filter.ref = f"A3:{lc1}{last_r1}"
        add_signed_cf(ws1, "H", last_r1, with_fill=True)
        add_signed_cf(ws1, "Q", last_r1, with_fill=False)
        add_signed_cf(ws1, "S", last_r1, with_fill=False)
        ch = BarChart()
        ch.type = "col"
        ch.style = 10
        ch.grouping = "clustered"
        ch.title = "مقایسه امتیاز کل سبد منتخب تولیدی و بانکی"
        ch.legend = None
        ch.x_axis.title = "نماد"
        ch.y_axis.title = "امتیاز کل (از ۱۰۰)"
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.x_axis.tickLblPos = "low"
        ch.y_axis.tickLblPos = "nextTo"
        ch.y_axis.scaling.min = 0
        ch.y_axis.scaling.max = 100
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showVal = True
        score_col_idx = h1.index("امتیاز_کل") + 1
        ch.add_data(Reference(ws1, min_col=score_col_idx, min_row=3, max_row=3 + len(df_ops_top)), titles_from_data=True)
        ch.set_categories(Reference(ws1, min_col=2, min_row=4, max_row=3 + len(df_ops_top)))
        ch.width, ch.height = 24, 12
        ws1.add_chart(ch, f"B{len(df_ops_top) + 6}")

    # شیت ۲: تنظیمات و وزن‌ها (کنترل زنده امتیازدهی و فیلتر در اکسل)
    ws_cfg = wb.create_sheet(title="تنظیمات و وزن‌ها")
    ws_cfg.views.sheetView[0].rightToLeft = True
    ws_cfg.merge_cells("A1:H1")
    ws_cfg["A1"], ws_cfg["A1"].font, ws_cfg["A1"].fill, ws_cfg["A1"].alignment = "پنل تنظیمات زنده وزن‌دهی بنیادی و آستانه فیلترها (متصل به شیت بانک کامل کل بازار)", f_title, fill_navy, Alignment(horizontal="center", vertical="center")
    ws_cfg.row_dimensions[1].height = 30
    ws_cfg.merge_cells("A2:H2")
    ws_cfg["A2"], ws_cfg["A2"].font, ws_cfg["A2"].fill, ws_cfg["A2"].alignment = "سلول‌های زرد را تغییر دهید تا امتیاز کل، رتبه‌بندی، درجه‌بندی (A+ تا D) و وضعیت فیلتر در شیت «بانک کامل کل بازار» فوراً به‌روز شوند", f_sub, fill_sub, Alignment(horizontal="center", vertical="center")
    ws_cfg.row_dimensions[2].height = 22

    cfg_headers_l = ["ردیف", "پارامتر بنیادی", "وزن (%)", "توضیح"]
    cfg_headers_r = ["آستانه فیلتر", "مقدار مجاز", "توضیح فیلتر"]
    ws_cfg.row_dimensions[4].height = 28
    for ci, h in enumerate(cfg_headers_l, 1):
        c = ws_cfg.cell(row=4, column=ci, value=h)
        c.font, c.fill, c.border, c.alignment = f_head, fill_head, b_head, Alignment(horizontal="center", vertical="center", wrap_text=True)
    for ci, h in enumerate(cfg_headers_r, 6):
        c = ws_cfg.cell(row=4, column=ci, value=h)
        c.font, c.fill, c.border, c.alignment = f_head, fill_head, b_head, Alignment(horizontal="center", vertical="center", wrap_text=True)

    weight_rows = [
        (1, "Forward P/E (معکوس)", 0.14, "ارزانی قیمت نسبت به سود برآوردی آینده"),
        (2, "Forward P/D (معکوس)", 0.15, "ارزانی قیمت نسبت به سود نقدی مجمع"),
        (3, "درصد تقسیم سود نقدی (≥۷۵٪ = ۱۰۰)", 0.15, "درصدهای سود نقدی بالای ۷۵٪ امتیاز کامل (۱۰۰) می‌گیرند"),
        (4, "نسبت بازده به ریسک (R/R)", 0.08, "پتانسیل رشد تا ارزش منصفانه تقسیم بر ریسک افت"),
        (5, "رشد فروش تجمعی ماهانه (%)", 0.09, "رشد فروش ریالی نسبت به دوره مشابه پارسال"),
        (6, "شتاب فروش ماه اخیر (%)", 0.09, "رشد فروش آخرین ماه نسبت به میانگین ماه‌های قبل"),
        (7, "رشد سود خالص (%)", 0.08, "رشد سود خالص گزارش میاندوره‌ای نسبت به پارسال"),
        (8, "بازده حقوق مالکانه (ROE %)", 0.08, "کارایی سرمایه سهامداران"),
        (9, "حاشیه سود عملیاتی (%)", 0.06, "قدرت قیمت‌گذاری و سودآوری عملیاتی"),
        (10, "کیفیت سود (عملیاتی/خالص)", 0.05, "تشخیص سود پایدار از سود غیرعملیاتی"),
        (11, "وضعیت حسابرسی گزارش", 0.03, "اعتبار بالاتر برای صورت‌های مالی حسابرسی‌شده"),
    ]
    filter_rows = [
        ("حداکثر Forward P/E مجاز", 6.5, "نمادهای با P/E بالاتر رد می‌شوند"),
        ("حداکثر Forward P/D مجاز", 7.0, "نمادهای با P/D بالاتر رد می‌شوند"),
        ("حداقل درصد تقسیم سود نقدی (%)", 70.0, "نمادهای با درصد تقسیم سود کمتر از ۷۰٪ رد می‌شوند"),
        ("حداقل ROE مجاز (%)", 15.0, "حداقل بازده حقوق مالکانه"),
        ("حداقل کیفیت سود مجاز", 0.50, "حداقل نسبت سود عملیاتی به سود خالص"),
        ("حداقل رشد سود خالص (%)", -20.0, "حداقل رشد سود خالص نسبت به پارسال"),
    ]
    for idx_w, (no, lbl, wt, desc) in enumerate(weight_rows):
        rr = 5 + idx_w
        ws_cfg.row_dimensions[rr].height = 24
        for ci, val in enumerate([no, lbl, wt, desc], 1):
            c = ws_cfg.cell(row=rr, column=ci, value=val)
            c.border, c.alignment = b_cell, Alignment(horizontal="right" if ci in {2, 4} else "center", vertical="center")
            c.fill = fill_yellow if ci == 3 else (fill_zebra if idx_w % 2 else fill_white)
            c.font = f_bold if ci == 3 else f_data
            if ci == 3:
                c.number_format = "0.0%"

    ws_cfg.row_dimensions[16].height = 26
    ws_cfg["B16"], ws_cfg["B16"].font, ws_cfg["B16"].alignment = "مجموع کل وزن‌ها (باید ۱۰۰٪ باشد):", f_bold, Alignment(horizontal="right", vertical="center")
    ws_cfg["C16"], ws_cfg["C16"].font, ws_cfg["C16"].number_format, ws_cfg["C16"].border, ws_cfg["C16"].alignment = "=SUM(C5:C15)", f_bold, "0.0%", b_head, Alignment(horizontal="center", vertical="center")
    ws_cfg["D16"], ws_cfg["D16"].font, ws_cfg["D16"].alignment = '=IF(ROUND(C16,3)=1,"✅ مجموع ۱۰۰٪ معتبر است","⚠️ جمع وزن‌ها باید ۱۰۰٪ باشد")', f_green, Alignment(horizontal="center", vertical="center")

    for idx_f, (flbl, fval, fdesc) in enumerate(filter_rows):
        rr = 5 + idx_f
        for ci, val in [(6, flbl), (7, fval), (8, fdesc)]:
            c = ws_cfg.cell(row=rr, column=ci, value=val)
            c.border, c.alignment = b_cell, Alignment(horizontal="right" if ci in {6, 8} else "center", vertical="center")
            c.fill = fill_yellow if ci == 7 else (fill_zebra if idx_f % 2 else fill_white)
            c.font = f_bold if ci == 7 else f_data
            if ci == 7 and isinstance(val, float):
                c.number_format = "0.00" if val < 2 else "0.0"

    for col_i, w_i in [(1, 8), (2, 28), (3, 12), (4, 38), (5, 4), (6, 30), (7, 13), (8, 36)]:
        ws_cfg.column_dimensions[get_column_letter(col_i)].width = w_i

    # شیت ۳: سرمایه‌گذاری‌ها و هلدینگ‌ها (مبنای P/NAV با دقت بالا و درجه‌بندی اطمینان NAV)
    ws2 = wb.create_sheet(title="سرمایه‌گذاری‌ها (مبنای P_NAV)")
    h2 = [
        "رتبه", "نماد", "نام", "ارزش_بازار_همت", "قیمت_پایانی",
        "NAV_هر_سهم", "P_NAV", "تخفیف_به_NAV_%",
        "مازاد_بورسی_همت", "وزن_بورسی_%", "پشتوانه_شفاف_NAV_%", "اطمینان_NAV",
        "ارزش_منصفانه (0.85 NAV)", "سقف_خرید_مجاز", "فاصله_تا_سقف_%", "RR",
        "امتیاز_کل_P_NAV", "وضعیت_انتخاب", "وضعیت_گزارش",
    ]
    w2 = {
        "رتبه": 7, "نماد": 10, "نام": 24, "ارزش_بازار_همت": 12, "قیمت_پایانی": 11,
        "NAV_هر_سهم": 12, "P_NAV": 9, "تخفیف_به_NAV_%": 12,
        "مازاد_بورسی_همت": 13, "وزن_بورسی_%": 11, "پشتوانه_شفاف_NAV_%": 13, "اطمینان_NAV": 13,
        "ارزش_منصفانه (0.85 NAV)": 14, "سقف_خرید_مجاز": 12, "فاصله_تا_سقف_%": 11, "RR": 8,
        "امتیاز_کل_P_NAV": 12, "وضعیت_انتخاب": 24, "وضعیت_گزارش": 16,
    }
    h2_hidden = {"وضعیت_گزارش", "وزن_بورسی_%", "ارزش_منصفانه (0.85 NAV)", "سقف_خرید_مجاز"}
    lc2 = setup_banner(
        ws2, h2,
        f"شیت اختصاصی شرکت‌های سرمایه‌گذاری و هلدینگ‌ها — رتبه‌بندی دقیق بر پایه P/NAV، وزن همگن بورسی و پشتوانه شفاف NAV ({jalali_today})",
        "NAV = (حقوق مالکانه شرکت اصلی + مازاد روز سهام بورسی و صندوق‌های قیمت‌دار + تعدیل ارزش منصفانه) ÷ سهام | وزن بورسی بر مبنای همگن بهای تمام‌شده کل سرمایه‌گذاری‌هاست | ستون NAV قابل ویرایش دستی است",
        w2, freeze="C4", hidden_cols=h2_hidden,
    )

    for i, (_, rd) in enumerate(df_inv_all.iterrows()):
        r = 4 + i
        ws2.row_dimensions[r].height = 25
        bg, sym = (fill_zebra if i % 2 else fill_white), rd["نماد"]
        nav_v = float(rd["NAV_هر_سهم"]) if pd.notna(rd["NAV_هر_سهم"]) else "—"
        surp_v = float(rd["مازاد_بورسی_همت"]) if pd.notna(rd.get("مازاد_بورسی_همت", np.nan)) else "—"
        w_bourse_v = float(rd["وزن_بورسی_%"]) if pd.notna(rd.get("وزن_بورسی_%", np.nan)) else "—"
        w_cov_v = float(rd["پشتوانه_شفاف_NAV_%"]) if pd.notna(rd.get("پشتوانه_شفاف_NAV_%", np.nan)) else "—"
        conf_lbl = str(rd.get("اطمینان_NAV", "⏳ ناقص"))
        vals = [
            i + 1,
            f'=HYPERLINK("https://codal.ir/ReportList.aspx?search&Symbol={sym}", "{sym}")',
            rd["نام"],
            float(rd["ارزش_بازار_همت"]),
            float(rd["قیمت_پایانی_0908"]),
            nav_v,
            f'=IF(ISNUMBER(F{r}), ROUND(E{r}/F{r}, 2), "—")',
            f'=IF(ISNUMBER(G{r}), ROUND((1-G{r})*100, 1), "—")',
            surp_v,
            w_bourse_v,
            w_cov_v,
            conf_lbl,
            f'=IF(ISNUMBER(F{r}), ROUND(F{r}*0.85, 0), "—")',
            f'=IF(ISNUMBER(F{r}), ROUND(MIN((M{r}+3*F{r}*0.55)/4, F{r}*0.84), 0), "—")',
            f'=IF(ISNUMBER(N{r}), ROUND((N{r}-E{r})/E{r}*100, 1), "—")',
            f'=IF(ISNUMBER(F{r}), ROUND(((M{r}-E{r})/E{r}*100)/MAX((E{r}-F{r}*0.55)/E{r}*100, 5), 2), "—")',
            f'=IF(ISNUMBER(G{r}), ROUND(0.55*IF(G{r}<0.25, 60, MIN(MAX((1.15-G{r})/0.65*100,0),100)) + 0.20*IF(L{r}="🟢 بالا",100,IF(L{r}="🟡 متوسط",70,IF(L{r}="🟠 غیربورسی",30,25))) + 0.15*MIN(MAX(P{r}/6*100,0),100) + 0.10*MIN(MAX((LOG10(MAX(D{r},0.5))+0.3)/3.0*100,0),100), 1), "—")',
            f'=IF(ISNUMBER(G{r}), IF(AND(G{r}<0.85, OR(L{r}="🟢 بالا", L{r}="🟡 متوسط")), "✅ واجد شرایط (P/NAV < 0.85)", IF(G{r}<0.85, "⚠️ ارزان ولی غیربورسی/تلفیقی", "❌ بالای آستانه 0.85")), "⏳ منتظر NAV")',
            rd["وضعیت_گزارش"],
        ]
        for ci, v in enumerate(vals, 1):
            hn = h2[ci - 1]
            c = ws2.cell(row=r, column=ci, value=v)
            c.border = b_cell
            if hn == "NAV_هر_سهم" and v == "—":
                c.fill = fill_yellow
            elif hn == "اطمینان_NAV":
                c.fill = fill_green if "بالا" in conf_lbl else (fill_yellow if "متوسط" in conf_lbl else (fill_orange if "غیربورسی" in conf_lbl else (fill_red if "تلفیقی" in conf_lbl else bg)))
            else:
                c.fill = bg
            c.font = f_link if ci == 2 else (f_bold if hn in {"رتبه", "P_NAV", "امتیاز_کل_P_NAV"} else f_data)
            c.alignment = Alignment(horizontal="right" if ci == 3 else "center", vertical="center")
            if hn in {"رتبه", "قیمت_پایانی", "NAV_هر_سهم", "ارزش_منصفانه (0.85 NAV)", "سقف_خرید_مجاز"}:
                c.number_format = "#,##0"
            elif hn in {"ارزش_بازار_همت", "P_NAV", "RR", "مازاد_بورسی_همت"}:
                c.number_format = "#,##0.00"
            elif hn in {"تخفیف_به_NAV_%", "وزن_بورسی_%", "پشتوانه_شفاف_NAV_%", "فاصله_تا_سقف_%", "امتیاز_کل_P_NAV"}:
                c.number_format = "#,##0.0"
            apply_signed_font(c, hn, v)
    ws2.auto_filter.ref = f"A3:{lc2}{3 + len(df_inv_all)}"
    last_r2 = 3 + len(df_inv_all)
    if len(df_inv_all) > 0:
        ws2.conditional_formatting.add(f"G4:G{last_r2}", FormulaRule(formula=["AND(ISNUMBER(G4),G4<0.75)"], fill=fill_green, font=f_green))
        ws2.conditional_formatting.add(f"G4:G{last_r2}", FormulaRule(formula=["AND(ISNUMBER(G4),G4>1.10)"], fill=fill_red, font=f_red))
        add_signed_cf(ws2, "H", last_r2, with_fill=False)
        add_signed_cf(ws2, "I", last_r2, with_fill=False)
        add_signed_cf(ws2, "O", last_r2, with_fill=True)
        add_signed_cf(ws2, "P", last_r2, with_fill=False)
        ws2.conditional_formatting.add(f"R4:R{last_r2}", CellIsRule(operator="equal", formula=['"✅ واجد شرایط (P/NAV < 0.85)"'], fill=fill_green, font=f_green))

    # شیت ۳: شبیه‌ساز چیدمان سبد
    ws3 = wb.create_sheet(title="شبیه‌ساز چیدمان سبد")
    ws3.views.sheetView[0].rightToLeft = True
    np_rows = len(df_ops_top)
    lp = 5 + np_rows
    ws3.merge_cells("A1:I1")
    ws3["A1"], ws3["A1"].font, ws3["A1"].fill, ws3["A1"].alignment = "شبیه‌ساز هوشمند چیدمان پرتفوی (تخصیص سرمایه بر اساس امتیاز بنیادی)", f_title, fill_navy, Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 30
    ws3.merge_cells("A3:B3")
    ws3["A3"], ws3["A3"].font = "سرمایه کل (تومان):", f_bold
    ws3["C3"] = 1000000000
    ws3["C3"].font, ws3["C3"].fill, ws3["C3"].number_format, ws3["C3"].border = f_green, fill_yellow, "#,##0", Border(left=med, right=med, top=med, bottom=med)
    ws3["D3"], ws3["D3"].font = "مبلغ خرید کل:", f_bold
    ws3["E3"] = f"=SUM(G6:G{lp})" if np_rows > 0 else 0
    ws3["E3"].font, ws3["E3"].number_format = f_bold, "#,##0"
    ws3["F3"], ws3["F3"].font = "بازده نقدی سبد (%):", f_bold
    ws3["G3"] = "=ROUND(I3/E3*100, 1)" if np_rows > 0 else 0
    ws3["G3"].font, ws3["G3"].fill, ws3["G3"].number_format = f_green, fill_green, "#,##0.0"
    ws3["H3"], ws3["H3"].font = "سود نقدی مجمع (تومان):", f_bold
    ws3["I3"] = f"=SUM(I6:I{lp})" if np_rows > 0 else 0
    ws3["I3"].font, ws3["I3"].fill, ws3["I3"].number_format = f_green, fill_green, "#,##0"
    for col_l in ["A3", "C3", "D3", "E3", "F3", "G3", "H3", "I3"]: ws3[col_l].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[3].height = 28

    h3 = ["نماد", "صنعت", "امتیاز_کل", "وزن_پیشنهادی_%", "قیمت_پایانی (ریال)", "تعداد_سهم_پیشنهادی", "مبلغ_خرید (تومان)", "سود_نقدی_هر_سهم (ریال)", "درآمد_نقدی_مجمع (تومان)"]
    ws3.row_dimensions[5].height = 38
    for ci, hn in enumerate(h3, 1):
        c = ws3.cell(row=5, column=ci, value=clean_header(hn))
        c.font, c.fill, c.border, c.alignment = f_head, fill_head, b_head, Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws3.column_dimensions[get_column_letter(ci)].width = 14

    for i in range(np_rows):
        rs, r = 4 + i, 6 + i
        ws3.row_dimensions[r].height = 24
        bg = fill_zebra if i % 2 else fill_white
        v3 = [f"='سبد منتخب تولیدی و بانکی'!B{rs}", f"='سبد منتخب تولیدی و بانکی'!D{rs}", f"='سبد منتخب تولیدی و بانکی'!U{rs}", f"=ROUND(C{r}/SUM($C$6:$C${lp})*100, 1)", f"='سبد منتخب تولیدی و بانکی'!F{rs}", f"=ROUNDDOWN(($C$3*(D{r}/100)*10)/E{r}, 0)", f"=ROUND((F{r}*E{r})/10, 0)", f"='سبد منتخب تولیدی و بانکی'!K{rs}", f"=ROUND((F{r}*H{r})/10, 0)"]
        for ci, v in enumerate(v3, 1):
            c = ws3.cell(row=r, column=ci, value=v)
            c.border, c.fill, c.alignment = b_cell, bg, Alignment(horizontal="center", vertical="center")
            c.font = f_bold if ci in {1, 6, 7, 9} else f_data
            c.number_format = "#,##0" if ci in {5, 6, 7, 8, 9} else ("#,##0.0" if ci in {3, 4} else "@")
    ws3.freeze_panes = "B6"

    # شیت ۴: خلاصه صنایع و تغییرات روزانه
    ws4 = wb.create_sheet(title="خلاصه صنایع و تغییرات روزانه")
    h4 = ["صنعت", "تعداد_در_بانک", "تعداد_نماد_برتر", "مجموع_ارزش_بازار_همت", "میانگین_P/E_یا_P/NAV", "میانگین_Forward_PD", "میانگین_امتیاز", "نماد_برتر_صنعت"]
    setup_banner(ws4, h4, "تحلیل تجمیعی صنایع بورس و تغییرات روزانه", "", {"صنعت": 20, "تعداد_در_بانک": 12, "تعداد_نماد_برتر": 12, "مجموع_ارزش_بازار_همت": 14, "میانگین_P/E_یا_P/NAV": 14, "میانگین_Forward_PD": 13, "میانگین_امتیاز": 12, "نماد_برتر_صنعت": 16}, freeze="B4")
    qual_inv = df_inv_all[df_inv_all["P_NAV"].notna() & (df_inv_all["P_NAV"] < 0.85) & df_inv_all["اطمینان_NAV"].isin(["🟢 بالا", "🟡 متوسط"])].head(MAX_PER_INDUSTRY)
    active_inds = [ind for ind in TARGET_INDUSTRIES if (ind == "سرمایه‌گذاری") or (df_ops_all["صنعت"] == ind).any()]
    for i, ind in enumerate(active_inds):
        r = 4 + i
        ws4.row_dimensions[r].height = 24
        if ind == "سرمایه‌گذاری":
            v4 = [ind, len(df_inv_all), len(qual_inv), round(qual_inv["ارزش_بازار_همت"].sum(), 2) if len(qual_inv) else 0.0, round(qual_inv["P_NAV"].mean(), 2) if len(qual_inv) else "—", "—", "—", qual_inv.iloc[0]["نماد"] if len(qual_inv) else "شیت سرمایه‌گذاری‌ها"]
        else:
            cnt_all = int((df_ops_all["صنعت"] == ind).sum())
            grp = df_ops_top[df_ops_top["صنعت"] == ind].sort_values(by="امتیاز_کل", ascending=False)
            grp_all = df_ops_all[df_ops_all["صنعت"] == ind].sort_values(by="امتیاز_کل", ascending=False)
            top_sym = grp.iloc[0]["نماد"] if len(grp) else (grp_all.iloc[0]["نماد"] if len(grp_all) else "—")
            v4 = [ind, cnt_all, len(grp), round(grp_all["ارزش_بازار_همت"].sum(), 2) if len(grp_all) else 0.0, round(grp_all["Forward_PE"].median(), 2) if len(grp_all) else "—", round(grp_all["Forward_PD"].median(), 2) if len(grp_all) else "—", round(grp_all["امتیاز_کل"].mean(), 1) if len(grp_all) else "—", top_sym]
        for ci, v in enumerate(v4, 1):
            c = ws4.cell(row=r, column=ci, value=v)
            c.border, c.font, c.alignment = b_cell, (f_bold if ci in {1, 8} else f_data), Alignment(horizontal="center", vertical="center")
            if ci == 1 and ind in ind_colors: c.fill = PatternFill("solid", fgColor=ind_colors[ind])
            if isinstance(v, float): c.number_format = "#,##0.0" if ci == 7 else "#,##0.00"

    prev_syms = json.load(open(SNAPSHOT_FILE, "r", encoding="utf-8")) if os.path.exists(SNAPSHOT_FILE) else []
    curr_syms = df_ops_top["نماد"].tolist()
    new_entries = [s for s in curr_syms if s not in prev_syms] if prev_syms else []
    exits = [s for s in prev_syms if s not in curr_syms] if prev_syms else []
    json.dump(curr_syms, open(SNAPSHOT_FILE, "w", encoding="utf-8"), ensure_ascii=False)

    log_row = 5 + len(active_inds)
    ws4[f"A{log_row}"], ws4[f"A{log_row}"].font = "گزارش تغییرات امروز:", f_bold
    ws4[f"B{log_row}"], ws4[f"B{log_row}"].font = f"🟢 ورود جدید: {', '.join(new_entries) if new_entries else 'بدون تغییر'}", f_green
    ws4[f"B{log_row+1}"], ws4[f"B{log_row+1}"].font = f"🔴 خروج از فهرست: {', '.join(exits) if exits else 'بدون تغییر'}", f_red
    ws4[f"B{log_row+2}"], ws4[f"B{log_row+2}"].font = f"🔄 گزارش‌های کدال به‌روزشده امروز: {', '.join(updated_syms) if updated_syms else '۰ گزارش جدید'}", f_data

    # شیت ۶: بانک کامل کل بازار (فقط بازار اصلی — امتیازدهی، درجه‌بندی و فیلتر زنده متصل به شیت تنظیمات)
    ws5 = wb.create_sheet(title="بانک کامل کل بازار")
    h5_tape = [
        "سرانه_خرید_میلیون", "سرانه_فروش_میلیون", "قدرت_خریدار_حقیقی",
        "خالص_ورود_پول_میلیارد", "نسبت_حجم_به_ماهانه", "جایگاه_قیمتی_%",
        "امتیاز_تاییدیه_۴گانه", "وضعیت_تابلوخوانی", "هشدار_تله_گاوی",
    ]
    h5 = [
        "رتبه", "نماد", "نام", "صنعت", "طول_دوره_ماه",
        "ارزش_بازار_همت", "قیمت_پایانی", "EPS_Forward", "Forward_PE", "Forward_DPS",
        "درصد_تقسیم_سود_%", "Forward_PD", "بازده_نقدی_%", "P_B", "P_S", "ROE_%", "حاشیه_سود_عملیاتی_%",
        "کیفیت_سود", "رشد_فروش_ماهانه_%", "شتاب_فروش_%", "رشد_درآمد_عملیاتی_%",
        "رشد_سود_خالص_%", "نسبت_انباشته_به_سرمایه_%", "هشدار_بنیادی", "وضعیت_گزارش", "امتیاز_حسابرسی",
        "ارزش_منصفانه_پایه", "پتانسیل_رشد_%", "ریسک_افت_%", "RR",
        "امتیاز_PE", "امتیاز_PD", "امتیاز_تقسیم_سود", "امتیاز_سلامت_مالی", "امتیاز_رشد_فروش", "امتیاز_شتاب",
        "امتیاز_رشد_سود", "امتیاز_ROE", "امتیاز_حاشیه", "امتیاز_کیفیت", "امتیاز_حسابرسی_نرمال",
        "امتیاز_کل", "درجه_بندی", "وضعیت_فیلتر", "تخفیف_به_صنعت_%", "روش_برآورد_EPS", "اطمینان_برآورد",
        "نسبت_نقد_به_سود", "نسبت_جاری", "پوشش_هزینه_مالی", "بازده_نقدی_موثر_%"
    ] + h5_tape
    w5 = {
        **w1, "صنعت": 15, "طول_دوره_ماه": 10, "درصد_تقسیم_سود_%": 12, "P_B": 9, "P_S": 9,
        "ROE_%": 10, "حاشیه_سود_عملیاتی_%": 12, "کیفیت_سود": 10, "رشد_فروش_ماهانه_%": 12, "شتاب_فروش_%": 16,
        "رشد_درآمد_عملیاتی_%": 12, "رشد_سود_خالص_%": 11, "نسبت_انباشته_به_سرمایه_%": 13,
        "هشدار_بنیادی": 18, "امتیاز_حسابرسی": 10, "امتیاز_تقسیم_سود": 12, "درجه_بندی": 10, "وضعیت_فیلتر": 12,
        "تخفیف_به_صنعت_%": 12, "روش_برآورد_EPS": 24, "اطمینان_برآورد": 12,
        "نسبت_نقد_به_سود": 12, "نسبت_جاری": 10, "پوشش_هزینه_مالی": 12, "بازده_نقدی_موثر_%": 13,
    }
    h5_hidden = {
        "طول_دوره_ماه", "EPS_Forward", "Forward_DPS", "P_S",
        "حاشیه_سود_عملیاتی_%", "رشد_فروش_ماهانه_%", "رشد_درآمد_عملیاتی_%",
        "رشد_سود_خالص_%", "نسبت_انباشته_به_سرمایه_%", "وضعیت_گزارش", "امتیاز_حسابرسی",
        "ارزش_منصفانه_پایه", "پتانسیل_رشد_%", "ریسک_افت_%",
        "امتیاز_PE", "امتیاز_PD", "امتیاز_تقسیم_سود", "امتیاز_سلامت_مالی", "امتیاز_رشد_فروش", "امتیاز_شتاب",
        "امتیاز_رشد_سود", "امتیاز_ROE", "امتیاز_حاشیه", "امتیاز_کیفیت", "امتیاز_حسابرسی_نرمال",
        "تخفیف_به_صنعت_%", "روش_برآورد_EPS", "اطمینان_برآورد",
        "نسبت_نقد_به_سود", "پوشش_هزینه_مالی", "بازده_نقدی_موثر_%",
        "سرانه_فروش_میلیون", "جایگاه_قیمتی_%", "هشدار_تله_گاوی",
    }
    lc5 = setup_banner(ws5, h5, "بانک جامع بنیادی کل بازار (حذف بازار پایه) — امتیازدهی استراتژی «ارزان + سود نقدی سنگین مجمع» (همگام ۱۰۰٪ با سبد منتخب)", "وزن‌ها: P/E (۱۸٪) + P/D (۱۸٪) + تقسیم سود (۸٪) + کیفیت سود (۱۲٪) + سلامت مالی (۸٪) + رشد/شتاب/سودآوری (۳۳٪) + حسابرسی (۳٪)", w5, freeze="C4", hidden_cols=h5_hidden)
    last_r5 = 3 + len(df_ops_all)
    for i, (_, rd) in enumerate(df_ops_all.iterrows()):
        r = 4 + i
        ws5.row_dimensions[r].height = 25
        bg = fill_zebra if i % 2 else fill_white
        sym_val = rd["نماد"]
        for ci, hn in enumerate(h5, 1):
            if hn == "رتبه":
                v = f"=RANK(AP{r}, $AP$4:$AP${last_r5}, 0)" if len(df_ops_all) > 0 else 1
            elif hn == "نماد":
                v = f'=HYPERLINK("https://codal.ir/ReportList.aspx?search&Symbol={sym_val}", "{sym_val}")'
            elif hn in {"امتیاز_PE", "امتیاز_PD", "امتیاز_تقسیم_سود", "امتیاز_سلامت_مالی", "امتیاز_رشد_فروش", "امتیاز_شتاب", "امتیاز_رشد_سود", "امتیاز_ROE", "امتیاز_حاشیه", "امتیاز_کیفیت"}:
                v = round(float(rd[hn]), 1) if pd.notna(rd.get(hn, np.nan)) else 0.0
            elif hn == "امتیاز_حسابرسی_نرمال":
                v = f"=Z{r}"
            elif hn == "امتیاز_کل":
                v = (
                    f"=ROUND(AE{r}*0.18+AF{r}*0.18+AG{r}*0.08+AH{r}*0.08+"
                    f"AI{r}*0.07+AJ{r}*0.07+AK{r}*0.06+AL{r}*0.08+"
                    f"AM{r}*0.05+AN{r}*0.12+AO{r}*0.03, 1)"
                )
            elif hn == "درجه_بندی":
                v = f'=IF(AP{r}>=80,"A+",IF(AP{r}>=65,"A",IF(AP{r}>=50,"B",IF(AP{r}>=35,"C","D"))))'
            elif hn == "وضعیت_فیلتر":
                v = (
                    f'=IF(OR(NOT(ISNUMBER(I{r})),NOT(ISNUMBER(L{r}))),"❌ ردشده",'
                    f'IF(AND(I{r}<=6.5,L{r}<=7,K{r}>=70,'
                    f'OR(P{r}="—",P{r}>=15),OR(R{r}="—",R{r}>=0.5),'
                    f'OR(V{r}="—",V{r}>=-20)),"✅ مجاز","❌ ردشده"))'
                )
            else:
                v = rd.get(hn, np.nan)
                if pd.isna(v):
                    v = "—"

            c = ws5.cell(row=r, column=ci, value=v)
            c.border, c.fill = b_cell, bg
            c.font = f_link if hn == "نماد" else (f_bold if hn in {"رتبه", "امتیاز_کل", "درجه_بندی", "امتیاز_تاییدیه_۴گانه"} else f_data)
            c.alignment = Alignment(horizontal="right" if hn == "نام" else "center", vertical="center")
            if hn == "صنعت" and str(v) in ind_colors:
                c.fill, c.font = PatternFill("solid", fgColor=ind_colors[str(v)]), f_bold
            if hn in {"رتبه", "طول_دوره_ماه", "قیمت_پایانی", "EPS_Forward", "Forward_DPS", "ارزش_منصفانه_پایه", "امتیاز_حسابرسی", "امتیاز_تاییدیه_۴گانه"} and (isinstance(v, (int, float, np.number)) or hn == "رتبه"):
                c.number_format = "#,##0"
            elif hn in {"ارزش_بازار_همت", "Forward_PE", "Forward_PD", "RR", "P_B", "P_S", "کیفیت_سود", "نسبت_نقد_به_سود", "نسبت_جاری", "قدرت_خریدار_حقیقی", "خالص_ورود_پول_میلیارد", "نسبت_حجم_به_ماهانه"} and isinstance(v, (int, float, np.number)):
                c.number_format = "#,##0.00"
            elif hn == "شتاب_فروش_%":
                style_momentum_cell(c, v)
            elif hn.startswith("امتیاز_") or (isinstance(v, (int, float, np.number)) and hn not in {"رتبه", "طول_دوره_ماه", "قیمت_پایانی", "EPS_Forward", "Forward_DPS", "ارزش_منصفانه_پایه", "امتیاز_حسابرسی", "امتیاز_تاییدیه_۴گانه"}):
                c.number_format = "#,##0.0"
            if hn != "شتاب_فروش_%":
                apply_signed_font(c, hn, v)
            style_tape_cell(c, hn, v)
    if len(df_ops_all) > 0:
        ws5.auto_filter.ref = f"A3:{lc5}{last_r5}"
        ws5.conditional_formatting.add(f"I4:I{last_r5}", FormulaRule(formula=["AND(ISNUMBER(I4),I4<=5.5)"], fill=fill_green, font=f_green))
        ws5.conditional_formatting.add(f"I4:I{last_r5}", FormulaRule(formula=["AND(ISNUMBER(I4),I4>=12)"], fill=fill_red, font=f_red))
        ws5.conditional_formatting.add(f"P4:P{last_r5}", FormulaRule(formula=["AND(ISNUMBER(P4),P4>=45)"], fill=fill_green, font=f_pos))
        ws5.conditional_formatting.add(f"P4:P{last_r5}", FormulaRule(formula=["AND(ISNUMBER(P4),P4<0)"], fill=fill_red, font=f_neg))
        ws5.conditional_formatting.add(f"AS4:AS{last_r5}", FormulaRule(formula=["AND(ISNUMBER(AS4),AS4>=15)"], fill=fill_green, font=f_pos))
        ws5.conditional_formatting.add(f"AS4:AS{last_r5}", FormulaRule(formula=["AND(ISNUMBER(AS4),AS4<=-15)"], fill=fill_red, font=f_neg))
        ws5.conditional_formatting.add(f"AQ4:AQ{last_r5}", CellIsRule(operator="equal", formula=['"A+"'], fill=fill_green, font=f_green))
        ws5.conditional_formatting.add(f"AR4:AR{last_r5}", CellIsRule(operator="equal", formula=['"✅ مجاز"'], fill=fill_green, font=f_green))
        ws5.conditional_formatting.add(f"AR4:AR{last_r5}", CellIsRule(operator="equal", formula=['"❌ ردشده"'], fill=fill_red, font=f_red))

    # انتقال شیت «بانک کامل کل بازار» به عنوان اولین شیت (شیت ۱)، «سبد منتخب» شیت ۲، «سرمایه‌گذاری‌ها» شیت ۳ و حذف شیت‌های اضافی
    for extra_ws in (ws_cfg, ws3, ws4):
        if extra_ws in wb._sheets:
            wb._sheets.remove(extra_ws)
    wb._sheets.remove(ws5)
    wb._sheets.insert(0, ws5)
    wb.active = 0

    # شیت ۴: تابلوخوانی و جریان پول (تحلیل کامل رفتار بازیگران، تأییدیه چهارگانه و هشدار تله گاوی)
    ws_tape = wb.create_sheet(title="تابلوخوانی و جریان پول")
    h_tape = [
        "رتبه", "نماد", "نام", "صنعت", "قیمت_پایانی", "Forward_PE", "امتیاز_کل",
        "ارزش_معاملات_میلیارد", "نسبت_حجم_به_ماهانه",
        "سرانه_خرید_میلیون", "سرانه_فروش_میلیون", "قدرت_خریدار_حقیقی", "تفسیر_قدرت_خریدار",
        "خالص_ورود_پول_میلیارد", "نسبت_ورود_پول_%", "سهم_خرید_حقیقی_%", "سهم_فروش_حقوقی_%",
        "جایگاه_قیمتی_%", "بازدهی_۶۰_روزه_%", "موقعیت_قیمتی",
        "پایه_۱_موقعیت", "پایه_۲_حجم", "پایه_۳_ورود_پول", "پایه_۴_قدرت_خریدار",
        "امتیاز_تاییدیه_۴گانه", "وضعیت_تابلوخوانی", "هشدار_تله_گاوی",
    ]
    w_tape = {
        **w5,
        "ارزش_معاملات_میلیارد": 14, "نسبت_حجم_به_ماهانه": 13,
        "سرانه_خرید_میلیون": 13, "سرانه_فروش_میلیون": 13, "قدرت_خریدار_حقیقی": 13, "تفسیر_قدرت_خریدار": 20,
        "خالص_ورود_پول_میلیارد": 14, "نسبت_ورود_پول_%": 12, "سهم_خرید_حقیقی_%": 12, "سهم_فروش_حقوقی_%": 12,
        "جایگاه_قیمتی_%": 12, "بازدهی_۶۰_روزه_%": 12, "موقعیت_قیمتی": 18,
        "پایه_۱_موقعیت": 10, "پایه_۲_حجم": 10, "پایه_۳_ورود_پول": 10, "پایه_۴_قدرت_خریدار": 11,
        "امتیاز_تاییدیه_۴گانه": 13, "وضعیت_تابلوخوانی": 23, "هشدار_تله_گاوی": 24,
    }
    h_tape_hidden = {
        "نسبت_ورود_پول_%", "سهم_خرید_حقیقی_%", "بازدهی_۶۰_روزه_%",
        "پایه_۱_موقعیت", "پایه_۲_حجم", "پایه_۳_ورود_پول", "پایه_۴_قدرت_خریدار",
    }
    lc_t = setup_banner(
        ws_tape, h_tape,
        f"تابلوخوانی و جریان پول هوشمند (چارچوب تأییدیه چهارگانه و تشخیص تله گاوی) — {jalali_today}",
        "مرتب‌شده بر اساس امتیاز تأییدیه ۴گانه و خالص ورود پول حقیقی | ستون‌های کمکی ۴ پایه مخفی (Hidden) هستند و فرمول اکسل زنده است",
        w_tape, freeze="C4", hidden_cols=h_tape_hidden,
    )
    tape_sort_df = df_ops_all.copy()
    for sc in ["امتیاز_تاییدیه_۴گانه", "خالص_ورود_پول_میلیارد", "قدرت_خریدار_حقیقی", "امتیاز_کل"]:
        if sc not in tape_sort_df.columns:
            tape_sort_df[sc] = np.nan
    tape_sort_df = tape_sort_df.sort_values(
        by=["امتیاز_تاییدیه_۴گانه", "خالص_ورود_پول_میلیارد", "امتیاز_کل"],
        ascending=[False, False, False],
        na_position="last",
    )
    for idx_t, (_, rd) in enumerate(tape_sort_df.iterrows()):
        rt = 4 + idx_t
        ws_tape.row_dimensions[rt].height = 24
        bg = fill_zebra if idx_t % 2 else fill_white
        sym_v = rd["نماد"]
        for ci, hn in enumerate(h_tape, 1):
            if hn == "رتبه":
                v = idx_t + 1
            elif hn == "نماد":
                v = f'=HYPERLINK("https://codal.ir/ReportList.aspx?search&Symbol={sym_v}", "{sym_v}")'
            elif hn == "قدرت_خریدار_حقیقی":
                v = f'=IF(AND(ISNUMBER(J{rt}),ISNUMBER(K{rt}),K{rt}>0),ROUND(J{rt}/K{rt},2),"—")'
            elif hn == "امتیاز_تاییدیه_۴گانه":
                v = f'=IF(COUNT(U{rt}:X{rt})=4,SUM(U{rt}:X{rt}),"—")'
            else:
                v = rd.get(hn, np.nan)
                if pd.isna(v):
                    v = "—"
            c = ws_tape.cell(row=rt, column=ci, value=v)
            c.border, c.fill = b_cell, bg
            c.font = f_link if hn == "نماد" else (f_bold if hn in {"رتبه", "امتیاز_تاییدیه_۴گانه", "قدرت_خریدار_حقیقی"} else f_data)
            c.alignment = Alignment(horizontal="right" if hn == "نام" else "center", vertical="center")
            if hn == "صنعت" and str(v) in ind_colors:
                c.fill, c.font = PatternFill("solid", fgColor=ind_colors[str(v)]), f_bold
            if hn in {"رتبه", "قیمت_پایانی", "پایه_۱_موقعیت", "پایه_۲_حجم", "پایه_۳_ورود_پول", "پایه_۴_قدرت_خریدار", "امتیاز_تاییدیه_۴گانه"}:
                c.number_format = "#,##0"
            elif hn in {"Forward_PE", "ارزش_معاملات_میلیارد", "نسبت_حجم_به_ماهانه", "قدرت_خریدار_حقیقی", "خالص_ورود_پول_میلیارد"}:
                c.number_format = "#,##0.00"
            elif isinstance(v, (int, float, np.number)):
                c.number_format = "#,##0.0"
            apply_signed_font(c, hn, v)
            style_tape_cell(c, hn, rd.get(hn, v))
    if len(tape_sort_df) > 0:
        last_rt = 3 + len(tape_sort_df)
        ws_tape.auto_filter.ref = f"A3:{lc_t}{last_rt}"
        ws_tape.conditional_formatting.add(f"L4:L{last_rt}", FormulaRule(formula=["AND(ISNUMBER(L4),L4>=1.5)"], fill=fill_green, font=f_green))
        ws_tape.conditional_formatting.add(f"L4:L{last_rt}", FormulaRule(formula=["AND(ISNUMBER(L4),L4<0.85)"], fill=fill_red, font=f_red))
        add_signed_cf(ws_tape, "N", last_rt, with_fill=False)
        ws_tape.conditional_formatting.add(f"Y4:Y{last_rt}", FormulaRule(formula=["AND(ISNUMBER(Y4),Y4=4)"], fill=fill_green, font=f_green))
        ws_tape.conditional_formatting.add(f"Y4:Y{last_rt}", FormulaRule(formula=["AND(ISNUMBER(Y4),Y4=3)"], fill=fill_yellow, font=f_yellow))

    # شیت ۵: راهنمای تفسیر تابلوخوانی (خلاصه ساختاریافته سند tape-reading-and-money-flow.md)
    ws_guide = wb.create_sheet(title="راهنمای تفسیر تابلوخوانی")
    ws_guide.views.sheetView[0].rightToLeft = True
    ws_guide.merge_cells("A1:D1")
    ws_guide["A1"], ws_guide["A1"].font, ws_guide["A1"].fill, ws_guide["A1"].alignment = (
        "راهنمای تحلیلی روان‌شناسی تابلوخوانی و جریان پول (مرجع تفسیر ستون‌های اکسل)",
        f_title, fill_navy, Alignment(horizontal="center", vertical="center"),
    )
    ws_guide.row_dimensions[1].height = 30
    ws_guide.merge_cells("A2:D2")
    ws_guide["A2"], ws_guide["A2"].font, ws_guide["A2"].fill, ws_guide["A2"].alignment = (
        "تابلوخوانی لایه مکمل و مستقل در کنار تحلیل بنیادی است: بنیادی می‌گوید «چه سهمی»، تابلوخوانی می‌گوید «چه زمانی».",
        f_sub, fill_sub, Alignment(horizontal="center", vertical="center"),
    )
    ws_guide.row_dimensions[2].height = 22
    for col_l, width in [("A", 24), ("B", 26), ("C", 34), ("D", 54)]:
        ws_guide.column_dimensions[col_l].width = width

    guide_sections = [
        ("۱. جدول تفسیر سطوح قدرت خریدار حقیقی (سرانه خرید حقیقی ÷ سرانه فروش حقیقی)", [
            ("مقدار شاخص", "مثال عددی", "وضعیت بازار", "تفسیر رفتاری"),
            ("برابر با ۱ (۰٫۸۵ تا ۱٫۱۵)", "۲۰ میلیون به ۲۰ میلیون تومان", "⚪ آتش‌بس موقت", "هیچ نیروی پنهانی در حال جمع‌آوری نیست و کسی با وحشت فرار نمی‌کند."),
            ("بزرگ‌تر از ۱ (۱٫۱۵ تا ۱٫۵)", "۴۰ میلیون به ۲۰ میلیون تومان", "🟢 برتری خریداران", "پول درشت‌تر در حال بلعیدن فروش‌های خرد است."),
            ("اعداد بالاتر (۱٫۵ تا ۳+)", "سرانه خرید ۲ تا ۳ برابر فروش", "🔥 تمرکز شدید پول هوشمند", "نهنگ‌ها در حال جمع‌آوری سهام از دست فروشندگان هیجانی هستند."),
            ("کوچک‌تر از ۰٫۸۵", "نسبت ۰٫۵", "🔴 برتری فروشندگان", "میانگین سرمایه خروجی هر فروشنده سنگین‌تر از سرمایه ورودی خریداران است."),
        ]),
        ("۲. مقایسه سیگنال طلایی (جمع‌آوری) در برابر تله گاوی (کد به کد در سقف)", [
            ("معیار بررسی", "سناریوی الف: جمع‌آوری (اکومولیشن)", "سناریوی ب: تله گاوی (توزیع و خروج)", "نکته عملیاتی در اکسل"),
            ("موقعیت قیمتی", "پس از اصلاح و روی کف حمایتی (جایگاه ≤ ۳۵٪)", "پس از رشد سنگین زیر مقاومت/سقف (جایگاه ≥ ۷۵٪)", "ستون «جایگاه قیمتی %» و «بازدهی ۶۰ روزه %»"),
            ("حجم و سرانه", "جهش حجم نسبت به ماهانه + ورود پول + سرانه خرید بالا", "حجم عجیب + ورود پول ظاهری + فروش سنگین حقوقی", "ستون‌های «نسبت حجم به ماهانه» و «سهم فروش حقوقی %»"),
            ("نتیجه و برچسب", "🌟 سیگنال طلایی (۴ از ۴) — احتمال کد به کد بسیار کم", "🚨 هشدار تله گاوی / کد به کد — خطر تخلیه روی خریداران خرد", "هرگز صرفاً با یک اندیکاتور بدون جایگاه قیمتی وارد نشوید."),
        ]),
        ("۳. چارچوب تأییدیه چهارگانه (۴ پایه امتیازدهی در شیت تابلوخوانی)", [
            ("پایه تأییدیه", "شرط در اکسل", "منطق تحلیلی", "توضیح تکمیلی"),
            ("پایه ۱: موقعیت قیمتی مناسب", "جایگاه قیمتی ≤ ۶۵٪ و بازدهی ۶۰ روزه < ۵۵٪", "تفکیک پول هوشمند در کف از پول احمق (فومو) در سقف", "ورود پول در اوج حباب اغلب تله است."),
            ("پایه ۲: افزایش منطقی حجم", "نسبت حجم به میانگین ۲۰ روزه ≥ ۱٫۵", "تأیید ورود جریان معنادار و خروج از رکود", "حجم بالا به تنهایی جهت را نمی‌گوید اما اهمیت اتفاق را نشان می‌دهد."),
            ("پایه ۳: خالص ورود پول حقیقی", "خالص ورود پول حقیقی ≥ ۰٫۱ میلیارد تومان", "تزریق نقدینگی تازه از اقتصاد خرد به استخر بازار", "معاملات حقوقی به دلیل بازارگردانی/نیاز نقدینگی از قدرت خریدار کنار گذاشته می‌شوند."),
            ("پایه ۴: برتری مطلق سرانه خرید", "قدرت خریدار ≥ ۱٫۵ و سرانه خرید ≥ ۲۰ میلیون", "وزن سرمایه خریداران (وزنه‌برداران) بسیار بیشتر از فروشندگان است", "نشان می‌دهد رد پای سنگین متعلق به پول درشت است نه صدها کد خرد."),
        ]),
        ("۴. هشدار محدودیت‌های الگوریتمی (سفارش‌های کوه یخ / Iceberg Orders)", [
            ("محدودیت", "مکانیسم اثر روی تابلو", "پیامد تحلیلی", "راهکار مکمل"),
            ("ربات‌های الگوریتمی و کوه یخ", "خرد شدن سفارش ۱۰۰ میلیاردی به هزاران سفارش ۵ میلیونی", "سرانه خرید ظاهراً کوچک و شبیه معامله‌گران خرد دیده می‌شود", "همیشه تابلوخوانی را کنار نمودار تکنیکال، روند چندروزه پول و ارزش بنیادی (P/E و P/D) بسنجید."),
        ]),
    ]
    cur_r = 4
    for sec_title, rows_sec in guide_sections:
        ws_guide.merge_cells(f"A{cur_r}:D{cur_r}")
        ws_guide[f"A{cur_r}"] = sec_title
        ws_guide[f"A{cur_r}"].font = f_head
        ws_guide[f"A{cur_r}"].fill = fill_head
        ws_guide[f"A{cur_r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_guide.row_dimensions[cur_r].height = 26
        cur_r += 1
        for r_idx, row_vals in enumerate(rows_sec):
            ws_guide.row_dimensions[cur_r].height = 24 if r_idx == 0 else 32
            for ci, val in enumerate(row_vals, 1):
                cell = ws_guide.cell(row=cur_r, column=ci, value=val)
                cell.border = b_cell
                if r_idx == 0:
                    cell.fill, cell.font = fill_sub, f_bold
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.fill = fill_zebra if r_idx % 2 == 0 else fill_white
                    cell.font = f_bold if ci == 1 else f_data
                    cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            cur_r += 1
        cur_r += 1

    # شیت‌های اختصاصی صنایع مهم (هر صنعت در یک شیت جداگانه)
    major_industries = [
        "پالایشی", "روانکار و قیر", "پتروشیمی", "فلزات اساسی", "کانه‌های فلزی و معدن", "سیمانی",
        "دارویی و پخش", "غذایی و زراعت", "بانکی", "خودرو و قطعات", "شیمیایی",
        "برق و تجهیزات", "لاستیکی",
    ]
    h_ind = [
        "رتبه", "نماد", "نام", "ارزش_بازار_همت", "قیمت_پایانی",
        "Forward_PE", "تخفیف_به_صنعت_%", "درصد_تقسیم_سود_%", "Forward_PD", "بازده_نقدی_%",
        "P_B", "ROE_%", "کیفیت_سود", "شتاب_فروش_%",
        "ارزش_منصفانه_پایه", "RR", "هشدار_بنیادی", "امتیاز_کل",
    ]
    for ind_name in major_industries:
        sub_df = df_ops_all[df_ops_all["صنعت"] == ind_name].sort_values(by=["امتیاز_کل", "ارزش_بازار_همت"], ascending=[False, False]).copy()
        if sub_df.empty:
            continue
        ws_i = wb.create_sheet(title=ind_name[:31])
        ws_i.sheet_state = "hidden"
        h_ind_hidden = {"تخفیف_به_صنعت_%", "ارزش_منصفانه_پایه"}
        lc_i = setup_banner(ws_i, h_ind, f"تحلیل بنیادی صنعت {ind_name} ({len(sub_df)} نماد) — {jalali_today}", "مرتب‌شده بر اساس امتیاز کل | کلیک روی نماد = کدال", w5, freeze="C4", hidden_cols=h_ind_hidden)
        for idx_r, (_, rd) in enumerate(sub_df.iterrows()):
            rr = 4 + idx_r
            ws_i.row_dimensions[rr].height = 25
            bg = fill_zebra if idx_r % 2 else fill_white
            sym_v = rd["نماد"]
            for ci, hn in enumerate(h_ind, 1):
                if hn == "رتبه":
                    v = idx_r + 1
                elif hn == "نماد":
                    v = f'=HYPERLINK("https://codal.ir/ReportList.aspx?search&Symbol={sym_v}", "{sym_v}")'
                else:
                    v = rd[hn]
                    if pd.isna(v):
                        v = "—"
                c = ws_i.cell(row=rr, column=ci, value=v)
                c.border, c.fill = b_cell, bg
                c.font = f_link if hn == "نماد" else (f_bold if hn in {"رتبه", "امتیاز_کل"} else f_data)
                c.alignment = Alignment(horizontal="right" if hn == "نام" else "center", vertical="center")
                if hn in {"رتبه", "قیمت_پایانی", "ارزش_منصفانه_پایه"} and isinstance(v, (int, float, np.number)):
                    c.number_format = "#,##0"
                elif hn in {"ارزش_بازار_همت", "Forward_PE", "Forward_PD", "RR", "P_B", "کیفیت_سود"} and isinstance(v, (int, float, np.number)):
                    c.number_format = "#,##0.00"
                elif hn == "شتاب_فروش_%":
                    style_momentum_cell(c, v)
                elif isinstance(v, (int, float, np.number)):
                    c.number_format = "#,##0.0"
                if hn == "امتیاز_کل" and isinstance(v, (int, float, np.number)) and float(v) >= 70.0:
                    c.fill, c.font = fill_green, f_green
                if hn != "شتاب_فروش_%":
                    apply_signed_font(c, hn, v)
        last_ri = 3 + len(sub_df)
        ws_i.auto_filter.ref = f"A3:{lc_i}{last_ri}"
        ws_i.conditional_formatting.add(f"F4:F{last_ri}", FormulaRule(formula=["AND(ISNUMBER(F4),F4<=5.5)"], fill=fill_green, font=f_green))
        ws_i.conditional_formatting.add(f"F4:F{last_ri}", FormulaRule(formula=["AND(ISNUMBER(F4),F4>=12)"], fill=fill_red, font=f_red))
        ws_i.conditional_formatting.add(f"G4:G{last_ri}", FormulaRule(formula=["AND(ISNUMBER(G4),G4>=15)"], fill=fill_green, font=f_pos))
        ws_i.conditional_formatting.add(f"G4:G{last_ri}", FormulaRule(formula=["AND(ISNUMBER(G4),G4<=-15)"], fill=fill_red, font=f_neg))
        ws_i.conditional_formatting.add(f"L4:L{last_ri}", FormulaRule(formula=["AND(ISNUMBER(L4),L4>=45)"], fill=fill_green, font=f_pos))
        ws_i.conditional_formatting.add(f"L4:L{last_ri}", FormulaRule(formula=["AND(ISNUMBER(L4),L4<0)"], fill=fill_red, font=f_neg))
    try:
        from pathlib import Path
        from portfolio_sheet import add_portfolio_sheet_to_workbook, find_default_portfolio_file, normalize_symbol
        port_file = find_default_portfolio_file([Path.cwd(), Path(__file__).resolve().parent])
        if port_file is not None:
            close_pct_map = {}
            for src_df, col_name in [(df_ops_all, "درصد_پایانی_امروز"), (df_inv_all, "درصد_پایانی_امروز")]:
                if src_df is not None and not src_df.empty and col_name in src_df.columns and "نماد" in src_df.columns:
                    for _, sr in src_df[["نماد", col_name]].dropna(subset=[col_name]).iterrows():
                        ns = normalize_symbol(sr["نماد"])
                        if ns:
                            close_pct_map[ns] = float(sr[col_name])
            if df_tape is not None and not df_tape.empty and "درصد_پایانی_امروز_%" in df_tape.columns and "نماد" in df_tape.columns:
                for _, sr in df_tape[["نماد", "درصد_پایانی_امروز_%"]].dropna(subset=["درصد_پایانی_امروز_%"]).iterrows():
                    ns = normalize_symbol(sr["نماد"])
                    if ns and ns not in close_pct_map:
                        close_pct_map[ns] = float(sr["درصد_پایانی_امروز_%"])
            p_stats = add_portfolio_sheet_to_workbook(
                wb,
                port_file,
                jalali_today=jalali_today,
                close_pct_map=close_pct_map if close_pct_map else None,
                existing_workbook_path=output_path,
                fetch_live_close_pct=False,
            )
            print(f"شیت «پورتفوی من» از فایل {port_file.name} اضافه شد ({p_stats['ops_count']} تولیدی، {p_stats['inv_count']} هلدینگ).")
    except Exception as e:
        print(f"هشدار: افزودن شیت پورتفوی من با خطا مواجه شد: {e}")
    try:
        wb.save(output_path)
        return output_path
    except PermissionError:
        alt_path = output_path.replace(".xlsx", "_updated.xlsx")
        wb.save(alt_path)
        print(f"هشدار: فایل {output_path} در اکسل باز بود؛ خروجی در {alt_path} ذخیره شد.")
        return alt_path

def export_top30_ranking(df_all: pd.DataFrame, updated_syms: list, df_tape: pd.DataFrame | None = None):
    df_calc = df_all.copy()
    numeric_cols = [
        "قیمت_پایانی_0908", "ارزش_معاملات", "طول_دوره_ماه", "کد_بازار", "کد_گروه_بورس",
        "EPS_تابلو", "تعداد_سهام_تابلو", "EPS_دوره_گزارش", "درصد_تقسیم_سود_واقعی",
        "فروش_آبان_1405", "فروش_تجمعی_1405", "فروش_تجمعی_پارسال",
        "سرمایه_میلیون_ریال", "حقوق_مالکانه", "سود_انباشته", "سود_غیرتکرارشونده",
        "درآمد_عملیاتی_دوره", "درآمد_عملیاتی_پارسال", "درآمد_عملیاتی_سال_قبل",
        "سود_عملیاتی_دوره", "سود_عملیاتی_پارسال", "سود_خالص_دوره", "سود_خالص_پارسال",
        "جریان_نقد_عملیاتی", "دارایی_جاری", "بدهی_جاری", "جمع_بدهی", "هزینه_مالی",
        "جمع_دارایی", "سود_تغییر_ارزش_دوره", "حقوق_مالکانه_شرکت_اصلی",
        "بهای_تمام_شده_پرتفوی", "ارزش_بازار_پرتفوی", "بهای_تمام_شده_غیربورسی", "NAV_مستقیم",
        "بهای_تمام_شده_صندوق_شفاف", "ارزش_بازار_صندوق_شفاف", "سپرده_بانکی_پرتفوی",
        "جمع_بهای_تمام_شده_سرمایه_گذاری", "سود_تغییر_ارزش_ماهانه",
    ]
    for col_n in numeric_cols:
        if col_n in df_calc.columns:
            df_calc[col_n] = pd.to_numeric(df_calc[col_n], errors="coerce").astype(float)

    df_calc["صنعت"] = df_calc.apply(classify_industry, axis=1)
    df_calc["وضعیت_گزارش"] = df_calc["عنوان_صورت_مالی"].apply(get_audit_badge)
    df_calc["شتاب_فروش_%"] = df_calc.apply(get_sales_momentum_pct, axis=1)
    df_calc["شتاب_فروش"] = df_calc.apply(get_sales_momentum, axis=1)
    df_calc["امتیاز_حسابرسی"] = np.where(df_calc["وضعیت_گزارش"].str.contains("حسابرسی‌شده", na=False), 100, 60)

    # پاکسازی خطاهای پارس در ارقام کلیدی (اعداد نجومی یا تاریخ به‌جای مبلغ)
    for col_clean in ["سرمایه_میلیون_ریال", "حقوق_مالکانه", "سود_انباشته", "درآمد_عملیاتی_دوره", "درآمد_عملیاتی_پارسال", "درآمد_عملیاتی_سال_قبل", "سود_عملیاتی_دوره", "سود_عملیاتی_پارسال", "سود_خالص_دوره", "سود_خالص_پارسال", "جریان_نقد_عملیاتی", "دارایی_جاری", "بدهی_جاری", "جمع_بدهی", "هزینه_مالی"]:
        if col_clean in df_calc.columns:
            df_calc[col_clean] = np.where(df_calc[col_clean].abs() > 1e11, np.nan, df_calc[col_clean])

    raw_cap = np.where((df_calc["سرمایه_میلیون_ریال"] >= 1000) & (df_calc["سرمایه_میلیون_ریال"] <= 1e11), df_calc["سرمایه_میلیون_ریال"], np.nan)
    implied_cap = np.where((df_calc["سود_خالص_دوره"] > 0) & (df_calc["EPS_دوره_گزارش"] > 0), (df_calc["سود_خالص_دوره"] / df_calc["EPS_دوره_گزارش"]) * 1000.0, np.nan)
    if "تعداد_سهام_تابلو" in df_calc.columns:
        board_cap = np.where(df_calc["تعداد_سهام_تابلو"].notna() & (df_calc["تعداد_سهام_تابلو"] > 1e6), df_calc["تعداد_سهام_تابلو"] / 1000.0, np.nan)
    else:
        board_cap = np.full(len(df_calc), np.nan)

    # اصلاح خطای واحد سرمایه در برخی فایل‌های کدال که به‌جای میلیون ریال به ریال درج شده است (نسبت ≈ ۱۰۰۰)
    raw_cap = np.where(
        pd.notna(raw_cap) & pd.notna(board_cap) & ((raw_cap / board_cap) >= 500.0) & ((raw_cap / board_cap) <= 2000.0),
        raw_cap / 1000.0,
        raw_cap,
    )
    raw_matches_board = pd.notna(raw_cap) & pd.notna(board_cap) & ((raw_cap / board_cap) >= 0.74) & ((raw_cap / board_cap) <= 1.35)
    cap_ratio = raw_cap / implied_cap
    codal_cap = np.where(raw_matches_board, raw_cap, np.where(pd.notna(implied_cap) & ((cap_ratio < 0.70) | (cap_ratio > 1.45) | pd.isna(raw_cap)), implied_cap, raw_cap))

    df_calc["سرمایه_واقعی_میلیون_ریال"] = np.where(pd.notna(board_cap), board_cap, codal_cap)
    df_calc["ضریب_تعدیل_سرمایه"] = np.where(
        pd.notna(board_cap) & pd.notna(codal_cap) & (codal_cap > 0) & ((board_cap / codal_cap > 1.35) | (board_cap / codal_cap < 0.74)),
        codal_cap / board_cap,
        1.0,
    )
    df_calc["ارزش_بازار_همت"] = np.where(
        (df_calc["سرمایه_واقعی_میلیون_ریال"] > 0) & (df_calc["قیمت_پایانی_0908"] > 0),
        ((df_calc["سرمایه_واقعی_میلیون_ریال"] * df_calc["قیمت_پایانی_0908"]) / 1e10).round(2),
        np.nan,
    )

    is_base = (
        ((df_calc["کد_بازار"].notna() & (~df_calc["کد_بازار"].isin([1.0, 2.0]))) if "کد_بازار" in df_calc.columns else False)
        | df_calc["نماد"].isin(BASE_MARKET_SYMBOLS)
    )
    is_fund = df_calc.apply(lambda r: is_fund_symbol(r.get("نماد", ""), r.get("نام", ""), r.get("کد_گروه_بورس", "")), axis=1).values
    base_pool = df_calc[(~is_base) & (~is_fund)].copy()

    # نگهداری کلیه نمادهای غیرسرمایه‌گذاری بورس و فرابورس (از جمله زیان‌ده‌ها و بدون گزارش) در بانک کامل کل بازار
    ops = base_pool[base_pool["صنعت"] != "سرمایه‌گذاری"].copy()
    valid_period = ops["طول_دوره_ماه"].isin([3.0, 6.0, 9.0, 12.0])
    has_price = ops["قیمت_پایانی_0908"].notna() & (ops["قیمت_پایانی_0908"] > 0)

    # شاخص‌های بنیادی فاز ۲: رشد، حاشیه سود، کیفیت سود، ROE، P/B، P/S و انباشته
    ann_factor = np.where(valid_period, 12.0 / ops["طول_دوره_ماه"], np.nan)
    non_rec = ops["سود_غیرتکرارشونده"] if "سود_غیرتکرارشونده" in ops.columns else pd.Series(np.nan, index=ops.index)
    has_heavy_non_rec = non_rec.notna() & (non_rec > 0) & (ops["سود_خالص_دوره"] > 0) & (non_rec >= 0.35 * ops["سود_خالص_دوره"])
    eff_net_period = np.where(has_heavy_non_rec, np.maximum(ops["سود_خالص_دوره"] - non_rec, 0.0), ops["سود_خالص_دوره"])
    ann_net = eff_net_period * ann_factor
    ann_rev = ops["درآمد_عملیاتی_دوره"] * ann_factor

    f_cum_cur = np.where(ops["فروش_تجمعی_1405"].apply(_is_jalali_date_num), np.nan, ops["فروش_تجمعی_1405"]).astype(float)
    f_cum_prv = np.where(ops["فروش_تجمعی_پارسال"].apply(_is_jalali_date_num), np.nan, ops["فروش_تجمعی_پارسال"]).astype(float)
    f_cum_prv_pos = np.where(f_cum_prv > 0, f_cum_prv, np.nan)
    sg = np.where((f_cum_cur > 0) & (f_cum_prv > 0), np.round((f_cum_cur - f_cum_prv_pos) / f_cum_prv_pos * 100.0, 1), np.nan)
    ops["رشد_فروش_ماهانه_%"] = np.where((sg >= -99.0) & (sg <= 1000.0), sg, np.nan)

    rg = np.where((ops["درآمد_عملیاتی_دوره"] > 0) & (ops["درآمد_عملیاتی_پارسال"] > 0), ((ops["درآمد_عملیاتی_دوره"] - ops["درآمد_عملیاتی_پارسال"]) / ops["درآمد_عملیاتی_پارسال"] * 100.0).round(1), np.nan)
    ops["رشد_درآمد_عملیاتی_%"] = np.where((rg >= -99.0) & (rg <= 1000.0), rg, np.nan)

    ng = np.where(ops["سود_خالص_پارسال"] > 0, ((ops["سود_خالص_دوره"] - ops["سود_خالص_پارسال"]) / ops["سود_خالص_پارسال"] * 100.0).round(1), np.nan)
    ops["رشد_سود_خالص_%"] = np.where((ng >= -99.0) & (ng <= 1000.0), ng, np.nan)

    is_fin = ops["صنعت"].isin(["بانکی", "بیمه و لیزینگ"])
    op_margin = np.where((~is_fin) & (ops["درآمد_عملیاتی_دوره"] > 0) & ops["سود_عملیاتی_دوره"].notna(), (ops["سود_عملیاتی_دوره"] / ops["درآمد_عملیاتی_دوره"] * 100.0).round(1), np.nan)
    ops["حاشیه_سود_عملیاتی_%"] = np.where((op_margin >= -100.0) & (op_margin <= 100.0), op_margin, np.nan)

    net_to_rev = np.where(ops["درآمد_عملیاتی_دوره"] > 0, ops["سود_خالص_دوره"] / ops["درآمد_عملیاتی_دوره"], np.nan)
    raw_qual = np.where((~is_fin) & (ops["سود_خالص_دوره"] > 0) & ops["سود_عملیاتی_دوره"].notna() & (pd.isna(net_to_rev) | (net_to_rev >= 0.01)), (ops["سود_عملیاتی_دوره"] / ops["سود_خالص_دوره"]).round(2), np.nan)
    op_qual_clean = np.where((raw_qual >= -5.0) & (raw_qual <= 15.0), raw_qual, np.nan)

    # فاز ۳: جریان نقد عملیاتی (CFO)، کیفیت سود دوگانه (عملیاتی + نقدی) و سلامت ترازنامه (ریسک بدهی)
    cfo_arr = ops["جریان_نقد_عملیاتی"].to_numpy(dtype=float) if "جریان_نقد_عملیاتی" in ops.columns else np.full(len(ops), np.nan)
    net_cur_arr = ops["سود_خالص_دوره"].to_numpy(dtype=float)
    net_cur_pos = np.where(net_cur_arr > 0, net_cur_arr, np.nan)
    cfo_to_net_raw = np.where((~is_fin.to_numpy(dtype=bool)) & pd.notna(cfo_arr) & (net_cur_arr > 0), cfo_arr / net_cur_pos, np.nan)
    cfo_to_net = np.where(pd.notna(cfo_to_net_raw), np.round(np.clip(cfo_to_net_raw, -2.0, 3.0), 2), np.nan)
    ops["نسبت_نقد_به_سود"] = cfo_to_net
    ops["کیفیت_سود"] = np.where(
        (~is_fin.to_numpy(dtype=bool)) & pd.notna(op_qual_clean) & pd.notna(cfo_to_net),
        np.round(0.65 * op_qual_clean + 0.35 * np.clip(cfo_to_net, -0.5, 1.5), 2),
        op_qual_clean,
    )

    ca_arr = ops["دارایی_جاری"].to_numpy(dtype=float) if "دارایی_جاری" in ops.columns else np.full(len(ops), np.nan)
    cl_arr = ops["بدهی_جاری"].to_numpy(dtype=float) if "بدهی_جاری" in ops.columns else np.full(len(ops), np.nan)
    cl_pos = np.where(cl_arr > 0, cl_arr, np.nan)
    curr_ratio_raw = np.where((~is_fin.to_numpy(dtype=bool)) & (ca_arr > 0) & (cl_arr > 0), ca_arr / cl_pos, np.nan)
    ops["نسبت_جاری"] = np.where(pd.notna(curr_ratio_raw), np.round(np.clip(curr_ratio_raw, 0.0, 15.0), 2), np.nan)

    fin_cost_arr = ops["هزینه_مالی"].to_numpy(dtype=float) if "هزینه_مالی" in ops.columns else np.full(len(ops), np.nan)
    fin_cost_pos = np.where(fin_cost_arr > 0, fin_cost_arr, np.nan)
    op_prof_arr = ops["سود_عملیاتی_دوره"].to_numpy(dtype=float)
    int_cov_raw = np.where((~is_fin.to_numpy(dtype=bool)) & pd.notna(op_prof_arr) & (fin_cost_arr > 0), op_prof_arr / fin_cost_pos, np.nan)
    ops["پوشش_هزینه_مالی"] = np.where(pd.notna(int_cov_raw), np.round(np.clip(int_cov_raw, -10.0, 50.0), 1), np.nan)

    debt_arr = ops["جمع_بدهی"].to_numpy(dtype=float) if "جمع_بدهی" in ops.columns else np.full(len(ops), np.nan)
    eq_arr = ops["حقوق_مالکانه"].to_numpy(dtype=float)
    assets_est = np.where((debt_arr > 0) & (eq_arr > 0), debt_arr + eq_arr, np.nan)
    ops["نسبت_بدهی_%"] = np.where(pd.notna(assets_est), np.round((debt_arr / assets_est) * 100.0, 1), np.nan)

    ops["ROE_%"] = np.where((ops["حقوق_مالکانه"] > 0) & pd.notna(ann_net), (ann_net / ops["حقوق_مالکانه"] * 100.0).round(1), np.nan)
    pb_raw = np.where((ops["حقوق_مالکانه"] > 0) & ops["ارزش_بازار_همت"].notna(), ((ops["ارزش_بازار_همت"] * 1e7) / ops["حقوق_مالکانه"]).round(2), np.nan)
    ops["P_B"] = np.where((pb_raw > 0) & (pb_raw <= 50.0), pb_raw, np.nan)
    ps_raw = np.where((ann_rev > 0) & ops["ارزش_بازار_همت"].notna(), ((ops["ارزش_بازار_همت"] * 1e7) / ann_rev).round(2), np.nan)
    ops["P_S"] = np.where((ps_raw > 0) & (ps_raw <= 50.0), ps_raw, np.nan)
    ret_ratio = np.where(ops["سود_انباشته"].notna() & (ops["سرمایه_واقعی_میلیون_ریال"] > 0), (ops["سود_انباشته"] / ops["سرمایه_واقعی_میلیون_ریال"] * 100.0).round(1), np.nan)
    ops["نسبت_انباشته_به_سرمایه_%"] = np.where(np.abs(ret_ratio) <= 10000.0, ret_ratio, np.nan)

    # فاز ۳: موتور چندگانه و دقیق برآورد EPS_Forward (ترکیب فروش ماهانه + TTM فصلی‌زدایی‌شده + میاندوره تعدیل‌شده)
    # در صورت افزایش سرمایه اخیر، کمینه بین EPS گزارش‌شده (تعدیل‌شده) و (سود خالص دوره / سرمایه فعلی) گرفته می‌شود
    # تا هم افزایش سرمایه‌ها دقیق تعدیل شوند و هم سهم منافع فاقد حق کنترل (تلفیقی) حفظ شود.
    cap_real = ops["سرمایه_واقعی_میلیون_ریال"].to_numpy(dtype=float)
    cap_real_pos = np.where(cap_real > 0, cap_real, np.nan)
    eps_from_net = np.where(
        (eff_net_period > 0) & (cap_real > 0),
        (eff_net_period / cap_real_pos) * 1000.0,
        np.nan,
    )
    eps_from_rep = np.where(
        ops["EPS_دوره_گزارش"].notna() & (ops["EPS_دوره_گزارش"] > 0),
        ops["EPS_دوره_گزارش"] * ops["ضریب_تعدیل_سرمایه"],
        np.nan,
    )
    is_cons_stmt = ops["عنوان_صورت_مالی"].astype(str).str.contains("تلفیقی", na=False).to_numpy(dtype=bool)
    # در صورت مالی شرکت اصلی (غیرتلفیقی)، EPS باید منطبق با سود خالص تقسیم بر سرمایه فعلی باشد؛
    # فقط در صورت مالی تلفیقی، کمتر بودن EPS گزارش‌شده نشانه کسر سهم منافع فاقد حق کنترل است.
    rep_matches_net = pd.notna(eps_from_rep) & pd.notna(eps_from_net) & (eps_from_net > 0) & ((eps_from_rep / np.where(eps_from_net > 0, eps_from_net, np.nan)) >= 0.85) & ((eps_from_rep / np.where(eps_from_net > 0, eps_from_net, np.nan)) <= 1.20)
    eps_period_eff = np.where(
        has_heavy_non_rec,
        eps_from_net,
        np.where(
            is_cons_stmt & pd.notna(eps_from_rep) & pd.notna(eps_from_net),
            np.minimum(eps_from_rep, eps_from_net),
            np.where(
                pd.notna(eps_from_net) & (~rep_matches_net),
                eps_from_net,
                np.where(pd.notna(eps_from_rep) & pd.notna(eps_from_net), np.minimum(eps_from_rep, eps_from_net), np.where(pd.notna(eps_from_rep), eps_from_rep, eps_from_net)),
            ),
        ),
    )
    profitable = valid_period & has_price & (ops["سود_خالص_دوره"] > 0) & pd.notna(eps_period_eff) & (eps_period_eff > 0) & (~ops["نماد"].isin(UNADJUSTED_SPLITS))
    # کیفیت سود به‌صورت مستقل در ستون «کیفیت سود»، «امتیاز کیفیت» (وزن ۱۲٪)، «هشدار بنیادی» و «وضعیت فیلتر» اعمال می‌شود؛
    # کاهش مصنوعی EPS بر مبنای OCF میاندوره‌ای باعث تورم کاذب Forward P/E (تا ۳ برابر) می‌شد و حذف شد.
    qual_adj = np.ones(len(ops), dtype=float)
    mom_adj = np.where(ops["شتاب_فروش_%"].notna(), 1.0 + np.clip(ops["شتاب_فروش_%"] / 100.0, -0.25, 0.35) * 0.25, 1.0)

    # استخراج دقیق تعداد ماه‌های سپری‌شده از سال مالی در گزارش فروش ماهانه (پشتیبانی از همه سال‌های مالی)
    int_ym = ops["عنوان_صورت_مالی"].apply(_extract_jalali_ym)
    mon_ym = ops["عنوان_ماهانه"].apply(_extract_jalali_ym) if "عنوان_ماهانه" in ops.columns else pd.Series([(np.nan, np.nan)] * len(ops), index=ops.index)
    d_i_arr = ops["طول_دوره_ماه"].to_numpy(dtype=float)
    diff_m = np.array([
        ((ym_m[0] - ym_i[0]) * 12 + (ym_m[1] - ym_i[1])) if (pd.notna(ym_i[0]) and pd.notna(ym_m[0])) else np.nan
        for ym_i, ym_m in zip(int_ym, mon_ym)
    ], dtype=float)
    valid_diff = pd.notna(diff_m) & (diff_m >= -2) & (diff_m <= 14) & valid_period.to_numpy(dtype=bool)
    m_elapsed = np.where(valid_diff, ((d_i_arr + diff_m - 1.0) % 12.0) + 1.0, np.nan)

    # ۱) برآوردگر خطی تعدیل‌شده با کیفیت سود (eps_linear)
    eps_linear = np.where(profitable, eps_period_eff * ann_factor * qual_adj, np.nan)

    # ۲) برآوردگر فصلی‌زدایی‌شده TTM × رشد نقطه‌به‌نقطه سود (eps_ttm_yoy)
    eps_tablo_arr = ops["EPS_تابلو"].to_numpy(dtype=float) if "EPS_تابلو" in ops.columns else np.full(len(ops), np.nan)
    net_prv_arr = ops["سود_خالص_پارسال"].to_numpy(dtype=float)
    net_prv_pos = np.where(net_prv_arr > 0, net_prv_arr, np.nan)
    yoy_net_g = np.where((eff_net_period > 0) & (net_prv_arr > 0), (eff_net_period - net_prv_pos) / net_prv_pos, np.nan)
    sg_arr = ops["رشد_فروش_ماهانه_%"].to_numpy(dtype=float)
    eps_lin_pos = np.where(eps_linear > 0, eps_linear, np.nan)
    tablo_ratio_lin = np.where(pd.notna(eps_tablo_arr) & (eps_tablo_arr > 0) & pd.notna(eps_lin_pos), eps_tablo_arr / eps_lin_pos, np.nan)
    tablo_consistent = (
        profitable.to_numpy(dtype=bool)
        & pd.notna(tablo_ratio_lin)
        & (tablo_ratio_lin >= 0.25)
        & np.where(d_i_arr < 12.0, tablo_ratio_lin <= 60.0, tablo_ratio_lin <= 3.50)
    )
    damped_yoy_g = np.where(
        d_i_arr == 12.0,
        np.where(pd.notna(sg_arr), np.clip(sg_arr / 100.0, -0.35, 0.80) * 0.70, 0.0),
        np.where(pd.notna(yoy_net_g), np.clip(yoy_net_g, -0.60, 0.80) * 0.65, 0.0),
    )
    eps_ttm_yoy = np.where(tablo_consistent, eps_tablo_arr * (1.0 + damped_yoy_g) * qual_adj, np.nan)

    # ۳) برآوردگر مبتنی بر فروش ماهانه (Run-Rate چندماهه اخیر + رشد نقطه‌به‌نقطه فروش) × حاشیه سود خالص تعدیل‌شده با روند حاشیه عملیاتی
    f_last = np.where(ops["فروش_آبان_1405"].apply(_is_jalali_date_num), np.nan, ops["فروش_آبان_1405"]).astype(float)
    rev_cur_arr = ops["درآمد_عملیاتی_دوره"].to_numpy(dtype=float)
    rev_prv_arr = ops["درآمد_عملیاتی_پارسال"].to_numpy(dtype=float)
    rev_prev_fy = ops["درآمد_عملیاتی_سال_قبل"].to_numpy(dtype=float) if "درآمد_عملیاتی_سال_قبل" in ops.columns else np.full(len(ops), np.nan)
    op_cur_arr = ops["سود_عملیاتی_دوره"].to_numpy(dtype=float)
    op_prv_arr = ops["سود_عملیاتی_پارسال"].to_numpy(dtype=float)
    rev_cur_pos = np.where(rev_cur_arr > 0, rev_cur_arr, np.nan)
    rev_prv_pos = np.where(rev_prv_arr > 0, rev_prv_arr, np.nan)
    ann_rev_arr = ann_rev.to_numpy(dtype=float)
    ann_rev_pos = np.where(ann_rev_arr > 0, ann_rev_arr, np.nan)

    # الف) برآورد فروش سالانه به روش Run-Rate (فاز ۲: استخراج میانگین چند ماه پس از آخرین گزارش میاندوره‌ای برای حذف نویز تک‌ماه)
    diff_m_pos = np.where(valid_diff & (diff_m >= 2.0) & (d_i_arr < 12.0), diff_m, np.nan)
    post_int_avg = np.where(
        pd.notna(diff_m_pos) & (f_cum_cur > rev_cur_arr) & (rev_cur_arr > 0),
        (f_cum_cur - rev_cur_arr) / diff_m_pos,
        np.nan,
    )
    f_last_pos = np.where(f_last > 0, f_last, np.nan)
    post_int_ok = pd.notna(post_int_avg) & pd.notna(f_last_pos) & ((post_int_avg / f_last_pos) >= 0.35) & ((post_int_avg / f_last_pos) <= 2.80)
    m_prev_cnt = np.where(m_elapsed >= 2.0, m_elapsed - 1.0, np.nan)
    avg_prev_m = np.where((m_elapsed >= 2.0) & (f_cum_cur > f_last) & (f_last > 0), (f_cum_cur - f_last) / m_prev_cnt, np.nan)
    monthly_rate = np.where(
        post_int_ok,
        0.50 * f_last + 0.50 * post_int_avg,
        np.where(
            (m_elapsed == 1.0) & (f_last > 0),
            f_last,
            np.where(
                pd.notna(avg_prev_m),
                0.60 * f_last + 0.40 * avg_prev_m,
                np.where((m_elapsed >= 1.0) & (f_cum_cur > 0), f_cum_cur / np.where(m_elapsed >= 1.0, m_elapsed, np.nan), np.nan),
            ),
        ),
    )
    rev_runrate = np.where(
        (~is_fin.to_numpy(dtype=bool)) & (f_cum_cur > 0) & pd.notna(m_elapsed) & pd.notna(monthly_rate),
        f_cum_cur + monthly_rate * (12.0 - m_elapsed),
        np.nan,
    )
    # تطبیق مقیاس در صورت مالی تلفیقی که فروش ماهانه فقط مربوط به شرکت اصلی است (مثل کاوان/غصینو/پارتا/عالیس)
    scope_mismatch = (
        is_cons_stmt
        & (d_i_arr < 12.0)
        & valid_diff
        & (diff_m >= 0.0)
        & ((d_i_arr + diff_m) <= 12.0)
        & (rev_cur_arr > 0)
        & (f_cum_cur > 0)
        & (f_cum_cur < 0.75 * rev_cur_arr)
    )
    est_standalone_int = np.where(scope_mismatch & (m_elapsed > 0), f_cum_cur * (d_i_arr / np.where(m_elapsed > 0, m_elapsed, np.nan)), np.nan)
    cons_scale = np.where(
        scope_mismatch & pd.notna(est_standalone_int) & (est_standalone_int > 0),
        np.clip(rev_cur_arr / np.where(est_standalone_int > 0, est_standalone_int, np.nan), 1.0, 5.0),
        1.0,
    )
    rev_runrate_eff = np.where(pd.notna(rev_runrate), rev_runrate * cons_scale, np.nan)

    # ب) برآورد فروش سالانه فصلی‌زدایی‌شده با نسبت فروش تجمعی امسال به مشابه پارسال (و پایه دقیق کل سال قبل در صورت وجود)
    raw_yoy_ratio = np.where((f_cum_cur > 0) & (f_cum_prv > 0) & pd.notna(sg_arr), f_cum_cur / f_cum_prv_pos, np.nan)
    yoy_sales_ratio = np.where(pd.notna(raw_yoy_ratio), np.clip(raw_yoy_ratio, 0.30, 8.0), np.nan)
    rev_yoy = np.where(
        (~is_fin.to_numpy(dtype=bool)) & pd.notna(yoy_sales_ratio) & (d_i_arr == 12.0) & (rev_cur_arr > 0),
        rev_cur_arr * yoy_sales_ratio,
        np.where(
            (~is_fin.to_numpy(dtype=bool)) & pd.notna(yoy_sales_ratio) & (d_i_arr < 12.0) & (rev_prev_fy > 0),
            rev_prev_fy * yoy_sales_ratio,
            np.where(
                (~is_fin.to_numpy(dtype=bool)) & pd.notna(yoy_sales_ratio) & (d_i_arr < 12.0) & (rev_prv_arr > 0),
                (rev_prv_arr * ann_factor) * yoy_sales_ratio,
                np.nan,
            ),
        ),
    )

    # کنترل منطقی برآورد YoY: فروش کل سال هرگز نمی‌تواند کمتر از فروش تحقق‌یافته فعلی باشد؛
    # در شرکت‌های با جهش ساختاری ظرفیت یا پایه نامتجانس پارسال (نسبت > ۳.۵ برابر یا افت شدید نسبت به Run-Rate)، برآورد Run-Rate مبنای اصلی است،
    # اما فصلی‌بودن طبیعی نیمه دوم سال (با نسبت YoY معقول) در ماه‌های ابتدایی و میانی سال حفظ می‌شود.
    yoy_below_realized = (~scope_mismatch) & (f_cum_cur > 0) & pd.notna(m_elapsed) & (
        np.where(m_elapsed < 12.0, rev_yoy <= f_cum_cur, rev_yoy < f_cum_cur * 0.98)
    )
    rev_rr_pos = np.where(rev_runrate_eff > 0, rev_runrate_eff, np.nan)
    yoy_ratio_to_rr = np.where(pd.notna(rev_yoy) & pd.notna(rev_rr_pos), rev_yoy / rev_rr_pos, np.nan)
    yoy_divergent = pd.notna(yoy_ratio_to_rr) & (
        ((m_elapsed >= 5.0) & (yoy_ratio_to_rr < 0.65))
        | ((m_elapsed >= 10.0) & (yoy_ratio_to_rr > 1.80))
    )
    yoy_regime_shift = pd.notna(raw_yoy_ratio) & ((raw_yoy_ratio > 3.50) | (raw_yoy_ratio < 0.30))
    rev_yoy_valid = np.where(
        pd.notna(rev_yoy) & (~yoy_below_realized) & (~(pd.notna(rev_runrate_eff) & (yoy_divergent | yoy_regime_shift))),
        rev_yoy,
        np.nan,
    )

    # ترکیب پویای Run-Rate و YoY بر اساس تعداد ماه‌های سپری‌شده از سال مالی + کنترل تطابق واحد
    w_rr = np.where(
        m_elapsed >= 12.0, 1.00,
        np.where(m_elapsed >= 9.0, 0.85,
        np.where(m_elapsed >= 5.0, 0.65, 0.50)),
    )
    fwd_rev_raw = np.where(
        pd.notna(rev_runrate_eff) & pd.notna(rev_yoy_valid),
        w_rr * rev_runrate_eff + (1.0 - w_rr) * rev_yoy_valid,
        np.where(pd.notna(rev_runrate_eff), rev_runrate_eff, rev_yoy_valid),
    )
    rev_scale_ok = pd.notna(fwd_rev_raw) & pd.notna(ann_rev_pos) & ((fwd_rev_raw / ann_rev_pos) >= 0.35) & ((fwd_rev_raw / ann_rev_pos) <= 3.0)
    fwd_rev = np.where(rev_scale_ok, fwd_rev_raw, np.nan)

    # حاشیه سود خالص تعدیل‌شده با لحاظ روند حاشیه سود عملیاتی (فاز ۱)
    # در صورت تغییر معنادار (>۳٪) حاشیه سود عملیاتی، وزن حاشیه دوره جدید به ۸۵٪ افزایش می‌یابد تا بهبود یا افت حاشیه سود سریعاً لحاظ شود
    curr_net_m = np.where((eff_net_period > 0) & (rev_cur_arr > 0), eff_net_period / rev_cur_pos, np.nan)
    prev_net_m = np.where((net_prv_arr > 0) & (rev_prv_arr > 0), net_prv_arr / rev_prv_pos, np.nan)
    curr_op_m = np.where(pd.notna(op_cur_arr) & (rev_cur_arr > 0), op_cur_arr / rev_cur_pos, np.nan)
    prev_op_m = np.where(pd.notna(op_prv_arr) & (rev_prv_arr > 0), op_prv_arr / rev_prv_pos, np.nan)
    margin_shifted = pd.notna(curr_op_m) & pd.notna(prev_op_m) & (np.abs(curr_op_m - prev_op_m) > 0.03)
    w_curr_m = np.where(margin_shifted, 0.85, 0.70)
    blended_net_m = np.where(pd.notna(curr_net_m) & pd.notna(prev_net_m), w_curr_m * curr_net_m + (1.0 - w_curr_m) * prev_net_m, curr_net_m)
    fwd_net_m = np.where(pd.notna(blended_net_m), np.clip(blended_net_m * qual_adj, 0.01, 0.75), np.nan)
    minority_factor = np.where(
        is_cons_stmt & pd.notna(eps_from_rep) & pd.notna(eps_from_net) & (eps_from_net > 0),
        np.clip(eps_from_rep / np.where(eps_from_net > 0, eps_from_net, np.nan), 0.30, 1.0),
        1.0,
    )
    eps_rev_runrate = np.where(
        profitable.to_numpy(dtype=bool) & pd.notna(fwd_rev) & pd.notna(fwd_net_m) & (cap_real > 0),
        (fwd_rev * fwd_net_m / cap_real_pos) * 1000.0 * minority_factor,
        np.nan,
    )

    # وزن‌دهی کاملاً آینده‌نگر (Pure Forward — فاز ۱):
    # برای گزارش‌های ۶، ۹ و ۱۲ ماهه دارای فروش ماهانه معتبر، وزن TTM صفر است تا هیچ تأخیر گذشته‌نگر وارد نشود؛
    # از TTM فصلی‌زدایی‌شده فقط برای گزارش ۳ ماهه (رفع تله فصلی) و شرکت‌های بدون فروش ماهانه (بانک/بیمه/خدماتی) استفاده می‌شود.
    has_rev_e = pd.notna(eps_rev_runrate) & (eps_rev_runrate > 0)
    has_ttm_e = pd.notna(eps_ttm_yoy) & (eps_ttm_yoy > 0)
    has_lin_e = pd.notna(eps_linear) & (eps_linear > 0)
    is_12m_fresh_sales = (d_i_arr == 12.0) & valid_diff & (diff_m >= 2.0)
    is_6m_step_change = (d_i_arr == 6.0) & post_int_ok & pd.notna(fwd_rev) & pd.notna(ann_rev_pos) & (np.abs((fwd_rev / ann_rev_pos) - 1.0) >= 0.30)

    # تشخیص شرکت‌های با فصلی‌بودن شدید نیمه دوم / هلدینگ‌های سودتقسیمی فصل چهارم (مثل نیشکر، سفارس، تبرک، فزر، بفجر، فخوز):
    # در گزارش‌های میاندوره‌ای که EPS تابلو (TTM واقعی) بیش از ۲.۲ برابر برآورد خطی و فروش میاندوره‌ای است،
    # بسط خطی حاشیه سود فصل کم‌سود منجر به P/E کاذب ۱۰۰ تا ۳۵۰ می‌شود؛ لذا TTM تعدیل‌شده با رشد نقطه‌به‌نقطه لنگر اصلی است.
    eps_rev_pos = np.where(has_rev_e, eps_rev_runrate, np.nan)
    is_heavy_seasonal = (
        (d_i_arr < 12.0)
        & has_ttm_e
        & pd.notna(tablo_ratio_lin)
        & (tablo_ratio_lin > 2.20)
        & np.where(has_rev_e, (eps_tablo_arr / eps_rev_pos) > 2.20, True)
    )

    w_rev = np.where(
        is_heavy_seasonal,
        0.15,
        np.where(d_i_arr == 3.0, 0.50, np.where(d_i_arr == 6.0, np.where(is_6m_step_change, 0.85, 0.75), np.where(d_i_arr == 9.0, 0.65, np.where(is_12m_fresh_sales, 0.85, 0.50)))),
    )
    w_ttm = np.where(
        is_heavy_seasonal,
        0.85,
        np.where(
            has_rev_e,
            np.where(d_i_arr == 3.0, 0.35, 0.0),
            np.where(d_i_arr == 3.0, 0.55, np.where(d_i_arr == 6.0, 0.45, np.where(d_i_arr == 9.0, 0.25, 0.20))),
        ),
    )
    w_lin = np.where(
        is_heavy_seasonal,
        np.where(has_rev_e, 0.0, 0.15),
        np.where(
            has_rev_e,
            np.where(d_i_arr == 3.0, 0.15, np.where(d_i_arr == 6.0, np.where(is_6m_step_change, 0.15, 0.25), np.where(d_i_arr == 9.0, 0.35, np.where(is_12m_fresh_sales, 0.15, 0.50)))),
            np.where(d_i_arr == 3.0, 0.45, np.where(d_i_arr == 6.0, 0.55, np.where(d_i_arr == 9.0, 0.75, 0.80))),
        ),
    )

    w_rev_eff = np.where(has_rev_e, w_rev, 0.0)
    w_ttm_eff = np.where(has_ttm_e, w_ttm, 0.0)
    w_lin_eff = np.where(has_lin_e, w_lin, 0.0)
    w_sum = w_rev_eff + w_ttm_eff + w_lin_eff
    w_sum_pos = np.where(w_sum > 0, w_sum, np.nan)

    eps_blended = (
        np.where(has_rev_e, eps_rev_runrate, 0.0) * w_rev_eff
        + np.where(has_ttm_e, eps_ttm_yoy, 0.0) * w_ttm_eff
        + np.where(has_lin_e, eps_linear, 0.0) * w_lin_eff
    ) / w_sum_pos
    # در صورت نبود فروش ماهانه معتبر، از تعدیل ملایم شتاب فروش استفاده شود (بدون دوباره‌شماری)
    eps_final_prof = np.where(has_rev_e, eps_blended, eps_blended * mom_adj)

    has_eps_tablo = ("EPS_تابلو" in ops.columns) & has_price & ops["EPS_تابلو"].notna() & (ops["EPS_تابلو"] > 0) if "EPS_تابلو" in ops.columns else np.zeros(len(ops), dtype=bool)
    used_tablo_fallback = (~profitable) & has_eps_tablo & (ops["سود_خالص_دوره"].isna() | (ops["سود_خالص_دوره"] > 0))
    ops["EPS_Forward"] = np.where(profitable & pd.notna(eps_final_prof), np.round(eps_final_prof, 0), np.where(used_tablo_fallback, ops["EPS_تابلو"].round(0), np.nan))
    ops["روش_برآورد_EPS"] = np.where(
        used_tablo_fallback, "EPS تابلو (TTM)",
        np.where(
            profitable & has_rev_e & (w_ttm_eff == 0.0), "آینده‌نگر خالص (فروش+میاندوره)",
            np.where(
                profitable & is_heavy_seasonal, "فصلی‌زدایی (TTM+فروش)",
                np.where(
                    profitable & has_rev_e & has_ttm_e, "ترکیبی ۳ماهه (فروش+TTM)",
                    np.where(profitable & has_ttm_e, "TTM فصلی‌زدایی + میاندوره", np.where(profitable, "میاندوره تعدیل‌شده", "—")),
                ),
            ),
        ),
    )
    # شاخص اطمینان برآورد (فاز ۲): بررسی همخوانی برآورد فروش ماهانه و میاندوره و نبود سود غیرتکرارشونده/کیفیت پایین
    rev_lin_ratio = np.where(has_rev_e & has_lin_e, eps_rev_runrate / eps_lin_pos, np.nan)
    rev_lin_aligned = pd.notna(rev_lin_ratio) & (rev_lin_ratio >= 0.65) & (rev_lin_ratio <= 1.35)
    low_qual_flag = (~is_fin.to_numpy(dtype=bool)) & ops["کیفیت_سود"].notna().to_numpy(dtype=bool) & (ops["کیفیت_سود"].to_numpy(dtype=float) < 0.55)
    ops["اطمینان_برآورد"] = np.where(
        (~profitable) & (~used_tablo_fallback), "—",
        np.where(
            used_tablo_fallback | has_heavy_non_rec.to_numpy(dtype=bool) | low_qual_flag | ((d_i_arr == 3.0) & (~has_rev_e)),
            "🔴 پایین",
            np.where(
                (d_i_arr >= 6.0) & has_rev_e & rev_lin_aligned,
                "🟢 بالا",
                "🟡 متوسط",
            ),
        ),
    )
    raw_fwd_pe = np.where(ops["EPS_Forward"] > 0, (ops["قیمت_پایانی_0908"] / ops["EPS_Forward"]).round(2), np.nan)
    extreme_pe_flag = pd.notna(raw_fwd_pe) & (raw_fwd_pe > 100.0)
    ops["Forward_PE"] = np.where(extreme_pe_flag, np.nan, raw_fwd_pe)
    ind_med_pe = ops.groupby("صنعت")["Forward_PE"].transform(lambda s: s[(s > 0) & (s <= 50)].median())
    disc_raw = np.where((ops["Forward_PE"] > 0) & (ind_med_pe > 0), ((ind_med_pe - ops["Forward_PE"]) / ind_med_pe * 100.0).round(1), np.nan)
    ops["تخفیف_به_صنعت_%"] = np.where(pd.notna(disc_raw), np.clip(disc_raw, -200.0, 99.0), np.nan)

    # فاز ۳: به‌روزرسانی ROE به ROE_Forward (بر مبنای EPS_Forward جدید به‌جای سود خطی قدیمی)
    fwd_net_implied = np.where((ops["EPS_Forward"] > 0) & (cap_real > 0), (ops["EPS_Forward"] / 1000.0) * cap_real, np.nan)
    eq_pos = np.where(eq_arr > 0, eq_arr, np.nan)
    roe_fwd = np.where((eq_arr > 0) & pd.notna(fwd_net_implied), np.round((fwd_net_implied / eq_pos) * 100.0, 1), ops["ROE_%"])
    ops["ROE_%"] = np.where(pd.notna(roe_fwd) & (roe_fwd >= -200.0) & (roe_fwd <= 500.0), roe_fwd, ops["ROE_%"])

    high_debt_risk = (~is_fin.to_numpy(dtype=bool)) & ops["نسبت_جاری"].notna().to_numpy(dtype=bool) & (ops["نسبت_جاری"].to_numpy(dtype=float) < 0.85) & ops["پوشش_هزینه_مالی"].notna().to_numpy(dtype=bool) & (ops["پوشش_هزینه_مالی"].to_numpy(dtype=float) < 2.0)
    neg_cfo_risk = (~is_fin.to_numpy(dtype=bool)) & pd.notna(cfo_to_net) & (cfo_to_net < 0.0)
    ops["هشدار_بنیادی"] = np.where(
        used_tablo_fallback, "⚠️ برمبنای EPS تابلو",
        np.where(~valid_period, "⚠️ بدون گزارش معتبر",
        np.where(ops["سود_خالص_دوره"].isna() | (ops["سود_خالص_دوره"] <= 0) | pd.isna(eps_period_eff) | (eps_period_eff <= 0), "⚠️ زیان‌ده / بدون EPS",
        np.where(extreme_pe_flag, "⚠️ سود ناچیز (P/E غیرمعنادار)",
        np.where(has_heavy_non_rec, "⚠️ سود غیرتکرارشونده",
        np.where(high_debt_risk, "⚠️ ریسک بدهی و نقدینگی",
        np.where(neg_cfo_risk, "⚠️ جریان نقد عملیاتی منفی",
        np.where((~is_fin) & ops["کیفیت_سود"].notna() & (ops["کیفیت_سود"] < 0.55), "⚠️ سود غیرعملیاتی",
        np.where((~is_fin) & ops["کیفیت_سود"].notna() & (ops["کیفیت_سود"] > 3.0), "⚠️ هزینه مالی سنگین",
        np.where(ops["سود_انباشته"].notna() & (ops["سود_انباشته"] < 0), "⚠️ زیان انباشته",
        np.where(ops["طول_دوره_ماه"] == 3.0, "⚠️ گزارش ۳ ماهه", "✅ باکیفیت"))))))))))
    )

    # فاز ۱: برآورد دقیق Forward DPS و Forward P/D با لحاظ توان قانونی تقسیم سود، جریان نقد عملیاتی و ارزش زمانی مجمع
    has_loss = ops["سود_انباشته"].notna() & (ops["سود_انباشته"] < 0)
    low_ret = ops["سود_انباشته"].notna() & (ops["سرمایه_واقعی_میلیون_ریال"] > 0) & ((ops["سود_انباشته"] / ops["سرمایه_واقعی_میلیون_ریال"]) < 0.10)
    ind_payout = ops["صنعت"].map(lambda x: INDUSTRY_VALUATION.get(x, (6.0, 4.0, 0.70))[2])
    est_payout = np.where(has_loss, 0.10, np.where(low_ret & (ops["صنعت"] != "بانکی"), np.minimum(ind_payout, 0.45), ind_payout))
    est_payout = np.where((~is_fin) & ops["کیفیت_سود"].notna() & (ops["کیفیت_سود"] < 0.55), est_payout * 0.65, est_payout)
    if "درصد_تقسیم_سود_واقعی" in ops.columns:
        has_actual_div = ops["درصد_تقسیم_سود_واقعی"].notna() & (ops["درصد_تقسیم_سود_واقعی"] >= 0) & (ops["درصد_تقسیم_سود_واقعی"] <= 100)
        actual_payout = np.where(has_loss, np.minimum(ops["درصد_تقسیم_سود_واقعی"] / 100.0, 0.10), ops["درصد_تقسیم_سود_واقعی"] / 100.0)
        payout = np.where(has_actual_div, actual_payout, np.clip(est_payout, 0.05, 0.90))
    else:
        payout = np.clip(est_payout, 0.05, 0.90)
    # حفظ دقیق درصد تقسیم سود واقعی مجمع کدال بدون کاهش مصنوعی جریان نقد میاندوره‌ای
    # (تأثیر جریان نقد عملیاتی به‌طور مستقل در ستون «کیفیت سود» با وزن ۱۲٪ و «هشدار بنیادی» لحاظ شده است)
    payout_adj = np.clip(payout, 0.0, 1.0)
    # کنترل سقف قانونی تقسیم سود (سود قابل تخصیص = ۹۵٪ سود برآوردی + سود/زیان انباشته هر سهم)
    ret_eps = np.where(ops["سود_انباشته"].notna() & (cap_real > 0), (ops["سود_انباشته"].to_numpy(dtype=float) / cap_real_pos) * 1000.0, np.nan)
    eps_fwd_arr = ops["EPS_Forward"].to_numpy(dtype=float)
    raw_dps = np.where(eps_fwd_arr > 0, eps_fwd_arr * payout_adj, np.nan)
    legal_cap_dps = np.where(pd.notna(ret_eps) & (ret_eps < 0) & (eps_fwd_arr > 0), np.maximum(0.0, eps_fwd_arr * 0.95 + ret_eps), np.nan)
    final_dps = np.where(pd.notna(legal_cap_dps), np.minimum(raw_dps, legal_cap_dps), raw_dps)
    ops["Forward_DPS"] = np.where(eps_fwd_arr > 0, np.round(final_dps, 0), np.nan)
    eps_fwd_pos = np.where(eps_fwd_arr > 0, eps_fwd_arr, np.nan)
    ops["درصد_تقسیم_سود_%"] = np.where(eps_fwd_arr > 0, np.round(np.clip(ops["Forward_DPS"].to_numpy(dtype=float) / eps_fwd_pos, 0.0, 1.0) * 100.0, 1), np.nan)
    raw_fwd_pd = np.where(has_price & (ops["Forward_DPS"] > 0), (ops["قیمت_پایانی_0908"] / ops["Forward_DPS"]).round(2), np.nan)
    ops["Forward_PD"] = np.where(pd.notna(raw_fwd_pd) & (raw_fwd_pd <= 150.0) & (~extreme_pe_flag), raw_fwd_pd, np.nan)
    ops["بازده_نقدی_%"] = np.where(has_price & ops["Forward_DPS"].notna(), ((ops["Forward_DPS"] / ops["قیمت_پایانی_0908"]) * 100.0).round(1), np.nan)
    # ارزش زمانی مجمع (تنزیل ماهانه ۲.۵٪ تا تاریخ تخمینی مجمع = ۳.۵ ماه پس از پایان سال مالی)
    months_to_agm = np.where(pd.notna(m_elapsed), np.clip((12.0 - m_elapsed) + 3.5, 1.5, 13.5), 6.0)
    pv_dps = np.where(ops["Forward_DPS"] > 0, ops["Forward_DPS"].to_numpy(dtype=float) / np.power(1.025, months_to_agm), np.nan)
    ops["بازده_نقدی_موثر_%"] = np.where(has_price & pd.notna(pv_dps), np.round((pv_dps / ops["قیمت_پایانی_0908"].to_numpy(dtype=float)) * 100.0, 1), np.nan)

    # فاز ۲: ارزش منصفانه پویا (Dynamic Industry P/E + تعدیل کیفیت/رشد PEG + ترکیب بازده نقدی و ارزش دفتری)
    fair_pe_base = ops["صنعت"].map(lambda x: INDUSTRY_VALUATION.get(x, (6.0, 4.0, 0.70))[0]).to_numpy(dtype=float)
    bear_pe_base = ops["صنعت"].map(lambda x: INDUSTRY_VALUATION.get(x, (6.0, 4.0, 0.70))[1]).to_numpy(dtype=float)
    ind_med_pe_arr = ind_med_pe.to_numpy(dtype=float)
    ind_pe_clamped = np.where(pd.notna(ind_med_pe_arr) & (ind_med_pe_arr > 0), np.clip(ind_med_pe_arr, fair_pe_base * 0.65, fair_pe_base * 1.35), fair_pe_base)
    dyn_fair_pe_raw = 0.60 * fair_pe_base + 0.40 * ind_pe_clamped

    # تعدیل ±۱۲٪ مضرب منصفانه بر اساس برتری ROE و رشد فروش شرکت نسبت به میانه صنعت خود
    ind_med_roe = ops.groupby("صنعت")["ROE_%"].transform("median").to_numpy(dtype=float)
    ind_med_sg = ops.groupby("صنعت")["رشد_فروش_ماهانه_%"].transform("median").to_numpy(dtype=float)
    roe_arr = ops["ROE_%"].to_numpy(dtype=float)
    roe_edge = np.where(pd.notna(roe_arr) & pd.notna(ind_med_roe), np.clip((roe_arr - ind_med_roe) / 100.0, -0.15, 0.15), 0.0)
    sg_edge = np.where(pd.notna(sg_arr) & pd.notna(ind_med_sg), np.clip((sg_arr - ind_med_sg) / 200.0, -0.15, 0.15), 0.0)
    peg_mult = np.clip(1.0 + 0.45 * roe_edge + 0.45 * sg_edge, 0.88, 1.12)
    dyn_fair_pe = np.round(dyn_fair_pe_raw * peg_mult, 2)
    ind_bear_clamped = np.where(pd.notna(ind_med_pe_arr) & (ind_med_pe_arr > 0), np.clip(ind_med_pe_arr * 0.72, bear_pe_base * 0.65, bear_pe_base * 1.30), bear_pe_base)
    dyn_bear_pe = np.round(0.60 * bear_pe_base + 0.40 * ind_bear_clamped, 2)
    ops["ضریب_منصفانه_پویا"] = dyn_fair_pe
    ops["ضریب_بدبینانه_پویا"] = dyn_bear_pe

    bvps = np.where((ops["حقوق_مالکانه"] > 0) & (cap_real > 0), (ops["حقوق_مالکانه"].to_numpy(dtype=float) / cap_real_pos) * 1000.0, np.nan)
    val_pe = np.where(eps_fwd_arr > 0, eps_fwd_arr * dyn_fair_pe, np.nan)
    val_ddm_raw = np.where((ops["Forward_DPS"] > 0) & (ops["درصد_تقسیم_سود_%"] >= 50.0), ops["Forward_DPS"].to_numpy(dtype=float) / 0.28, np.nan)
    val_ddm = np.where(pd.notna(val_ddm_raw) & pd.notna(val_pe), np.clip(val_ddm_raw, val_pe * 0.50, val_pe * 1.40), np.nan)
    is_bank = (ops["صنعت"] == "بانکی").to_numpy(dtype=bool)
    ops["ارزش_منصفانه_پایه"] = np.where(
        eps_fwd_arr > 0,
        np.where(
            is_bank & pd.notna(bvps),
            np.round(0.50 * val_pe + 0.50 * (bvps * 1.15), 0),
            np.where(pd.notna(val_ddm), np.round(0.80 * val_pe + 0.20 * val_ddm, 0), np.round(val_pe, 0)),
        ),
        np.nan,
    )
    bear_pe_val = np.where(eps_fwd_arr > 0, eps_fwd_arr * 0.85 * dyn_bear_pe, np.nan)
    solvent_bv = pd.notna(bvps) & (bvps > 0) & (ops["نسبت_بدهی_%"].isna().to_numpy(dtype=bool) | (ops["نسبت_بدهی_%"].to_numpy(dtype=float) < 75.0))
    bv_floor = np.where(solvent_bv & pd.notna(bear_pe_val), np.minimum(bvps * 0.85, bear_pe_val * 1.15), np.nan)
    ops["کف_بدبینانه"] = np.where(
        eps_fwd_arr > 0,
        np.where(pd.notna(bv_floor), np.round(0.85 * bear_pe_val + 0.15 * bv_floor, 0), np.round(bear_pe_val, 0)),
        np.nan,
    )
    ops["سقف_خرید_مجاز"] = np.where(ops["EPS_Forward"] > 0, np.minimum((ops["ارزش_منصفانه_پایه"] + 3.0 * ops["کف_بدبینانه"]) / 4.0, ops["EPS_Forward"] * 4.95).round(0), np.nan)
    ops["فاصله_تا_سقف_%"] = np.where(has_price & ops["سقف_خرید_مجاز"].notna(), (((ops["سقف_خرید_مجاز"] - ops["قیمت_پایانی_0908"]) / ops["قیمت_پایانی_0908"]) * 100.0).round(1), np.nan)
    ops["پتانسیل_رشد_%"] = np.where(has_price & ops["ارزش_منصفانه_پایه"].notna(), (((ops["ارزش_منصفانه_پایه"] - ops["قیمت_پایانی_0908"]) / ops["قیمت_پایانی_0908"]) * 100.0).round(1), np.nan)
    ops["ریسک_افت_%"] = np.where(has_price & ops["کف_بدبینانه"].notna(), np.maximum(((ops["قیمت_پایانی_0908"] - ops["کف_بدبینانه"]) / ops["قیمت_پایانی_0908"]) * 100.0, 5.0).round(1), np.nan)
    ops["RR"] = np.where(ops["پتانسیل_رشد_%"].notna() & (ops["ریسک_افت_%"] > 0), (ops["پتانسیل_رشد_%"] / ops["ریسک_افت_%"]).round(2), np.nan)

    # فاز ۴: امتیازدهی ترکیبی (۶۰٪ رتبه کل بازار + ۴۰٪ رتبه درون‌صنعتی) برای جلوگیری از اجحاف بین صنایع با حاشیه سود متفاوت
    def hybrid_score(s: pd.Series, inverse: bool = False, missing_val: float = 50.0) -> pd.Series:
        valid = s.dropna()
        if valid.empty:
            return pd.Series(missing_val, index=s.index)
        mkt_rank = s.rank(pct=True, ascending=not inverse) * 100.0
        ind_cnt = s.groupby(ops["صنعت"]).transform("count")
        ind_rank = s.groupby(ops["صنعت"]).rank(pct=True, ascending=not inverse) * 100.0
        combined = np.where(ind_cnt >= 5, 0.60 * mkt_rank + 0.40 * ind_rank, mkt_rank)
        return pd.Series(combined, index=s.index).fillna(missing_val)

    payout_sc = np.where(ops["درصد_تقسیم_سود_%"].isna(), 0.0, np.where(ops["درصد_تقسیم_سود_%"] >= 75.0, 100.0, (ops["درصد_تقسیم_سود_%"] / 75.0) * 60.0))
    q = ops["کیفیت_سود"]
    qual_sc = np.where(q.isna(), 50.0, np.where(q < 0, 0.0, np.where(q < 0.8, (q / 0.8) * 100.0, np.where(q <= 1.5, 100.0, np.maximum(10.0, 100.0 - (q - 1.5) * 10.0)))))

    # امتیاز سلامت مالی و توان نقدی پرداخت سود مجمع (ترکیب نسبت جاری، پوشش هزینه مالی و نسبت بدهی)
    cr_arr = ops["نسبت_جاری"].to_numpy(dtype=float)
    ic_arr = ops["پوشش_هزینه_مالی"].to_numpy(dtype=float)
    dr_arr = ops["نسبت_بدهی_%"].to_numpy(dtype=float)
    cr_sc = np.where(pd.notna(cr_arr), np.clip((cr_arr - 0.5) / 1.5 * 100.0, 0.0, 100.0), 55.0)
    ic_sc = np.where(pd.notna(ic_arr), np.clip(ic_arr / 8.0 * 100.0, 0.0, 100.0), 65.0)
    dr_sc = np.where(pd.notna(dr_arr), np.clip((85.0 - dr_arr) / 55.0 * 100.0, 0.0, 100.0), 55.0)
    health_sc = np.where(is_fin.to_numpy(dtype=bool), 65.0, np.round(0.45 * cr_sc + 0.30 * ic_sc + 0.25 * dr_sc, 1))

    ops["امتیاز_PE"] = hybrid_score(ops["Forward_PE"], inverse=True, missing_val=0.0).round(1)
    ops["امتیاز_PD"] = hybrid_score(ops["Forward_PD"], inverse=True, missing_val=0.0).round(1)
    ops["امتیاز_تقسیم_سود"] = np.round(payout_sc, 1)
    ops["امتیاز_سلامت_مالی"] = health_sc
    ops["امتیاز_رشد_فروش"] = hybrid_score(ops["رشد_فروش_ماهانه_%"]).round(1)
    ops["امتیاز_شتاب"] = hybrid_score(ops["شتاب_فروش_%"]).round(1)
    ops["امتیاز_رشد_سود"] = hybrid_score(ops["رشد_سود_خالص_%"]).round(1)
    ops["امتیاز_ROE"] = hybrid_score(ops["ROE_%"]).round(1)
    ops["امتیاز_حاشیه"] = hybrid_score(ops["حاشیه_سود_عملیاتی_%"]).round(1)
    ops["امتیاز_کیفیت"] = np.round(qual_sc, 1)

    # امتیاز کل بهینه‌شده برای استراتژی «خرید سهم ارزان + گرفتن سود نقدی سنگین مجمع» (بدون دوباره‌شماری R/R)
    ops["امتیاز_کل"] = (
        0.18 * ops["امتیاز_PE"]
        + 0.18 * ops["امتیاز_PD"]
        + 0.08 * ops["امتیاز_تقسیم_سود"]
        + 0.08 * ops["امتیاز_سلامت_مالی"]
        + 0.07 * ops["امتیاز_رشد_فروش"]
        + 0.07 * ops["امتیاز_شتاب"]
        + 0.06 * ops["امتیاز_رشد_سود"]
        + 0.08 * ops["امتیاز_ROE"]
        + 0.05 * ops["امتیاز_حاشیه"]
        + 0.12 * ops["امتیاز_کیفیت"]
        + 0.03 * ops["امتیاز_حسابرسی"]
    ).round(1)

    # فیلتر نقدشوندگی واقعی (فاز ۴) + ریسک بدهی + کیفیت سود + سقف ۳ نماد در هر صنعت
    # اگر ارزش معاملات به دلیل بسته بودن بازار صفر ثبت شده باشد، از آخرین روز معاملاتی تابلوخوانی پر می‌شود
    if df_tape is None:
        df_tape = tr.load_cached_tape_reading()
    if df_tape is not None and not df_tape.empty and "ارزش_معاملات_میلیارد" in df_tape.columns:
        tape_val_map = (
            df_tape.dropna(subset=["ارزش_معاملات_میلیارد"])
            .drop_duplicates(subset=["نماد"], keep="first")
            .set_index("نماد")["ارزش_معاملات_میلیارد"]
            .to_dict()
        )
        tape_rials = ops["نماد"].map(lambda s: tape_val_map.get(s, np.nan)) * 1e10
        if "ارزش_معاملات" not in ops.columns:
            ops["ارزش_معاملات"] = tape_rials
        else:
            ops["ارزش_معاملات"] = np.where(
                ops["ارزش_معاملات"].notna() & (ops["ارزش_معاملات"] > 0),
                ops["ارزش_معاملات"],
                np.where(tape_rials.notna() & (tape_rials > 0), tape_rials, ops["ارزش_معاملات"]),
            )

    qual_ok = is_fin | ops["کیفیت_سود"].isna() | (ops["کیفیت_سود"] >= 0.50)
    eps_ratio_ok = True if "EPS_تابلو" not in ops.columns else (ops["EPS_تابلو"].isna() | (ops["EPS_تابلو"] <= 0) | ((ops["EPS_Forward"] / ops["EPS_تابلو"]) <= 2.8))
    if "ارزش_معاملات" not in ops.columns:
        liq_ok = True
    else:
        zero_ratio = float((ops["ارزش_معاملات"].fillna(0) <= 0).mean())
        if zero_ratio > 0.50:
            # بازار در زمان دریافت داده بسته بوده (اکثر نمادها صفر هستند)؛ از حذف کل سبد جلوگیری کن
            liq_ok = ops["ارزش_معاملات"].isna() | (ops["ارزش_معاملات"] <= 0) | (ops["ارزش_معاملات"] >= MIN_DAILY_TURNOVER_RIALS)
        else:
            liq_ok = ops["ارزش_معاملات"].isna() | (ops["ارزش_معاملات"] >= MIN_DAILY_TURNOVER_RIALS)
    strict_ops = ops[
        profitable & eps_ratio_ok & liq_ok & (~high_debt_risk) & (ops["طول_دوره_ماه"].isin([6.0, 9.0, 12.0]))
        & qual_ok & (ops["Forward_PE"] > 0) & (ops["Forward_PE"] <= 6.5) & (ops["Forward_PD"] > 0) & (ops["Forward_PD"] <= 7.0)
        & (ops["درصد_تقسیم_سود_%"] >= 70.0)
    ].sort_values(by=["امتیاز_کل", "ارزش_بازار_همت"], ascending=[False, False])
    capped_ops = strict_ops.groupby("صنعت", group_keys=False).head(MAX_PER_INDUSTRY).sort_values(by=["امتیاز_کل", "ارزش_بازار_همت"], ascending=[False, False]).head(30).copy()
    capped_ops = capped_ops.rename(columns={"قیمت_پایانی_0908": "قیمت_پایانی"})
    capped_ops.insert(0, "رتبه", range(1, len(capped_ops) + 1))

    ops_all = ops.sort_values(by=["امتیاز_کل", "ارزش_بازار_همت"], ascending=[False, False]).rename(columns={"قیمت_پایانی_0908": "قیمت_پایانی"}).copy()
    ops_all.insert(0, "رتبه", range(1, len(ops_all) + 1))

    inv_all = base_pool[base_pool["صنعت"] == "سرمایه‌گذاری"].copy()
    for _c in [
        "بهای_تمام_شده_غیربورسی", "بهای_تمام_شده_صندوق_شفاف", "ارزش_بازار_صندوق_شفاف",
        "سپرده_بانکی_پرتفوی", "جمع_بهای_تمام_شده_سرمایه_گذاری", "سود_تغییر_ارزش_ماهانه",
        "جمع_دارایی", "سود_تغییر_ارزش_دوره", "حقوق_مالکانه_شرکت_اصلی",
    ]:
        if _c not in inv_all.columns:
            inv_all[_c] = np.nan

    # محاسبه دقیق تعدیل زمان‌بندی ارزش منصفانه (ΔFV) بین تاریخ ترازنامه و تاریخ گزارش ماهانه
    inv_int_ym = inv_all["عنوان_صورت_مالی"].apply(_extract_jalali_ym)
    inv_mon_ym = inv_all["عنوان_ماهانه"].apply(_extract_jalali_ym) if "عنوان_ماهانه" in inv_all.columns else pd.Series([(np.nan, np.nan)] * len(inv_all), index=inv_all.index)
    inv_diff_m = np.array([
        ((ym_m[0] - ym_i[0]) * 12 + (ym_m[1] - ym_i[1])) if (pd.notna(ym_i[0]) and pd.notna(ym_m[0])) else np.nan
        for ym_i, ym_m in zip(inv_int_ym, inv_mon_ym)
    ], dtype=float)
    inv_di = inv_all["طول_دوره_ماه"].to_numpy(dtype=float)
    fv_m_arr = inv_all["سود_تغییر_ارزش_ماهانه"].to_numpy(dtype=float)
    fv_i_arr = inv_all["سود_تغییر_ارزش_دوره"].to_numpy(dtype=float)
    same_fy = pd.notna(inv_diff_m) & (inv_diff_m > 0) & np.isin(inv_di, [3.0, 6.0, 9.0]) & ((inv_di + inv_diff_m) <= 12.0)
    next_fy = pd.notna(inv_diff_m) & (inv_diff_m > 0) & (inv_di == 12.0) & (inv_diff_m <= 12.0)
    delta_fv_arr = np.where(
        same_fy & pd.notna(fv_m_arr) & pd.notna(fv_i_arr),
        fv_m_arr - fv_i_arr,
        np.where(next_fy & pd.notna(fv_m_arr), fv_m_arr, 0.0),
    )
    inv_all["_delta_fv"] = delta_fv_arr

    lc_s = inv_all["بهای_تمام_شده_پرتفوی"].fillna(0.0).clip(lower=0.0).to_numpy(dtype=float)
    lmv_s = inv_all["ارزش_بازار_پرتفوی"].fillna(0.0).clip(lower=0.0).to_numpy(dtype=float)
    pfc_s = inv_all["بهای_تمام_شده_صندوق_شفاف"].fillna(0.0).clip(lower=0.0).to_numpy(dtype=float)
    pfmv_s = inv_all["ارزش_بازار_صندوق_شفاف"].fillna(0.0).clip(lower=0.0).to_numpy(dtype=float)
    dep_s = inv_all["سپرده_بانکی_پرتفوی"].fillna(0.0).clip(lower=0.0).to_numpy(dtype=float)
    uc_s = inv_all["بهای_تمام_شده_غیربورسی"].fillna(0.0).clip(lower=0.0).to_numpy(dtype=float)
    sum_tot_s = inv_all["جمع_بهای_تمام_شده_سرمایه_گذاری"].to_numpy(dtype=float)

    mkt_cost_s = lc_s + pfc_s
    mkt_mv_s = lmv_s + pfmv_s
    total_surplus_s = (mkt_mv_s - mkt_cost_s) + delta_fv_arr
    gross_inv_cost_s = np.where(
        pd.notna(sum_tot_s) & (sum_tot_s > 0),
        np.maximum(sum_tot_s, mkt_cost_s + dep_s + uc_s),
        mkt_cost_s + dep_s + uc_s,
    )

    inv_all["NAV_هر_سهم"] = inv_all.apply(compute_nav_per_share, axis=1).round(0)
    inv_all["P_NAV"] = np.where(inv_all["NAV_هر_سهم"] > 0, (inv_all["قیمت_پایانی_0908"] / inv_all["NAV_هر_سهم"]).round(2), np.nan)
    inv_all["مازاد_بورسی_همت"] = np.where(mkt_mv_s > 0, np.round(total_surplus_s / 1e7, 2), np.nan)

    # وزن بورسی همگن بر مبنای بهای تمام‌شده کل سرمایه‌گذاری‌ها (سهام بورسی + صندوق/اوراق قیمت‌دار + سپرده بانکی)
    inv_all["وزن_بورسی_%"] = np.where(
        gross_inv_cost_s > 0,
        np.round(np.clip((mkt_cost_s + dep_s) / gross_inv_cost_s * 100.0, 0.0, 100.0), 1),
        np.nan,
    )

    # پشتوانه شفاف NAV: سهم دارایی‌های قیمت‌دار روز و سپرده بانکی از کل دارایی‌های تعدیل‌شده ترازنامه
    tot_assets_s = inv_all["جمع_دارایی"].to_numpy(dtype=float)
    fallback_assets_s = inv_all["حقوق_مالکانه"].fillna(0.0).to_numpy(dtype=float) + inv_all["جمع_بدهی"].fillna(0.0).to_numpy(dtype=float)
    eff_assets_s = np.where(pd.notna(tot_assets_s) & (tot_assets_s > 0), tot_assets_s, np.where(fallback_assets_s > 0, fallback_assets_s, np.nan))
    gross_nav_assets_s = eff_assets_s + total_surplus_s
    inv_all["پشتوانه_شفاف_NAV_%"] = np.where(
        (mkt_mv_s > 0) & pd.notna(gross_nav_assets_s) & (gross_nav_assets_s > 0),
        np.round(np.clip((mkt_mv_s + dep_s) / gross_nav_assets_s * 100.0, 0.0, 100.0), 1),
        np.nan,
    )

    # تشخیص دقیق تلفیقی واقعی (فقط اگر ترازنامه شرکت اصلی در فایل نباشد و حقوق مالکانه تلفیقی باشد)
    is_cons_only = inv_all["حقوق_مالکانه_شرکت_اصلی"].eq(0.0).to_numpy(dtype=bool)
    stale_bs = pd.notna(inv_diff_m) & (inv_diff_m > 6.0)
    wc_arr = inv_all["وزن_بورسی_%"].fillna(0.0).to_numpy(dtype=float)
    wa_arr = np.where(inv_all["پشتوانه_شفاف_NAV_%"].notna(), inv_all["پشتوانه_شفاف_NAV_%"].to_numpy(dtype=float), wc_arr)

    inv_all["اطمینان_NAV"] = np.where(
        inv_all["NAV_هر_سهم"].isna(), "⏳ ناقص",
        np.where(
            is_cons_only, "🔴 تلفیقی",
            np.where(
                (wc_arr >= 72.0) & (wa_arr >= 72.0) & (~stale_bs), "🟢 بالا",
                np.where(((wc_arr >= 40.0) & (wa_arr >= 45.0)) | (wa_arr >= 75.0), "🟡 متوسط", "🟠 غیربورسی"),
            ),
        ),
    )

    pnav_arr = inv_all["P_NAV"].to_numpy(dtype=float)
    price_i = inv_all["قیمت_پایانی_0908"].to_numpy(dtype=float)
    nav_i = inv_all["NAV_هر_سهم"].to_numpy(dtype=float)
    mcap_i = inv_all["ارزش_بازار_همت"].fillna(0.5).to_numpy(dtype=float)
    fair_i = np.where(nav_i > 0, np.round(nav_i * 0.85, 0), np.nan)
    pnav_sc = np.where(pd.notna(pnav_arr), np.where(pnav_arr < 0.25, 60.0, np.clip((1.15 - pnav_arr) / 0.65 * 100.0, 0.0, 100.0)), np.nan)
    conf_sc = inv_all["اطمینان_NAV"].map({"🟢 بالا": 100.0, "🟡 متوسط": 70.0, "🟠 غیربورسی": 30.0, "🔴 تلفیقی": 25.0}).fillna(0.0).to_numpy(dtype=float)
    up_i = np.where(nav_i > 0, ((fair_i - price_i) / np.maximum(price_i, 1.0)) * 100.0, np.nan)
    dn_i = np.where(nav_i > 0, np.maximum(((price_i - nav_i * 0.55) / np.maximum(price_i, 1.0)) * 100.0, 5.0), np.nan)
    rr_i = np.where(pd.notna(up_i) & pd.notna(dn_i), np.round(up_i / dn_i, 2), np.nan)
    rr_sc = np.where(pd.notna(rr_i), np.clip(rr_i / 6.0 * 100.0, 0.0, 100.0), 0.0)
    size_sc = np.clip((np.log10(np.maximum(mcap_i, 0.5)) + 0.3) / 3.0 * 100.0, 0.0, 100.0)
    inv_all["امتیاز_کل_P_NAV"] = np.where(
        pd.notna(pnav_sc),
        np.round(0.55 * pnav_sc + 0.20 * conf_sc + 0.15 * rr_sc + 0.10 * size_sc, 1),
        np.nan,
    )
    inv_all = inv_all.sort_values(by=["امتیاز_کل_P_NAV", "P_NAV", "ارزش_بازار_همت"], ascending=[False, True, False], na_position="last").copy()

    _, today_j = get_date_window(days_back=0)
    # ثبت تاریخچه برآوردهای EPS برای سنجش دقت و کالیبراسیون آینده (فاز ۳)
    try:
        hist_cols = ["تاریخ_جلالی", "نماد", "صنعت", "طول_دوره_ماه", "عنوان_صورت_مالی", "قیمت_پایانی", "EPS_Forward", "Forward_PE", "روش_برآورد_EPS", "اطمینان_برآورد"]
        snap_df = ops_all[ops_all["EPS_Forward"].notna()][["نماد", "صنعت", "طول_دوره_ماه", "عنوان_صورت_مالی", "قیمت_پایانی", "EPS_Forward", "Forward_PE", "روش_برآورد_EPS", "اطمینان_برآورد"]].copy()
        snap_df.insert(0, "تاریخ_جلالی", today_j)
        if os.path.exists(HISTORY_FILE):
            old_h = pd.read_csv(HISTORY_FILE)
            old_h = old_h[old_h["تاریخ_جلالی"] != today_j]
            hist_out = pd.concat([old_h, snap_df], ignore_index=True)
        else:
            hist_out = snap_df
        hist_out[hist_cols].to_csv(HISTORY_FILE, index=False, encoding="utf-8-sig")
    except Exception:
        pass
    # اتصال لایه مستقل تابلوخوانی و جریان پول (بدون هیچ تغییری در فرمول‌ها و امتیازهای بنیادی)
    if df_tape is None:
        df_tape = tr.load_cached_tape_reading()
    if df_tape is not None and not df_tape.empty:
        tape_merge_cols = [c for c in df_tape.columns if c == "نماد" or c not in ops_all.columns]
        tape_clean = df_tape[tape_merge_cols].drop_duplicates(subset=["نماد"], keep="first")
        ops_all = ops_all.merge(tape_clean, on="نماد", how="left")
        capped_ops = capped_ops.merge(tape_clean, on="نماد", how="left")

    saved_path = save_final_workbook(capped_ops, inv_all, ops_all, TOP30_EXCEL, today_j, updated_syms, df_tape=df_tape)
    print(f"فایل اکسل نهایی ({saved_path}) همراه با شیت‌های تابلوخوانی و راهنما با موفقیت ساخته شد.")
    summary = "\n".join([f"{r['رتبه']}. {r['نماد']} ({r['صنعت']}) | P/E: {r['Forward_PE']} | P/D: {r['Forward_PD']}" for _, r in capped_ops.head(10).iterrows()])
    send_to_telegram(TOP30_EXCEL, f"گزارش روزانه بورس ({today_j}):\n{summary}")

# ==============================================================================
# اجرای چرخه اصلی به‌روزرسانی روزانه
# ==============================================================================
def run_daily_update(offline: bool = False, reparse: bool = False, days_back: int = 7, refresh_all: bool = False, only_new: bool = False):
    source_csv = None
    if os.path.exists(MASTER_LATEST):
        source_csv = MASTER_LATEST
    elif os.path.exists(INITIAL_MASTER):
        source_csv = INITIAL_MASTER
    else:
        csv_cands = sorted(glob.glob("Codal_Parsed_Numbers_*.csv"), key=os.path.getmtime, reverse=True)
        if csv_cands:
            source_csv = csv_cands[0]

    base_cols = [
        "نماد", "نام", "قیمت_پایانی_0908", "ارزش_معاملات",
        "عنوان_ماهانه", "عنوان_صورت_مالی", "طول_دوره_ماه",
        "فروش_آبان_1405", "فروش_تجمعی_1405", "فروش_تجمعی_پارسال",
        "درآمد_عملیاتی_دوره", "درآمد_عملیاتی_پارسال",
        "سود_عملیاتی_دوره", "سود_عملیاتی_پارسال",
        "سود_خالص_دوره", "سود_خالص_پارسال",
        "سرمایه_میلیون_ریال", "EPS_دوره_گزارش",
    ]
    if source_csv:
        df_master = pd.read_csv(source_csv)
    else:
        if offline:
            raise FileNotFoundError(
                f"هیچ فایل پایه ({MASTER_LATEST} یا {INITIAL_MASTER}) برای اجرای آفلاین یافت نشد. "
                "ابتدا اسکریپت را بدون --offline اجرا کنید یا فایل Codal_Parsed_Numbers_Latest.csv را در پوشه پروژه قرار دهید."
            )
        print(f"⚠️ فایل پایه ({MASTER_LATEST} / {INITIAL_MASTER}) یافت نشد؛ ساخت خودکار بانک داده از TSETMC و کدال آغاز می‌شود...")
        df_master = pd.DataFrame(columns=base_cols)

    for col in base_cols:
        if col not in df_master.columns:
            df_master[col] = np.nan
    df_master["نماد"] = df_master["نماد"].apply(norm)

    for col in [
        "کد_بازار", "کد_گروه_بورس", "EPS_تابلو", "تعداد_سهام_تابلو",
        "بهای_تمام_شده_پرتفوی", "ارزش_بازار_پرتفوی", "بهای_تمام_شده_غیربورسی", "NAV_مستقیم",
        "بهای_تمام_شده_صندوق_شفاف", "ارزش_بازار_صندوق_شفاف", "سپرده_بانکی_پرتفوی",
        "جمع_بهای_تمام_شده_سرمایه_گذاری", "سود_تغییر_ارزش_ماهانه",
        "حقوق_مالکانه", "سود_انباشته", "سود_غیرتکرارشونده", "درصد_تقسیم_سود_واقعی",
        "درآمد_عملیاتی_سال_قبل", "جریان_نقد_عملیاتی", "دارایی_جاری", "بدهی_جاری",
        "جمع_بدهی", "هزینه_مالی", "جمع_دارایی", "سود_تغییر_ارزش_دوره", "حقوق_مالکانه_شرکت_اصلی",
    ]:
        if col not in df_master.columns:
            df_master[col] = np.nan

    if (not only_new) or reparse:
        df_master = backfill_cache_metrics(df_master, force_reparse=reparse)
    seen_tracing = set(json.load(open(SEEN_FILE, "r", encoding="utf-8"))) if os.path.exists(SEEN_FILE) else set()

    updated_syms = []
    if not offline:
        df_prices = fetch_latest_prices(allow_local_fallback=df_master["قیمت_پایانی_0908"].isna().all())
        if not df_prices.empty:
            existing_syms = set(df_master["نماد"])
            new_main = df_prices[
                (~df_prices["نماد"].isin(existing_syms))
                & (df_prices["کد_بازار_جدید"].isin([1.0, 2.0]))
                & (~df_prices["نماد"].str.contains(r"\d$|ح$|^ض|^ط|^اخزا|^اراد", regex=True, na=False))
                & (~df_prices["نام_جدید"].astype(str).str.contains("صندوق|اوراق|تسهیلات|اختیار|سلف|آتی", regex=True, na=False))
                & (~df_prices.apply(lambda r: is_fund_symbol(r["نماد"], r["نام_جدید"], r.get("کد_گروه_بورس_جدید", "")), axis=1))
            ]
            if not new_main.empty:
                add_df = pd.DataFrame({"نماد": new_main["نماد"], "نام": new_main["نام_جدید"]})
                df_master = pd.concat([df_master, add_df], ignore_index=True)
                print(f"افزودن {len(new_main)} نماد جدید بورس/فرابورس از تابلو به بانک داده.")

            df_master = df_master.merge(df_prices, on="نماد", how="left")
            df_master["قیمت_پایانی_0908"] = df_master["قیمت_پایانی_جدید"].fillna(df_master["قیمت_پایانی_0908"])
            # هرگز ارزش معاملات معتبر قبلی را با ۰ روزهای تعطیل/بسته بازار بازنویسی نکن
            new_turnover = df_master["ارزش_معاملات_جدید"].where(df_master["ارزش_معاملات_جدید"] > 0, np.nan)
            df_master["ارزش_معاملات"] = new_turnover.fillna(df_master["ارزش_معاملات"])
            df_master["EPS_تابلو"] = df_master["EPS_تابلو_جدید"].fillna(df_master["EPS_تابلو"])
            df_master["کد_بازار"] = df_master["کد_بازار_جدید"].fillna(df_master["کد_بازار"])
            if "تعداد_سهام_تابلو_جدید" in df_master.columns:
                df_master["تعداد_سهام_تابلو"] = df_master["تعداد_سهام_تابلو_جدید"].fillna(df_master["تعداد_سهام_تابلو"])
            if "کد_گروه_بورس_جدید" in df_master.columns:
                df_master["کد_گروه_بورس"] = df_master["کد_گروه_بورس_جدید"].fillna(df_master["کد_گروه_بورس"])
            if "درصد_پایانی_امروز_جدید" in df_master.columns:
                if "درصد_پایانی_امروز" in df_master.columns:
                    df_master["درصد_پایانی_امروز"] = df_master["درصد_پایانی_امروز_جدید"].fillna(df_master["درصد_پایانی_امروز"])
                else:
                    df_master["درصد_پایانی_امروز"] = df_master["درصد_پایانی_امروز_جدید"]
            df_master = df_master.drop(columns=[c for c in ["نام_جدید", "قیمت_پایانی_جدید", "درصد_پایانی_امروز_جدید", "ارزش_معاملات_جدید", "EPS_تابلو_جدید", "کد_بازار_جدید", "تعداد_سهام_تابلو_جدید", "کد_گروه_بورس_جدید"] if c in df_master.columns])

        if not only_new:
            df_master = fetch_missing_codal_reports(df_master, refresh_all=refresh_all)
        else:
            print("حالت --only-new فعال است؛ دریافت گزارش‌های قدیمی/ناقص رد شد و فقط اطلاعیه‌های جدید کدال بررسی می‌شوند.")

        if df_master.empty:
            print("❌ خطا: بانک داده خالی است و اتصال به TSETMC برقرار نشد. برای جلوگیری از پاک شدن Top30_Forward_Latest.xlsx عملیات متوقف شد.")
            print("💡 راهکار: اتصال اینترنت/VPN (دسترسی به cdn.tsetmc.com) را بررسی کنید یا فایل Codal_Parsed_Numbers_Latest.csv را در پوشه پروژه قرار دهید.")
            return

        from_d, to_d = get_date_window(days_back=days_back)
        print(f"بررسی اطلاعیه‌های جدید کدال از {from_d} تا {to_d}...")
        recent_letters = fetch_all_recent_codal(from_d, to_d, seen_tracing=seen_tracing, stop_on_seen=only_new)

        for item in reversed(recent_letters):
            tno, raw_sym, title, excel_rel, letter_rel = str(item.get("TracingNo")), norm(item.get("Symbol")), norm(item.get("Title")), item.get("ExcelUrl") or "", item.get("Url") or ""
            sym = REVERSE_CODAL_ALIASES.get(raw_sym, raw_sym)
            if not sym or (not excel_rel and not letter_rel) or tno in seen_tracing or sym not in df_master["نماد"].values:
                if tno and tno != "None":
                    seen_tracing.add(tno)
                continue
            is_m = ("گزارش فعالیت ماهانه" in title) or ("صورت وضعیت پرتفوی" in title)
            is_i = any(k in title for k in ["صورت‌های مالی", "صورتهای مالی", "میاندوره‌ای"])
            if not (is_m or is_i):
                if tno and tno != "None":
                    seen_tracing.add(tno)
                continue

            idx = df_master.index[df_master["نماد"] == sym][0]
            old_title = str(df_master.at[idx, "عنوان_ماهانه" if is_m else "عنوان_صورت_مالی"] or "")
            if not _should_replace_report(title, old_title, is_m):
                seen_tracing.add(tno)
                continue

            safe_sym = re.sub(r"[^\w\-]", "_", sym)
            bin_path = os.path.join(CACHE_DIR, f"{safe_sym}_{'m' if is_m else 'i'}.bin")
            try:
                rows = []
                if excel_rel:
                    resp = session.get(urljoin("https://codal.ir", excel_rel), timeout=(20, 35))
                    if resp.status_code == 200 and len(resp.content) > 5000:
                        with open(bin_path, "wb") as f:
                            f.write(resp.content)
                        rows = extract_rows_from_bin(bin_path)
                if not rows and letter_rel:
                    rows = fetch_codal_html_monthly_rows(letter_rel, session_obj=session) if is_m else fetch_codal_html_interim_rows(letter_rel, session_obj=session)
                    if rows:
                        with open(bin_path, "wb") as f:
                            f.write(b"CODAL_ROWS_JSON:" + json.dumps(rows, ensure_ascii=False).encode("utf-8"))
                if not rows:
                    continue
                idx = df_master.index[df_master["نماد"] == sym][0]
                parsed = parse_monthly_rows(rows) if is_m else parse_interim_rows(rows)
                has_valid_data = any(pd.notna(v) for v in parsed.values())
                if not has_valid_data:
                    continue
                df_master.at[idx, "عنوان_ماهانه" if is_m else "عنوان_صورت_مالی"] = title
                if not is_m and pd.notna(detect_months(title)):
                    df_master.at[idx, "طول_دوره_ماه"] = detect_months(title)
                for k, v in parsed.items():
                    if pd.notna(v):
                        df_master.at[idx, k] = v
                seen_tracing.add(tno)
                updated_syms.append(sym)
                print(f"به‌روزرسانی جدید: {sym} | {title}")
                time.sleep(random.uniform(1.5, 2.2))
            except Exception:
                continue

        json.dump(list(seen_tracing), open(SEEN_FILE, "w", encoding="utf-8"), ensure_ascii=False)

    df_master.to_csv(MASTER_LATEST, index=False, encoding="utf-8-sig")
    print(f"پایان به‌روزرسانی ({'آفلاین' if offline else 'آنلاین'}). تعداد گزارش‌های جدید پردازش‌شده: {len(updated_syms)}")
    df_tape = tr.fetch_and_save_tape_reading(target_symbols=df_master["نماد"].tolist(), offline=offline)
    export_top30_ranking(df_master, updated_syms, df_tape=df_tape)

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="به‌روزرسانی روزانه داده‌های کدال و ساخت فایل اکسل رتبه‌بندی")
    parser.add_argument("--offline", action="store_true", help="اجرای آفلاین بدون درخواست شبکه")
    parser.add_argument("--reparse", action="store_true", help="بازخوانی کامل فایل‌های کش html در excel_cache")
    parser.add_argument("--days", type=int, default=7, help="تعداد روزهای اخیر کدال برای بررسی اطلاعیه‌های جدید (پیش‌فرض: 7)")
    parser.add_argument("--refresh-all", action="store_true", help="بازخوانی آخرین گزارش میاندوره‌ای و ماهانه کدال برای کل نمادها")
    parser.add_argument("--only-new", action="store_true", help="فقط بررسی اطلاعیه‌های جدید کدال بدون دریافت مجدد نمادهای ناقص/قدیمی")
    args = parser.parse_args()
    run_daily_update(offline=args.offline, reparse=args.reparse, days_back=args.days, refresh_all=args.refresh_all, only_new=args.only_new)