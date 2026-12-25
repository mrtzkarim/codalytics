# -*- coding: utf-8 -*-
"""
داشبورد جامع تحلیل بنیادی، روند سودآوری (TTM)، کانسلیم فصلی، حاشیه سود ۴دوره‌ای،
فروش ماهانه و نمایه کف و سقف P/E اختصاصی (جایگزین نسخه قبلی — فایل مستقل)
================================================================================
ویژگی‌ها:
  - پشتیبانی از ۵۰ نماد برتر بنیادی و هر نماد دلخواه دیگر
  - جدول ماتریسی کانسلیم فصلی (سه ماهه اول تا چهارم + درصد رشد YoY در سال‌های متوالی)
  - نمودار میله‌ای مقایسه‌ای ۴ فصل آخر در برابر ۴ فصل مشابه سال قبل
  - نمودار روند سودآوری ۴ فصل غلتان (TTM) + گیج نیم‌دایره‌ای امتیاز کل (۰ تا ۱۰۰)
  - شبکه ۲×۲ نمودارهای حاشیه سود (۳، ۶، ۹ و ۱۲ ماهه) برای عملیاتی، ناخالص و خالص
  - نمودار فروش کل ماهانه (فروردین تا اسفند) امسال در برابر پارسال (منفرد و تجمعی)
  - نمایه کف و سقف P/E اختصاصی هر نماد + جریان پول حقیقی ماهانه (TSETMC)
  - نقشه پراکندگی ارزندگی–رشد (Scatter Plot) و جدول رتبه‌بندی قابل مرتب‌سازی

حالت‌های اجرا:
  1) حالت آفلاین (بدون نیاز به اینترنت یا خاموش کردن VPN):
       python strategy_dashboard.py
     -> از کش‌های موجود (codal_history_cache / pe_history_cache / excel_cache)
        و فایل Codal_Parsed_Numbers_Latest.csv داشبورد Strategy_Dashboard.html را می‌سازد.

  2) دریافت تاریخچه ۴ ساله کدال + ۲ ساله TSETMC برای ۵۰ نماد برتر بنیادی (با VPN خاموش):
       python strategy_dashboard.py --fetch-top 50

  3) دریافت کامل همه اطلاعات فوق برای نمادهای دلخواه (با VPN خاموش):
       python strategy_dashboard.py --symbols فملی خراسان شغدیر دشیری غشوکو

  4) تنظیم بازه سال‌های کدال (پیش‌فرض ۴ سال = ۱۶ فصل):
       python strategy_dashboard.py --symbols خراسان فملی --years 5 --months 24

  5) دریافت مجدد حتی اگر کش محلی موجود باشد:
       python strategy_dashboard.py --symbols خراسان --force
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
import time
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Optional
from urllib.parse import urljoin

import jdatetime
import numpy as np
import pandas as pd
import requests
from bs4 import BeautifulSoup

# استفاده فقط‌خواندنی از منطق امتیازدهی strategy_screener (بدون دستکاری فایل‌های قبلی)
import strategy_screener as screener


BASE_DIR = Path(__file__).resolve().parent
EXCEL_CACHE_DIR = BASE_DIR / "excel_cache"
CODAL_HIST_DIR = BASE_DIR / "codal_history_cache"
PE_HIST_DIR = BASE_DIR / "pe_history_cache"
OUTPUT_HTML = BASE_DIR / "Strategy_Dashboard.html"

DEFAULT_YEARS = 4
DEFAULT_PE_MONTHS = 24
DEFAULT_TOP_N = 50

PERSIAN_MONTHS = [
    "فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور",
    "مهر", "آبان", "آذر", "دی", "بهمن", "اسفند",
]

CODAL_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://codal.ir/",
    "Origin": "https://codal.ir",
}

TSE_HEADERS = {
    "User-Agent": CODAL_HEADERS["User-Agent"],
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://www.tsetmc.com/",
    "Origin": "https://www.tsetmc.com",
}


# =============================================================================
# ابزارهای نرمال‌سازی، عدد و تاریخ جلالی
# =============================================================================
_DIGIT_TRANS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")


def norm_fa(text: Any) -> str:
    if text is None or (isinstance(text, float) and math.isnan(text)):
        return ""
    s = str(text).translate(_DIGIT_TRANS)
    s = s.replace("ك", "ک").replace("ي", "ی").replace("\u200c", " ")
    return re.sub(r"\s+", " ", s).strip()


def safe_filename(sym: str) -> str:
    return re.sub(r"[^\w\-]", "_", norm_fa(sym))


def to_num(val: Any) -> float:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return float("nan")
    if isinstance(val, (int, float, np.number)):
        f = float(val)
        return float("nan") if math.isinf(f) else f
    s = norm_fa(val)
    if not s or s in {"-", "—", "–", "N/A", "nan", "None"}:
        return float("nan")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]
    elif s.endswith("-"):
        neg = True
        s = s[:-1]
    s = s.replace(",", "").replace("،", "").replace(" ", "").replace("%", "").replace("٪", "")
    try:
        v = float(s)
        if math.isinf(v) or math.isnan(v):
            return float("nan")
        return -v if neg else v
    except Exception:
        return float("nan")


def safe_float(val: Any, decimals: int = 2) -> Optional[float]:
    try:
        f = float(val)
        if math.isnan(f) or math.isinf(f):
            return None
        return round(f, decimals)
    except Exception:
        return None


def extract_jalali_ym(title: str) -> tuple[Optional[int], Optional[int]]:
    t = norm_fa(title)
    m = re.search(r"(13\d{2}|14\d{2})/(\d{1,2})(?:/\d{1,2})?", t)
    if m:
        return int(m.group(1)), int(m.group(2))
    return None, None


def detect_period_months(title: str) -> Optional[int]:
    t = norm_fa(title)
    m = re.search(r"دوره\s*(\d{1,2})\s*ماهه", t)
    if m:
        val = int(m.group(1))
        if val in (1, 3, 6, 9, 12):
            return val
    if "سال مالی منتهی" in t or "سالانه" in t or "12 ماهه" in t:
        return 12
    if "3 ماهه" in t or "سه ماهه" in t:
        return 3
    if "6 ماهه" in t or "شش ماهه" in t:
        return 6
    if "9 ماهه" in t or "نه ماهه" in t:
        return 9
    return None


def is_audited_title(title: str) -> bool:
    t = norm_fa(title)
    return ("حسابرسی شده" in t) and ("نشده" not in t)


def d_even_to_jalali_ym(d_even: int) -> Optional[str]:
    try:
        s = str(int(d_even))
        dt = datetime(int(s[:4]), int(s[4:6]), int(s[6:8]))
        jdt = jdatetime.date.fromgregorian(date=dt.date())
        return f"{jdt.year}/{jdt.month:02d}"
    except Exception:
        return None


def add_months_ym(year: int, month: int, delta: int) -> tuple[int, int]:
    total = year * 12 + (month - 1) + delta
    return total // 12, (total % 12) + 1


# =============================================================================
# استخراج ردیف‌های اکسل / HTML کدال (سازگار با فایل‌های کش و دانلود مستقیم)
# =============================================================================
def extract_rows_from_bytes(content: bytes) -> list[list[Any]]:
    if not content or len(content) < 100:
        return []

    def _parse_single(raw: bytes) -> list[list[Any]]:
        out: list[list[Any]] = []
        head = raw[:2000].lower()
        if b"<table" in head or b"<html" in head or b"<tr" in head:
            for enc in ("utf-8", "utf-8-sig", "cp1256", "utf-16"):
                try:
                    soup = BeautifulSoup(raw.decode(enc), "html.parser")
                    for tr in soup.find_all("tr"):
                        cells = [c.get_text(" ", strip=True) for c in tr.find_all(["td", "th"])]
                        if any(cells):
                            out.append(cells)
                    if out:
                        return out
                except Exception:
                    continue
        for sig, eng in ((b"PK\x03\x04", "openpyxl"), (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1", "xlrd")):
            if raw.startswith(sig):
                try:
                    xls = pd.ExcelFile(io.BytesIO(raw), engine=eng)
                    for sh in xls.sheet_names:
                        out.extend(pd.read_excel(xls, sheet_name=sh, header=None).values.tolist())
                    return out
                except Exception:
                    pass
        return out

    all_rows: list[list[Any]] = []
    if zipfile.is_zipfile(io.BytesIO(content)):
        with zipfile.ZipFile(io.BytesIO(content), "r") as zf:
            for m in zf.namelist():
                all_rows.extend(_parse_single(zf.read(m)))
    else:
        all_rows.extend(_parse_single(content))
    return all_rows


def parse_income_statement(rows: list[list[Any]]) -> dict[str, Optional[float]]:
    """استخراج درآمد عملیاتی، سود ناخالص، سود عملیاتی، سود خالص و EPS (جاری و مشابه پارسال)."""
    res: dict[str, Optional[float]] = {
        "rev_curr": None, "rev_prev": None,
        "gp_curr": None, "gp_prev": None,
        "op_curr": None, "op_prev": None,
        "np_curr": None, "np_prev": None,
        "eps_curr": None, "eps_prev": None,
    }
    for row in rows:
        ne = [norm_fa(x) for x in row if norm_fa(x)]
        if not ne:
            continue
        lbl = re.sub(r"\s+", "", " ".join(ne[:2]))
        valid = [n for n in (to_num(x) for x in row) if not math.isnan(n) and abs(n) < 1e11]
        nonzero = [n for n in valid if n != 0]

        if res["rev_curr"] is None and any(k in lbl for k in ("درآمدهایعملیاتی", "فروشخالص", "درآمدعملیاتی")) and len(nonzero) >= 2:
            res["rev_curr"], res["rev_prev"] = round(nonzero[0], 1), round(nonzero[1], 1)

        if res["gp_curr"] is None and any(k in lbl for k in ("سود(زیان)ناخالص", "سودناخالص")) and "حاشیه" not in lbl and len(nonzero) >= 2:
            res["gp_curr"], res["gp_prev"] = round(nonzero[0], 1), round(nonzero[1], 1)

        if res["op_curr"] is None and any(k in lbl for k in (
            "سود(زیان)عملیاتی", "سودعملیاتی", "سود(زیان)فعالیتهایعملیاتی",
            "سودناشیازعملیات", "سود(زیان)عملیاتدرحالتداوم"
        )) and len(nonzero) >= 2:
            res["op_curr"], res["op_prev"] = round(nonzero[0], 1), round(nonzero[1], 1)

        if res["np_curr"] is None and any(k in lbl for k in ("سود(زیان)خالص", "سودخالص")) and "سهم" not in lbl and "تلفیق" not in lbl and len(nonzero) >= 2:
            res["np_curr"], res["np_prev"] = round(nonzero[0], 1), round(nonzero[1], 1)

        if res["eps_curr"] is None and any(k in lbl for k in (
            "سود(زیان)پایههرسهم", "سودپایههرسهم", "سود(زیان)خالصهرسهم", "سودخالصهرسهم", "سودهرسهم"
        )) and len(nonzero) >= 1:
            res["eps_curr"] = round(nonzero[0], 1)
            if len(nonzero) >= 2:
                res["eps_prev"] = round(nonzero[1], 1)

    return res


def parse_monthly_sales(rows: list[list[Any]]) -> dict[str, Optional[float]]:
    """استخراج فروش کل ماه منفرد، فروش تجمعی امسال و فروش تجمعی مشابه پارسال."""
    month_val: Optional[float] = None
    ytd_curr: Optional[float] = None
    ytd_prev: Optional[float] = None

    for row in rows:
        ne = [norm_fa(x) for x in row if norm_fa(x)]
        if not ne:
            continue
        lbl = re.sub(r"\s+", "", " ".join(ne[:2]))
        if any(k in lbl for k in ("جمعفروشداخلیوصادراتی", "جمعدرآمد", "جمعفروش", "جمعفروشوارائهخدمات", "جمعکل")):
            # فیلتر کردن اعداد واقعی (نه سال/تاریخ مثل 14050830)
            nums = []
            for x in row:
                v = to_num(x)
                if not math.isnan(v) and v > 0 and not (13800000 <= v <= 14500000):
                    nums.append(v)
            if nums:
                # معمولاً ستون‌های جدول ماهانه کدال شامل مقدار/نرخ/مبلغ است؛ بزرگ‌ترین مبالغ مربوط به فروش تجمعی و ماه هستند
                if len(nums) >= 3:
                    # بررسی الگوهای رایج: [..., فروش_ماه, ..., تجمعی_امسال, تجمعی_پارسال] یا [فروش_ماه, تجمعی_امسال, تجمعی_پارسال]
                    if nums[-1] > 0 and nums[-2] > 0 and nums[0] <= max(nums[-2], nums[-1]) * 1.1:
                        month_val = round(nums[0], 1) if month_val is None else month_val
                        ytd_curr = round(nums[-2], 1) if ytd_curr is None else ytd_curr
                        ytd_prev = round(nums[-1], 1) if ytd_prev is None else ytd_prev
                elif len(nums) == 2:
                    ytd_curr = round(nums[0], 1) if ytd_curr is None else ytd_curr
                    ytd_prev = round(nums[1], 1) if ytd_prev is None else ytd_prev
                else:
                    month_val = round(nums[0], 1) if month_val is None else month_val
                if month_val is not None or ytd_curr is not None:
                    break

    return {"month_sales": month_val, "ytd_curr": ytd_curr, "ytd_prev": ytd_prev}


# =============================================================================
# دریافت تاریخچه ۴ ساله کدال (LetterType=6 و LetterType=58)
# =============================================================================
def make_session(headers: dict[str, str]) -> requests.Session:
    s = requests.Session()
    s.trust_env = False
    s.headers.update(headers)
    return s


def codal_get_with_retry(
    session: requests.Session,
    url: str,
    params: Optional[dict[str, Any]] = None,
    timeout: tuple[int, int] = (15, 30),
    retries: int = 3,
) -> requests.Response:
    """دریافت ایمن از کدال با تلاش مجدد خودکار در صورت خطای ۵۰۰ یا تایم‌اوت."""
    last_exc: Optional[Exception] = None
    for attempt in range(1, retries + 1):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code in (429, 500, 502, 503, 504):
                last_exc = requests.HTTPError(f"{r.status_code} Server Error for url: {r.url}")
                if attempt < retries:
                    time.sleep(1.5 * attempt)
                    continue
            r.raise_for_status()
            return r
        except Exception as exc:
            last_exc = exc
            if attempt < retries:
                time.sleep(1.5 * attempt)
                continue
    raise last_exc if last_exc else RuntimeError("خطای نامشخص در ارتباط با کدال")


def fetch_codal_symbol_history(
    session: requests.Session,
    symbol: str,
    years: int = DEFAULT_YEARS,
) -> dict[str, Any]:
    """
    دریافت گزارش‌های فصلی (۳، ۶، ۹ و ۱۲ ماهه) و ماهانه سال‌های اخیر از API کدال
    و ذخیره خام ساختاریافته در کش.
    """
    sym_n = norm_fa(symbol)
    now_j = jdatetime.date.today()
    min_year = now_j.year - years

    # --- 1) جستجوی گزارش‌های فصلی و سالانه (LetterType=6) ---
    interim_cands: dict[tuple[int, int, int], dict[str, Any]] = {}
    for page in range(1, 5):
        r = codal_get_with_retry(
            session,
            "https://search.codal.ir/api/search/v2/q",
            params={
                "Symbol": sym_n,
                "LetterType": 6,
                "Mains": "true",
                "PageNumber": page,
                "Audited": "true",
                "NotAudited": "true",
            },
            timeout=(15, 30),
        )
        time.sleep(0.3)
        letters = r.json().get("Letters", [])
        if not letters:
            break
        reached_old = False
        for it in letters:
            if not (it.get("HasExcel") and it.get("ExcelUrl")):
                continue
            title = norm_fa(it.get("Title", ""))
            if "تلفیقی" in title:
                continue
            months = detect_period_months(title)
            yr, mo = extract_jalali_ym(title)
            if not months or months not in (3, 6, 9, 12) or not yr or not mo:
                continue
            if yr < min_year - 1:
                reached_old = True
                continue
            if yr < min_year:
                continue
            key = (yr, mo, months)
            aud = is_audited_title(title)
            prev = interim_cands.get(key)
            pub = str(it.get("PublishDateTime", ""))
            if prev is None or (aud and not prev["audited"]) or (aud == prev["audited"] and pub > prev["pub"]):
                interim_cands[key] = {
                    "year": yr,
                    "month": mo,
                    "period_months": months,
                    "title": title,
                    "audited": aud,
                    "pub": pub,
                    "url": str(it["ExcelUrl"]),
                }
        if reached_old:
            break

    interim_reports: list[dict[str, Any]] = []
    for key in sorted(interim_cands.keys()):
        meta = interim_cands[key]
        full_url = meta["url"] if meta["url"].startswith("http") else urljoin("https://codal.ir", meta["url"])
        try:
            resp = session.get(full_url, timeout=(15, 35))
            if resp.status_code != 200 or len(resp.content) < 2000:
                continue
            rows = extract_rows_from_bytes(resp.content)
            parsed = parse_income_statement(rows)
            if parsed["rev_curr"] is None and parsed["op_curr"] is None and parsed["np_curr"] is None:
                continue
            interim_reports.append({
                "year": meta["year"],
                "month": meta["month"],
                "ym": f"{meta['year']}/{meta['month']:02d}",
                "period_months": meta["period_months"],
                "audited": meta["audited"],
                "title": meta["title"],
                **parsed,
            })
            time.sleep(0.18)
        except Exception:
            continue

    # --- 2) جستجوی گزارش‌های فعالیت ماهانه (LetterType=58) برای ۲ سال اخیر ---
    monthly_cands: dict[tuple[int, int], dict[str, Any]] = {}
    min_m_year = now_j.year - 1
    for page in range(1, 4):
        r = session.get(
            "https://search.codal.ir/api/search/v2/q",
            params={
                "Symbol": sym_n,
                "LetterType": 58,
                "Mains": "true",
                "PageNumber": page,
                "Audited": "true",
                "NotAudited": "true",
            },
            timeout=(12, 25),
        )
        if r.status_code != 200:
            break
        letters = r.json().get("Letters", [])
        if not letters:
            break
        reached_old = False
        for it in letters:
            if not (it.get("HasExcel") and it.get("ExcelUrl")):
                continue
            title = norm_fa(it.get("Title", ""))
            yr, mo = extract_jalali_ym(title)
            if not yr or not mo:
                continue
            if yr < min_m_year:
                reached_old = True
                continue
            key = (yr, mo)
            pub = str(it.get("PublishDateTime", ""))
            prev = monthly_cands.get(key)
            if prev is None or pub > prev["pub"]:
                monthly_cands[key] = {"year": yr, "month": mo, "title": title, "pub": pub, "url": str(it["ExcelUrl"])}
        if reached_old:
            break

    monthly_reports: list[dict[str, Any]] = []
    for key in sorted(monthly_cands.keys()):
        meta = monthly_cands[key]
        full_url = meta["url"] if meta["url"].startswith("http") else urljoin("https://codal.ir", meta["url"])
        try:
            resp = session.get(full_url, timeout=(15, 35))
            if resp.status_code != 200 or len(resp.content) < 2000:
                continue
            rows = extract_rows_from_bytes(resp.content)
            parsed = parse_monthly_sales(rows)
            if parsed["month_sales"] is None and parsed["ytd_curr"] is None:
                continue
            monthly_reports.append({
                "year": meta["year"],
                "month": meta["month"],
                "ym": f"{meta['year']}/{meta['month']:02d}",
                "title": meta["title"],
                **parsed,
            })
            time.sleep(0.15)
        except Exception:
            continue

    return {
        "symbol": sym_n,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "years": years,
        "interim_reports": interim_reports,
        "monthly_reports": monthly_reports,
    }


# =============================================================================
# دریافت سابقه قیمت، تعدیل افزایش سرمایه و ورود پول حقیقی از TSETMC
# =============================================================================
def search_tse_ins_code(session: requests.Session, symbol: str) -> Optional[str]:
    sym_n = norm_fa(symbol)
    r = session.get(f"https://cdn.tsetmc.com/api/Instrument/GetInstrumentSearch/{sym_n}", timeout=(10, 20))
    r.raise_for_status()
    items = r.json().get("instrumentSearch", [])
    exact = [
        it for it in items
        if norm_fa(it.get("lVal18AFC")) == sym_n and str(it.get("cGrValCot", "")).upper() in ("N1", "N2", "Z1", "P1", "")
    ]
    if not exact:
        exact = [it for it in items if norm_fa(it.get("lVal18AFC")) == sym_n]
    if not exact and items:
        exact = items
    return str(exact[0]["insCode"]) if exact else None


def fetch_tse_pe_history(
    session: requests.Session,
    symbol: str,
    eps_forward: Optional[float],
    eps_ttm: Optional[float],
    sales_growth_pct: Optional[float],
    months: int = DEFAULT_PE_MONTHS,
) -> dict[str, Any]:
    ins_code = search_tse_ins_code(session, symbol)
    if not ins_code:
        raise ValueError(f"کد TSETMC برای '{symbol}' یافت نشد.")

    r_p = session.get(f"https://cdn.tsetmc.com/api/ClosingPrice/GetClosingPriceDailyList/{ins_code}/0", timeout=(12, 25))
    r_p.raise_for_status()
    daily_raw = r_p.json().get("closingPriceDaily", [])
    if not daily_raw:
        raise ValueError(f"تاریخچه قیمت برای '{symbol}' خالی است.")

    share_changes = []
    try:
        r_sc = session.get(f"https://cdn.tsetmc.com/api/Instrument/GetInstrumentShareChange/{ins_code}", timeout=(10, 20))
        if r_sc.status_code == 200:
            share_changes = r_sc.json().get("instrumentShareChange", [])
    except Exception:
        pass

    ct_map: dict[int, dict[str, Any]] = {}
    try:
        r_ct = session.get(f"https://cdn.tsetmc.com/api/ClientType/GetClientTypeHistory/{ins_code}", timeout=(12, 25))
        if r_ct.status_code == 200:
            for item in r_ct.json().get("clientType", []):
                de = int(item.get("recDate", 0))
                if de:
                    ct_map[de] = item
    except Exception:
        pass

    tse_eps = None
    try:
        r_i = session.get(f"https://cdn.tsetmc.com/api/Instrument/GetInstrumentInfo/{ins_code}", timeout=(10, 20))
        if r_i.status_code == 200:
            tse_eps = safe_float(r_i.json().get("instrumentInfo", {}).get("eps", {}).get("estimatedEPS"))
    except Exception:
        pass

    rows = []
    for d in daily_raw:
        de = int(d.get("dEven", 0))
        pc = safe_float(d.get("pClosing"))
        if not de or not pc or pc <= 0:
            continue
        ym = d_even_to_jalali_ym(de)
        if not ym:
            continue
        ct = ct_map.get(de)
        net_bt = 0.0
        if ct:
            net_bt = (float(ct.get("buy_I_Value") or 0) - float(ct.get("sell_I_Value") or 0)) / 1e10
        rows.append({"dEven": de, "ym": ym, "pClosing": pc, "net_real_bt": net_bt})

    df_d = pd.DataFrame(rows).sort_values("dEven").reset_index(drop=True)
    df_d["adj"] = 1.0
    for sc in share_changes:
        sc_d = int(sc.get("dEven", 0))
        os_ = float(sc.get("numberOfShareOld") or 0)
        ns_ = float(sc.get("numberOfShareNew") or 0)
        if sc_d and os_ > 0 and ns_ > os_:
            df_d.loc[df_d["dEven"] < sc_d, "adj"] *= (os_ / ns_)
    df_d["p_adj"] = df_d["pClosing"] * df_d["adj"]

    monthly = (
        df_d.groupby("ym", sort=True)
        .agg(price_close=("p_adj", "last"), net_real_bt=("net_real_bt", "sum"))
        .reset_index()
        .tail(months)
        .reset_index(drop=True)
    )

    base_eps = eps_forward if (eps_forward and eps_forward > 0) else (eps_ttm if (eps_ttm and eps_ttm > 0) else tse_eps)
    annual_g = max(0.0, min(1.20, (sales_growth_pct / 100.0))) if sales_growth_pct is not None else 0.35
    n_m = len(monthly)
    pe_series: list[Optional[float]] = []
    for i, r in monthly.iterrows():
        if base_eps and base_eps > 0:
            months_ago = (n_m - 1) - i
            eps_m = base_eps / ((1.0 + annual_g) ** (months_ago / 12.0))
            pe_series.append(round(float(r["price_close"]) / eps_m, 2) if eps_m > 0 else None)
        else:
            pe_series.append(None)

    valid_pes = [p for p in pe_series if p is not None and 0.5 <= p <= 60.0]
    if valid_pes:
        pe_min = round(float(np.min(valid_pes)), 2)
        pe_p10 = round(float(np.percentile(valid_pes, 10)), 2)
        pe_med = round(float(np.median(valid_pes)), 2)
        pe_p90 = round(float(np.percentile(valid_pes, 90)), 2)
        pe_max = round(float(np.max(valid_pes)), 2)
        curr_pe = valid_pes[-1]
        denom = (pe_p90 - pe_p10) if (pe_p90 - pe_p10) > 0.05 else max(pe_max - pe_min, 0.1)
        pos_pct = round(max(0.0, min(100.0, ((curr_pe - pe_p10) / denom) * 100.0)), 1)
    else:
        pe_min = pe_p10 = pe_med = pe_p90 = pe_max = curr_pe = pos_pct = None

    return {
        "symbol": norm_fa(symbol),
        "ins_code": ins_code,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "months_count": len(monthly),
        "pe_profile": {
            "min": pe_min, "p10_floor": pe_p10, "median": pe_med,
            "p90_ceiling": pe_p90, "max": pe_max, "current": curr_pe, "position_pct": pos_pct,
        },
        "series": [
            {"ym": str(r["ym"]), "price": round(float(r["price_close"]), 0), "pe": pe_series[i], "money_flow_bt": round(float(r["net_real_bt"]), 2)}
            for i, r in monthly.iterrows()
        ],
    }


# =============================================================================
# مدیریت کش محلی
# =============================================================================
def load_json_cache(folder: Path) -> dict[str, dict[str, Any]]:
    folder.mkdir(exist_ok=True)
    out: dict[str, dict[str, Any]] = {}
    for fp in folder.glob("*.json"):
        try:
            with open(fp, "r", encoding="utf-8") as f:
                obj = json.load(f)
            sym = norm_fa(obj.get("symbol"))
            if sym:
                out[sym] = obj
        except Exception:
            continue
    return out


def save_json_cache(folder: Path, data: dict[str, Any]) -> None:
    folder.mkdir(exist_ok=True)
    fp = folder / f"{safe_filename(data['symbol'])}.json"
    with open(fp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# =============================================================================
# موتور تحلیلی: تبدیل به تک‌فصلی، کانسلیم، TTM، حاشیه سود ۴دوره‌ای و فروش ماهانه
# =============================================================================
def build_deep_analytics(codal_hist: Optional[dict[str, Any]], row: pd.Series, cum_sales_col: Optional[str]) -> dict[str, Any]:
    """
    تبدیل گزارش‌های خام کدال (یا آخرین گزارش CSV در حالت آفلاین) به ساختار تحلیلی کامل:
      - canslim_matrix: جدول فصلی Q1..Q4 در سال‌های متوالی + رشد YoY + نشانگرهای تأیید
      - last4_compare: مقایسه ۴ فصل آخر با ۴ فصل مشابه پارسال
      - ttm_series: روند ۴ فصل غلتان (TTM) + تأیید TTM و رشد شیب
      - margin_grid: حاشیه سود ۳، ۶، ۹ و ۱۲ ماهه (عملیاتی، ناخالص، خالص)
      - monthly_sales: مقایسه ۱۲ ماه فروردین تا اسفند (امسال در برابر پارسال، منفرد و تجمعی)
    """
    reports = list(codal_hist.get("interim_reports", [])) if codal_hist else []
    m_reports = list(codal_hist.get("monthly_reports", [])) if codal_hist else []

    # اگر کش تاریخچه کدال خالی بود، حداقل آخرین گزارش موجود در Codal_Parsed_Numbers_Latest.csv را اضافه کن
    has_full_history = len(reports) >= 4
    if not reports:
        title = norm_fa(row.get("عنوان_صورت_مالی", ""))
        yr, mo = extract_jalali_ym(title)
        pm = detect_period_months(title) or (int(row["طول_دوره_ماه"]) if pd.notna(row.get("طول_دوره_ماه")) else None)
        if yr and mo and pm in (3, 6, 9, 12):
            reports.append({
                "year": yr, "month": mo, "ym": f"{yr}/{mo:02d}", "period_months": pm,
                "audited": is_audited_title(title), "title": title,
                "rev_curr": safe_float(row.get("درآمد_عملیاتی_دوره"), 1),
                "rev_prev": safe_float(row.get("درآمد_عملیاتی_پارسال"), 1),
                "gp_curr": None, "gp_prev": None,
                "op_curr": safe_float(row.get("سود_عملیاتی_دوره"), 1),
                "op_prev": safe_float(row.get("سود_عملیاتی_پارسال"), 1),
                "np_curr": safe_float(row.get("سود_خالص_دوره"), 1),
                "np_prev": safe_float(row.get("سود_خالص_پارسال"), 1),
                "eps_curr": safe_float(row.get("EPS_دوره_گزارش"), 1),
                "eps_prev": None,
            })

    # سازماندهی بر اساس سال مالی (شروع سال مالی از روی گزارش‌های ۱۲/۳/۶/۹ استنباط می‌شود)
    by_ym: dict[tuple[int, int, int], dict[str, Any]] = {}
    for r in reports:
        by_ym[(int(r["year"]), int(r["month"]), int(r["period_months"]))] = r

    def _sub(a: Optional[float], b: Optional[float]) -> Optional[float]:
        if a is None or b is None:
            return None
        return round(a - b, 1)

    def _find_prev_cum(yr: int, mo: int, pm: int) -> Optional[dict[str, Any]]:
        if pm == 3:
            return None
        py, pmo = add_months_ym(yr, mo, -3)
        return by_ym.get((py, pmo, pm - 3))

    # استخراج فصل‌های تک‌فصلی (Standalone) — همچنین استفاده از ستون پارسال در صورت نبودن گزارش سال قبل
    standalone_map: dict[tuple[int, int], dict[str, Any]] = {}  # key = (fy_year, q_num 1..4)
    for (yr, mo, pm), r in sorted(by_ym.items()):
        q_num = pm // 3
        fy_year = yr  # سال پایان دوره (برای مقایسه سال‌به‌سال بر اساس فصل)
        prev_cum = _find_prev_cum(yr, mo, pm)

        for is_prev_col in (False, True):
            sfx = "prev" if is_prev_col else "curr"
            tyr = fy_year - 1 if is_prev_col else fy_year
            key = (tyr, q_num)
            if is_prev_col and key in standalone_map:
                continue

            if pm == 3:
                rev, gp, op, np_ = r.get(f"rev_{sfx}"), r.get(f"gp_{sfx}"), r.get(f"op_{sfx}"), r.get(f"np_{sfx}")
            else:
                if prev_cum is None:
                    # اگر دوره قبلی را نداریم، فقط اگر دوره قبلی واقعی موجود نیست از آن صرف‌نظر می‌کنیم (دقت بالا)
                    continue
                rev = _sub(r.get(f"rev_{sfx}"), prev_cum.get(f"rev_{sfx}"))
                gp = _sub(r.get(f"gp_{sfx}"), prev_cum.get(f"gp_{sfx}"))
                op = _sub(r.get(f"op_{sfx}"), prev_cum.get(f"op_{sfx}"))
                np_ = _sub(r.get(f"np_{sfx}"), prev_cum.get(f"np_{sfx}"))

            if np_ is None and op is None and rev is None:
                continue

            end_y = yr - 1 if is_prev_col else yr
            standalone_map[key] = {
                "fy": tyr,
                "q": q_num,
                "ym": f"{end_y}/{mo:02d}",
                "rev": rev, "gp": gp, "op": op, "np": np_,
            }

    # --- 1) جدول ماتریسی کانسلیم فصلی (مبنای اصلی: سود خالص) ---
    years_sorted = sorted({k[0] for k in standalone_map.keys()})[-6:]
    canslim_rows = []
    for q in (1, 2, 3, 4):
        vals = {}
        growths = {}
        for y in years_sorted:
            cur = standalone_map.get((y, q), {}).get("np")
            prv = standalone_map.get((y - 1, q), {}).get("np")
            vals[str(y)] = round(cur, 0) if cur is not None else None
            if cur is not None and prv is not None and abs(prv) > 0:
                growths[str(y)] = round(((cur - prv) / abs(prv)) * 100.0, 1)
            else:
                growths[str(y)] = None
        canslim_rows.append({"q": q, "label": f"سه ماهه {['اول','دوم','سوم','چهارم'][q-1]}", "vals": vals, "growths": growths})

    # محاسبه نشانگرهای تأیید کانسلیم
    ordered_q = [standalone_map[k] for k in sorted(standalone_map.keys()) if standalone_map[k].get("np") is not None]
    last_q = ordered_q[-1] if ordered_q else None
    canslim_ok = False
    annual_growth_ok = False
    best_q_ok = False
    if last_q:
        prv_same_q = standalone_map.get((last_q["fy"] - 1, last_q["q"]))
        if prv_same_q and prv_same_q.get("np") and prv_same_q["np"] > 0:
            canslim_ok = ((last_q["np"] - prv_same_q["np"]) / prv_same_q["np"]) >= 0.20
        same_qs = [v["np"] for (fy, q), v in standalone_map.items() if q == last_q["q"] and v.get("np") is not None]
        if same_qs and last_q["np"] >= max(same_qs):
            best_q_ok = True

    # --- 2) مقایسه ۴ فصل آخر در برابر ۴ فصل مشابه پارسال ---
    last4_compare = []
    for item in ordered_q[-4:]:
        prv = standalone_map.get((item["fy"] - 1, item["q"]), {})
        def _g(c, p):
            return round(((c - p) / abs(p)) * 100.0, 1) if (c is not None and p is not None and abs(p) > 0) else None
        last4_compare.append({
            "label": f"{item['ym']} (Q{item['q']})",
            "rev_curr": item["rev"], "rev_prev": prv.get("rev"), "rev_g": _g(item["rev"], prv.get("rev")),
            "op_curr": item["op"], "op_prev": prv.get("op"), "op_g": _g(item["op"], prv.get("op")),
            "np_curr": item["np"], "np_prev": prv.get("np"), "np_g": _g(item["np"], prv.get("np")),
        })

    # --- 3) روند سودآوری ۴ فصل غلتان (TTM) ---
    ttm_series = []
    for i in range(3, len(ordered_q)):
        window = ordered_q[i - 3: i + 1]
        s_np = sum(x["np"] for x in window if x.get("np") is not None)
        s_op = sum(x["op"] for x in window if x.get("op") is not None)
        s_rev = sum(x["rev"] for x in window if x.get("rev") is not None)
        ttm_series.append({
            "label": f"{window[-1]['fy']} [{window[-1]['q']}]",
            "np": round(s_np, 0),
            "op": round(s_op, 0),
            "rev": round(s_rev, 0),
        })
    ttm_ok = len(ttm_series) >= 2 and ttm_series[-1]["np"] > ttm_series[-2]["np"]
    ttm_slope_ok = len(ttm_series) >= 3 and ttm_series[-1]["np"] > ttm_series[-2]["np"] >= ttm_series[-3]["np"]

    if len(ttm_series) >= 5 and ttm_series[-5]["np"] > 0:
        annual_growth_ok = ttm_series[-1]["np"] > ttm_series[-5]["np"]
    elif last_q and standalone_map.get((last_q["fy"] - 1, last_q["q"]), {}).get("np"):
        annual_growth_ok = last_q["np"] > standalone_map[(last_q["fy"] - 1, last_q["q"])]["np"]

    # --- 4) شبکه ۲×۲ حاشیه سود (۳، ۶، ۹ و ۱۲ ماهه) ---
    def _margin(num: Optional[float], den: Optional[float]) -> Optional[float]:
        if num is None or den is None or den <= 0:
            return None
        val = (num / den) * 100.0
        return round(max(-100.0, min(100.0, val)), 2)

    margin_grid: dict[str, list[dict[str, Any]]] = {"3": [], "6": [], "9": [], "12": []}
    for pm in (3, 6, 9, 12):
        pts_map: dict[int, dict[str, Any]] = {}
        for (yr, mo, p), r in sorted(by_ym.items()):
            if p != pm:
                continue
            pts_map[yr] = {
                "label": f"{yr}-{pm // 3}",
                "op": _margin(r.get("op_curr"), r.get("rev_curr")),
                "gp": _margin(r.get("gp_curr"), r.get("rev_curr")),
                "np": _margin(r.get("np_curr"), r.get("rev_curr")),
            }
            if (yr - 1) not in pts_map:
                m_op_p = _margin(r.get("op_prev"), r.get("rev_prev"))
                m_gp_p = _margin(r.get("gp_prev"), r.get("rev_prev"))
                m_np_p = _margin(r.get("np_prev"), r.get("rev_prev"))
                if m_op_p is not None or m_np_p is not None:
                    pts_map[yr - 1] = {
                        "label": f"{yr - 1}-{pm // 3}",
                        "op": m_op_p, "gp": m_gp_p, "np": m_np_p,
                    }
        margin_grid[str(pm)] = [pts_map[y] for y in sorted(pts_map.keys())[-6:]]

    # --- 5) فروش ماهانه فروردین تا اسفند (امسال در برابر پارسال) ---
    monthly_chart = []
    if m_reports:
        years_m = sorted({int(m["year"]) for m in m_reports})
        curr_my = years_m[-1]
        prev_my = curr_my - 1
        map_m = {(int(m["year"]), int(m["month"])): m for m in m_reports}
        for mo in range(1, 13):
            mc = map_m.get((curr_my, mo), {})
            mp = map_m.get((prev_my, mo), {})
            monthly_chart.append({
                "month": PERSIAN_MONTHS[mo - 1],
                "curr_year": curr_my,
                "prev_year": prev_my,
                "curr": mc.get("month_sales"),
                "prev": mp.get("month_sales"),
                "curr_ytd": mc.get("ytd_curr"),
                "prev_ytd": mc.get("ytd_prev") if mc.get("ytd_prev") is not None else mp.get("ytd_curr"),
            })

    # --- خلاصه آفلاین از CSV برای زمانی که تاریخچه کامل هنوز دانلود نشده ---
    sales_c_csv = safe_float(row.get(cum_sales_col), 1) if cum_sales_col else None
    sales_p_csv = safe_float(row.get("فروش_تجمعی_پارسال"), 1)
    latest_m_title = norm_fa(row.get("عنوان_ماهانه", ""))
    my_r, mm_r = extract_jalali_ym(latest_m_title)
    latest_i_title = norm_fa(row.get("عنوان_صورت_مالی", ""))
    iy_r, im_r = extract_jalali_ym(latest_i_title)

    return {
        "has_full_history": has_full_history,
        "latest_interim_ym": f"{iy_r}/{im_r:02d}" if (iy_r and im_r) else "—",
        "latest_monthly_ym": f"{my_r}/{mm_r:02d}" if (my_r and mm_r) else "—",
        "canslim": {
            "years": [str(y) for y in years_sorted],
            "rows": canslim_rows,
            "ok": canslim_ok,
            "annual_ok": annual_growth_ok,
            "best_q_ok": best_q_ok,
        },
        "last4_compare": last4_compare,
        "ttm": {
            "series": ttm_series,
            "ok": ttm_ok,
            "slope_ok": ttm_slope_ok,
        },
        "margin_grid": margin_grid,
        "monthly_sales": monthly_chart,
        "csv_fallback": {
            "sales_curr": sales_c_csv, "sales_prev": sales_p_csv,
            "rev_curr": safe_float(row.get("درآمد_عملیاتی_دوره"), 1),
            "rev_prev": safe_float(row.get("درآمد_عملیاتی_پارسال"), 1),
            "op_curr": safe_float(row.get("سود_عملیاتی_دوره"), 1),
            "op_prev": safe_float(row.get("سود_عملیاتی_پارسال"), 1),
            "np_curr": safe_float(row.get("سود_خالص_دوره"), 1),
            "np_prev": safe_float(row.get("سود_خالص_پارسال"), 1),
            "ocf_curr": safe_float(row.get("جریان_نقد_عملیاتی"), 1),
        },
    }


# =============================================================================
# ساخت داده یکپارچه داشبورد
# =============================================================================
def build_payload(
    scored_df: pd.DataFrame,
    latest_date: str,
    codal_cache: dict[str, dict[str, Any]],
    pe_cache: dict[str, dict[str, Any]],
    target_top: int = DEFAULT_TOP_N,
) -> dict[str, Any]:
    cum_sales_col = screener.find_matching_column(list(scored_df.columns), r"^فروش_تجمعی_14\d{2}$")

    valid_pe = scored_df[scored_df["Forward_PE_نهایی"].between(1.0, 35.0)]
    ind_stats = (
        valid_pe.groupby("صنعت_نهایی")["Forward_PE_نهایی"]
        .agg(p10=lambda s: float(np.percentile(s, 10)), med="median", p90=lambda s: float(np.percentile(s, 90)))
        .to_dict("index")
    )

    records = []
    for _, row in scored_df.iterrows():
        sym = norm_fa(row.get("نماد"))
        passed = bool(row.get("نتیجه_فیلتر_اولیه"))
        has_codal = sym in codal_cache
        has_pe = sym in pe_cache
        if not passed and not has_codal and not has_pe:
            continue

        ind = str(row.get("صنعت_نهایی") or "نامشخص")
        pe = safe_float(row.get("Forward_PE_نهایی"))
        ist = ind_stats.get(ind, {"p10": 3.5, "med": 6.0, "p90": 10.0})

        p_obj = pe_cache.get(sym)
        if p_obj and p_obj.get("pe_profile", {}).get("p10_floor") is not None:
            prof = p_obj["pe_profile"]
            pe_band = {
                "source": "historical",
                "floor": prof["p10_floor"], "median": prof["median"], "ceiling": prof["p90_ceiling"],
                "min": prof["min"], "max": prof["max"], "pos_pct": prof["position_pct"],
                "months": p_obj.get("months_count", 0), "series": p_obj.get("series", []),
            }
        else:
            p10, med, p90 = round(ist["p10"], 2), round(ist["med"], 2), round(ist["p90"], 2)
            pos = round(max(0.0, min(100.0, ((pe - p10) / (p90 - p10)) * 100.0)), 1) if (pe is not None and (p90 - p10) > 0.1) else None
            pe_band = {
                "source": "industry",
                "floor": p10, "median": med, "ceiling": p90,
                "min": p10, "max": p90, "pos_pct": pos, "months": 0, "series": [],
            }

        deep = build_deep_analytics(codal_cache.get(sym), row, cum_sales_col)

        # محاسبه P/S حدودی در صورت وجود فروش و ارزش بازار
        mcap_bt = safe_float(row.get("ارزش_بازار_میلیارد_تومان"))
        rev_ann = safe_float(row.get("درآمد_عملیاتی_سال_قبل"))
        ps_val = round((mcap_bt * 10000.0) / rev_ann, 2) if (mcap_bt and rev_ann and rev_ann > 0) else None

        records.append({
            "sym": sym,
            "name": str(row.get("نام") or sym),
            "ind": ind,
            "passed": passed,
            "tag": str(row.get("برچسب_استراتژی") or ""),
            "conf": str(row.get("اطمینان_برآورد") or "—"),
            "price": safe_float(row.get("قیمت_مبنا"), 0),
            "mcap_bt": mcap_bt,
            "eps_fwd": safe_float(row.get("EPS_Forward"), 0),
            "pe": pe,
            "ps": ps_val,
            "rel_pe": safe_float(row.get("نسبت_PE_به_صنعت")),
            "sales_g": safe_float(row.get("رشد_فروش_درصد"), 1),
            "op_g": safe_float(row.get("رشد_سود_عملیاتی_درصد"), 1),
            "roe": safe_float(row.get("ROE_آینده_نگر_درصد"), 1),
            "ocf_ratio": safe_float(row.get("کیفیت_نقدی_سود_OCF")),
            "curr_ratio": safe_float(row.get("نسبت_جاری")),
            "dy": safe_float(row.get("بازده_سود_نقدی_آینده_درصد"), 1),
            "payout": safe_float(row.get("درصد_تقسیم_سود"), 1),
            "ret_cap": safe_float(row.get("سود_انباشته_به_سرمایه_درصد"), 0),
            "score": safe_float(row.get("امتیاز_نهایی_ترکیبی"), 1),
            "pe_band": pe_band,
            "deep": deep,
        })

    records.sort(key=lambda x: (x["score"] is not None, x["score"] or -1), reverse=True)

    return {
        "latest_date": latest_date,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "total_universe": len(scored_df),
        "passed_count": int(scored_df["نتیجه_فیلتر_اولیه"].sum()),
        "top_target": target_top,
        "codal_cached_count": sum(1 for r in records if r["deep"]["has_full_history"]),
        "pe_cached_count": sum(1 for r in records if r["pe_band"]["source"] == "historical"),
        "industries": sorted(list({r["ind"] for r in records})),
        "records": records,
    }


# =============================================================================
# قالب HTML تعاملی (تم تیره حرفه‌ای الهام‌گرفته از تصاویر مرجع — ۱۰۰٪ آفلاین)
# =============================================================================
HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="fa" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>داشبورد جامع بنیادی، TTM، کانسلیم و نمایه P/E</title>
<style>
  :root {
    --bg: #080b18;
    --bg2: #0f1429;
    --card: rgba(20, 26, 51, 0.88);
    --card2: rgba(13, 18, 37, 0.92);
    --border: rgba(139, 92, 246, 0.25);
    --text: #f1f5f9;
    --muted: #94a3b8;
    --purple: #8b5cf6;
    --purple2: #a855f7;
    --cyan: #38bdf8;
    --green: #22c55e;
    --amber: #f59e0b;
    --red: #ef4444;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0; padding: 16px 20px;
    background: radial-gradient(circle at 15% 15%, rgba(139,92,246,0.18), transparent 40%),
                radial-gradient(circle at 85% 20%, rgba(56,189,248,0.12), transparent 40%),
                var(--bg);
    color: var(--text);
    font-family: Tahoma, "Segoe UI", system-ui, sans-serif;
    font-size: 13px; line-height: 1.55;
    min-height: 100vh;
  }
  .topbar {
    display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px;
    padding: 12px 16px; border-radius: 14px;
    background: var(--card); border: 1px solid var(--border);
    margin-bottom: 14px;
  }
  .topbar h1 { margin: 0; font-size: 18px; color: #fff; }
  .topbar .sub { font-size: 11.5px; color: var(--muted); margin-top: 2px; }
  .kpi-row { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 10px; margin-bottom: 14px; }
  .kpi {
    background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 10px 14px;
  }
  .kpi .k { font-size: 11px; color: var(--muted); }
  .kpi .v { font-size: 19px; font-weight: bold; margin-top: 3px; color: var(--cyan); }
  .tabs { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 14px; }
  .tab-btn {
    background: var(--card2); color: var(--muted); border: 1px solid var(--border);
    padding: 9px 15px; border-radius: 10px; cursor: pointer; font-family: inherit; font-size: 12.5px;
    transition: 0.15s;
  }
  .tab-btn.active {
    background: linear-gradient(135deg, var(--purple), var(--purple2));
    color: #fff; font-weight: bold; border-color: var(--purple2);
    box-shadow: 0 0 18px rgba(139,92,246,0.4);
  }
  .tab-pane { display: none; }
  .tab-pane.active { display: block; }
  .card {
    background: var(--card); border: 1px solid var(--border); border-radius: 14px;
    padding: 15px; margin-bottom: 14px;
  }
  .card h2 { margin: 0 0 10px 0; font-size: 14.5px; color: #fff; display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; }
  .controls { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 10px; }
  select, input[type="text"] {
    background: var(--card2); color: var(--text); border: 1px solid var(--border);
    padding: 7px 10px; border-radius: 8px; font-family: inherit; font-size: 12px;
  }
  .subtabs { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 12px; }
  .subtab {
    background: var(--card2); color: #cbd5e1; border: 1px solid rgba(148,163,184,0.22);
    padding: 6px 13px; border-radius: 8px; cursor: pointer; font-family: inherit; font-size: 12px;
  }
  .subtab.active { background: var(--purple); color: #fff; border-color: var(--purple2); font-weight: bold; }
  .subpane { display: none; }
  .subpane.active { display: block; }
  .hero-grid { display: grid; grid-template-columns: 310px 1fr; gap: 14px; align-items: start; }
  @media (max-width: 960px) { .hero-grid { grid-template-columns: 1fr; } }
  .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(360px, 1fr)); gap: 14px; }
  .mini-cards { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; margin: 10px 0; }
  .mini {
    background: var(--card2); border: 1px solid rgba(148,163,184,0.18); border-radius: 9px;
    padding: 8px; text-align: center;
  }
  .mini .k { font-size: 10.5px; color: var(--muted); }
  .mini .v { font-size: 14px; font-weight: bold; color: #fff; margin-top: 2px; }
  .check-row { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 10px; }
  .badge { display: inline-block; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: bold; }
  .b-green { background: rgba(34,197,94,0.18); color: #4ade80; border: 1px solid rgba(34,197,94,0.35); }
  .b-amber { background: rgba(245,158,11,0.18); color: #fbbf24; border: 1px solid rgba(245,158,11,0.35); }
  .b-red   { background: rgba(239,68,68,0.18); color: #f87171; border: 1px solid rgba(239,68,68,0.35); }
  .b-blue  { background: rgba(56,189,248,0.16); color: #38bdf8; border: 1px solid rgba(56,189,248,0.32); }
  .b-purple{ background: rgba(139,92,246,0.2); color: #c4b5fd; border: 1px solid rgba(139,92,246,0.4); }
  .matrix-table { width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 6px; }
  .matrix-table th, .matrix-table td {
    padding: 9px 10px; border: 1px solid rgba(148,163,184,0.18); text-align: center;
  }
  .matrix-table th { background: rgba(15,23,42,0.9); color: #c4b5fd; }
  .cell-pos { background: rgba(34,197,94,0.14); color: #4ade80; font-weight: bold; }
  .cell-neg { background: rgba(239,68,68,0.15); color: #f87171; font-weight: bold; }
  .cell-muted { color: #94a3b8; font-size: 11px; }
  .gauge-bar {
    position: relative; height: 22px; border-radius: 11px; margin: 16px 0 8px 0;
    background: linear-gradient(to left, #22c55e 0%, #f59e0b 50%, #ef4444 100%);
  }
  .gauge-pin {
    position: absolute; top: -6px; width: 12px; height: 34px; border-radius: 4px;
    background: #fff; border: 2px solid #0f172a; transform: translateX(50%);
    box-shadow: 0 0 12px rgba(255,255,255,0.85);
  }
  .gauge-labels { display: flex; justify-content: space-between; font-size: 11.5px; color: var(--muted); }
  .rank-table { width: 100%; border-collapse: collapse; font-size: 12px; }
  .rank-table th, .rank-table td { padding: 8px 9px; border-bottom: 1px solid rgba(148,163,184,0.16); text-align: center; }
  .rank-table th { background: var(--card2); color: var(--cyan); cursor: pointer; position: sticky; top: 0; }
  .rank-table tr:hover td { background: rgba(139,92,246,0.12); cursor: pointer; }
  .svg-wrap { width: 100%; overflow-x: auto; }
  svg text { font-family: Tahoma, sans-serif; }
  .hint-box {
    background: rgba(139,92,246,0.1); border: 1px dashed var(--purple2);
    padding: 12px 14px; border-radius: 10px; color: #e2e8f0; font-size: 12px; margin-top: 8px;
  }
  code { background: #070a14; color: #38bdf8; padding: 2px 7px; border-radius: 5px; direction: ltr; display: inline-block; margin-top: 4px; }
  .tooltip {
    position: fixed; pointer-events: none; z-index: 9999; display: none;
    background: rgba(10, 14, 28, 0.97); border: 1px solid var(--purple2);
    color: #fff; padding: 9px 12px; border-radius: 8px; font-size: 11.5px;
    box-shadow: 0 10px 28px rgba(0,0,0,0.6); max-width: 280px;
  }
</style>
</head>
<body>

<div class="topbar">
  <div>
    <h1>داشبورد جامع بنیادی، روند TTM، کانسلیم فصلی و نمایه کف/سقف P/E</h1>
    <div class="sub" id="metaSub"></div>
  </div>
  <div id="cacheStatus"></div>
</div>

<div class="kpi-row" id="kpiRow"></div>

<div class="tabs">
  <button class="tab-btn active" onclick="switchMainTab('symbol', this)">۱. تحلیل عمیق نماد (TTM / کانسلیم / حاشیه سود / P/E)</button>
  <button class="tab-btn" onclick="switchMainTab('scatter', this)">۲. نقشه ارزندگی–رشد (Scatter)</button>
  <button class="tab-btn" onclick="switchMainTab('table', this)">۳. جدول رتبه‌بندی ۵۰ برتر و کل نمادها</button>
</div>

<!-- MAIN TAB 1: SYMBOL DEEP DIVE -->
<div id="main-symbol" class="tab-pane active">
  <div class="card">
    <div class="controls">
      <label><b>انتخاب نماد:</b></label>
      <input type="text" id="symSearch" placeholder="جستجو (مثلاً خراسان، فملی، دشیری)..." oninput="filterSymDropdown()">
      <select id="symSelect" onchange="renderSymbol(this.value)" style="min-width:260px;"></select>
      <span id="symTopBadges"></span>
    </div>
  </div>

  <div class="hero-grid">
    <!-- LEFT PANEL: GAUGE & SNAPSHOT -->
    <div class="card">
      <div id="scoreGaugeWrap" style="text-align:center;"></div>
      <div id="symIdentity" style="text-align:center;margin-top:4px;"></div>
      <div class="mini-cards" id="symMiniCards"></div>
      <div id="symMetaTable" style="font-size:12px;color:#cbd5e1;"></div>
    </div>

    <!-- RIGHT PANEL: SUB-TABS -->
    <div class="card">
      <div class="check-row" id="symChecks"></div>
      <div class="subtabs">
        <button class="subtab active" onclick="switchSubTab('ttm', this)">روند سودآوری TTM</button>
        <button class="subtab" onclick="switchSubTab('canslim', this)">کانسلیم و ۴ فصل آخر</button>
        <button class="subtab" onclick="switchSubTab('margins', this)">حاشیه سود ۴ دوره‌ای (۳/۶/۹/۱۲)</button>
        <button class="subtab" onclick="switchSubTab('monthly', this)">فروش کل ماهانه</button>
        <button class="subtab" onclick="switchSubTab('peband', this)">نمایه کف و سقف P/E و پول حقیقی</button>
      </div>

      <div id="sub-ttm" class="subpane active">
        <div class="svg-wrap" id="ttmChartWrap"></div>
        <div id="ttmNote"></div>
      </div>

      <div id="sub-canslim" class="subpane">
        <div style="overflow-x:auto;" id="canslimMatrixWrap"></div>
        <div class="controls" style="margin-top:14px;">
          <label><b>مقایسه ۴ فصل آخر با مشابه پارسال:</b></label>
          <select id="l4Metric" onchange="renderLast4Chart()">
            <option value="np">سود خالص</option>
            <option value="op">سود عملیاتی</option>
            <option value="rev">درآمد عملیاتی</option>
          </select>
        </div>
        <div class="svg-wrap" id="last4ChartWrap"></div>
      </div>

      <div id="sub-margins" class="subpane">
        <div class="controls">
          <label><b>نوع حاشیه سود:</b></label>
          <select id="marginType" onchange="renderMarginGrid()">
            <option value="op">حاشیه سود عملیاتی</option>
            <option value="gp">حاشیه سود ناخالص</option>
            <option value="np">حاشیه سود خالص</option>
          </select>
        </div>
        <div class="grid-2" id="marginGridWrap"></div>
      </div>

      <div id="sub-monthly" class="subpane">
        <div class="controls">
          <button class="subtab active" id="btnMSingle" onclick="setMonthlyMode('single')">فروش کل ماهانه</button>
          <button class="subtab" id="btnMYtd" onclick="setMonthlyMode('ytd')">فروش کل ماهانه تجمعی</button>
        </div>
        <div class="svg-wrap" id="monthlyChartWrap"></div>
      </div>

      <div id="sub-peband" class="subpane">
        <div id="peGaugeWrap"></div>
        <div class="grid-2" style="margin-top:12px;">
          <div class="svg-wrap" id="peHistWrap"></div>
          <div class="svg-wrap" id="mfHistWrap"></div>
        </div>
      </div>
    </div>
  </div>
</div>

<!-- MAIN TAB 2: SCATTER -->
<div id="main-scatter" class="tab-pane">
  <div class="card">
    <div class="controls">
      <select id="scBucket" onchange="renderScatter()">
        <option value="top50">۵۰ نماد برتر بنیادی</option>
        <option value="all">همه نمادهای تأییدشده</option>
        <option value="core">سبد هسته (Core)</option>
        <option value="dps">سود نقدی هوشمند</option>
        <option value="cap">پتانسیل افزایش سرمایه</option>
      </select>
      <select id="scIndustry" onchange="renderScatter()"><option value="ALL">همه صنایع</option></select>
      <select id="scYAxis" onchange="renderScatter()">
        <option value="sales_g">رشد فروش (%)</option>
        <option value="op_g">رشد سود عملیاتی (%)</option>
        <option value="roe">ROE آینده‌نگر (%)</option>
        <option value="dy">بازده سود نقدی (%)</option>
      </select>
      <input type="text" id="scSearch" placeholder="جستجوی نماد..." oninput="renderScatter()">
      <span style="color:var(--muted);font-size:11.5px;">💡 گوشه <b>بالا-چپ</b> = بهترین ترکیب ارزندگی + رشد</span>
    </div>
    <div class="svg-wrap" id="scatterWrap"></div>
  </div>
</div>

<!-- MAIN TAB 3: TABLE -->
<div id="main-table" class="tab-pane">
  <div class="card">
    <div class="controls">
      <select id="tbBucket" onchange="renderTable()">
        <option value="top50">۵۰ نماد برتر بنیادی</option>
        <option value="all">همه نمادهای تأییدشده</option>
        <option value="core">سبد هسته (Core)</option>
        <option value="dps">سود نقدی هوشمند</option>
        <option value="cap">پتانسیل افزایش سرمایه</option>
        <option value="cached">فقط دارای تاریخچه کدال/P/E</option>
      </select>
      <select id="tbIndustry" onchange="renderTable()"><option value="ALL">همه صنایع</option></select>
      <input type="text" id="tbSearch" placeholder="جستجوی نماد..." oninput="renderTable()">
    </div>
    <div style="overflow-x:auto; max-height: 600px;">
      <table class="rank-table">
        <thead>
          <tr>
            <th onclick="sortTable('sym')">نماد</th>
            <th onclick="sortTable('ind')">صنعت</th>
            <th onclick="sortTable('score')">امتیاز</th>
            <th onclick="sortTable('pe')">P/E</th>
            <th onclick="sortTable('pe_pos')">باند P/E</th>
            <th onclick="sortTable('sales_g')">رشد فروش٪</th>
            <th onclick="sortTable('op_g')">رشد سود عم.٪</th>
            <th onclick="sortTable('roe')">ROE٪</th>
            <th onclick="sortTable('dy')">بازده نقدی٪</th>
            <th onclick="sortTable('ret_cap')">انباشته/سرمایه٪</th>
            <th>وضعیت کش</th>
          </tr>
        </thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>
  </div>
</div>

<div class="tooltip" id="tooltip"></div>

<script>
const DATA = __PAYLOAD_JSON__;
let currentSym = null;
let monthlyMode = 'single';
let sortKey = 'score';
let sortAsc = false;

function fmt(v, d=1) {
  if (v === null || v === undefined || Number.isNaN(Number(v))) return '—';
  return Number(v).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d });
}
function fmtInt(v) {
  if (v === null || v === undefined || Number.isNaN(Number(v))) return '—';
  return Math.round(Number(v)).toLocaleString('en-US');
}
function showTip(evt, html) {
  const tt = document.getElementById('tooltip');
  tt.innerHTML = html; tt.style.display = 'block';
  tt.style.left = Math.min(evt.clientX + 14, window.innerWidth - 295) + 'px';
  tt.style.top = Math.min(evt.clientY + 14, window.innerHeight - 160) + 'px';
}
function hideTip() { document.getElementById('tooltip').style.display = 'none'; }

function matchBucket(r, b, idx) {
  if (b === 'top50') return idx < DATA.top_target;
  if (b === 'all') return r.passed;
  if (b === 'core') return r.tag.includes('هسته');
  if (b === 'dps') return r.tag.includes('سود نقدی هوشمند');
  if (b === 'cap') return r.tag.includes('افزایش سرمایه');
  if (b === 'cached') return r.deep.has_full_history || r.pe_band.source === 'historical';
  return true;
}

function peZoneBadge(pos, src) {
  if (pos === null || pos === undefined) return '<span class="badge b-blue">—</span>';
  const lbl = src === 'historical' ? 'تاریخی' : 'صنعت';
  if (pos <= 25) return `<span class="badge b-green">🟢 کف ${lbl} (${fmt(pos,0)}%)</span>`;
  if (pos <= 70) return `<span class="badge b-amber">🟡 متعادل ${lbl} (${fmt(pos,0)}%)</span>`;
  return `<span class="badge b-red">🔴 سقف ${lbl} (${fmt(pos,0)}%)</span>`;
}

function init() {
  document.getElementById('metaSub').textContent = `تاریخ مبنا: ${DATA.latest_date} | تولید گزارش: ${DATA.generated_at}`;
  document.getElementById('cacheStatus').innerHTML =
    `<span class="badge b-purple">کدال تاریخی: ${DATA.codal_cached_count} نماد</span> &nbsp;` +
    `<span class="badge b-blue">P/E تاریخی TSETMC: ${DATA.pe_cached_count} نماد</span>`;

  document.getElementById('kpiRow').innerHTML = `
    <div class="kpi"><div class="k">تأییدشده در فیلتر بنیادی</div><div class="v">${DATA.passed_count} <span style="font-size:11px;color:var(--muted)">از ${DATA.total_universe}</span></div></div>
    <div class="kpi"><div class="k">سبد هدف برتر بنیادی</div><div class="v" style="color:var(--purple2)">${DATA.top_target} نماد</div></div>
    <div class="kpi"><div class="k">دارای تاریخچه فصلی کدال</div><div class="v" style="color:var(--green)">${DATA.codal_cached_count}</div></div>
    <div class="kpi"><div class="k">دارای کف/سقف P/E اختصاصی</div><div class="v" style="color:var(--amber)">${DATA.pe_cached_count}</div></div>
  `;

  ['scIndustry', 'tbIndustry'].forEach(id => {
    const sel = document.getElementById(id);
    DATA.industries.forEach(ind => {
      const o = document.createElement('option'); o.value = ind; o.textContent = ind; sel.appendChild(o);
    });
  });

  populateSymDropdown(DATA.records);
  if (DATA.records.length) renderSymbol(DATA.records[0].sym);
  renderScatter();
  renderTable();
}

function populateSymDropdown(list) {
  const sel = document.getElementById('symSelect');
  sel.innerHTML = '';
  list.forEach(r => {
    const o = document.createElement('option');
    o.value = r.sym;
    const star = (r.deep.has_full_history && r.pe_band.source === 'historical') ? '★ ' : (r.deep.has_full_history ? '◆ ' : '');
    o.textContent = `${star}${r.sym} — ${r.ind} (امتیاز ${fmt(r.score,1)})`;
    sel.appendChild(o);
  });
}

function filterSymDropdown() {
  const q = document.getElementById('symSearch').value.trim();
  const list = q ? DATA.records.filter(r => r.sym.includes(q) || r.name.includes(q) || r.ind.includes(q)) : DATA.records;
  populateSymDropdown(list);
  if (list.length) renderSymbol(list[0].sym);
}

function switchMainTab(name, btn) {
  document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById('main-' + name).classList.add('active');
  if (btn) btn.classList.add('active');
}

function switchSubTab(name, btn) {
  document.querySelectorAll('.subpane').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.subtabs .subtab').forEach(b => b.classList.remove('active'));
  document.getElementById('sub-' + name).classList.add('active');
  if (btn) btn.classList.add('active');
}

function openSymbol(sym) {
  document.getElementById('symSearch').value = '';
  populateSymDropdown(DATA.records);
  document.getElementById('symSelect').value = sym;
  renderSymbol(sym);
  switchMainTab('symbol', document.querySelectorAll('.tab-btn')[0]);
}

// =========================================================================
// SEMI-CIRCULAR SCORE GAUGE (LIKE REFERENCE SCREENSHOTS)
// =========================================================================
function renderScoreGauge(score) {
  const s = Math.max(0, Math.min(100, Number(score || 0)));
  const ang = Math.PI - (s / 100) * Math.PI;
  const cx = 120, cy = 110, r = 82;
  const nx = cx + (r - 12) * Math.cos(ang);
  const ny = cy - (r - 12) * Math.sin(ang);
  return `
    <svg viewBox="0 0 240 138" style="width:220px;max-width:100%;">
      <defs>
        <linearGradient id="gGrad" x1="0%" y1="0%" x2="100%" y2="0%">
          <stop offset="0%" stop-color="#ef4444"/>
          <stop offset="50%" stop-color="#f59e0b"/>
          <stop offset="100%" stop-color="#22c55e"/>
        </linearGradient>
      </defs>
      <path d="M 38 110 A 82 82 0 0 1 202 110" fill="none" stroke="#1e293b" stroke-width="18" stroke-linecap="round"/>
      <path d="M 38 110 A 82 82 0 0 1 202 110" fill="none" stroke="url(#gGrad)" stroke-width="14" stroke-linecap="round"/>
      <line x1="${cx}" y1="${cy}" x2="${nx}" y2="${ny}" stroke="#fff" stroke-width="3.5" stroke-linecap="round"/>
      <circle cx="${cx}" cy="${cy}" r="7" fill="#fff"/>
      <text x="${cx}" y="${cy + 24}" fill="#fff" font-size="22" font-weight="bold" text-anchor="middle">${fmt(s,0)}</text>
    </svg>`;
}

// =========================================================================
// RENDER FULL SYMBOL VIEW
// =========================================================================
function renderSymbol(sym) {
  currentSym = sym;
  const r = DATA.records.find(x => x.sym === sym);
  if (!r) return;

  document.getElementById('symTopBadges').innerHTML =
    `<span class="badge b-purple">${r.tag || '—'}</span> &nbsp; ${peZoneBadge(r.pe_band.pos_pct, r.pe_band.source)}`;

  document.getElementById('scoreGaugeWrap').innerHTML = renderScoreGauge(r.score);
  document.getElementById('symIdentity').innerHTML = `
    <div style="font-size:17px;font-weight:bold;color:#fff;">${r.name} (${r.sym})</div>
    <div style="font-size:12px;color:var(--muted);">صنعت: ${r.ind}</div>
    <div style="font-size:11px;color:var(--cyan);margin-top:3px;">آخرین فصلی: ${r.deep.latest_interim_ym} | آخرین ماهانه: ${r.deep.latest_monthly_ym}</div>
  `;

  document.getElementById('symMiniCards').innerHTML = `
    <div class="mini"><div class="k">EPS برآوردی</div><div class="v">${fmtInt(r.eps_fwd)}</div></div>
    <div class="mini"><div class="k">Forward P/E</div><div class="v" style="color:var(--cyan)">${fmt(r.pe,2)}</div></div>
    <div class="mini"><div class="k">P/S</div><div class="v">${fmt(r.ps,2)}</div></div>
  `;

  document.getElementById('symMetaTable').innerHTML = `
    <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px solid rgba(148,163,184,0.12);"><span>قیمت مبنا (ریال)</span><b>${fmtInt(r.price)}</b></div>
    <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px solid rgba(148,163,184,0.12);"><span>رشد فروش / سود عم.</span><b>${fmt(r.sales_g,1)}% / ${fmt(r.op_g,1)}%</b></div>
    <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px solid rgba(148,163,184,0.12);"><span>ROE آینده‌نگر</span><b>${fmt(r.roe,1)}%</b></div>
    <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px solid rgba(148,163,184,0.12);"><span>بازده سود نقدی (DY)</span><b style="color:var(--amber)">${fmt(r.dy,1)}%</b></div>
    <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px solid rgba(148,163,184,0.12);"><span>کیفیت نقدی (OCF/NP)</span><b>${fmt(r.ocf_ratio,2)}</b></div>
    <div style="display:flex;justify-content:space-between;padding:4px 0;"><span>سود انباشته / سرمایه</span><b style="color:var(--purple2)">${fmt(r.ret_cap,0)}%</b></div>
  `;

  const d = r.deep;
  document.getElementById('symChecks').innerHTML = `
    <span class="badge ${d.ttm.ok ? 'b-green' : 'b-amber'}">تأیید TTM: ${d.ttm.ok ? '✓' : '—'}</span>
    <span class="badge ${d.ttm.slope_ok ? 'b-green' : 'b-amber'}">رشد شیب TTM: ${d.ttm.slope_ok ? '✓' : '—'}</span>
    <span class="badge ${d.canslim.ok ? 'b-green' : 'b-amber'}">تأیید کانسلیم: ${d.canslim.ok ? '✓' : '—'}</span>
    <span class="badge ${d.canslim.annual_ok ? 'b-green' : 'b-amber'}">رشد سالیانه: ${d.canslim.annual_ok ? '✓' : '—'}</span>
    <span class="badge ${d.canslim.best_q_ok ? 'b-green' : 'b-amber'}">رکورد فصل: ${d.canslim.best_q_ok ? '✓' : '—'}</span>
  `;

  renderTTMChart(r);
  renderCanslimMatrix(r);
  renderLast4Chart();
  renderMarginGrid();
  renderMonthlyChart(r);
  renderPEBandTab(r);
}

// --- 1) TTM TREND LINE CHART ---
function renderTTMChart(r) {
  const s = r.deep.ttm.series || [];
  if (s.length < 2) {
    document.getElementById('ttmChartWrap').innerHTML = `
      <div class="hint-box">هنوز گزارش‌های چندساله کدال برای <b>${r.sym}</b> دانلود نشده است (در حالت آفلاین، فقط آخرین گزارش در دسترس است).<br>
      برای دریافت کامل ۴ سال کدال + TSETMC با VPN خاموش اجرا کنید:
      <code>python strategy_dashboard.py --symbols ${r.sym}</code><br>
      یا برای ۵۰ نماد برتر یکجا: <code>python strategy_dashboard.py --fetch-top 50</code></div>`;
    document.getElementById('ttmNote').innerHTML = '';
    return;
  }
  const W = 720, H = 310, padL = 52, padR = 26, padT = 32, padB = 46;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const vals = s.map(x => x.np);
  const yMin = Math.min(...vals, 0) * 0.9, yMax = Math.max(...vals, 1) * 1.15;
  const sx = i => padL + (i / Math.max(s.length - 1, 1)) * plotW;
  const sy = v => padT + plotH - ((v - yMin) / Math.max(yMax - yMin, 1)) * plotH;

  let svg = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;background:#070a18;border-radius:12px;">`;
  svg += `<defs><linearGradient id="ttmArea" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="#a855f7" stop-opacity="0.38"/><stop offset="100%" stop-color="#a855f7" stop-opacity="0"/></linearGradient></defs>`;
  for (let i = 0; i <= 4; i++) {
    const v = yMin + (i / 4) * (yMax - yMin);
    svg += `<line x1="${padL}" y1="${sy(v)}" x2="${padL+plotW}" y2="${sy(v)}" stroke="#1e293b"/>`;
  }
  const pts = s.map((x, i) => `${sx(i)},${sy(x.np)}`).join(' ');
  const areaPts = `${sx(0)},${padT+plotH} ${pts} ${sx(s.length-1)},${padT+plotH}`;
  svg += `<polygon points="${areaPts}" fill="url(#ttmArea)"/>`;
  svg += `<polyline fill="none" stroke="#c084fc" stroke-width="3" points="${pts}"/>`;

  s.forEach((x, i) => {
    svg += `<circle cx="${sx(i)}" cy="${sy(x.np)}" r="4.5" fill="#fff" stroke="#a855f7" stroke-width="2"
      onmousemove="showTip(event, '<b>${x.label}</b><br>سود خالص TTM: <b>${fmtInt(x.np)}</b> م.ریال<br>فروش TTM: ${fmtInt(x.rev)} م.ریال')"
      onmouseleave="hideTip()"/>`;
    if (i === s.length - 1 || i % Math.max(1, Math.ceil(s.length / 8)) === 0) {
      svg += `<text x="${sx(i)}" y="${sy(x.np)-10}" fill="#f1f5f9" font-size="10" text-anchor="middle">${fmtInt(x.np)}</text>`;
      svg += `<text x="${sx(i)}" y="${H-16}" fill="#94a3b8" font-size="10" text-anchor="middle">${x.label}</text>`;
    }
  });
  svg += `</svg>`;
  document.getElementById('ttmChartWrap').innerHTML = svg;
  document.getElementById('ttmNote').innerHTML = `<div style="font-size:11.5px;color:var(--muted);margin-top:6px;">واحد: میلیون ریال | هر نقطه برابر جمع سود خالص ۴ فصل متوالی منتهی به آن فصل است (اثر فصلی بودن کاملاً حذف شده).</div>`;
}

// --- 2) CANSLIM MATRIX + LAST 4 QUARTERS COMPARISON ---
function renderCanslimMatrix(r) {
  const cm = r.deep.canslim;
  if (!cm.years || cm.years.length === 0) {
    document.getElementById('canslimMatrixWrap').innerHTML = `<div class="hint-box">برای نمایش جدول کانسلیم فصلی <b>${r.sym}</b> با VPN خاموش اجرا کنید: <code>python strategy_dashboard.py --symbols ${r.sym}</code></div>`;
    return;
  }
  const yrs = cm.years.slice().reverse();
  let html = `<table class="matrix-table"><thead><tr><th>عملکرد / سال</th>${yrs.map(y => `<th>${y}</th>`).join('')}</tr></thead><tbody>`;
  cm.rows.forEach(row => {
    html += `<tr><td style="text-align:right;font-weight:bold;color:#e2e8f0;">${row.label}</td>`;
    yrs.forEach(y => {
      const v = row.vals[y];
      const g = row.growths[y];
      const cls = g === null ? '' : (g >= 0 ? 'cell-pos' : 'cell-neg');
      html += `<td class="${cls}">${v !== null ? fmtInt(v) : '—'}</td>`;
    });
    html += `</tr><tr><td class="cell-muted" style="text-align:right;">درصد پیشرفت ${row.label}</td>`;
    yrs.forEach(y => {
      const g = row.growths[y];
      const txt = g === null ? '—' : (g >= 0 ? `${fmt(g,0)}%` : `${fmt(Math.abs(g),0)}%-`);
      html += `<td class="cell-muted" style="color:${g===null?'#64748b':(g>=0?'#4ade80':'#f87171')}">${txt}</td>`;
    });
    html += `</tr>`;
  });
  html += `</tbody></table>`;
  document.getElementById('canslimMatrixWrap').innerHTML = html;
}

function renderLast4Chart() {
  const r = DATA.records.find(x => x.sym === currentSym);
  if (!r) return;
  const metric = document.getElementById('l4Metric').value;
  const l4 = r.deep.last4_compare || [];
  if (l4.length === 0) {
    document.getElementById('last4ChartWrap').innerHTML = '';
    return;
  }
  const W = 720, H = 250, padL = 36, padR = 26, padT = 32, padB = 42;
  const slotW = (W - padL - padR) / l4.length;
  const allVals = l4.flatMap(x => [x[metric+'_curr'] || 0, x[metric+'_prev'] || 0]).map(Math.abs);
  const mx = Math.max(...allVals, 1);
  const yBase = H - padB;
  const maxH = H - padT - padB - 14;

  let svg = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;background:#070a18;border-radius:12px;">`;
  svg += `<rect x="18" y="10" width="10" height="10" fill="#64748b"/><text x="34" y="19" fill="#94a3b8" font-size="11">فصل مشابه پارسال</text>`;
  svg += `<rect x="140" y="10" width="10" height="10" fill="#22c55e"/><text x="156" y="19" fill="#e2e8f0" font-size="11">فصل جاری</text>`;

  l4.forEach((x, i) => {
    const pv = x[metric+'_prev'] || 0, cv = x[metric+'_curr'] || 0, gv = x[metric+'_g'];
    const hp = (Math.max(0, pv) / mx) * maxH, hc = (Math.max(0, cv) / mx) * maxH;
    const xc = padL + i * slotW + slotW / 2;
    const bw = Math.min(34, slotW * 0.28);
    svg += `<rect x="${xc - bw - 3}" y="${yBase - hp}" width="${bw}" height="${Math.max(2,hp)}" rx="3" fill="#64748b"/>`;
    svg += `<rect x="${xc + 3}" y="${yBase - hc}" width="${bw}" height="${Math.max(2,hc)}" rx="3" fill="${cv >= pv ? '#22c55e' : '#ef4444'}"/>`;
    svg += `<text x="${xc - bw/2 - 3}" y="${yBase - hp - 5}" fill="#94a3b8" font-size="9.5" text-anchor="middle">${fmtInt(pv)}</text>`;
    svg += `<text x="${xc + bw/2 + 3}" y="${yBase - hc - 5}" fill="#fff" font-size="9.5" text-anchor="middle">${fmtInt(cv)}</text>`;
    if (gv !== null) {
      svg += `<text x="${xc}" y="${padT-4}" fill="${gv>=0?'#4ade80':'#f87171'}" font-size="10.5" font-weight="bold" text-anchor="middle">${gv>=0?'+':''}${fmt(gv,0)}%</text>`;
    }
    svg += `<text x="${xc}" y="${H-16}" fill="#cbd5e1" font-size="10.5" text-anchor="middle">${x.label}</text>`;
  });
  svg += `</svg>`;
  document.getElementById('last4ChartWrap').innerHTML = svg;
}

// --- 3) 2x2 MARGIN GRID (3M / 6M / 9M / 12M) ---
function renderMarginGrid() {
  const r = DATA.records.find(x => x.sym === currentSym);
  if (!r) return;
  const mType = document.getElementById('marginType').value;
  const titles = { '3': 'عملکرد سه ماهه', '6': 'عملکرد شش ماهه', '9': 'عملکرد نه ماهه', '12': 'عملکرد دوازده ماهه' };
  const tNames = { op: 'عملیاتی', gp: 'ناخالص', np: 'خالص' };
  const wrap = document.getElementById('marginGridWrap');

  wrap.innerHTML = ['9', '12', '3', '6'].map(pm => {
    const pts = (r.deep.margin_grid[pm] || []).filter(p => p[mType] !== null);
    if (pts.length === 0) {
      return `<div class="card" style="margin:0;background:var(--card2);"><h2>حاشیه سود ${tNames[mType]} (${titles[pm]})</h2><div style="color:var(--muted);font-size:12px;">داده تاریخی کافی موجود نیست.</div></div>`;
    }
    const W = 380, H = 190, padL = 34, padR = 20, padT = 26, padB = 34;
    const plotW = W - padL - padR, plotH = H - padT - padB;
    const vs = pts.map(p => p[mType]);
    const yMin = Math.min(...vs) - 5, yMax = Math.max(...vs) + 8;
    const sx = i => padL + (pts.length === 1 ? plotW/2 : (i / (pts.length - 1)) * plotW);
    const sy = v => padT + plotH - ((v - yMin) / Math.max(yMax - yMin, 1)) * plotH;
    const poly = pts.map((p, i) => `${sx(i)},${sy(p[mType])}`).join(' ');
    let svg = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;background:#070a18;border-radius:10px;">`;
    svg += `<polyline fill="none" stroke="#a78bfa" stroke-width="2.6" points="${poly}"/>`;
    pts.forEach((p, i) => {
      svg += `<circle cx="${sx(i)}" cy="${sy(p[mType])}" r="4" fill="#fff" stroke="#8b5cf6" stroke-width="2"
        onmousemove="showTip(event,'<b>${p.label}</b><br>حاشیه سود ${tNames[mType]}: <b>${fmt(p[mType],1)}%</b>')" onmouseleave="hideTip()"/>`;
      svg += `<text x="${sx(i)}" y="${sy(p[mType])-9}" fill="#e2e8f0" font-size="9.5" text-anchor="middle">${fmt(p[mType],1)}%</text>`;
      svg += `<text x="${sx(i)}" y="${H-11}" fill="#94a3b8" font-size="9.5" text-anchor="middle">${p.label}</text>`;
    });
    svg += `</svg>`;
    return `<div class="card" style="margin:0;background:var(--card2);"><h2>حاشیه سود ${tNames[mType]} — ${titles[pm]}</h2>${svg}</div>`;
  }).join('');
}

// --- 4) MONTHLY SALES COMPARISON (FARVARDIN–ESFAND) ---
function setMonthlyMode(mode) {
  monthlyMode = mode;
  document.getElementById('btnMSingle').classList.toggle('active', mode === 'single');
  document.getElementById('btnMYtd').classList.toggle('active', mode === 'ytd');
  const r = DATA.records.find(x => x.sym === currentSym);
  if (r) renderMonthlyChart(r);
}

function renderMonthlyChart(r) {
  const ms = r.deep.monthly_sales || [];
  if (ms.length === 0) {
    document.getElementById('monthlyChartWrap').innerHTML =
      `<div class="hint-box">هنوز گزارش‌های ماهانه ۲ سال اخیر برای <b>${r.sym}</b> دانلود نشده است.<br>با VPN خاموش اجرا کنید: <code>python strategy_dashboard.py --symbols ${r.sym}</code></div>`;
    return;
  }
  const kPrev = monthlyMode === 'single' ? 'prev' : 'prev_ytd';
  const kCurr = monthlyMode === 'single' ? 'curr' : 'curr_ytd';
  const W = 820, H = 310, padL = 32, padR = 20, padT = 36, padB = 46;
  const slotW = (W - padL - padR) / 12;
  const mx = Math.max(...ms.flatMap(m => [m[kPrev] || 0, m[kCurr] || 0]), 1);
  const yBase = H - padB, maxH = H - padT - padB - 14;
  const py = ms[0].prev_year, cy = ms[0].curr_year;

  let svg = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;background:#070a18;border-radius:12px;">`;
  svg += `<rect x="20" y="10" width="10" height="10" fill="#38bdf8"/><text x="35" y="19" fill="#94a3b8" font-size="11">${py}</text>`;
  svg += `<rect x="85" y="10" width="10" height="10" fill="#a855f7"/><text x="100" y="19" fill="#f1f5f9" font-size="11">${cy}</text>`;

  ms.forEach((m, i) => {
    const pv = m[kPrev] || 0, cv = m[kCurr] || 0;
    const hp = (pv / mx) * maxH, hc = (cv / mx) * maxH;
    const xc = padL + i * slotW + slotW / 2;
    const bw = Math.min(20, slotW * 0.34);
    if (pv > 0) {
      svg += `<rect x="${xc - bw - 2}" y="${yBase - hp}" width="${bw}" height="${Math.max(2,hp)}" rx="2" fill="#38bdf8"
        onmousemove="showTip(event,'<b>${m.month} ${py}</b><br>${fmtInt(pv)} م.ریال')" onmouseleave="hideTip()"/>`;
    }
    if (cv > 0) {
      svg += `<rect x="${xc + 2}" y="${yBase - hc}" width="${bw}" height="${Math.max(2,hc)}" rx="2" fill="#a855f7"
        onmousemove="showTip(event,'<b>${m.month} ${cy}</b><br>${fmtInt(cv)} م.ریال')" onmouseleave="hideTip()"/>`;
    }
    svg += `<text x="${xc}" y="${H-16}" fill="#cbd5e1" font-size="10" text-anchor="middle">${m.month}</text>`;
  });
  svg += `</svg>`;
  document.getElementById('monthlyChartWrap').innerHTML = svg;
}

// --- 5) P/E BAND PROFILE & MONEY FLOW ---
function renderPEBandTab(r) {
  const pb = r.pe_band;
  const isHist = pb.source === 'historical';
  const pos = pb.pos_pct !== null ? pb.pos_pct : 50;
  let html = `
    <div style="display:flex;justify-content:space-between;align-items:center;">
      <span><b>${isHist ? `باند اختصاصی P/E (${pb.months} ماه اخیر TSETMC)` : `باند مرجع صنعت (${r.ind})`}</b></span>
      <span>${peZoneBadge(pb.pos_pct, pb.source)}</span>
    </div>
    <div class="gauge-bar"><div class="gauge-pin" style="right:${pos}%"></div></div>
    <div class="gauge-labels">
      <span>🟢 کف (P10): <b>${fmt(pb.floor,2)}</b></span>
      <span>🟡 میانه: <b>${fmt(pb.median,2)}</b></span>
      <span>🔴 سقف (P90): <b>${fmt(pb.ceiling,2)}</b></span>
    </div>
    <div class="mini-cards" style="grid-template-columns:repeat(4,1fr);margin-top:12px;">
      <div class="mini"><div class="k">حداقل مطلق</div><div class="v">${fmt(pb.min,2)}</div></div>
      <div class="mini"><div class="k">P/E فعلی</div><div class="v" style="color:var(--cyan)">${fmt(r.pe,2)}</div></div>
      <div class="mini"><div class="k">حداکثر مطلق</div><div class="v">${fmt(pb.max,2)}</div></div>
      <div class="mini"><div class="k">نسبت به صنعت</div><div class="v">${fmt(r.rel_pe,2)}</div></div>
    </div>`;
  document.getElementById('peGaugeWrap').innerHTML = html;

  const series = pb.series || [];
  if (series.length < 2) {
    const msg = `<div class="hint-box">برای رسم نمودار ماهانه P/E و پول حقیقی <b>${r.sym}</b> با VPN خاموش اجرا کنید: <code>python strategy_dashboard.py --symbols ${r.sym}</code></div>`;
    document.getElementById('peHistWrap').innerHTML = msg;
    document.getElementById('mfHistWrap').innerHTML = '';
    return;
  }
  const W = 430, H = 220, padL = 38, padR = 14, padT = 20, padB = 34;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const pes = series.map(x => x.pe).filter(v => v !== null);
  const yMin = Math.max(0, Math.min(...pes, pb.floor || 999) * 0.85);
  const yMax = Math.max(...pes, pb.ceiling || 1) * 1.12;
  const sx = i => padL + (i / Math.max(series.length - 1, 1)) * plotW;
  const sy = v => padT + plotH - ((v - yMin) / Math.max(yMax - yMin, 0.5)) * plotH;

  let svg = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;background:#070a18;border-radius:10px;">`;
  if (pb.floor !== null && pb.ceiling !== null) {
    svg += `<rect x="${padL}" y="${sy(pb.ceiling)}" width="${plotW}" height="${Math.max(1,sy(pb.floor)-sy(pb.ceiling))}" fill="rgba(56,189,248,0.12)"/>`;
    svg += `<line x1="${padL}" y1="${sy(pb.ceiling)}" x2="${padL+plotW}" y2="${sy(pb.ceiling)}" stroke="#ef4444" stroke-dasharray="4,4"/>`;
    svg += `<line x1="${padL}" y1="${sy(pb.floor)}" x2="${padL+plotW}" y2="${sy(pb.floor)}" stroke="#22c55e" stroke-dasharray="4,4"/>`;
  }
  const pts = series.map((x,i)=>x.pe!==null?`${sx(i)},${sy(x.pe)}`:null).filter(Boolean).join(' ');
  svg += `<polyline fill="none" stroke="#38bdf8" stroke-width="2.4" points="${pts}"/>`;
  const step = Math.max(1, Math.ceil(series.length / 6));
  series.forEach((x,i)=>{
    if (x.pe!==null) svg += `<circle cx="${sx(i)}" cy="${sy(x.pe)}" r="3" fill="#38bdf8" onmousemove="showTip(event,'<b>${x.ym}</b><br>P/E: <b>${fmt(x.pe,2)}</b>')" onmouseleave="hideTip()"/>`;
    if (i % step === 0 || i === series.length - 1) svg += `<text x="${sx(i)}" y="${H-10}" fill="#94a3b8" font-size="9" text-anchor="middle">${x.ym}</text>`;
  });
  svg += `</svg>`;
  document.getElementById('peHistWrap').innerHTML = svg;

  const mfMax = Math.max(...series.map(x => Math.abs(x.money_flow_bt || 0)), 1);
  const y0 = padT + plotH / 2, bw = Math.max(5, (plotW / series.length) * 0.65);
  let svg2 = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;background:#070a18;border-radius:10px;">`;
  svg2 += `<line x1="${padL}" y1="${y0}" x2="${padL+plotW}" y2="${y0}" stroke="#475569"/>`;
  series.forEach((x,i)=>{
    const v = x.money_flow_bt || 0, h = (Math.abs(v) / mfMax) * (plotH / 2 - 10);
    const px = padL + (i + 0.5) * (plotW / series.length) - bw / 2;
    svg2 += `<rect x="${px}" y="${v>=0?y0-h:y0}" width="${bw}" height="${Math.max(1.5,h)}" rx="2" fill="${v>=0?'#22c55e':'#ef4444'}"
      onmousemove="showTip(event,'<b>${x.ym}</b><br>پول حقیقی: <b>${fmt(v,1)}</b> م.ت')" onmouseleave="hideTip()"/>`;
    if (i % step === 0 || i === series.length - 1) svg2 += `<text x="${px+bw/2}" y="${H-10}" fill="#94a3b8" font-size="9" text-anchor="middle">${x.ym}</text>`;
  });
  svg2 += `</svg>`;
  document.getElementById('mfHistWrap').innerHTML = svg2;
}

// =========================================================================
// TAB 2: SCATTER PLOT
// =========================================================================
function renderScatter() {
  const b = document.getElementById('scBucket').value;
  const ind = document.getElementById('scIndustry').value;
  const yk = document.getElementById('scYAxis').value;
  const q = document.getElementById('scSearch').value.trim();

  const items = DATA.records.filter((r, i) => matchBucket(r, b, i) && (ind === 'ALL' || r.ind === ind) && (!q || r.sym.includes(q)) && r.pe !== null && r[yk] !== null);
  if (!items.length) { document.getElementById('scatterWrap').innerHTML = '<p style="color:var(--muted)">موردی یافت نشد.</p>'; return; }

  const W = 940, H = 450, padL = 56, padR = 26, padT = 24, padB = 42;
  const plotW = W - padL - padR, plotH = H - padT - padB;
  const xs = items.map(r => r.pe), ys = items.map(r => r[yk]);
  const xMin = Math.max(0, Math.min(...xs) - 0.7), xMax = Math.min(22, Math.max(...xs) + 0.7);
  const yMin = Math.min(...ys) - 10, yMax = Math.max(...ys) + 12;
  const sx = x => padL + ((x - xMin) / Math.max(xMax - xMin, 0.5)) * plotW;
  const sy = y => padT + plotH - ((y - yMin) / Math.max(yMax - yMin, 1)) * plotH;

  let svg = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;max-width:1100px;background:#070a18;border-radius:12px;">`;
  for (let i = 0; i <= 5; i++) {
    const xv = xMin + (i / 5) * (xMax - xMin), yv = yMin + (i / 5) * (yMax - yMin);
    svg += `<line x1="${sx(xv)}" y1="${padT}" x2="${sx(xv)}" y2="${padT+plotH}" stroke="#1e293b"/>`;
    svg += `<text x="${sx(xv)}" y="${H-14}" fill="#94a3b8" font-size="10.5" text-anchor="middle">${xv.toFixed(1)}</text>`;
    svg += `<line x1="${padL}" y1="${sy(yv)}" x2="${padL+plotW}" y2="${sy(yv)}" stroke="#1e293b"/>`;
    svg += `<text x="${padL-8}" y="${sy(yv)+4}" fill="#94a3b8" font-size="10.5" text-anchor="end">${Math.round(yv)}%</text>`;
  }
  items.forEach(r => {
    const cx = sx(r.pe), cy = sy(r[yk]), rad = Math.max(6, Math.min(16, 5 + (r.dy || 0) * 0.45));
    const col = (r.score || 0) >= 75 ? '#22c55e' : ((r.score || 0) >= 62 ? '#a855f7' : '#38bdf8');
    svg += `<circle cx="${cx}" cy="${cy}" r="${rad}" fill="${col}" fill-opacity="0.78" stroke="#0f172a" style="cursor:pointer"
      onmousemove="showTip(event,'<b>${r.sym}</b> (${r.ind})<br>امتیاز: <b>${fmt(r.score,1)}</b> | P/E: <b>${fmt(r.pe,2)}</b><br>رشد فروش: <b>${fmt(r.sales_g,1)}%</b> | DY: <b>${fmt(r.dy,1)}%</b>')"
      onmouseleave="hideTip()" onclick="openSymbol('${r.sym}')"/>`;
    if (items.length <= 55 || (r.score || 0) >= 76) {
      svg += `<text x="${cx}" y="${cy-rad-3}" fill="#e2e8f0" font-size="10" text-anchor="middle" pointer-events="none">${r.sym}</text>`;
    }
  });
  svg += `</svg>`;
  document.getElementById('scatterWrap').innerHTML = svg;
}

// =========================================================================
// TAB 3: SORTABLE TABLE
// =========================================================================
function sortTable(k) {
  if (sortKey === k) sortAsc = !sortAsc; else { sortKey = k; sortAsc = (k === 'pe' || k === 'pe_pos'); }
  renderTable();
}
function renderTable() {
  const b = document.getElementById('tbBucket').value;
  const ind = document.getElementById('tbIndustry').value;
  const q = document.getElementById('tbSearch').value.trim();

  let list = DATA.records.filter((r, i) => matchBucket(r, b, i) && (ind === 'ALL' || r.ind === ind) && (!q || r.sym.includes(q) || r.name.includes(q)));
  list.sort((a, bO) => {
    const va = sortKey === 'pe_pos' ? a.pe_band.pos_pct : a[sortKey];
    const vb = sortKey === 'pe_pos' ? bO.pe_band.pos_pct : bO[sortKey];
    if (va === null || va === undefined) return 1;
    if (vb === null || vb === undefined) return -1;
    return typeof va === 'string' ? (sortAsc ? va.localeCompare(vb) : vb.localeCompare(va)) : (sortAsc ? va - vb : vb - va);
  });

  document.getElementById('tableBody').innerHTML = list.map(r => {
    const cs = (r.deep.has_full_history ? '✅کدال ' : '') + (r.pe_band.source === 'historical' ? '✅PE' : '');
    return `<tr onclick="openSymbol('${r.sym}')">
      <td><b>${r.sym}</b></td><td>${r.ind}</td>
      <td style="color:var(--green)"><b>${fmt(r.score,1)}</b></td>
      <td>${fmt(r.pe,2)}</td>
      <td>${peZoneBadge(r.pe_band.pos_pct, r.pe_band.source)}</td>
      <td>${fmt(r.sales_g,1)}%</td><td>${fmt(r.op_g,1)}%</td>
      <td>${fmt(r.roe,1)}%</td><td style="color:var(--amber)"><b>${fmt(r.dy,1)}%</b></td>
      <td style="color:var(--purple2)">${fmt(r.ret_cap,0)}%</td>
      <td>${cs || '<span style="color:var(--muted)">آفلاین</span>'}</td>
    </tr>`;
  }).join('');
}

init();
</script>
</body>
</html>
"""


def render_html(payload: dict[str, Any]) -> None:
    html = HTML_TEMPLATE.replace("__PAYLOAD_JSON__", json.dumps(payload, ensure_ascii=False))
    with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)


# =============================================================================
# اجرای اصلی
# =============================================================================
def main() -> None:
    parser = argparse.ArgumentParser(
        description="داشبورد جامع بنیادی، روند TTM، کانسلیم فصلی، حاشیه سود ۴دوره‌ای، فروش ماهانه و نمایه کف/سقف P/E"
    )
    parser.add_argument(
        "--fetch-top",
        type=int,
        default=0,
        help="دریافت تاریخچه ۴ ساله کدال + TSETMC برای N نماد برتر بنیادی (مثال: --fetch-top 50)",
    )
    parser.add_argument(
        "--symbols",
        nargs="+",
        default=[],
        help="دریافت تاریخچه کامل برای نمادهای دلخواه (مثال: --symbols فملی خراسان شغدیر دشیری)",
    )
    parser.add_argument(
        "--years",
        type=int,
        default=DEFAULT_YEARS,
        help="تعداد سال‌های تاریخچه کدال (پیش‌فرض: 4 سال = 16 فصل)",
    )
    parser.add_argument(
        "--months",
        type=int,
        default=DEFAULT_PE_MONTHS,
        help="تعداد ماه‌های تاریخچه P/E از TSETMC (پیش‌فرض: 24 ماه)",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="دریافت مجدد حتی اگر کش محلی موجود باشد",
    )
    parser.add_argument(
        "--skip-codal",
        action="store_true",
        help="فقط دریافت P/E از TSETMC و رد شدن از دانلود تاریخچه کدال",
    )
    parser.add_argument(
        "--skip-tse",
        action="store_true",
        help="فقط دریافت تاریخچه کدال و رد شدن از TSETMC",
    )
    args = parser.parse_args()

    print("در حال بارگذاری داده‌های کدال و محاسبه امتیازهای بنیادی...")
    merged, latest_date = screener.load_and_merge_data()
    scored = screener.compute_metrics_and_scores(merged)

    codal_cache = load_json_cache(CODAL_HIST_DIR)
    pe_cache = load_json_cache(PE_HIST_DIR)

    # تعیین لیست نمادهای هدف
    targets: list[str] = [norm_fa(s) for s in args.symbols if norm_fa(s)]
    if args.fetch_top > 0:
        ranked = scored[scored["نتیجه_فیلتر_اولیه"]].sort_values("امتیاز_نهایی_ترکیبی", ascending=False)
        for s in ranked["نماد"].head(args.fetch_top).tolist():
            sn = norm_fa(s)
            if sn not in targets:
                targets.append(sn)

    if targets:
        print(f"\nدریافت آنلاین داده‌های کامل برای {len(targets)} نماد (در حالت بدون VPN اجرا شود)...")
        s_codal = make_session(CODAL_HEADERS)
        try:
            if not args.skip_codal:
                s_codal.get("https://codal.ir/", timeout=(10, 20))
        except Exception:
            pass
        s_tse = make_session(TSE_HEADERS)
        scored_idx = scored.set_index(scored["نماد"].apply(norm_fa))

        for i, sym in enumerate(targets, start=1):
            row = scored_idx.loc[sym] if sym in scored_idx.index else None
            if isinstance(row, pd.DataFrame):
                row = row.iloc[0]

            if not args.skip_codal:
                existing_c = codal_cache.get(sym)
                has_valid_c = bool(existing_c and (existing_c.get("interim_reports") or existing_c.get("monthly_reports")))
                if has_valid_c and not args.force:
                    print(f"  [{i}/{len(targets)}] {sym} | کدال: از کش محلی (بدون ریکوئست مجدد)")
                else:
                    try:
                        c_data = fetch_codal_symbol_history(s_codal, sym, years=args.years)
                        n_i = len(c_data["interim_reports"])
                        n_m = len(c_data["monthly_reports"])
                        if n_i > 0 or n_m > 0:
                            save_json_cache(CODAL_HIST_DIR, c_data)
                            codal_cache[sym] = c_data
                            print(f"  [{i}/{len(targets)}] {sym} | کدال ✅ ({n_i} گزارش فصلی، {n_m} ماهانه)")
                        else:
                            print(f"  [{i}/{len(targets)}] {sym} | کدال ⚠️ 0 گزارش دریافت شد (در کش ذخیره نشد)")
                        time.sleep(0.5)
                    except Exception as exc:
                        print(f"  [{i}/{len(targets)}] {sym} | کدال ❌ {exc}")
                        time.sleep(1.0)

            if not args.skip_tse:
                existing_p = pe_cache.get(sym)
                has_valid_p = bool(existing_p and existing_p.get("series"))
                if has_valid_p and not args.force:
                    print(f"  [{i}/{len(targets)}] {sym} | TSETMC: از کش محلی (بدون ریکوئست مجدد)")
                else:
                    eps_f = safe_float(row.get("EPS_Forward")) if row is not None else None
                    eps_t = safe_float(row.get("EPS_تابلو")) if row is not None else None
                    sg = safe_float(row.get("رشد_فروش_درصد")) if row is not None else None
                    try:
                        p_data = fetch_tse_pe_history(s_tse, sym, eps_f, eps_t, sg, months=args.months)
                        save_json_cache(PE_HIST_DIR, p_data)
                        pe_cache[sym] = p_data
                        prof = p_data["pe_profile"]
                        print(
                            f"  [{i}/{len(targets)}] {sym} | TSETMC ✅ "
                            f"کف P10={prof['p10_floor']} | میانه={prof['median']} | سقف P90={prof['p90_ceiling']}"
                        )
                    except Exception as exc:
                        print(f"  [{i}/{len(targets)}] {sym} | TSETMC ❌ {exc}")

    payload = build_payload(scored, latest_date, codal_cache, pe_cache, target_top=DEFAULT_TOP_N)
    render_html(payload)
    print(f"\nداشبورد جامع ساخته شد: {OUTPUT_HTML}")
    print("کافی است فایل Strategy_Dashboard.html را با مرورگر (Chrome / Edge) باز کنید.")


if __name__ == "__main__":
    main()
