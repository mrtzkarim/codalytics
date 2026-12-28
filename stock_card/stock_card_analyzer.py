# -*- coding: utf-8 -*-
"""
سامانه هوشمند کارت تحلیلی نماد و مقایسه سریع بنیادی (مشابه StockArk)
====================================================================
استخراج خودکار صورت سود و زیان کامل، ترازنامه، جریان وجوه نقد، موجودی کالا و مواد اولیه،
وزن واردات و ترکیب سود ناخالص محصولات از گزارش‌های جامع کدال (GetAll) به همراه قیمت
و ارزش بازار از TSETMC (و فال‌بک خودکار به CSV محلی).

نحوه اجرا:
  1) با لیست نماد دلخواه:
       python stock_card_analyzer.py --symbols بموتو فملی فولاد خراسان
  2) با فایل watchlist.txt (هر خط یک نماد):
       python stock_card_analyzer.py
  3) اجبار به دریافت مجدد از کدال (بدون استفاده از کش):
       python stock_card_analyzer.py --symbols بموتو --force
  4) حالت کاملاً آفلاین (فقط از کش محلی stock_card_cache):
       python stock_card_analyzer.py --offline
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
import sys
import time
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Optional
from urllib.parse import urljoin

import jdatetime
import pandas as pd
import requests
from bs4 import BeautifulSoup

from stock_card_template import render_dashboard_html

BASE_DIR = Path(__file__).resolve().parent
ROOT_DIR = BASE_DIR.parent
CACHE_DIR = BASE_DIR / "stock_card_cache"
EXCEL_CACHE_DIR = ROOT_DIR / "excel_cache"
CODAL_HIST_DIR = ROOT_DIR / "codal_history_cache"
DEFAULT_WATCHLIST = BASE_DIR / "watchlist.txt"
DEFAULT_OUTPUT_HTML = BASE_DIR / "Stock_Comparison_Dashboard.html"
PARSED_CSV_PATH = ROOT_DIR / "Codal_Parsed_Numbers_Latest.csv"

CODAL_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://codal.ir/",
}

TSE_HEADERS = {
    "User-Agent": CODAL_HEADERS["User-Agent"],
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://www.tsetmc.com/",
    "Origin": "https://www.tsetmc.com",
}

_DIGIT_TRANS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")

PERSIAN_MONTH_NAMES = {
    1: "فروردین", 2: "اردیبهشت", 3: "خرداد",
    4: "تیر", 5: "مرداد", 6: "شهریور",
    7: "مهر", 8: "آبان", 9: "آذر",
    10: "دی", 11: "بهمن", 12: "اسفند",
}

PERSIAN_MONTH_DAYS = {
    1: 31, 2: 31, 3: 31, 4: 31, 5: 31, 6: 31,
    7: 30, 8: 30, 9: 30, 10: 30, 11: 30, 12: 29,
}

# کدهای گروه صنعت TSETMC (برای حالت فال‌بک CSV)
SECTOR_CODE_MAP = {
    "13": "استخراج کانه های فلزی",
    "27": "فلزات اساسی",
    "34": "خودرو و ساخت قطعات",
    "38": "قند و شکر",
    "39": "شرکتهای چند رشته ای صنعتی",
    "42": "محصولات غذایی و آشامیدنی به جز قند و شکر",
    "43": "مواد و محصولات دارویی",
    "44": "محصولات شیمیایی",
    "49": "کاشی و سرامیک",
    "53": "سیمان، آهک و گچ",
    "54": "سایر محصولات کانی غیرفلزی",
    "56": "سرمایه گذاریها",
    "57": "بانکها و موسسات اعتباری",
    "58": "سایر واسطه گریهای مالی",
    "60": "حمل و نقل، انبارداری و ارتباطات",
    "64": "مخابرات",
    "66": "بیمه و صندوق بازنشستگی",
    "70": "انبوه سازی، املاک و مستغلات",
    "72": "رایانه و فعالیت‌های وابسته به آن",
    "73": "اطلاعات و ارتباطات",
    "23": "فراورده های نفتی، کک و سوخت هسته ای",
    "25": "لاستیک و پلاستیک",
    "28": "ساخت محصولات فلزی",
    "29": "ماشین آلات و تجهیزات",
    "31": "ماشین آلات و دستگاه های برقی",
    "32": "ساخت دستگاه‌ها و وسایل ارتباطی",
    "40": "عرضه برق، گاز، بخار و آب گرم",
}

HOLDING_SECTORS = {"سرمایه گذاریها", "شرکتهای چند رشته ای صنعتی", "56", "39"}


# =============================================================================
# ابزارهای متن، عدد و تاریخ جلالی
# =============================================================================
def norm_fa(text: Any) -> str:
    if text is None or (isinstance(text, float) and math.isnan(text)):
        return ""
    s = str(text).translate(_DIGIT_TRANS)
    s = s.replace("ك", "ک").replace("ي", "ی").replace("ئ", "ی")
    s = s.replace("\u200c", " ").replace("\u0640", "").replace("\u00ad", "").replace("\u200f", "").replace("\u200e", "")
    return re.sub(r"\s+", " ", s).strip()


def norm_compact(text: Any) -> str:
    return re.sub(r"\s+", "", norm_fa(text))


def safe_filename(sym: str) -> str:
    return re.sub(r"[^\w\-]", "_", norm_fa(sym))


def to_num(val: Any) -> Optional[float]:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    if isinstance(val, (int, float)):
        f = float(val)
        return None if (math.isnan(f) or math.isinf(f)) else f
    s = norm_fa(val)
    if not s or s in {"-", "—", "–", "--", "N/A", "nan", "None"}:
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    elif s.endswith("-"):
        neg = True
        s = s[:-1].strip()
    s = s.replace(",", "").replace("٬", "").replace("،", "").replace("%", "").replace("٪", "").strip()
    try:
        v = float(s)
        if math.isnan(v) or math.isinf(v):
            return None
        return -abs(v) if neg else v
    except ValueError:
        return None


def detect_period_months(title: str) -> Optional[int]:
    t = norm_fa(title)
    m = re.search(r"دوره\s*(\d{1,2})\s*ماهه", t)
    if m:
        return int(m.group(1))
    if "سال مالی" in t or "سالانه" in t or "12 ماهه" in t:
        return 12
    return None


def extract_jalali_ymd(title: str) -> tuple[Optional[int], Optional[int], Optional[int]]:
    t = norm_fa(title)
    m = re.search(r"(1[34]\d{2})/(\d{1,2})/(\d{1,2})", t)
    if m:
        return int(m.group(1)), int(m.group(2)), int(m.group(3))
    m2 = re.search(r"(1[34]\d{2})/(\d{1,2})", t)
    if m2:
        mo = int(m2.group(2))
        return int(m2.group(1)), mo, PERSIAN_MONTH_DAYS.get(mo, 30)
    return None, None, None


def is_audited_title(title: str) -> bool:
    t = norm_fa(title)
    return ("حسابرسی شده" in t) and ("نشده" not in t)


def quarter_season_label(year: int, end_month: int) -> str:
    yy = str(year)[-2:]
    if end_month in (2, 3, 4):
        season = "بهار"
    elif end_month in (5, 6, 7):
        season = "تابستان"
    elif end_month in (8, 9, 10):
        season = "پاییز"
    else:
        season = "زمستان"
    return f"{season} {yy}"


def fiscal_year_key(year: int, end_month: int, period_months: int) -> tuple[int, int]:
    """
    محاسبه کلید سال مالی (سال پایان سال مالی، ماه پایان سال مالی) برای هر دوره ۳/۶/۹/۱۲ ماهه.
    مثال: دوره ۹ ماهه منتهی به ۱۴۰۵/۰۳ -> پایان سال مالی ۱۴۰۵/۰۶.
    مثال: دوره ۳ ماهه منتهی به ۱۴۰۴/۰۹ -> پایان سال مالی ۱۴۰۵/۰۶.
    """
    rem = 12 - period_months
    total = year * 12 + (end_month - 1) + rem
    fy_year = total // 12
    fy_end_month = (total % 12) + 1
    return fy_year, fy_end_month


def make_session(headers: dict[str, str]) -> requests.Session:
    s = requests.Session()
    s.trust_env = False
    s.headers.update(headers)
    return s


def http_get_retry(
    session: requests.Session,
    url: str,
    params: Optional[dict[str, Any]] = None,
    timeout: tuple[int, int] = (15, 35),
    retries: int = 4,
) -> requests.Response:
    last_exc: Optional[Exception] = None
    for attempt in range(1, retries + 1):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 429:
                retry_after = to_num(r.headers.get("Retry-After"))
                wait_s = max(float(retry_after or 0), 15.0 * attempt)
                last_exc = requests.HTTPError(f"429 Rate Limited: {r.url}")
                if attempt < retries:
                    print(f"    [مکث] محدودیت نرخ کدال (429) — انتظار {int(wait_s)} ثانیه...")
                    time.sleep(wait_s)
                    continue
            if r.status_code in (500, 502, 503, 504):
                last_exc = requests.HTTPError(f"{r.status_code} Server Error: {r.url}")
                if attempt < retries:
                    time.sleep(2.0 * attempt)
                    continue
            r.raise_for_status()
            return r
        except Exception as exc:
            last_exc = exc
            if attempt < retries:
                time.sleep(2.5 * attempt)
                continue
    raise last_exc if last_exc else RuntimeError("خطای ارتباط با سرور")


# =============================================================================
# ابزار پارس جداول HTML کدال (با پشتیبانی کامل از colspan و rowspan)
# =============================================================================
def table_to_grid(table_tag) -> list[list[str]]:
    """تبدیل جدول HTML با colspan/rowspan به ماتریس دوبعدی تمیز."""
    grid: list[list[str]] = []
    spans: dict[tuple[int, int], str] = {}
    for r_idx, tr in enumerate(table_tag.find_all("tr")):
        row: list[str] = []
        c_idx = 0
        cells = tr.find_all(["td", "th"])
        for cell in cells:
            while (r_idx, c_idx) in spans:
                row.append(spans.pop((r_idx, c_idx)))
                c_idx += 1
            txt = norm_fa(cell.get_text(" ", strip=True))
            try:
                cs = max(1, int(cell.get("colspan", 1)))
            except Exception:
                cs = 1
            try:
                rs = max(1, int(cell.get("rowspan", 1)))
            except Exception:
                rs = 1
            for dc in range(cs):
                val = txt if dc == 0 else txt
                row.append(val)
                if rs > 1:
                    for dr in range(1, rs):
                        spans[(r_idx + dr, c_idx + dc)] = val
            c_idx += cs
        while (r_idx, c_idx) in spans:
            row.append(spans.pop((r_idx, c_idx)))
            c_idx += 1
        if any(row):
            grid.append(row)
    return grid


def extract_html_tables(content: bytes) -> list[list[list[str]]]:
    """استخراج همه جداول از خروجی GetAll کدال (HTML یا ZIP)."""
    if not content or len(content) < 200:
        return []

    def _parse_raw(raw: bytes) -> list[list[list[str]]]:
        head = raw[:3000].lower()
        if b"<table" in head or b"<html" in head or b"<tr" in head:
            for enc in ("utf-8", "utf-8-sig", "cp1256", "utf-16"):
                try:
                    soup = BeautifulSoup(raw.decode(enc), "html.parser")
                    tbls = soup.find_all("table")
                    if tbls:
                        return [table_to_grid(t) for t in tbls if len(t.find_all("tr")) >= 2]
                except Exception:
                    continue
        return []

    if zipfile.is_zipfile(io.BytesIO(content)):
        out: list[list[list[str]]] = []
        with zipfile.ZipFile(io.BytesIO(content), "r") as zf:
            for m in zf.namelist():
                out.extend(_parse_raw(zf.read(m)))
        return out
    return _parse_raw(content)


# =============================================================================
# پارسرهای تخصصی صورت‌های مالی و جداول تفسیری کدال
# =============================================================================
def _row_first_two_nums(row: list[str]) -> list[float]:
    nums: list[float] = []
    for cell in row[1:]:
        v = to_num(cell)
        if v is not None and abs(v) < 1e12:
            nums.append(v)
    return nums


def parse_full_income_statement(tables: list[list[list[str]]]) -> dict[str, Optional[float]]:
    """استخراج کامل اقلام صورت سود و زیان از جدول سود و زیان کدال (میلیون ریال)."""
    fields = [
        "revenue", "cogs", "gross_profit", "sga", "other_op_inc", "other_op_exp",
        "op_profit", "finance_cost", "other_non_op", "pretax_profit",
        "tax_curr", "tax_prev", "tax_total", "net_profit", "eps", "capital",
        "rev_prev", "gp_prev", "op_prev", "np_prev",
    ]
    res: dict[str, Optional[float]] = {k: None for k in fields}

    # پیدا کردن جدول صورت سود و زیان
    target = None
    for grid in tables[:6]:
        txt = " ".join(" ".join(r[:2]) for r in grid)
        c_txt = norm_compact(txt)
        if ("درآمدهایعملیاتی" in c_txt or "فروشخالص" in c_txt) and ("سود(زیان)خالص" in c_txt or "سودخالص" in c_txt):
            target = grid
            break
    if not target:
        return res

    in_tax_section = False
    for row in target:
        if not row:
            continue
        lbl = norm_compact(row[0])
        if not lbl and len(row) > 1:
            lbl = norm_compact(row[1])
        if not lbl:
            continue
        nums = _row_first_two_nums(row)

        if "هزینهمالیاتبردرآمد" in lbl or "مالیاتبردرآمد" in lbl:
            if nums:
                res["tax_total"] = nums[0]
            else:
                in_tax_section = True
            continue

        if in_tax_section:
            if "سالجاری" in lbl and nums:
                res["tax_curr"] = nums[0]
                continue
            if ("سالهایقبل" in lbl or "سنواتقبل" in lbl) and nums:
                res["tax_prev"] = nums[0]
                continue
            if "سود" in lbl or "عملیات" in lbl:
                in_tax_section = False

        if not nums:
            continue

        if res["revenue"] is None and any(k in lbl for k in ("درآمدهایعملیاتی", "فروشخالص", "درآمدعملیاتی")) and "بهای" not in lbl:
            res["revenue"] = nums[0]
            if len(nums) >= 2:
                res["rev_prev"] = nums[1]

        elif res["cogs"] is None and any(k in lbl for k in ("بهایتمامشدهدرآمدهایعملیاتی", "بهایتمامشدهکالایفروش", "بهایتمامشده")):
            res["cogs"] = -abs(nums[0]) if nums[0] > 0 else nums[0]

        elif res["gross_profit"] is None and any(k in lbl for k in ("سود(زیان)ناخالص", "سودناخالص")) and "حاشیه" not in lbl:
            res["gross_profit"] = nums[0]
            if len(nums) >= 2:
                res["gp_prev"] = nums[1]

        elif res["sga"] is None and any(k in lbl for k in ("هزینههایفروش،اداریوعمومی", "هزینههایفروشاداریوعمومی", "هزینهفروش،اداری")):
            res["sga"] = -abs(nums[0]) if nums[0] > 0 else nums[0]

        elif res["other_op_inc"] is None and lbl in ("سایردرآمدها", "سایردرآمدهایعملیاتی"):
            res["other_op_inc"] = nums[0]

        elif res["other_op_exp"] is None and lbl in ("سایرهزینهها", "سایرهزینههایعملیاتی"):
            res["other_op_exp"] = -abs(nums[0]) if nums[0] > 0 else nums[0]

        elif res["op_profit"] is None and any(k in lbl for k in ("سود(زیان)عملیاتی", "سودعملیاتی", "سود(زیان)فعالیتهایعملیاتی")) and "غیر" not in lbl:
            res["op_profit"] = nums[0]
            if len(nums) >= 2:
                res["op_prev"] = nums[1]

        elif res["finance_cost"] is None and any(k in lbl for k in ("هزینههایمالی", "هزینهمالی")):
            res["finance_cost"] = -abs(nums[0]) if nums[0] > 0 else nums[0]

        elif res["other_non_op"] is None and any(k in lbl for k in ("سایردرآمدهاوهزینههایغیرعملیاتی", "سایردرآمدهایغیرعملیاتی")):
            res["other_non_op"] = nums[0]

        elif res["pretax_profit"] is None and any(k in lbl for k in ("قبلارمالیات", "قبلازمالیات", "قبلارکسرمالیات", "قبلازکسرمالیات")):
            res["pretax_profit"] = nums[0]

        elif res["net_profit"] is None and lbl in ("سود(زیان)خالص", "سودخالص", "سود(زیان)خالصعملیاتدرحالتداوم"):
            res["net_profit"] = nums[0]
            if len(nums) >= 2:
                res["np_prev"] = nums[1]

        elif res["eps"] is None and any(k in lbl for k in ("سود(زیان)خالصهرسهم", "سود(زیان)پایههرسهم", "سودخالصهرسهم")):
            res["eps"] = nums[0]

        elif res["capital"] is None and lbl == "سرمایه":
            res["capital"] = nums[0]

    # محاسبه مالیات کل از جمع سال جاری و قبل
    if res["tax_total"] is None and (res["tax_curr"] is not None or res["tax_prev"] is not None):
        res["tax_total"] = (res["tax_curr"] or 0.0) + (res["tax_prev"] or 0.0)
    if res["tax_total"] is not None and res["tax_total"] > 0:
        res["tax_total"] = -res["tax_total"]

    # تجمیع سایر درآمدهای عملیاتی خالص
    other_op = None
    if res["other_op_inc"] is not None or res["other_op_exp"] is not None:
        other_op = (res["other_op_inc"] or 0.0) + (res["other_op_exp"] or 0.0)
    res["other_op_net"] = other_op
    return res


def parse_balance_sheet(tables: list[list[list[str]]]) -> dict[str, Optional[float]]:
    """استخراج سود انباشته، موجودی مواد و کالا، سرمایه و حقوق مالکانه از ترازنامه."""
    res: dict[str, Optional[float]] = {
        "retained_earnings": None,
        "total_inventory": None,
        "total_equity": None,
        "bs_capital": None,
        "total_assets": None,
    }
    target = None
    for grid in tables[:12]:
        txt = norm_compact(" ".join(" ".join(r[:2]) for r in grid))
        if "داراییهایجاری" in txt and ("حقوقمالکانه" in txt or "بدهیهایجاری" in txt):
            target = grid
            break
    if not target:
        return res

    for row in target:
        if not row:
            continue
        lbl = norm_compact(row[0])
        nums = _row_first_two_nums(row)
        if not nums:
            continue
        if res["retained_earnings"] is None and ("سود(زیان)انباشته" in lbl or "سودانباشته" in lbl):
            res["retained_earnings"] = nums[0]
        elif res["total_inventory"] is None and ("موجودیموادوکالا" in lbl or "موجودیهایموادوکالا" in lbl):
            res["total_inventory"] = nums[0]
        elif res["total_equity"] is None and ("جمعحقوقمالکانه" in lbl or lbl == "حقوقمالکانه"):
            res["total_equity"] = nums[0]
        elif res["bs_capital"] is None and lbl == "سرمایه":
            res["bs_capital"] = nums[0]
        elif res["total_assets"] is None and "جمعداراییها" in lbl:
            res["total_assets"] = nums[0]
    return res


def parse_cash_flow(tables: list[list[list[str]]]) -> Optional[float]:
    """استخراج جریان خالص ورود (خروج) نقد حاصل از فعالیت‌های عملیاتی."""
    for grid in tables[:15]:
        txt = norm_compact(" ".join(" ".join(r[:2]) for r in grid))
        if "فعالیتهایعملیاتی" in txt and ("نقد" in txt or "وجوهنقد" in txt):
            for row in grid:
                if not row:
                    continue
                lbl = norm_compact(row[0])
                if ("جریانخالص" in lbl or "خالصوجوهنقد" in lbl) and "عملیاتی" in lbl:
                    nums = _row_first_two_nums(row)
                    if nums:
                        return nums[0]
    return None


def parse_product_gross_profit(
    tables: list[list[list[str]]],
    target_ym: str,
) -> dict[str, float]:
    """
    استخراج سود ناخالص به تفکیک محصول از جدول گزارش تفسیری (معمولاً جدول T9).
    خروجی: دیکشنری {نام محصول: سود ناخالص میلیون ریال} برای دوره جاری گزارش.
    """
    products: dict[str, float] = {}
    for grid in tables:
        if len(grid) < 4:
            continue
        hdr0 = " ".join(grid[0])
        hdr1 = " ".join(grid[1]) if len(grid) > 1 else ""
        if "نوع کالا" not in hdr0 and "شرح محصول" not in hdr0:
            continue
        if "سود ناخالص" not in hdr1 and "سودناخالص" not in norm_compact(hdr1):
            continue

        # یافتن ستون «سود ناخالص» متعلق به دوره جاری (target_ym) که برآورد نباشد
        gp_col: Optional[int] = None
        fallback_gp_col: Optional[int] = None
        row0 = grid[0]
        row1 = grid[1]
        max_cols = min(len(row0), len(row1))
        for c in range(max_cols):
            h1 = norm_compact(row1[c])
            h0 = norm_fa(row0[c])
            if "سودناخالص" in h1:
                if "برآورد" in h0 or "پیش بینی" in h0:
                    continue
                if target_ym in h0:
                    gp_col = c
                    break
                fallback_gp_col = c
        if gp_col is None:
            gp_col = fallback_gp_col
        if gp_col is None:
            continue

        section = ""
        for row in grid[2:]:
            if not row or len(row) <= gp_col:
                continue
            name = norm_fa(row[0])
            nc = norm_compact(name)
            if not nc:
                continue
            if "فروشداخلی" in nc and "جمع" not in nc:
                section = "داخلی"
                continue
            if "فروشصادراتی" in nc and "جمع" not in nc:
                section = "صادراتی"
                continue
            if any(skip in nc for skip in ("جمع", "درآمدارائهخدمات", "فروشداخلی", "فروشصادراتی")):
                continue
            val = to_num(row[gp_col])
            if val is None or val == 0:
                continue
            # برچسب‌گذاری شفاف مثل تصویر StockArk
            label = name
            if section == "داخلی" and "داخلی" not in label and "صادراتی" not in label and "سایر" not in label:
                label = f"{label} داخلی"
            elif section == "صادراتی" and "صادراتی" not in label:
                label = f"{label} صادراتی"
            products[label] = products.get(label, 0.0) + val

        if products:
            break
    return products


def parse_finished_inventory(
    tables: list[list[list[str]]],
    target_ym: str,
    period_months: int,
) -> Optional[float]:
    """
    محاسبه «موجودی کالا (به ماه)» از جدول گردش کالای ساخته شده (T17):
    موجودی پایان دوره (مبلغ) / (بهای تمام شده فروش رفته / طول دوره به ماه)
    """
    for grid in tables:
        if len(grid) < 4:
            continue
        h0 = norm_fa(" ".join(grid[0]))
        h1 = norm_fa(" ".join(grid[1])) if len(grid) > 1 else ""
        if "شرح محصول" not in h0 or "موجودی پایان دوره" not in h1 or "فروش" not in h1:
            continue
        if "برآورد" in h0 or "پیش بینی" in h0:
            continue
        if target_ym and target_ym not in h0:
            continue

        # یافتن ستون مبلغ فروش و مبلغ موجودی پایان دوره
        row1 = grid[1]
        row2 = grid[2] if len(grid) > 2 else []
        n_cols = min(len(row1), len(row2))
        sold_amt_col: Optional[int] = None
        end_amt_col: Optional[int] = None
        for c in range(n_cols):
            p = norm_compact(row1[c])
            sub = norm_compact(row2[c])
            if "فروش" in p and ("مبلغ" in sub or "بهایتمامشده" in sub):
                sold_amt_col = c
            if "موجودیپایاندوره" in p and ("مبلغ" in sub or "بهایتمامشده" in sub):
                end_amt_col = c
        if sold_amt_col is None or end_amt_col is None:
            continue

        for row in reversed(grid[3:]):
            if not row:
                continue
            lbl = norm_compact(row[0])
            if "جمع" in lbl and len(row) > max(sold_amt_col, end_amt_col):
                sold = to_num(row[sold_amt_col])
                end_inv = to_num(row[end_amt_col])
                if sold and sold > 0 and end_inv is not None and end_inv >= 0 and period_months > 0:
                    monthly_cogs = sold / period_months
                    if monthly_cogs > 0:
                        return round(end_inv / monthly_cogs, 2)
    return None


def parse_raw_material_metrics(
    tables: list[list[list[str]]],
    target_ym: str,
    period_months: int,
) -> tuple[Optional[float], Optional[float]]:
    """
    محاسبه «موجودی مواد اولیه (به ماه)» و «وزن واردات مواد اولیه (%)» از جدول گردش مواد اولیه (T20).
    """
    raw_months: Optional[float] = None
    import_weight_pct: Optional[float] = None

    for grid in tables:
        if len(grid) < 5:
            continue
        h0 = norm_fa(" ".join(grid[0]))
        h1 = norm_fa(" ".join(grid[1])) if len(grid) > 1 else ""
        if "موجودی پایان دوره" not in h1 or "مصرف" not in h1:
            continue
        if "برآورد" in h0 or "پیش بینی" in h0:
            continue
        if target_ym and target_ym not in h0:
            continue
        full_txt = norm_fa(" ".join(r[0] for r in grid if r))
        if "مواد اولیه" not in full_txt and "مواداولیه" not in norm_compact(full_txt):
            continue

        row1 = grid[1]
        row2 = grid[2] if len(grid) > 2 else []
        n_cols = min(len(row1), len(row2))
        cons_amt_col: Optional[int] = None
        end_amt_col: Optional[int] = None
        buy_amt_col: Optional[int] = None
        for c in range(n_cols):
            p = norm_compact(row1[c])
            sub = norm_compact(row2[c])
            if "مصرف" in p and ("مبلغ" in sub or "بهایتمامشده" in sub):
                cons_amt_col = c
            if "موجودیپایاندوره" in p and ("مبلغ" in sub or "بهایتمامشده" in sub):
                end_amt_col = c
            if "خرید" in p and ("مبلغ" in sub or "بهایتمامشده" in sub):
                buy_amt_col = c

        if cons_amt_col is None or end_amt_col is None:
            continue

        total_cons = None
        total_end = None
        imp_cons = None
        imp_buy = None
        total_buy = None

        for row in grid[3:]:
            if not row:
                continue
            lbl = norm_compact(row[0])
            if "جمعمواداولیهوارداتی" in lbl or ("جمع" in lbl and "وارداتی" in lbl):
                if len(row) > cons_amt_col:
                    imp_cons = to_num(row[cons_amt_col])
                if buy_amt_col is not None and len(row) > buy_amt_col:
                    imp_buy = to_num(row[buy_amt_col])
            elif "جمعکل" in lbl or lbl == "جمع":
                if len(row) > cons_amt_col:
                    total_cons = to_num(row[cons_amt_col])
                if len(row) > end_amt_col:
                    total_end = to_num(row[end_amt_col])
                if buy_amt_col is not None and len(row) > buy_amt_col:
                    total_buy = to_num(row[buy_amt_col])

        if total_cons and total_cons > 0 and total_end is not None and total_end >= 0 and period_months > 0:
            raw_months = round(total_end / (total_cons / period_months), 2)
        if imp_cons is not None and total_cons and total_cons > 0:
            import_weight_pct = round((imp_cons / total_cons) * 100.0, 1)
        elif imp_buy is not None and total_buy and total_buy > 0:
            import_weight_pct = round((imp_buy / total_buy) * 100.0, 1)
        break

    return raw_months, import_weight_pct


# =============================================================================
# دریافت اطلاعات زنده از TSETMC (با فیلتر اکید حذف بازار پایه و فال‌بک CSV)
# =============================================================================
def _load_csv_fallback(symbol: str) -> dict[str, Any]:
    if not PARSED_CSV_PATH.exists():
        return {}
    try:
        df = pd.read_csv(PARSED_CSV_PATH)
        sym_n = norm_fa(symbol).replace("_", " ")
        matches = df[df["نماد"].astype(str).apply(lambda x: norm_fa(x).replace("_", " ")) == sym_n]
        if matches.empty:
            return {}
        row = matches.iloc[0]
        price_col = next((c for c in df.columns if c.startswith("قیمت_پایانی")), None)
        price = to_num(row[price_col]) if price_col else None
        shares = to_num(row.get("تعداد_سهام_تابلو"))
        flow = to_num(row.get("کد_بازار"))
        sec_code = str(row.get("کد_گروه_بورس", "")).split(".")[0].strip()
        nav = to_num(row.get("NAV_مستقیم"))
        return {
            "symbol": sym_n,
            "name": norm_fa(row.get("نام", "")),
            "price_close": price,
            "price_last": price,
            "shares": shares,
            "flow": int(flow) if flow is not None else None,
            "market_title": "بورس تهران" if flow == 1 else ("فرابورس ایران" if flow == 2 else "نامشخص"),
            "industry": SECTOR_CODE_MAP.get(sec_code, sec_code),
            "sector_code": sec_code,
            "tse_eps": to_num(row.get("EPS_تابلو")),
            "nav_direct": nav,
            "price_source": "کش محلی CSV",
            "isin": "",
        }
    except Exception:
        return {}


def is_base_market(info: dict[str, Any]) -> bool:
    """فیلتر اکید حذف نمادهای بازار پایه فرابورس (زرد، نارنجی، قرمز)."""
    flow = info.get("flow")
    isin = str(info.get("isin", "")).upper()
    m_title = norm_fa(info.get("market_title", ""))
    if flow == 4:
        return True
    if isin.startswith("IRO7"):
        return True
    if "پایه" in m_title:
        return True
    return False


def fetch_market_info(session: requests.Session, symbol: str, offline: bool = False) -> dict[str, Any]:
    sym_n = norm_fa(symbol)
    fallback = _load_csv_fallback(sym_n)
    if offline:
        return fallback

    try:
        r = session.get(f"https://cdn.tsetmc.com/api/Instrument/GetInstrumentSearch/{sym_n}", timeout=(6, 10))
        r.raise_for_status()
        items = r.json().get("instrumentSearch", [])
        exact = [
            it for it in items
            if norm_fa(it.get("lVal18AFC")) == sym_n
            and str(it.get("cGrValCot", "")).upper() in ("N1", "N2", "Z1", "P1", "")
        ]
        if not exact:
            exact = [it for it in items if norm_fa(it.get("lVal18AFC")) == sym_n]
        if exact:
            chosen = exact[0]
            ins_code = str(chosen["insCode"])
            r_info = session.get(f"https://cdn.tsetmc.com/api/Instrument/GetInstrumentInfo/{ins_code}", timeout=(6, 10))
            info = r_info.json().get("instrumentInfo", {}) if r_info.status_code == 200 else {}
            r_price = session.get(f"https://cdn.tsetmc.com/api/ClosingPrice/GetClosingPriceInfo/{ins_code}", timeout=(6, 10))
            pinfo = r_price.json().get("closingPriceInfo", {}) if r_price.status_code == 200 else {}

            flow = info.get("flow") or chosen.get("flow")
            isin = info.get("instrumentID") or chosen.get("instrumentID") or ""
            flow_title = info.get("flowTitle") or ("بورس تهران" if flow == 1 else ("فرابورس ایران" if flow == 2 else ""))
            sector = info.get("sector", {}) or {}
            ind_name = norm_fa(sector.get("lSecVal", "")) or fallback.get("industry", "")
            p_close = to_num(pinfo.get("pClosing")) or fallback.get("price_close")
            p_last = to_num(pinfo.get("pDrCotVal")) or p_close
            shares = to_num(info.get("zTitad")) or fallback.get("shares")
            tse_eps = to_num((info.get("eps") or {}).get("estimatedEPS")) or fallback.get("tse_eps")
            return {
                "symbol": sym_n,
                "name": norm_fa(info.get("lVal30") or chosen.get("lVal30") or fallback.get("name", "")),
                "ins_code": ins_code,
                "isin": isin,
                "flow": int(flow) if flow is not None else fallback.get("flow"),
                "market_title": norm_fa(flow_title) or fallback.get("market_title", "بورس تهران"),
                "industry": ind_name,
                "sector_code": str(sector.get("cSecVal", "")).strip() or fallback.get("sector_code", ""),
                "price_close": p_close,
                "price_last": p_last,
                "shares": shares,
                "tse_eps": tse_eps,
                "nav_direct": fallback.get("nav_direct"),
                "price_source": "TSETMC زنده",
            }
    except Exception:
        pass

    return fallback


# =============================================================================
# دریافت و پارس کامل تاریخچه کدال برای یک نماد
# =============================================================================
def fetch_codal_full_reports(
    session: requests.Session,
    symbol: str,
    years: int = 3,
) -> list[dict[str, Any]]:
    sym_n = norm_fa(symbol)
    now_j = jdatetime.date.today()
    min_year = now_j.year - years

    cands: dict[tuple[int, int, int], dict[str, Any]] = {}
    for page in range(1, 4):
        try:
            r = http_get_retry(
                session,
                "https://search.codal.ir/api/search/v2/q",
                params={
                    "Symbol": sym_n,
                    "LetterType": 6,
                    "Mains": "true",
                    "PageNumber": page,
                    "Audited": "true",
                    "NotAudited": "true",
                    "search": "true",
                },
                timeout=(15, 30),
                retries=3,
            )
            letters = r.json().get("Letters", [])
        except Exception as exc:
            if cands:
                print(f"    [هشدار] صفحه {page} جستجوی کدال برای {sym_n} با خطا مواجه شد ({exc})؛ ادامه با {len(cands)} گزارش یافت‌شده.")
                break
            raise
        time.sleep(2.2)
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
            yr, mo, dy = extract_jalali_ymd(title)
            if months not in (3, 6, 9, 12) or not yr or not mo:
                continue
            if yr < min_year - 1:
                reached_old = True
                continue
            if yr < min_year:
                continue
            key = (yr, mo, months)
            aud = is_audited_title(title)
            pub = str(it.get("PublishDateTime", ""))
            prev = cands.get(key)
            if prev is None or (aud and not prev["audited"]) or (aud == prev["audited"] and pub > prev["pub"]):
                cands[key] = {
                    "year": yr,
                    "month": mo,
                    "day": dy or PERSIAN_MONTH_DAYS.get(mo, 30),
                    "ym": f"{yr}/{mo:02d}",
                    "period_months": months,
                    "audited": aud,
                    "pub": pub,
                    "title": title,
                    "url": str(it["ExcelUrl"]),
                    "company_name": norm_fa(it.get("CompanyName", "")),
                }
        if reached_old:
            break

    reports: list[dict[str, Any]] = []
    for key in sorted(cands.keys()):
        meta = cands[key]
        full_url = meta["url"] if meta["url"].startswith("http") else urljoin("https://codal.ir", meta["url"])
        try:
            resp = http_get_retry(session, full_url, timeout=(15, 45), retries=2)
            if len(resp.content) < 2000:
                continue
            tables = extract_html_tables(resp.content)
            if not tables:
                continue
            inc = parse_full_income_statement(tables)
            if inc["revenue"] is None and inc["op_profit"] is None and inc["net_profit"] is None:
                continue
            bs = parse_balance_sheet(tables)
            ocf = parse_cash_flow(tables)
            prods = parse_product_gross_profit(tables, meta["ym"])
            fin_inv_m = parse_finished_inventory(tables, meta["ym"], meta["period_months"])
            raw_inv_m, imp_w = parse_raw_material_metrics(tables, meta["ym"], meta["period_months"])

            reports.append({
                "year": meta["year"],
                "month": meta["month"],
                "day": meta["day"],
                "ym": meta["ym"],
                "period_months": meta["period_months"],
                "audited": meta["audited"],
                "title": meta["title"],
                "company_name": meta["company_name"],
                "income": inc,
                "balance": bs,
                "ocf": ocf,
                "products_gp": prods,
                "finished_inv_months": fin_inv_m,
                "raw_mat_inv_months": raw_inv_m,
                "import_weight_pct": imp_w,
            })
            time.sleep(0.25)
        except Exception as exc:
            print(f"    [هشدار] خطا در پارس {sym_n} ({meta['ym']}): {exc}")
            continue

    return reports


# =============================================================================
# تفکیک فصلی (Standalone Quarters) و محاسبه کامل شاخص‌های کارت StockArk
# =============================================================================
def _sub(a: Optional[float], b: Optional[float]) -> Optional[float]:
    if a is None:
        return None
    if b is None:
        return None
    return round(a - b, 2)


def build_symbol_card_data(
    symbol: str,
    reports: list[dict[str, Any]],
    market: dict[str, Any],
) -> dict[str, Any]:
    """تبدیل گزارش‌های تجمعی کدال به فصل‌های منفرد و محاسبه همه KPIها (میلیارد تومان)."""
    if not reports:
        raise ValueError(f"هیچ گزارش مالی معتبری برای '{symbol}' یافت نشد.")

    # گروه‌بندی بر اساس سال مالی (fy_year, fy_end_month)
    by_fy: dict[tuple[int, int], dict[int, dict[str, Any]]] = {}
    for rep in reports:
        fy = fiscal_year_key(rep["year"], rep["month"], rep["period_months"])
        by_fy.setdefault(fy, {})[rep["period_months"]] = rep

    # تعیین آخرین گزارش برای متادیتا و سرمایه مبنا
    latest_rep = sorted(reports, key=lambda r: (r["year"], r["month"], r["period_months"]))[-1]
    latest_fy = fiscal_year_key(latest_rep["year"], latest_rep["month"], latest_rep["period_months"])
    fy_end_month = latest_fy[1]
    fy_end_day = PERSIAN_MONTH_DAYS.get(fy_end_month, 30)
    fy_end_label = f"منتهی به {fy_end_day} {PERSIAN_MONTH_NAMES.get(fy_end_month, '')}"

    latest_cap_m_irr = (
        latest_rep["income"].get("capital")
        or latest_rep["balance"].get("bs_capital")
        or ((market.get("shares") or 0) / 1000.0 if market.get("shares") else None)
    )
    latest_cap_b_toman = round(latest_cap_m_irr / 10_000.0, 2) if latest_cap_m_irr else None

    # ساخت فصل‌های منفرد (Standalone Quarters)
    standalone_quarters: list[dict[str, Any]] = []
    inc_keys = [
        "revenue", "cogs", "gross_profit", "sga", "other_op_net",
        "op_profit", "finance_cost", "other_non_op", "pretax_profit",
        "tax_total", "net_profit",
    ]

    for fy_key in sorted(by_fy.keys()):
        fy_reps = by_fy[fy_key]
        for pm in (3, 6, 9, 12):
            rep = fy_reps.get(pm)
            if not rep:
                continue
            prev_rep = fy_reps.get(pm - 3) if pm > 3 else None
            if pm > 3 and prev_rep is None:
                # بدون فصل قبل همان سال مالی، تفکیک فصل منفرد ممکن نیست
                continue

            q_inc_m_irr: dict[str, Optional[float]] = {}
            for k in inc_keys:
                v_curr = rep["income"].get(k)
                if pm == 3:
                    q_inc_m_irr[k] = v_curr
                else:
                    v_prev = prev_rep["income"].get(k) if prev_rep else None
                    q_inc_m_irr[k] = _sub(v_curr, v_prev)

            # محاسبه سود ناخالص منفرد محصولات
            q_prods_m_irr: dict[str, float] = {}
            if rep.get("products_gp"):
                if pm == 3:
                    q_prods_m_irr = dict(rep["products_gp"])
                elif prev_rep and prev_rep.get("products_gp"):
                    for p_name, p_val in rep["products_gp"].items():
                        q_prods_m_irr[p_name] = p_val - prev_rep["products_gp"].get(p_name, 0.0)
                else:
                    q_prods_m_irr = dict(rep["products_gp"])

            # تبدیل همه ارقام به میلیارد تومان (تقسیم بر 10,000)
            q_b: dict[str, Optional[float]] = {
                k: (round(v / 10_000.0, 2) if v is not None else None)
                for k, v in q_inc_m_irr.items()
            }
            rev_b = q_b["revenue"]
            gp_b = q_b["gross_profit"]
            op_b = q_b["op_profit"]
            np_b = q_b["net_profit"]

            gp_margin = round((gp_b / rev_b) * 100.0, 1) if (rev_b and rev_b != 0 and gp_b is not None) else None
            op_margin = round((op_b / rev_b) * 100.0, 1) if (rev_b and rev_b != 0 and op_b is not None) else None
            np_margin = round((np_b / rev_b) * 100.0, 1) if (rev_b and rev_b != 0 and np_b is not None) else None

            # EPS تعدیل‌شده بر مبنای آخرین سرمایه (به تومان)
            adj_eps_toman = None
            if q_inc_m_irr["net_profit"] is not None and latest_cap_m_irr and latest_cap_m_irr > 0:
                adj_eps_toman = round((q_inc_m_irr["net_profit"] / latest_cap_m_irr) * 100.0, 1)

            standalone_quarters.append({
                "year": rep["year"],
                "month": rep["month"],
                "ym": rep["ym"],
                "period_months": pm,
                "fy_year": fy_key[0],
                "label": quarter_season_label(rep["year"], rep["month"]),
                "audited": rep["audited"],
                **q_b,
                "gp_margin": gp_margin,
                "op_margin": op_margin,
                "np_margin": np_margin,
                "capital_b": latest_cap_b_toman,
                "eps_toman": adj_eps_toman,
                "products_gp_b": {k: round(v / 10_000.0, 2) for k, v in q_prods_m_irr.items()},
                "ocf_ytd_b": round(rep["ocf"] / 10_000.0, 2) if rep.get("ocf") is not None else None,
                "np_ytd_b": round(rep["income"]["net_profit"] / 10_000.0, 2) if rep["income"].get("net_profit") is not None else None,
                "np_prev_ytd_b": round(rep["income"]["np_prev"] / 10_000.0, 2) if rep["income"].get("np_prev") is not None else None,
                "retained_earnings_b": round(rep["balance"]["retained_earnings"] / 10_000.0, 2) if rep["balance"].get("retained_earnings") is not None else None,
                "finished_inv_months": rep.get("finished_inv_months"),
                "raw_mat_inv_months": rep.get("raw_mat_inv_months"),
                "import_weight_pct": rep.get("import_weight_pct"),
            })

    standalone_quarters.sort(key=lambda q: (q["year"], q["month"]))
    if not standalone_quarters:
        # فال‌بک: اگر فقط یک گزارش تجمعی (مثلاً ۶ یا ۹ ماهه) موجود باشد، آن را به‌صورت دوره‌ای نمایش می‌دهیم
        rep = latest_rep
        q_b = {k: (round(rep["income"].get(k) / 10_000.0, 2) if rep["income"].get(k) is not None else None) for k in inc_keys}
        rev_b, gp_b, op_b, np_b = q_b["revenue"], q_b["gross_profit"], q_b["op_profit"], q_b["net_profit"]
        pm = rep["period_months"]
        adj_eps = round((rep["income"]["net_profit"] / latest_cap_m_irr) * 100.0, 1) if (rep["income"].get("net_profit") is not None and latest_cap_m_irr) else None
        standalone_quarters.append({
            "year": rep["year"], "month": rep["month"], "ym": rep["ym"],
            "period_months": pm, "fy_year": latest_fy[0],
            "is_cumulative": True,
            "label": f"{pm}ماهه {str(rep['year'])[-2:]}/{rep['month']:02d}",
            "audited": rep["audited"], **q_b,
            "gp_margin": round((gp_b / rev_b) * 100.0, 1) if (rev_b and gp_b is not None) else None,
            "op_margin": round((op_b / rev_b) * 100.0, 1) if (rev_b and op_b is not None) else None,
            "np_margin": round((np_b / rev_b) * 100.0, 1) if (rev_b and np_b is not None) else None,
            "capital_b": latest_cap_b_toman, "eps_toman": adj_eps,
            "products_gp_b": {k: round(v / 10_000.0, 2) for k, v in (rep.get("products_gp") or {}).items()},
            "ocf_ytd_b": round(rep["ocf"] / 10_000.0, 2) if rep.get("ocf") is not None else None,
            "np_ytd_b": np_b,
            "np_prev_ytd_b": round(rep["income"]["np_prev"] / 10_000.0, 2) if rep["income"].get("np_prev") is not None else None,
            "retained_earnings_b": round(rep["balance"]["retained_earnings"] / 10_000.0, 2) if rep["balance"].get("retained_earnings") is not None else None,
            "finished_inv_months": rep.get("finished_inv_months"),
            "raw_mat_inv_months": rep.get("raw_mat_inv_months"),
            "import_weight_pct": rep.get("import_weight_pct"),
        })

    latest_q = standalone_quarters[-1]

    # ارزش بازار (همت و میلیارد تومان)
    p_close = market.get("price_close")
    shares = market.get("shares") or (latest_cap_m_irr * 1000.0 if latest_cap_m_irr else None)
    market_cap_b_toman = round((p_close * shares) / 1e10, 2) if (p_close and shares) else None
    market_cap_hemmat = round(market_cap_b_toman / 1000.0, 2) if market_cap_b_toman else None

    # TTM سود خالص (جمع ۴ فصل اخیر) و P/E (TTM)
    last_4 = standalone_quarters[-4:]
    ttm_np_b = round(sum(q["net_profit"] for q in last_4 if q["net_profit"] is not None), 2) if len(last_4) == 4 else None
    pe_ttm = round(market_cap_b_toman / ttm_np_b, 2) if (market_cap_b_toman and ttm_np_b and ttm_np_b > 0) else None

    # Forward P/E (قانون ارزش‌گذاری: معیار اصلی شرکت‌های عملیاتی)
    # برآورد سود تحلیلی سالانه بر مبنای میانگین وزنی سود TTM و نرخ سالانه‌شده آخرین فصل
    last_2 = standalone_quarters[-2:]
    is_cum_only = bool(latest_q.get("is_cumulative"))
    ann_factor = (12.0 / latest_q["period_months"]) if (is_cum_only and latest_q.get("period_months")) else 4.0
    run_rate_2q = sum(q["net_profit"] for q in last_2 if q["net_profit"] is not None) * 2.0 if (len(last_2) == 2 and not is_cum_only) else None
    run_rate_1q = (latest_q["net_profit"] * ann_factor) if latest_q["net_profit"] is not None else None
    if run_rate_2q is not None and ttm_np_b is not None:
        fwd_np_b = round(0.6 * run_rate_2q + 0.4 * ttm_np_b, 2)
    elif run_rate_1q is not None:
        fwd_np_b = round(run_rate_1q, 2)
    else:
        fwd_np_b = ttm_np_b
    pe_forward = round(market_cap_b_toman / fwd_np_b, 2) if (market_cap_b_toman and fwd_np_b and fwd_np_b > 0) else None

    # تشخیص هلدینگ و محاسبه P/NAV
    is_holding = (market.get("industry") in HOLDING_SECTORS) or (market.get("sector_code") in HOLDING_SECTORS)
    nav_direct = market.get("nav_direct")
    p_nav = round(p_close / nav_direct, 2) if (is_holding and p_close and nav_direct and nav_direct > 0) else None

    # کارت ۲: حاشیه سود ناخالص فصل + میانگین ۱۰ فصل
    gp_margins_10 = [q["gp_margin"] for q in standalone_quarters[-10:] if q["gp_margin"] is not None]
    gp_margin_avg10 = round(sum(gp_margins_10) / len(gp_margins_10), 1) if gp_margins_10 else None

    # کارت ۳: سود فصلی به مارکت (%) و P/E متناظر سالانه
    q_np_to_mcap = round((latest_q["net_profit"] / market_cap_b_toman) * 100.0, 1) if (market_cap_b_toman and latest_q["net_profit"] is not None) else None
    q_pe_equiv = round(market_cap_b_toman / (latest_q["net_profit"] * ann_factor), 1) if (market_cap_b_toman and latest_q["net_profit"] and latest_q["net_profit"] > 0) else None

    # کارت ۴: رشد سود دوره (YTD YoY) و فصل (Quarter YoY)
    period_growth_pct = None
    if latest_q["np_ytd_b"] is not None and latest_q["np_prev_ytd_b"] and latest_q["np_prev_ytd_b"] > 0:
        period_growth_pct = round(((latest_q["np_ytd_b"] - latest_q["np_prev_ytd_b"]) / abs(latest_q["np_prev_ytd_b"])) * 100.0, 0)

    same_q_prev = next(
        (q for q in standalone_quarters if q["year"] == latest_q["year"] - 1 and q["month"] == latest_q["month"]),
        None,
    )
    quarter_yoy_growth_pct = None
    if same_q_prev and same_q_prev["net_profit"] and same_q_prev["net_profit"] > 0 and latest_q["net_profit"] is not None:
        quarter_yoy_growth_pct = round(((latest_q["net_profit"] - same_q_prev["net_profit"]) / abs(same_q_prev["net_profit"])) * 100.0, 0)

    # کارت ۵: سود انباشته (همت و % از مارکت)
    re_b = latest_q.get("retained_earnings_b")
    re_hemmat = round(re_b / 1000.0, 2) if re_b is not None else None
    re_to_mcap = round((re_b / market_cap_b_toman) * 100.0, 1) if (re_b is not None and market_cap_b_toman) else None

    # کارت ۶: جریان نقدی عملیاتی به سود خالص (در دوره گزارش اخیر)
    ocf_b = latest_q.get("ocf_ytd_b")
    np_ytd_b = latest_q.get("np_ytd_b")
    ocf_to_np_pct = round((ocf_b / np_ytd_b) * 100.0, 1) if (ocf_b is not None and np_ytd_b and np_ytd_b > 0) else None

    # کارت‌های ۷، ۸، ۹: موجودی کالا، موجودی مواد اولیه، وزن واردات
    fin_inv_m = latest_q.get("finished_inv_months")
    raw_inv_m = latest_q.get("raw_mat_inv_months")
    imp_w_pct = latest_q.get("import_weight_pct")
    # فال‌بک به گزارش قبلی اگر در آخرین گزارش خالی بود
    for q in reversed(standalone_quarters[:-1]):
        if fin_inv_m is None and q.get("finished_inv_months") is not None:
            fin_inv_m = q["finished_inv_months"]
        if raw_inv_m is None and q.get("raw_mat_inv_months") is not None:
            raw_inv_m = q["raw_mat_inv_months"]
        if imp_w_pct is None and q.get("import_weight_pct") is not None:
            imp_w_pct = q["import_weight_pct"]

    # ترکیب و سهم سود ناخالص محصولات (آخرین فصل در برابر میانگین فصول گذشته)
    product_mix = _compute_product_mix(standalone_quarters[-8:])

    now_j = jdatetime.date.today()
    return {
        "symbol": norm_fa(symbol),
        "company_name": market.get("name") or latest_rep.get("company_name") or norm_fa(symbol),
        "market_title": market.get("market_title") or "بورس تهران",
        "industry": market.get("industry") or "نامشخص",
        "company_type": "شرکت اصلی",
        "fiscal_year_end": fy_end_label,
        "latest_report_label": latest_q["label"],
        "latest_period_months": latest_q["period_months"],
        "report_date_jalali": f"{now_j.year}/{now_j.month:02d}/{now_j.day:02d}",
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "price_source": market.get("price_source") or "نامشخص",
        "price_close": p_close,
        "price_last": market.get("price_last"),
        "is_holding": is_holding,
        "kpis": {
            "market_cap_b": market_cap_b_toman,
            "market_cap_hemmat": market_cap_hemmat,
            "pe_forward": pe_forward,
            "pe_ttm": pe_ttm,
            "p_nav": p_nav,
            "gp_margin_latest": latest_q["gp_margin"],
            "gp_margin_avg10": gp_margin_avg10,
            "op_margin_latest": latest_q["op_margin"],
            "np_margin_latest": latest_q["np_margin"],
            "q_np_to_mcap_pct": q_np_to_mcap,
            "q_pe_equiv": q_pe_equiv,
            "period_growth_pct": period_growth_pct,
            "quarter_yoy_growth_pct": quarter_yoy_growth_pct,
            "retained_earnings_b": re_b,
            "retained_earnings_hemmat": re_hemmat,
            "retained_earnings_to_mcap_pct": re_to_mcap,
            "ocf_ytd_b": ocf_b,
            "ocf_to_np_pct": ocf_to_np_pct,
            "finished_inv_months": fin_inv_m,
            "raw_mat_inv_months": raw_inv_m,
            "import_weight_pct": imp_w_pct,
            "latest_np_b": latest_q["net_profit"],
            "ttm_np_b": ttm_np_b,
            "fwd_np_b": fwd_np_b,
        },
        "quarters_8": standalone_quarters[-8:],
        "quarters_5": list(reversed(standalone_quarters[-5:])),  # جدیدترین فصل در ستون اول راست
        "product_mix": product_mix,
    }


def _compute_product_mix(quarters: list[dict[str, Any]]) -> dict[str, Any]:
    """محاسبه سهم سود ناخالص هر محصول در آخرین فصل در برابر میانگین فصول گذشته."""
    valid_qs = [q for q in quarters if q.get("products_gp_b")]
    if not valid_qs:
        return {"items": [], "latest_label": "", "history_count": 0}

    latest_q = valid_qs[-1]
    latest_map = latest_q["products_gp_b"]
    latest_pos_total = sum(v for v in latest_map.values() if v > 0)

    # میانگین سهم محصولات در فصول موجود
    all_names: set[str] = set()
    q_shares: list[dict[str, float]] = []
    for q in valid_qs:
        pm = q["products_gp_b"]
        tot = sum(v for v in pm.values() if v > 0)
        if tot <= 0:
            continue
        sh = {k: (v / tot) * 100.0 for k, v in pm.items() if v > 0}
        all_names.update(sh.keys())
        q_shares.append(sh)

    if not q_shares or latest_pos_total <= 0:
        return {"items": [], "latest_label": latest_q["label"], "history_count": 0}

    items = []
    for name in all_names:
        cur_val = latest_map.get(name, 0.0)
        cur_pct = round((cur_val / latest_pos_total) * 100.0, 1) if cur_val > 0 else 0.0
        avg_pct = round(sum(s.get(name, 0.0) for s in q_shares) / len(q_shares), 1)
        if cur_pct < 0.5 and avg_pct < 0.5:
            continue
        items.append({
            "name": name,
            "latest_pct": cur_pct,
            "avg_pct": avg_pct,
            "diff_pct": round(cur_pct - avg_pct, 1),
            "latest_gp_b": round(cur_val, 2),
        })

    items.sort(key=lambda x: (-x["latest_pct"], -x["avg_pct"]))
    # تجمیع محصولات خیلی کوچک در «سایر محصولات» اگر بیش از ۶ محصول باشد
    if len(items) > 6:
        top5 = items[:5]
        rest = items[5:]
        other_cur = round(sum(x["latest_pct"] for x in rest), 1)
        other_avg = round(sum(x["avg_pct"] for x in rest), 1)
        top5.append({
            "name": "سایر محصولات",
            "latest_pct": other_cur,
            "avg_pct": other_avg,
            "diff_pct": round(other_cur - other_avg, 1),
            "latest_gp_b": round(sum(x["latest_gp_b"] for x in rest), 2),
        })
        items = top5

    return {
        "items": items,
        "latest_label": latest_q["label"],
        "history_count": len(q_shares),
    }


# =============================================================================
# مدیریت واچ‌لیست، کش و اجرای CLI
# =============================================================================
def load_watchlist(path: Path) -> list[str]:
    if not path.exists():
        return []
    syms = []
    for line in path.read_text(encoding="utf-8").splitlines():
        s = line.split("#")[0].strip()
        if s:
            syms.append(norm_fa(s))
    return syms


def build_fallback_reports_from_local_cache(symbol: str) -> list[dict[str, Any]]:
    """
    فال‌بک هوشمند محلی: در صورت محدودیت نرخ کدال (429) یا اجرای آفلاین،
    از فایل‌های excel_cache/<symbol>_i.bin و codal_history_cache/<symbol>.json
    برای ساخت گزارش‌های ساختاریافته استفاده می‌کند.
    """
    sym_n = norm_fa(symbol)
    fname = safe_filename(sym_n)
    reports: list[dict[str, Any]] = []

    # 1) بارگذاری تاریخچه فصلی از codal_history_cache (در صورت وجود)
    hist_path = CODAL_HIST_DIR / f"{fname}.json"
    by_ym: dict[tuple[int, int, int], dict[str, Any]] = {}
    if hist_path.exists():
        try:
            hdata = json.loads(hist_path.read_text(encoding="utf-8"))
            for it in hdata.get("interim_reports", []):
                yr, mo, pm = it.get("year"), it.get("month"), it.get("period_months")
                if not (yr and mo and pm in (3, 6, 9, 12)):
                    continue
                rev = it.get("rev_curr")
                gp = it.get("gp_curr")
                cogs = -(rev - gp) if (rev is not None and gp is not None) else None
                rep = {
                    "year": int(yr),
                    "month": int(mo),
                    "day": PERSIAN_MONTH_DAYS.get(int(mo), 30),
                    "ym": f"{int(yr)}/{int(mo):02d}",
                    "period_months": int(pm),
                    "audited": bool(it.get("audited", False)),
                    "title": it.get("title", ""),
                    "company_name": sym_n,
                    "income": {
                        "revenue": rev, "cogs": cogs, "gross_profit": gp,
                        "sga": None, "other_op_net": None,
                        "op_profit": it.get("op_curr"), "finance_cost": None,
                        "other_non_op": None, "pretax_profit": None, "tax_total": None,
                        "net_profit": it.get("np_curr"), "eps": it.get("eps_curr"),
                        "capital": None,
                        "rev_prev": it.get("rev_prev"), "gp_prev": it.get("gp_prev"),
                        "op_prev": it.get("op_prev"), "np_prev": it.get("np_prev"),
                    },
                    "balance": {"retained_earnings": None, "total_inventory": None, "total_equity": None, "bs_capital": None, "total_assets": None},
                    "ocf": None,
                    "products_gp": {},
                    "finished_inv_months": None,
                    "raw_mat_inv_months": None,
                    "import_weight_pct": None,
                }
                by_ym[(int(yr), int(mo), int(pm))] = rep
        except Exception:
            pass

    # 2) پارس کامل فایل excel_cache/<symbol>_i.bin (حاوی ۵۲ جدول کامل آخرین گزارش)
    bin_path = EXCEL_CACHE_DIR / f"{fname}_i.bin"
    if bin_path.exists():
        try:
            raw = bin_path.read_bytes()
            tables = extract_html_tables(raw)
            if tables:
                inc = parse_full_income_statement(tables)
                bs = parse_balance_sheet(tables)
                ocf = parse_cash_flow(tables)

                # استخراج تاریخ و طول دوره از هدر جدول سود و زیان یا CSV
                yr, mo, dy, pm = None, None, None, None
                hdr_txt = " ".join(tables[0][0]) if tables[0] else ""
                yr, mo, dy = extract_jalali_ymd(hdr_txt)
                pm = detect_period_months(hdr_txt)
                if PARSED_CSV_PATH.exists():
                    try:
                        df = pd.read_csv(PARSED_CSV_PATH)
                        m = df[df["نماد"].astype(str).apply(norm_fa) == sym_n]
                        if not m.empty:
                            row = m.iloc[0]
                            if pm is None:
                                pm_v = to_num(row.get("طول_دوره_ماه"))
                                if pm_v in (3, 6, 9, 12):
                                    pm = int(pm_v)
                            if yr is None or mo is None:
                                yr, mo, dy = extract_jalali_ymd(str(row.get("عنوان_صورت_مالی", "")))
                    except Exception:
                        pass

                if yr and mo and pm in (3, 6, 9, 12):
                    ym = f"{yr}/{mo:02d}"
                    prods = parse_product_gross_profit(tables, ym)
                    fin_inv_m = parse_finished_inventory(tables, ym, pm)
                    raw_inv_m, imp_w = parse_raw_material_metrics(tables, ym, pm)
                    full_rep = {
                        "year": yr,
                        "month": mo,
                        "day": dy or PERSIAN_MONTH_DAYS.get(mo, 30),
                        "ym": ym,
                        "period_months": pm,
                        "audited": "حسابرسی شده" in hdr_txt and "نشده" not in hdr_txt,
                        "title": f"گزارش دوره {pm} ماهه منتهی به {ym}",
                        "company_name": sym_n,
                        "income": inc,
                        "balance": bs,
                        "ocf": ocf,
                        "products_gp": prods,
                        "finished_inv_months": fin_inv_m,
                        "raw_mat_inv_months": raw_inv_m,
                        "import_weight_pct": imp_w,
                    }
                    by_ym[(yr, mo, pm)] = full_rep
        except Exception:
            pass

    for k in sorted(by_ym.keys()):
        reports.append(by_ym[k])
    return reports


def process_symbol(
    symbol: str,
    codal_sess: requests.Session,
    tse_sess: requests.Session,
    years: int = 3,
    force: bool = False,
    offline: bool = False,
) -> Optional[dict[str, Any]]:
    sym_n = norm_fa(symbol)
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file = CACHE_DIR / f"{safe_filename(sym_n)}.json"

    market = fetch_market_info(tse_sess, sym_n, offline=offline)
    if market and is_base_market(market):
        print(f"  [حذف] نماد '{sym_n}' متعلق به بازار پایه فرابورس است و طبق قانون حذف شد.")
        return None

    reports = None
    if cache_file.exists() and not force:
        try:
            cached = json.loads(cache_file.read_text(encoding="utf-8"))
            reports = cached.get("reports")
            if reports:
                print(f"  [کش] {sym_n}: {len(reports)} گزارش مالی از کش محلی بارگذاری شد.")
        except Exception:
            reports = None

    if reports is None and not offline:
        print(f"  [دریافت آنلاین] {sym_n}: در حال دریافت صورت‌های مالی و گزارش تفسیری از کدال...")
        try:
            reports = fetch_codal_full_reports(codal_sess, sym_n, years=years)
            if reports:
                cache_file.write_text(
                    json.dumps({"symbol": sym_n, "updated_at": datetime.now().isoformat(), "reports": reports}, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
                print(f"  [ذخیره] {sym_n}: {len(reports)} گزارش با موفقیت پارس و ذخیره شد.")
        except Exception as exc:
            print(f"  [هشدار آنلاین] {sym_n}: {exc} -> تلاش برای استفاده از کش محلی پروژه...")
            reports = None

    if not reports:
        fb = build_fallback_reports_from_local_cache(sym_n)
        if fb:
            print(f"  [کش محلی پروژه] {sym_n}: {len(fb)} گزارش از excel_cache / codal_history_cache بارگذاری شد.")
            reports = fb
        else:
            print(f"  [خطا] {sym_n}: گزارشی نه آنلاین و نه در کش محلی یافت نشد.")
            return None

    return build_symbol_card_data(sym_n, reports, market)


def main() -> None:
    parser = argparse.ArgumentParser(description="ساخت کارت تحلیلی StockArk و داشبورد مقایسه نمادها")
    parser.add_argument("--symbols", nargs="+", help="لیست نمادهای دلخواه (مثلاً: بموتو فملی فولاد)")
    parser.add_argument("--watchlist", type=str, default=str(DEFAULT_WATCHLIST), help="مسیر فایل watchlist.txt")
    parser.add_argument("--years", type=int, default=3, help="تعداد سال تاریخچه کدال (پیش‌فرض: 3)")
    parser.add_argument("--force", action="store_true", help="دریافت مجدد از کدال حتی اگر کش موجود باشد")
    parser.add_argument("--offline", action="store_true", help="اجرای آفلاین فقط از کش محلی")
    parser.add_argument("--output", type=str, default=str(DEFAULT_OUTPUT_HTML), help="مسیر فایل HTML خروجی")
    args = parser.parse_args()

    symbols = [norm_fa(s) for s in args.symbols] if args.symbols else load_watchlist(Path(args.watchlist))
    if not symbols:
        print("هیچ نمادی مشخص نشده است! از --symbols استفاده کنید یا فایل watchlist.txt را پر کنید.")
        sys.exit(1)

    print(f"=== تحلیل و ساخت کارت بنیادی برای {len(symbols)} نماد: {', '.join(symbols)} ===")
    codal_sess = make_session(CODAL_HEADERS)
    tse_sess = make_session(TSE_HEADERS)
    if not args.offline:
        try:
            codal_sess.get("https://codal.ir/", timeout=(10, 20))
            time.sleep(1.0)
        except Exception:
            pass

    cards: list[dict[str, Any]] = []
    for sym in symbols:
        try:
            card = process_symbol(sym, codal_sess, tse_sess, years=args.years, force=args.force, offline=args.offline)
            if card:
                cards.append(card)
        except Exception as exc:
            print(f"  [خطا] {sym}: {exc}")

    if not cards:
        print("هیچ کارتی ساخته نشد.")
        sys.exit(1)

    out_path = Path(args.output)
    html = render_dashboard_html(cards)
    out_path.write_text(html, encoding="utf-8")
    print(f"\n[موفق] داشبورد تعاملی با {len(cards)} نماد در مسیر زیر ساخته شد:\n  {out_path}")


if __name__ == "__main__":
    main()
