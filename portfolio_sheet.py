# -*- coding: utf-8 -*-
"""
ساخت و افزودن شیت «پورتفوی من» در کنار «بانک کامل کل بازار» در فایل Top30_Forward_Latest.xlsx.

ویژگی‌ها:
- خواندن گزارش پورتفوی کارگزاری (CSV یا XLSX) و نگاشت خودکار نمادهای با پیشوند «ذ» (توثیق/سپرده‌گذاری) به نماد پایه
- اتصال خودکار پارامترهای بنیادی و تابلوخوانی از شیت «بانک کامل کل بازار» برای شرکت‌های تولیدی/بانکی (مبنای Forward P/E و Forward P/D)
- اتصال خودکار پارامترهای NAV از شیت «سرمایه‌گذاری‌ها (مبنای P_NAV)» برای هلدینگ‌ها و شرکت‌های سرمایه‌گذاری (بدون استفاده از Forward P/E)
- درج خلاصه آماری وزنی پورتفوی (Forward P/E، Forward P/D، بازده نقدی، سود نقدی تخمینی سالانه، P/NAV هلدینگ‌ها و امتیاز کل)
- قابل استفاده هم به‌صورت مستقل (CLI) روی اکسل موجود و هم به‌صورت خودکار در پایان اجرای daily_update.py
"""

from __future__ import annotations

import argparse
import datetime
import glob
import math
import os
import re
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd
import requests
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SHEET_NAME = "پورتفوی من"
OPS_SHEET_NAME = "بانک کامل کل بازار"
INV_SHEET_NAME = "سرمایه‌گذاری‌ها (مبنای P_NAV)"

COST_PRICE_COL_CANDIDATES = (
    "قیمت تمام شده خرید",
    "قیمت تمام شده",
    "میانگین قیمت خرید",
    "بهای تمام شده",
    "قیمت خرید",
    "میانگین خرید",
    "avg_buy_price",
    "cost_price",
)

DEFAULT_PORTFOLIO_CANDIDATES = (
    "portfo-report (1).csv",
    "portfo-report (1).xlsx",
    "portfo-report.csv",
    "portfo-report.xlsx",
    "portfolio.csv",
    "portfolio.xlsx",
)

JALALI_MONTH_NAMES = {
    1: "فروردین",
    2: "اردیبهشت",
    3: "خرداد",
    4: "تیر",
    5: "مرداد",
    6: "شهریور",
    7: "مهر",
    8: "آبان",
    9: "آذر",
    10: "دی",
    11: "بهمن",
    12: "اسفند",
}

PERSIAN_DIGITS_MAP = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")

IND_COLORS = {
    "پالایشی": "FCE4D6",
    "روانکار و قیر": "FBE5D6",
    "پتروشیمی": "DDEBF7",
    "فلزات اساسی": "EDEDED",
    "سیمانی": "FFF2CC",
    "غذایی": "E2EFDA",
    "لاستیکی": "F2DCDB",
    "سرمایه‌گذاری": "E4DFEC",
    "بانکی": "D9E1F2",
}


def normalize_symbol(sym: Any) -> str:
    if sym is None or (isinstance(sym, float) and math.isnan(sym)):
        return ""
    s = str(sym).strip()
    s = s.replace("ي", "ی").replace("ك", "ک").replace("\u200c", "").replace(" ", "")
    return s


def extract_symbol_from_cell(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    m = re.search(r'"([^"]+)"\)$', s)
    if m:
        return m.group(1).strip()
    return s


def parse_number(val: Any) -> float | None:
    if val is None:
        return None
    if isinstance(val, (int, float, np.number)):
        fv = float(val)
        return None if (math.isnan(fv) or math.isinf(fv)) else fv
    s = str(val).strip()
    if not s or s in {"—", "-", "nan", "None"}:
        return None
    s = s.replace(",", "").replace("٬", "").replace("%", "").strip()
    try:
        fv = float(s)
        return None if (math.isnan(fv) or math.isinf(fv)) else fv
    except ValueError:
        return None


def compute_grade(score: float | None) -> str:
    if score is None:
        return "—"
    if score >= 80:
        return "A+"
    if score >= 65:
        return "A"
    if score >= 50:
        return "B"
    if score >= 35:
        return "C"
    return "D"


def _compute_ops_total_score(rec: dict[str, Any]) -> float | None:
    weights = [
        ("امتیاز PE", 0.18),
        ("امتیاز PD", 0.18),
        ("امتیاز تقسیم سود", 0.08),
        ("امتیاز سلامت مالی", 0.08),
        ("امتیاز رشد فروش", 0.07),
        ("امتیاز شتاب", 0.07),
        ("امتیاز رشد سود", 0.06),
        ("امتیاز ROE", 0.08),
        ("امتیاز حاشیه", 0.05),
        ("امتیاز کیفیت", 0.12),
        ("امتیاز حسابرسی", 0.03),
    ]
    total = 0.0
    has_any = False
    for key, w in weights:
        v = parse_number(rec.get(key))
        if v is not None:
            total += v * w
            has_any = True
    return round(total, 1) if has_any else None


def _compute_ops_filter_status(rec: dict[str, Any]) -> str:
    fpe = parse_number(rec.get("Forward P/E"))
    fpd = parse_number(rec.get("Forward P/D"))
    payout = parse_number(rec.get("درصد تقسیم سود %"))
    roe = parse_number(rec.get("ROE %"))
    qual = parse_number(rec.get("کیفیت سود"))
    np_g = parse_number(rec.get("رشد سود خالص %"))
    if fpe is None or fpd is None:
        return "❌ ردشده"
    if (
        fpe <= 6.5
        and fpd <= 7.0
        and (payout is not None and payout >= 70.0)
        and (roe is None or roe >= 15.0)
        and (qual is None or qual >= 0.5)
        and (np_g is None or np_g >= -20.0)
    ):
        return "✅ مجاز"
    return "❌ ردشده"


def _compute_inv_metrics(rec: dict[str, Any]) -> dict[str, Any]:
    price = parse_number(rec.get("قیمت پایانی"))
    nav = parse_number(rec.get("NAV هر سهم"))
    mcap = parse_number(rec.get("ارزش بازار همت"))
    conf = str(rec.get("اطمینان NAV") or "—").strip()

    out = dict(rec)
    if price is not None and nav is not None and nav > 0 and price > 0:
        p_nav = round(price / nav, 2)
        disc = round((1.0 - p_nav) * 100.0, 1)
        fair = round(nav * 0.85, 0)
        upside = round((fair - price) / price * 100.0, 1)
        downside = max((price - nav * 0.55) / price * 100.0, 5.0)
        rr = round(upside / downside, 2)

        pnav_score = 60.0 if p_nav < 0.25 else min(max((1.15 - p_nav) / 0.65 * 100.0, 0.0), 100.0)
        if conf == "🟢 بالا":
            conf_score = 100.0
        elif conf == "🟡 متوسط":
            conf_score = 70.0
        elif conf == "🟠 غیربورسی":
            conf_score = 30.0
        else:
            conf_score = 25.0
        rr_score = min(max(rr / 6.0 * 100.0, 0.0), 100.0)
        mcap_val = max(mcap or 0.5, 0.5)
        size_score = min(max((math.log10(mcap_val) + 0.3) / 3.0 * 100.0, 0.0), 100.0)
        total_score = round(0.55 * pnav_score + 0.20 * conf_score + 0.15 * rr_score + 0.10 * size_score, 1)

        if p_nav < 0.85 and conf in {"🟢 بالا", "🟡 متوسط"}:
            status = "✅ واجد شرایط (P/NAV < 0.85)"
        elif p_nav < 0.85:
            status = "⚠️ ارزان ولی غیربورسی/تلفیقی"
        else:
            status = "❌ بالای آستانه 0.85"

        out["P/NAV"] = p_nav
        out["تخفیف به NAV %"] = disc
        out["ارزش منصفانه پایه"] = fair
        out["پتانسیل رشد %"] = upside
        out["R/R"] = rr
        out["امتیاز کل"] = total_score
        out["وضعیت فیلتر"] = status
    else:
        out["P/NAV"] = None
        out["تخفیف به NAV %"] = None
        out["ارزش منصفانه پایه"] = None
        out["پتانسیل رشد %"] = None
        out["R/R"] = None
        out["امتیاز کل"] = None
        out["وضعیت فیلتر"] = "⏳ منتظر NAV"
    return out


def load_portfolio_dataframe(portfolio_path: str | Path) -> pd.DataFrame:
    p = Path(portfolio_path)
    if not p.exists():
        raise FileNotFoundError(f"فایل پورتفوی یافت نشد: {p}")
    if p.suffix.lower() == ".csv":
        df = pd.read_csv(p, encoding="utf-8-sig")
    else:
        df = pd.read_excel(p)

    df.columns = [str(c).strip() for c in df.columns]
    if "نماد" not in df.columns:
        raise ValueError(f"ستون «نماد» در فایل پورتفوی یافت نشد. ستون‌ها: {list(df.columns)}")

    df = df[df["نماد"].notna()].copy()
    df["نماد"] = df["نماد"].astype(str).str.strip()
    df = df[df["نماد"] != ""].copy()

    # پاکسازی ردیف جمع کل احتمالی
    df = df[~df["نماد"].str.contains("جمع", na=False)].copy()

    df["_qty"] = df["تعداد سهم"].apply(parse_number).fillna(0.0) if "تعداد سهم" in df.columns else 0.0
    df["_val"] = df["ارزش ریالی"].apply(parse_number).fillna(0.0) if "ارزش ریالی" in df.columns else 0.0
    df["_pct"] = df["درصد از کل"].apply(parse_number).fillna(0.0) if "درصد از کل" in df.columns else 0.0

    cost_col = next((c for c in COST_PRICE_COL_CANDIDATES if c in df.columns), None)
    df["_cost"] = df[cost_col].apply(parse_number) if cost_col else None

    # مرتب‌سازی نزولی بر اساس ارزش ریالی
    df = df.sort_values(by=["_val", "_qty"], ascending=[False, False]).reset_index(drop=True)
    return df


def _read_existing_cost_prices(
    wb: openpyxl.Workbook,
    existing_workbook_path: str | Path | None = None,
) -> dict[str, float]:
    """خواندن قیمت‌های تمام شده خرید واردشده قبلی در شیت پورتفوی من برای حفظ هنگام بازسازی فایل."""
    ws = None
    ext_wb = None
    try:
        if SHEET_NAME in wb.sheetnames:
            ws = wb[SHEET_NAME]
        elif existing_workbook_path is not None and Path(existing_workbook_path).exists():
            ext_wb = openpyxl.load_workbook(existing_workbook_path, read_only=True, data_only=True)
            if SHEET_NAME in ext_wb.sheetnames:
                ws = ext_wb[SHEET_NAME]
        if ws is None:
            return {}

        header_row = None
        col_map: dict[str, int] = {}
        for r in range(1, min(15, ws.max_row + 1)):
            row_vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, ws.max_column + 1)]
            if "نماد پورتفوی" in row_vals:
                header_row = r
                for ci, val in enumerate(row_vals, 1):
                    if val:
                        col_map[val] = ci
                break
        if header_row is None:
            return {}

        cost_ci = next((col_map[c] for c in COST_PRICE_COL_CANDIDATES if c in col_map), None)
        if cost_ci is None:
            return {}

        raw_sym_ci = col_map.get("نماد پورتفوی")
        base_sym_ci = col_map.get("نماد پایه")
        saved: dict[str, float] = {}
        for r in range(header_row + 1, ws.max_row + 1):
            raw_v = ws.cell(r, raw_sym_ci).value if raw_sym_ci else None
            if raw_v is None:
                continue
            raw_s = str(raw_v).strip()
            if not raw_s or "جمع" in raw_s:
                continue
            cost_v = parse_number(ws.cell(r, cost_ci).value)
            if cost_v is None or cost_v <= 0:
                continue
            ns_raw = normalize_symbol(raw_s)
            if ns_raw:
                saved[ns_raw] = cost_v
            if base_sym_ci:
                base_s = extract_symbol_from_cell(ws.cell(r, base_sym_ci).value)
                ns_base = normalize_symbol(base_s)
                if ns_base and ns_base not in saved:
                    saved[ns_base] = cost_v
        return saved
    except Exception:
        return {}
    finally:
        if ext_wb is not None:
            try:
                ext_wb.close()
            except Exception:
                pass


def fetch_today_close_pct_map(
    search_dirs: list[Path] | None = None,
    allow_network: bool = True,
) -> dict[str, float]:
    """دریافت درصد تغییر قیمت پایانی امروز نمادها (ابتدا از TSETMC و سپس فایل‌های کش محلی)."""
    pct_map: dict[str, float] = {}
    if allow_network:
        tse_h = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Accept": "application/json, text/plain, */*",
            "Accept-Encoding": "gzip, deflate",
            "Referer": "https://www.tsetmc.com/",
            "Origin": "https://www.tsetmc.com",
        }
        for trust_env in (False, True):
            s = requests.Session()
            s.trust_env = trust_env
            try:
                r1 = s.get(
                    "https://cdn.tsetmc.com/api/ClosingPrice/GetMarketWatch"
                    "?market=0&paperTypes%5B0%5D=1&paperTypes%5B1%5D=2&paperTypes%5B2%5D=8"
                    "&showTraded=false&withBestLimits=false",
                    headers=tse_h,
                    timeout=(5, 10),
                )
                if r1.status_code == 200:
                    for it in r1.json().get("closingPriceDaily", []):
                        ns = normalize_symbol(it.get("lVal18AFC"))
                        if not ns:
                            continue
                        pc = parse_number(it.get("pClosing"))
                        py = parse_number(it.get("priceYesterday"))
                        if pc is not None and py is not None and py > 0:
                            pct_map[ns] = round((pc - py) / py * 100.0, 2)
                    if len(pct_map) > 100:
                        return pct_map
            except Exception:
                pass
            try:
                r2 = s.get(
                    "http://old.tsetmc.com/tsev2/data/MarketWatchPlus.aspx?h=0&r=0",
                    headers={"User-Agent": tse_h["User-Agent"], "Accept-Encoding": "gzip, deflate"},
                    timeout=(5, 10),
                )
                if r2.status_code == 200 and "@" in r2.text:
                    parts = r2.text.split("@")
                    if len(parts) >= 3 and ";" in parts[2]:
                        for ln in parts[2].split(";"):
                            c = ln.split(",")
                            if len(c) < 14:
                                continue
                            ns = normalize_symbol(c[2])
                            if not ns:
                                continue
                            pc = parse_number(c[6])
                            py = parse_number(c[13])
                            if pc is not None and py is not None and py > 0:
                                pct_map[ns] = round((pc - py) / py * 100.0, 2)
                        if len(pct_map) > 100:
                            return pct_map
            except Exception:
                pass

    dirs = search_dirs or [Path.cwd(), Path(__file__).resolve().parent]
    for d in dirs:
        tape_csv = d / "Tape_Reading_Latest.csv"
        if tape_csv.exists():
            try:
                tdf = pd.read_csv(tape_csv, encoding="utf-8-sig")
                if "نماد" in tdf.columns and "درصد_پایانی_امروز_%" in tdf.columns:
                    for _, tr in tdf[["نماد", "درصد_پایانی_امروز_%"]].dropna().iterrows():
                        ns = normalize_symbol(tr["نماد"])
                        v = parse_number(tr["درصد_پایانی_امروز_%"])
                        if ns and v is not None:
                            pct_map[ns] = round(v, 2)
                    if pct_map:
                        return pct_map
            except Exception:
                pass

        mw_files = sorted(glob.glob(str(d / "MarketWatchPlus-*.csv")), key=os.path.getmtime, reverse=True)
        if mw_files:
            try:
                mw = pd.read_csv(mw_files[0], skiprows=2)
                mw.columns = [str(c).strip() for c in mw.columns]
                if "نماد" in mw.columns and "قیمت پایانی - درصد" in mw.columns:
                    for _, mr in mw[["نماد", "قیمت پایانی - درصد"]].dropna().iterrows():
                        ns = normalize_symbol(mr["نماد"])
                        v = parse_number(mr["قیمت پایانی - درصد"])
                        if ns and v is not None:
                            pct_map[ns] = round(v, 2)
                    if pct_map:
                        return pct_map
            except Exception:
                pass

    return pct_map


def _read_sheet_records(ws) -> dict[str, dict[str, Any]]:
    headers = [str(ws.cell(3, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    records: dict[str, dict[str, Any]] = {}
    for r in range(4, ws.max_row + 1):
        sym_raw = extract_symbol_from_cell(ws.cell(r, 2).value)
        ns = normalize_symbol(sym_raw)
        if not ns:
            continue
        rec: dict[str, Any] = {"_sym": sym_raw, "_row": r}
        for ci, h in enumerate(headers, 1):
            if not h:
                continue
            val = ws.cell(r, ci).value
            if ci == 2:
                val = sym_raw
            rec[h] = val
        records[ns] = rec
    return records


def _gregorian_to_jalali(gy: int, gm: int, gd: int) -> tuple[int, int, int]:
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
    if days < 186:
        jm = 1 + (days // 31)
        jd = 1 + (days % 31)
    else:
        jm = 7 + ((days - 186) // 30)
        jd = 1 + ((days - 186) % 30)
    return jy, jm, jd


def _prev_jalali_ym(y: int, m: int) -> tuple[int, int]:
    return (y - 1, 12) if m <= 1 else (y, m - 1)


def _jalali_ym_diff(ym_a: tuple[int, int], ym_b: tuple[int, int]) -> int:
    return (ym_a[0] - ym_b[0]) * 12 + (ym_a[1] - ym_b[1])


def _extract_jalali_ym(text: Any) -> tuple[int, int] | None:
    if text is None or (isinstance(text, float) and math.isnan(text)):
        return None
    s = str(text).translate(PERSIAN_DIGITS_MAP)
    m = re.search(r"(13\d{2}|14\d{2})[/\-](1[0-2]|0?[1-9])(?![0-9])", s)
    if not m:
        return None
    return (int(m.group(1)), int(m.group(2)))


def _detect_period_months(title: Any, col_len: Any = None) -> int | None:
    num = parse_number(col_len)
    if num is not None and int(round(num)) in (3, 6, 9, 12):
        return int(round(num))
    if title is None or (isinstance(title, float) and math.isnan(title)):
        return None
    t = str(title).replace("ي", "ی").replace("ك", "ک").translate(PERSIAN_DIGITS_MAP)
    for m_val, pat in ((3, "3 ماهه"), (6, "6 ماهه"), (9, "9 ماهه"), (12, "سال مالی"), (12, "12 ماهه")):
        if pat in t:
            return m_val
    return None


def _resolve_expected_monthly_ym(jalali_today: str = "") -> tuple[int, int]:
    ym = _extract_jalali_ym(jalali_today)
    if ym is None:
        today = datetime.date.today()
        jy, jm, _ = _gregorian_to_jalali(today.year, today.month, today.day)
        ym = (jy, jm)
    return _prev_jalali_ym(ym[0], ym[1])


def _load_codal_report_meta(
    jalali_today: str = "",
    search_dirs: list[Path] | None = None,
) -> dict[str, dict[str, Any]]:
    """استخراج سال مالی، وضعیت آخرین گزارش ماهانه و دوره گزارش فصلی از Codal_Parsed_Numbers_Latest.csv."""
    dirs = search_dirs or [Path.cwd(), Path(__file__).resolve().parent]
    csv_path: Path | None = None
    for d in dirs:
        cand = d / "Codal_Parsed_Numbers_Latest.csv"
        if cand.exists():
            csv_path = cand
            break
    if csv_path is None:
        return {}

    try:
        df = pd.read_csv(csv_path, encoding="utf-8-sig")
    except Exception:
        return {}

    if "نماد" not in df.columns:
        return {}

    exp_ym = _resolve_expected_monthly_ym(jalali_today)
    prev_exp_ym = _prev_jalali_ym(exp_ym[0], exp_ym[1])
    meta: dict[str, dict[str, Any]] = {}

    for _, row in df.iterrows():
        ns = normalize_symbol(row.get("نماد"))
        if not ns:
            continue
        int_title = row.get("عنوان_صورت_مالی")
        mon_title = row.get("عنوان_ماهانه")
        plen = _detect_period_months(int_title, row.get("طول_دوره_ماه"))
        int_ym = _extract_jalali_ym(int_title)
        mon_ym = _extract_jalali_ym(mon_title)

        if int_ym is not None and plen is not None:
            fy_m = ((int_ym[1] + (12 - plen) - 1) % 12) + 1
            fiscal_year = JALALI_MONTH_NAMES.get(fy_m, "—")
            q_label = f"{plen} ماهه ({JALALI_MONTH_NAMES.get(int_ym[1], int_ym[1])} {int_ym[0]})"
            q_stale = _jalali_ym_diff(exp_ym, int_ym) > 4
        else:
            fiscal_year = "—"
            q_label = "—"
            q_stale = False

        if mon_ym is not None:
            m_lbl = f"{JALALI_MONTH_NAMES.get(mon_ym[1], mon_ym[1])} {mon_ym[0]}"
            if mon_ym >= exp_ym:
                m_str = f"✅ {m_lbl} (جدید)"
                m_state = "fresh"
            elif mon_ym == prev_exp_ym:
                m_str = f"⏳ {m_lbl} (ماه قبل)"
                m_state = "prev"
            else:
                m_str = f"⚠️ {m_lbl} (قدیمی)"
                m_state = "old"
        else:
            m_str = "—"
            m_state = "none"

        meta[ns] = {
            "fiscal_year": fiscal_year,
            "monthly_label": m_str,
            "monthly_state": m_state,
            "quarterly_label": q_label,
            "quarterly_stale": q_stale,
        }
    return meta


def resolve_portfolio_symbol(
    raw_sym: str,
    asset_type: str,
    company_name: str,
    ops_map: dict[str, dict[str, Any]],
    inv_map: dict[str, dict[str, Any]],
) -> tuple[str, str, dict[str, Any] | None]:
    """برگرداندن (نوع تحلیل، نماد پایه، رکورد متناظر)."""
    ns = normalize_symbol(raw_sym)
    at = str(asset_type or "").strip()
    cname = str(company_name or "").strip()

    if "تبعی" in at or ns.startswith("ذه") or ns.startswith("ه"):
        if ns not in ops_map and ns not in inv_map:
            return ("تبعی / اختیار", raw_sym, None)

    # تطبیق مستقیم
    if ns in ops_map:
        return ("تولیدی/بانکی (Forward P/E)", ops_map[ns]["_sym"], ops_map[ns])
    if ns in inv_map:
        return ("هلدینگ/سرمایه‌گذاری (P/NAV)", inv_map[ns]["_sym"], inv_map[ns])

    # حذف پیشوند «ذ» (سهام توثیقی / سپرده کارگزاری)
    if ns.startswith("ذ") and len(ns) > 2:
        base = ns[1:]
        if base in ops_map:
            return ("تولیدی/بانکی (Forward P/E)", ops_map[base]["_sym"], ops_map[base])
        if base in inv_map:
            return ("هلدینگ/سرمایه‌گذاری (P/NAV)", inv_map[base]["_sym"], inv_map[base])

    # حق تقدم و سهام جایزه
    if ns.endswith("ح") and len(ns) > 2 and ns[:-1] in ops_map:
        return ("حق تقدم", ops_map[ns[:-1]]["_sym"], None)
    if ns.endswith("ح") and len(ns) > 2 and ns[:-1] in inv_map:
        return ("حق تقدم", inv_map[ns[:-1]]["_sym"], None)
    if ns.endswith("ج") and len(ns) > 2 and ns[:-1] in ops_map:
        return ("سهام جایزه", ops_map[ns[:-1]]["_sym"], None)
    if ns.endswith("ج") and len(ns) > 2 and ns[:-1] in inv_map:
        return ("سهام جایزه", inv_map[ns[:-1]]["_sym"], None)

    base_clean = raw_sym[1:] if raw_sym.startswith("ذ") and len(raw_sym) > 2 else raw_sym
    if "سرمایه‌گذاری" in cname or "سرمایه گذاری" in cname or "هلدینگ" in cname:
        return ("هلدینگ/سرمایه‌گذاری (فاقد NAV در بانک)", base_clean, None)
    return ("خارج از بانک اصلی", base_clean, None)


def add_portfolio_sheet_to_workbook(
    wb: openpyxl.Workbook,
    portfolio_path: str | Path,
    jalali_today: str = "",
    close_pct_map: dict[str, float] | None = None,
    existing_workbook_path: str | Path | None = None,
    fetch_live_close_pct: bool = True,
) -> dict[str, Any]:
    """
    افزودن یا جایگزینی شیت «پورتفوی من» درست در کنار «بانک کامل کل بازار» (شیت دوم).
    """
    if OPS_SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"شیت «{OPS_SHEET_NAME}» در فایل اکسل یافت نشد.")

    saved_costs = _read_existing_cost_prices(wb, existing_workbook_path=existing_workbook_path)
    df_port = load_portfolio_dataframe(portfolio_path)
    ops_raw = _read_sheet_records(wb[OPS_SHEET_NAME])
    inv_raw = _read_sheet_records(wb[INV_SHEET_NAME]) if INV_SHEET_NAME in wb.sheetnames else {}
    codal_meta = _load_codal_report_meta(jalali_today=jalali_today)

    if close_pct_map is None:
        close_pct_map = fetch_today_close_pct_map(allow_network=fetch_live_close_pct)
    else:
        close_pct_map = {normalize_symbol(k): float(v) for k, v in close_pct_map.items() if normalize_symbol(k) and parse_number(v) is not None}

    # تکمیل فیلدهای فرمولی بانک و سرمایه‌گذاری‌ها در پایتون
    ops_map: dict[str, dict[str, Any]] = {}
    for k, rec in ops_raw.items():
        r2 = dict(rec)
        score = parse_number(r2.get("امتیاز کل"))
        if score is None:
            score = _compute_ops_total_score(r2)
        r2["امتیاز کل"] = score
        r2["درجه بندی"] = compute_grade(score)
        fstat = r2.get("وضعیت فیلتر")
        if not isinstance(fstat, str) or fstat.startswith("="):
            r2["وضعیت فیلتر"] = _compute_ops_filter_status(r2)
        ops_map[k] = r2

    inv_map: dict[str, dict[str, Any]] = {k: _compute_inv_metrics(rec) for k, rec in inv_raw.items()}

    # حذف شیت قبلی در صورت وجود
    if SHEET_NAME in wb.sheetnames:
        del wb[SHEET_NAME]

    # درج شیت درست بعد از «بانک کامل کل بازار»
    ops_idx = wb.sheetnames.index(OPS_SHEET_NAME)
    ws = wb.create_sheet(title=SHEET_NAME, index=ops_idx + 1)
    ws.views.sheetView[0].rightToLeft = True

    # استایل‌های همسان با Top30_Forward_Latest.xlsx
    thin = Side(border_style="thin", color="BFBFBF")
    med = Side(border_style="medium", color="1B365D")
    dbl = Side(border_style="double", color="1B365D")
    b_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_head = Border(left=thin, right=thin, top=med, bottom=dbl)
    b_total = Border(left=thin, right=thin, top=med, bottom=dbl)

    f_title = Font(name="Tahoma", size=12, bold=True, color="FFFFFF")
    f_sub = Font(name="Tahoma", size=9, italic=True, color="1B365D")
    f_head = Font(name="Tahoma", size=10, bold=True, color="FFFFFF")
    f_data = Font(name="Tahoma", size=10, color="111111")
    f_bold = Font(name="Tahoma", size=10, bold=True, color="111111")
    f_link = Font(name="Tahoma", size=10, bold=True, color="0563C1", underline="single")
    f_green = Font(name="Tahoma", size=10, bold=True, color="006B2E")
    f_red = Font(name="Tahoma", size=10, bold=True, color="C00000")
    f_pos = Font(name="Tahoma", size=10, bold=True, color="008000")
    f_neg = Font(name="Tahoma", size=10, bold=True, color="CC0000")
    f_yellow = Font(name="Tahoma", size=10, bold=True, color="7F6000")
    f_kpi_lbl = Font(name="Tahoma", size=9, bold=True, color="1B365D")
    f_kpi_val = Font(name="Tahoma", size=11, bold=True, color="1B365D")

    fill_navy = PatternFill("solid", fgColor="1B365D")
    fill_head = PatternFill("solid", fgColor="244062")
    fill_head_cost = PatternFill("solid", fgColor="2F5597")
    fill_head_codal = PatternFill("solid", fgColor="2C4D75")
    fill_head_nav = PatternFill("solid", fgColor="4B3B6B")
    fill_head_tape = PatternFill("solid", fgColor="1F5C4E")
    fill_sub = PatternFill("solid", fgColor="E9EDF4")
    fill_kpi = PatternFill("solid", fgColor="F2F5FA")
    fill_zebra = PatternFill("solid", fgColor="F5F8FC")
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_input = PatternFill("solid", fgColor="FFFDF0")
    fill_total = PatternFill("solid", fgColor="D9E1F2")
    fill_green = PatternFill("solid", fgColor="E2EFDA")
    fill_red = PatternFill("solid", fgColor="FFC7CE")
    fill_yellow = PatternFill("solid", fgColor="FFF2CC")
    fill_muted = PatternFill("solid", fgColor="F2F2F2")

    headers = [
        "ردیف",
        "نماد پورتفوی",
        "نماد پایه",
        "نام شرکت",
        "صنعت",
        "تعداد سهم",
        "قیمت تمام شده خرید",
        "قیمت پایانی",
        "درصد پایانی امروز %",
        "ارزش ریالی",
        "سود و زیان (ریال)",
        "سود و زیان %",
        "درصد از کل %",
        "سال مالی",
        "آخرین گزارش ماهانه",
        "آخرین گزارش فصلی",
        "ارزش بازار همت",
        "اندازه شرکت",
        "EPS Forward",
        "Forward P/E",
        "Forward DPS",
        "درصد تقسیم سود %",
        "Forward P/D",
        "بازده نقدی %",
        "سود نقدی تخمینی (م.تومان)",
        "NAV هر سهم",
        "P/NAV",
        "تخفیف به NAV %",
        "P/B",
        "ROE %",
        "کیفیت سود",
        "شتاب فروش %",
        "نسبت جاری",
        "ارزش منصفانه پایه",
        "پتانسیل رشد %",
        "R/R",
        "هشدار بنیادی / اطمینان NAV",
        "امتیاز کل",
        "درجه بندی",
        "وضعیت فیلتر",
        "قدرت خریدار حقیقی",
        "خالص ورود پول میلیارد",
        "امتیاز تاییدیه ۴گانه",
        "وضعیت تابلوخوانی",
        "نوع دارایی",
        "کارگزار ناظر",
        "کد سهامداری",
        "وضعیت گزارش",
    ]
    widths = {
        "ردیف": 6,
        "نماد پورتفوی": 12,
        "نماد پایه": 11,
        "نام شرکت": 26,
        "صنعت": 15,
        "تعداد سهم": 12,
        "قیمت تمام شده خرید": 15,
        "قیمت پایانی": 12,
        "درصد پایانی امروز %": 13,
        "ارزش ریالی": 16,
        "سود و زیان (ریال)": 16,
        "سود و زیان %": 12,
        "درصد از کل %": 11,
        "سال مالی": 11,
        "آخرین گزارش ماهانه": 20,
        "آخرین گزارش فصلی": 20,
        "ارزش بازار همت": 12,
        "اندازه شرکت": 12,
        "EPS Forward": 12,
        "Forward P/E": 11,
        "Forward DPS": 12,
        "درصد تقسیم سود %": 12,
        "Forward P/D": 11,
        "بازده نقدی %": 11,
        "سود نقدی تخمینی (م.تومان)": 15,
        "NAV هر سهم": 12,
        "P/NAV": 10,
        "تخفیف به NAV %": 12,
        "P/B": 9,
        "ROE %": 10,
        "کیفیت سود": 10,
        "شتاب فروش %": 16,
        "نسبت جاری": 10,
        "ارزش منصفانه پایه": 13,
        "پتانسیل رشد %": 12,
        "R/R": 9,
        "هشدار بنیادی / اطمینان NAV": 22,
        "امتیاز کل": 10,
        "درجه بندی": 10,
        "وضعیت فیلتر": 22,
        "قدرت خریدار حقیقی": 13,
        "خالص ورود پول میلیارد": 14,
        "امتیاز تاییدیه ۴گانه": 13,
        "وضعیت تابلوخوانی": 22,
        "نوع دارایی": 12,
        "کارگزار ناظر": 20,
        "کد سهامداری": 12,
        "وضعیت گزارش": 15,
    }
    col_idx = {h: idx for idx, h in enumerate(headers, 1)}
    col_let = {h: get_column_letter(idx) for idx, h in enumerate(headers, 1)}
    hidden_cols = {"نوع دارایی", "کارگزار ناظر", "کد سهامداری", "وضعیت گزارش"}
    cost_header_cols = {"قیمت تمام شده خرید", "سود و زیان (ریال)", "سود و زیان %"}
    codal_header_cols = {"سال مالی", "آخرین گزارش ماهانه", "آخرین گزارش فصلی"}
    nav_header_cols = {"NAV هر سهم", "P/NAV", "تخفیف به NAV %"}
    tape_header_cols = {"قدرت خریدار حقیقی", "خالص ورود پول میلیارد", "امتیاز تاییدیه ۴گانه", "وضعیت تابلوخوانی"}

    last_col_letter = get_column_letter(len(headers))
    date_suffix = f" — {jalali_today}" if jalali_today else ""

    # بنر عنوان (ردیف 1 و 2)
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = f"پورتفوی من — تحلیل بنیادی و تابلوخوانی متصل به بانک کامل کل بازار{date_suffix}"
    ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = f_title, fill_navy, Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{last_col_letter}2")
    ws["A2"] = "تولیدی/بانکی: مبنای Forward P/E و Forward P/D | هلدینگ و سرمایه‌گذاری: مبنای P/NAV (جدا از Forward P/E) | نمادهای با پیشوند «ذ» به‌صورت خودکار به نماد پایه متصل شده‌اند"
    ws["A2"].font, ws["A2"].fill, ws["A2"].alignment = f_sub, fill_sub, Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # ردیف‌های 4 و 5: داشبورد خلاصه پورتفوی (بعد از محاسبه ردیف‌ها با فرمول زنده پر می‌شود)
    ws.row_dimensions[3].height = 8
    ws.row_dimensions[4].height = 22
    ws.row_dimensions[5].height = 26
    ws.row_dimensions[6].height = 8

    # ردیف 7: سرستون‌های جدول
    header_row = 7
    data_start_row = 8
    ws.row_dimensions[header_row].height = 40
    for idx, h in enumerate(headers, 1):
        c = ws.cell(row=header_row, column=idx, value=h)
        if h in cost_header_cols:
            c.fill = fill_head_cost
        elif h in codal_header_cols:
            c.fill = fill_head_codal
        elif h in nav_header_cols:
            c.fill = fill_head_nav
        elif h in tape_header_cols:
            c.fill = fill_head_tape
        else:
            c.fill = fill_head
        c.font, c.border = f_head, b_head
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        col_l = get_column_letter(idx)
        ws.column_dimensions[col_l].width = widths.get(h, 12)
        if h in hidden_cols:
            ws.column_dimensions[col_l].hidden = True

    ws.freeze_panes = "D8"

    # آمارگیری هم‌زمان برای گزارش متنی
    stats = {
        "total_rows": len(df_port),
        "total_value_rial": 0.0,
        "ops_count": 0,
        "ops_value": 0.0,
        "inv_count": 0,
        "inv_value": 0.0,
        "other_count": 0,
        "other_value": 0.0,
        "ops_w_pe_num": 0.0,
        "ops_w_pe_den": 0.0,
        "ops_w_pd_num": 0.0,
        "ops_w_pd_den": 0.0,
        "ops_w_divy_num": 0.0,
        "ops_w_divy_den": 0.0,
        "est_div_mtoman": 0.0,
        "inv_w_pnav_num": 0.0,
        "inv_w_pnav_den": 0.0,
        "inv_w_disc_num": 0.0,
        "inv_w_disc_den": 0.0,
        "all_w_score_num": 0.0,
        "all_w_score_den": 0.0,
        "all_w_chg_num": 0.0,
        "all_w_chg_den": 0.0,
        "monthly_fresh_count": 0,
        "monthly_total_count": 0,
    }

    total_row = data_start_row + len(df_port)
    c_qty = col_let["تعداد سهم"]
    c_cost = col_let["قیمت تمام شده خرید"]
    c_price = col_let["قیمت پایانی"]
    c_val = col_let["ارزش ریالی"]
    c_pnl = col_let["سود و زیان (ریال)"]
    c_pnl_pct = col_let["سود و زیان %"]
    c_pct = col_let["درصد از کل %"]
    c_dps = col_let["Forward DPS"]
    c_div = col_let["سود نقدی تخمینی (م.تومان)"]

    for i, (_, prow) in enumerate(df_port.iterrows()):
        r = data_start_row + i
        ws.row_dimensions[r].height = 24
        raw_sym = str(prow["نماد"]).strip()
        cname_raw = "" if pd.isna(prow.get("نام شرکت")) else str(prow.get("نام شرکت")).strip()
        asset_type = "" if pd.isna(prow.get("نوع دارایی")) else str(prow.get("نوع دارایی")).strip()
        broker = "" if pd.isna(prow.get("کارگزار ناظر")) else str(prow.get("کارگزار ناظر")).strip()
        trade_code = "" if pd.isna(prow.get("کد سهامداری")) else str(prow.get("کد سهامداری")).strip()
        qty = float(prow["_qty"])
        csv_val_rial = float(prow["_val"])

        analysis_type, base_sym, rec = resolve_portfolio_symbol(raw_sym, asset_type, cname_raw, ops_map, inv_map)
        is_ops = analysis_type.startswith("تولیدی/بانکی")
        is_inv = analysis_type == "هلدینگ/سرمایه‌گذاری (P/NAV)"

        price_live = parse_number(rec.get("قیمت پایانی")) if rec is not None else None
        val_rial = round(qty * price_live) if (price_live is not None and price_live > 0 and qty > 0) else csv_val_rial
        stats["total_value_rial"] += val_rial

        if is_ops:
            stats["ops_count"] += 1
            stats["ops_value"] += val_rial
        elif is_inv:
            stats["inv_count"] += 1
            stats["inv_value"] += val_rial
        else:
            stats["other_count"] += 1
            stats["other_value"] += val_rial

        # استخراج مقادیر بر اساس نوع شرکت
        if is_ops and rec is not None:
            comp_name = cname_raw or str(rec.get("نام") or "—")
            ind = str(rec.get("صنعت") or "—")
            mcap = parse_number(rec.get("ارزش بازار همت"))
            price = parse_number(rec.get("قیمت پایانی"))
            eps_f = parse_number(rec.get("EPS Forward"))
            fpe = parse_number(rec.get("Forward P/E"))
            dps_f = parse_number(rec.get("Forward DPS"))
            payout = parse_number(rec.get("درصد تقسیم سود %"))
            fpd = parse_number(rec.get("Forward P/D"))
            div_y = parse_number(rec.get("بازده نقدی %"))
            nav_ps = "—"
            p_nav = "—"
            disc_nav = "—"
            pb = parse_number(rec.get("P/B"))
            roe = parse_number(rec.get("ROE %"))
            qual = parse_number(rec.get("کیفیت سود"))
            mom = parse_number(rec.get("شتاب فروش %"))
            curr_ratio = parse_number(rec.get("نسبت جاری"))
            fair_val = parse_number(rec.get("ارزش منصفانه پایه"))
            upside = parse_number(rec.get("پتانسیل رشد %"))
            rr = parse_number(rec.get("R/R"))
            warn = str(rec.get("هشدار بنیادی") or "—")
            score = parse_number(rec.get("امتیاز کل"))
            grade = str(rec.get("درجه بندی") or compute_grade(score))
            fstatus = str(rec.get("وضعیت فیلتر") or "—")
            bpow = parse_number(rec.get("قدرت خریدار حقیقی"))
            net_flow = parse_number(rec.get("خالص ورود پول میلیارد"))
            t_score = parse_number(rec.get("امتیاز تاییدیه ۴گانه"))
            t_status = str(rec.get("وضعیت تابلوخوانی") or "—")
            rep_status = str(rec.get("وضعیت گزارش") or "—")

            if fpe is not None and fpe > 0 and val_rial > 0:
                stats["ops_w_pe_num"] += val_rial / fpe
                stats["ops_w_pe_den"] += val_rial
            if fpd is not None and fpd > 0 and val_rial > 0:
                stats["ops_w_pd_num"] += val_rial / fpd
                stats["ops_w_pd_den"] += val_rial
            if div_y is not None and val_rial > 0:
                stats["ops_w_divy_num"] += div_y * val_rial
                stats["ops_w_divy_den"] += val_rial
            if dps_f is not None and dps_f > 0 and qty > 0:
                stats["est_div_mtoman"] += (qty * dps_f) / 1e7
            if score is not None and val_rial > 0:
                stats["all_w_score_num"] += score * val_rial
                stats["all_w_score_den"] += val_rial

        elif is_inv and rec is not None:
            comp_name = cname_raw or str(rec.get("نام") or "—")
            ind = "سرمایه‌گذاری"
            mcap = parse_number(rec.get("ارزش بازار همت"))
            price = parse_number(rec.get("قیمت پایانی"))
            eps_f = "—"
            fpe = "—"
            dps_f = "—"
            payout = "—"
            fpd = "—"
            div_y = "—"
            nav_ps = parse_number(rec.get("NAV هر سهم"))
            p_nav = parse_number(rec.get("P/NAV"))
            disc_nav = parse_number(rec.get("تخفیف به NAV %"))
            pb = "—"
            roe = "—"
            qual = "—"
            mom = "—"
            curr_ratio = "—"
            fair_val = parse_number(rec.get("ارزش منصفانه پایه"))
            upside = parse_number(rec.get("پتانسیل رشد %"))
            rr = parse_number(rec.get("R/R"))
            warn = str(rec.get("اطمینان NAV") or "—")
            score = parse_number(rec.get("امتیاز کل"))
            grade = compute_grade(score)
            fstatus = str(rec.get("وضعیت فیلتر") or "—")
            bpow = "—"
            net_flow = "—"
            t_score = "—"
            t_status = "—"
            rep_status = str(rec.get("وضعیت گزارش") or "—")

            if p_nav is not None and p_nav > 0 and val_rial > 0:
                stats["inv_w_pnav_num"] += p_nav * val_rial
                stats["inv_w_pnav_den"] += val_rial
            if disc_nav is not None and val_rial > 0:
                stats["inv_w_disc_num"] += disc_nav * val_rial
                stats["inv_w_disc_den"] += val_rial
            if score is not None and val_rial > 0:
                stats["all_w_score_num"] += score * val_rial
                stats["all_w_score_den"] += val_rial

        else:
            comp_name = cname_raw or "—"
            ind = "سرمایه‌گذاری" if "هلدینگ" in analysis_type else ("تبعی / مشتقه" if "تبعی" in analysis_type else "سایر")
            mcap = price = eps_f = fpe = dps_f = payout = fpd = div_y = "—"
            nav_ps = p_nav = disc_nav = pb = roe = qual = mom = curr_ratio = "—"
            fair_val = upside = rr = warn = score = grade = fstatus = "—"
            bpow = net_flow = t_score = t_status = rep_status = "—"

        def _v(x: Any) -> Any:
            return "—" if x is None else x

        # قیمت تمام شده خرید (از فایل ورودی یا مقادیر ذخیره‌شده قبلی در شیت)
        ns_raw = normalize_symbol(raw_sym)
        ns_base = normalize_symbol(base_sym)
        cost_price = parse_number(prow.get("_cost"))
        if cost_price is None or cost_price <= 0:
            cost_price = saved_costs.get(ns_raw) or saved_costs.get(ns_base)
        cost_cell_val: Any = int(round(cost_price)) if (cost_price is not None and cost_price > 0) else None

        # درصد پایانی امروز %
        today_close_pct = close_pct_map.get(ns_base)
        if today_close_pct is None:
            today_close_pct = close_pct_map.get(ns_raw)
        if today_close_pct is not None and val_rial > 0:
            stats["all_w_chg_num"] += today_close_pct * val_rial
            stats["all_w_chg_den"] += val_rial

        # اطلاعات سال مالی، آخرین گزارش ماهانه و آخرین گزارش فصلی از دیتابیس کدال
        cmeta = codal_meta.get(ns_base) or codal_meta.get(ns_raw) or {}
        fiscal_year = cmeta.get("fiscal_year", "—")
        monthly_label = cmeta.get("monthly_label", "—")
        monthly_state = cmeta.get("monthly_state", "none")
        quarterly_label = cmeta.get("quarterly_label", "—")
        quarterly_stale = bool(cmeta.get("quarterly_stale", False))
        if monthly_state != "none":
            stats["monthly_total_count"] += 1
            if monthly_state == "fresh":
                stats["monthly_fresh_count"] += 1

        # دسته‌بندی اندازه شرکت بر مبنای ارزش بازار (همت): بزرگ ≥ ۱۰۰ | متوسط ۲۰ تا ۱۰۰ | کوچک < ۲۰
        if isinstance(mcap, (int, float)):
            if mcap >= 100.0:
                size_tier = "بزرگ"
            elif mcap >= 20.0:
                size_tier = "متوسط"
            else:
                size_tier = "کوچک"
        else:
            size_tier = "—"

        # فرمول‌های زنده ارزش ریالی (قیمت پایانی × تعداد سهم)، درصد از کل، سود و زیان، و سود نقدی تخمینی
        val_formula = f"=IF(AND(ISNUMBER({c_qty}{r}),{c_qty}{r}>0,ISNUMBER({c_price}{r}),{c_price}{r}>0), ROUND({c_qty}{r}*{c_price}{r}, 0), {int(round(csv_val_rial))})"
        pct_formula = f"=IF(${c_val}${total_row}>0, ROUND({c_val}{r}/${c_val}${total_row}*100, 2), 0)"
        pnl_formula = (
            f'=IF(AND(ISNUMBER({c_cost}{r}),{c_cost}{r}>0,ISNUMBER({c_qty}{r}),{c_qty}{r}>0),'
            f' IF(ISNUMBER({c_price}{r}), ROUND({c_qty}{r}*({c_price}{r}-{c_cost}{r}), 0),'
            f' ROUND({c_val}{r}-{c_qty}{r}*{c_cost}{r}, 0)), "")'
        )
        pnl_pct_formula = (
            f'=IF(AND(ISNUMBER({c_cost}{r}),{c_cost}{r}>0,ISNUMBER({c_qty}{r}),{c_qty}{r}>0),'
            f' IF(ISNUMBER({c_price}{r}), ROUND(({c_price}{r}-{c_cost}{r})/{c_cost}{r}*100, 2),'
            f' ROUND(({c_val}{r}/({c_qty}{r}*{c_cost}{r})-1)*100, 2)), "")'
        )
        est_div_formula = f'=IF(AND(ISNUMBER({c_qty}{r}),ISNUMBER({c_dps}{r})), ROUND({c_qty}{r}*{c_dps}{r}/10000000, 2), "—")'
        base_sym_val = f'=HYPERLINK("https://codal.ir/ReportList.aspx?search&Symbol={base_sym}", "{base_sym}")' if (is_ops or is_inv) else base_sym

        row_vals = [
            i + 1,
            raw_sym,
            base_sym_val,
            comp_name,
            ind,
            int(round(qty)),
            cost_cell_val,
            _v(price),
            _v(today_close_pct),
            val_formula,
            pnl_formula,
            pnl_pct_formula,
            pct_formula,
            fiscal_year,
            monthly_label,
            quarterly_label,
            _v(mcap),
            size_tier,
            _v(eps_f),
            _v(fpe),
            _v(dps_f),
            _v(payout),
            _v(fpd),
            _v(div_y),
            est_div_formula,
            _v(nav_ps),
            _v(p_nav),
            _v(disc_nav),
            _v(pb),
            _v(roe),
            _v(qual),
            _v(mom),
            _v(curr_ratio),
            _v(fair_val),
            _v(upside),
            _v(rr),
            _v(warn),
            _v(score),
            _v(grade),
            _v(fstatus),
            _v(bpow),
            _v(net_flow),
            _v(t_score),
            _v(t_status),
            asset_type or "—",
            broker or "—",
            trade_code or "—",
            rep_status or "—",
        ]

        bg = fill_muted if (not is_ops and not is_inv) else (fill_zebra if i % 2 else fill_white)

        for ci, (hn, v) in enumerate(zip(headers, row_vals), 1):
            c = ws.cell(row=r, column=ci, value=v)
            c.border = b_cell
            c.fill = bg
            c.font = f_data
            c.alignment = Alignment(horizontal="right" if hn == "نام شرکت" else "center", vertical="center")

            if hn == "نماد پایه" and (is_ops or is_inv):
                c.font = f_link
            elif hn in {"ردیف", "نماد پورتفوی", "امتیاز کل", "درجه بندی", "ارزش ریالی", "سود و زیان (ریال)"}:
                c.font = f_bold

            if hn == "صنعت" and str(v) in IND_COLORS:
                c.fill = PatternFill("solid", fgColor=IND_COLORS[str(v)])
                c.font = f_bold
            elif hn == "قیمت تمام شده خرید":
                c.fill = fill_input
                c.font = f_bold
            elif hn == "سال مالی" and v != "—":
                c.font = f_bold
            elif hn == "اندازه شرکت" and v != "—":
                if v == "بزرگ":
                    c.fill, c.font = fill_total, f_bold
                elif v == "متوسط":
                    c.fill, c.font = fill_yellow, f_yellow
                elif v == "کوچک":
                    c.fill, c.font = fill_green, f_green
            elif hn == "آخرین گزارش ماهانه":
                if monthly_state == "fresh":
                    c.fill, c.font = fill_green, f_green
                elif monthly_state == "prev":
                    c.fill, c.font = fill_yellow, f_yellow
                elif monthly_state == "old":
                    c.fill, c.font = fill_red, f_red
            elif hn == "آخرین گزارش فصلی" and v != "—":
                if quarterly_stale:
                    c.fill, c.font = fill_yellow, f_yellow
                elif str(v).startswith("12 "):
                    c.font = f_bold

            # فرمت اعداد
            if hn in {"ردیف", "تعداد سهم", "قیمت تمام شده خرید", "ارزش ریالی", "قیمت پایانی", "EPS Forward", "Forward DPS", "NAV هر سهم", "ارزش منصفانه پایه", "امتیاز تاییدیه ۴گانه"}:
                if hn in {"قیمت تمام شده خرید", "ارزش ریالی"} or isinstance(v, (int, float, np.number)):
                    c.number_format = "#,##0"
            elif hn == "سود و زیان (ریال)":
                c.number_format = "+#,##0;-#,##0;0"
            elif hn == "سود و زیان %":
                c.number_format = '+0.00"%";-0.00"%";0.00"%"'
            elif hn in {"درصد از کل %", "سود نقدی تخمینی (م.تومان)"}:
                c.number_format = "#,##0.00"
            elif hn in {"ارزش بازار همت", "Forward P/E", "Forward P/D", "P/NAV", "P/B", "کیفیت سود", "نسبت جاری", "R/R", "قدرت خریدار حقیقی", "خالص ورود پول میلیارد"} and isinstance(v, (int, float, np.number)):
                c.number_format = "#,##0.00"
            elif isinstance(v, (int, float, np.number)):
                c.number_format = "#,##0.0"

            # رنگ‌بندی مقادیر کلیدی
            if hn == "درصد پایانی امروز %" and isinstance(v, (int, float, np.number)):
                fv = float(v)
                c.number_format = '+0.00"%";-0.00"%";0.00"%"'
                if fv > 0:
                    c.font, c.fill = f_pos, fill_green
                elif fv < 0:
                    c.font, c.fill = f_neg, fill_red
            elif hn == "شتاب فروش %" and isinstance(v, (int, float, np.number)):
                fv = float(v)
                if fv > 0:
                    c.number_format, c.font, c.fill = '"🟢 +"0.0"%"', f_pos, fill_green
                elif fv == 0:
                    c.number_format, c.font, c.fill = '"🟡 "0.0"%"', f_yellow, fill_yellow
                else:
                    c.number_format, c.font, c.fill = '"🔴 "0.0"%"', f_neg, fill_red
            elif hn in {"پتانسیل رشد %", "تخفیف به NAV %", "خالص ورود پول میلیارد"} and isinstance(v, (int, float, np.number)):
                if float(v) > 0:
                    c.font = f_pos
                elif float(v) < 0:
                    c.font = f_neg
            elif hn == "Forward P/E" and isinstance(v, (int, float, np.number)):
                if float(v) <= 5.5:
                    c.fill, c.font = fill_green, f_green
                elif float(v) >= 12.0:
                    c.fill, c.font = fill_red, f_red
            elif hn == "P/NAV" and isinstance(v, (int, float, np.number)):
                if float(v) < 0.70:
                    c.fill, c.font = fill_green, f_green
                elif float(v) >= 0.90:
                    c.fill, c.font = fill_red, f_red
            elif hn == "امتیاز کل" and isinstance(v, (int, float, np.number)):
                if float(v) >= 70.0:
                    c.fill, c.font = fill_green, f_green
                elif float(v) < 40.0:
                    c.fill, c.font = fill_red, f_red
            elif hn == "درجه بندی":
                if v == "A+":
                    c.fill, c.font = fill_green, f_green
                elif v == "D":
                    c.fill, c.font = fill_red, f_red
            elif hn == "وضعیت فیلتر":
                sv = str(v)
                if "✅" in sv:
                    c.fill, c.font = fill_green, f_green
                elif "⚠️" in sv:
                    c.fill, c.font = fill_yellow, f_yellow
                elif "❌" in sv:
                    c.fill, c.font = fill_red, f_red
            elif hn == "وضعیت تابلوخوانی":
                sv = str(v)
                if "طلایی" in sv or "تأیید قوی" in sv:
                    c.fill, c.font = fill_green, f_green
                elif "تله گاوی" in sv or "خروج پول" in sv:
                    c.fill, c.font = fill_red, f_red
                elif "تأیید نسبی" in sv or "نیازمند" in sv:
                    c.fill, c.font = fill_yellow, f_yellow

    # ردیف جمع کل / میانگین وزنی در انتهای جدول
    last_data_row = total_row - 1
    ws.row_dimensions[total_row].height = 28
    for ci in range(1, len(headers) + 1):
        c = ws.cell(row=total_row, column=ci)
        c.fill = fill_total
        c.border = b_total
        c.font = f_bold
        c.alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(row=total_row, column=col_idx["نماد پورتفوی"], value="جمع / میانگین وزنی")
    ws.cell(row=total_row, column=col_idx["تعداد سهم"], value=f"=SUM({c_qty}{data_start_row}:{c_qty}{last_data_row})").number_format = "#,##0"
    ws.cell(row=total_row, column=col_idx["ارزش ریالی"], value=f"=SUM({c_val}{data_start_row}:{c_val}{last_data_row})").number_format = "#,##0"
    ws.cell(row=total_row, column=col_idx["سود و زیان (ریال)"], value=f"=SUM({c_pnl}{data_start_row}:{c_pnl}{last_data_row})").number_format = "+#,##0;-#,##0;0"
    total_cost_expr = f"SUMPRODUCT({c_qty}{data_start_row}:{c_qty}{last_data_row},{c_cost}{data_start_row}:{c_cost}{last_data_row})"
    ws.cell(
        row=total_row,
        column=col_idx["سود و زیان %"],
        value=f'=IF({total_cost_expr}>0, ROUND({c_pnl}{total_row}/{total_cost_expr}*100, 2), "—")',
    ).number_format = '+0.00"%";-0.00"%";0.00"%"'
    ws.cell(row=total_row, column=col_idx["درصد از کل %"], value=f"=ROUND(SUM({c_pct}{data_start_row}:{c_pct}{last_data_row}), 1)").number_format = "#,##0.0"
    if stats["monthly_total_count"] > 0:
        ws.cell(
            row=total_row,
            column=col_idx["آخرین گزارش ماهانه"],
            value=f"{stats['monthly_fresh_count']} از {stats['monthly_total_count']} به‌روز",
        )

    # میانگین‌های وزنی (برای P/E و P/D پورتفوی از میانگین هارمونیک = مجموع ارزش / مجموع سود یا سود نقدی استفاده می‌شود)
    w_chg = round(stats["all_w_chg_num"] / stats["all_w_chg_den"], 2) if stats["all_w_chg_den"] > 0 else "—"
    w_fpe = round(stats["ops_w_pe_den"] / stats["ops_w_pe_num"], 2) if stats["ops_w_pe_num"] > 0 else "—"
    w_fpd = round(stats["ops_w_pd_den"] / stats["ops_w_pd_num"], 2) if stats["ops_w_pd_num"] > 0 else "—"
    w_divy = round(stats["ops_w_divy_num"] / stats["ops_w_divy_den"], 1) if stats["ops_w_divy_den"] > 0 else "—"
    w_pnav = round(stats["inv_w_pnav_num"] / stats["inv_w_pnav_den"], 2) if stats["inv_w_pnav_den"] > 0 else "—"
    w_disc = round(stats["inv_w_disc_num"] / stats["inv_w_disc_den"], 1) if stats["inv_w_disc_den"] > 0 else "—"
    w_score = round(stats["all_w_score_num"] / stats["all_w_score_den"], 1) if stats["all_w_score_den"] > 0 else "—"

    chg_total_cell = ws.cell(row=total_row, column=col_idx["درصد پایانی امروز %"], value=w_chg)
    if isinstance(w_chg, (int, float)):
        chg_total_cell.number_format = '+0.00"%";-0.00"%";0.00"%"'
        if w_chg > 0:
            chg_total_cell.font, chg_total_cell.fill = f_pos, fill_green
        elif w_chg < 0:
            chg_total_cell.font, chg_total_cell.fill = f_neg, fill_red

    ws.cell(row=total_row, column=col_idx["Forward P/E"], value=w_fpe).number_format = "#,##0.00"
    ws.cell(row=total_row, column=col_idx["Forward P/D"], value=w_fpd).number_format = "#,##0.00"
    ws.cell(row=total_row, column=col_idx["بازده نقدی %"], value=w_divy).number_format = "#,##0.0"
    ws.cell(row=total_row, column=col_idx["سود نقدی تخمینی (م.تومان)"], value=f"=ROUND(SUM({c_div}{data_start_row}:{c_div}{last_data_row}), 2)").number_format = "#,##0.00"
    ws.cell(row=total_row, column=col_idx["P/NAV"], value=w_pnav).number_format = "#,##0.00"
    ws.cell(row=total_row, column=col_idx["تخفیف به NAV %"], value=w_disc).number_format = "#,##0.0"
    ws.cell(row=total_row, column=col_idx["امتیاز کل"], value=w_score).number_format = "#,##0.0"
    ws.cell(row=total_row, column=col_idx["درجه بندی"], value=compute_grade(w_score if isinstance(w_score, (int, float)) else None))

    # پر کردن نوار KPI خلاصه در ردیف‌های 4 و 5
    ops_w_pct = round(stats["ops_value"] / stats["total_value_rial"] * 100.0, 1) if stats["total_value_rial"] > 0 else 0.0
    inv_w_pct = round(stats["inv_value"] / stats["total_value_rial"] * 100.0, 1) if stats["total_value_rial"] > 0 else 0.0
    kpi_cards = [
        ("B", "D", "ارزش کل پورتفوی (میلیون تومان)", f"=ROUND({c_val}{total_row}/10000000, 2)", "#,##0.00"),
        ("E", "G", "سود و زیان کل (میلیون تومان)", f"=ROUND({c_pnl}{total_row}/10000000, 2)", "+#,##0.00;-#,##0.00;0.00"),
        ("H", "J", "ترکیب نمادها (تولیدی / هلدینگ / سایر)", f"{stats['ops_count']} تولیدی | {stats['inv_count']} هلدینگ | {stats['other_count']} سایر", None),
        ("K", "M", "وزن تولیدی/بانکی در برابر هلدینگ", f"{ops_w_pct}% تولیدی/بانکی | {inv_w_pct}% هلدینگ", None),
        ("N", "P", "میانگین وزنی Forward P/E (تولیدی/بانکی)", w_fpe, "#,##0.00"),
        ("Q", "S", "میانگین وزنی Forward P/D | بازده نقدی %", f"{w_fpd}  |  {w_divy}%", None),
        ("T", "V", "سود نقدی تخمینی سالانه (میلیون تومان)", f"={c_div}{total_row}", "#,##0.00"),
        ("W", "Y", "میانگین وزنی P/NAV هلدینگ‌ها (تخفیف)", f"{w_pnav} ({w_disc}%)" if isinstance(w_pnav, (int, float)) else "—", None),
        ("Z", "AB", "میانگین وزنی امتیاز کل پورتفوی", w_score, "#,##0.0"),
    ]
    for c_start, c_end, lbl, val, num_fmt in kpi_cards:
        ws.merge_cells(f"{c_start}4:{c_end}4")
        ws.merge_cells(f"{c_start}5:{c_end}5")
        lbl_cell = ws[f"{c_start}4"]
        val_cell = ws[f"{c_start}5"]
        lbl_cell.value = lbl
        val_cell.value = val
        lbl_cell.font, val_cell.font = f_kpi_lbl, f_kpi_val
        lbl_cell.fill, val_cell.fill = fill_sub, fill_kpi
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        if num_fmt and (isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("="))):
            val_cell.number_format = num_fmt
        s_idx = openpyxl.utils.column_index_from_string(c_start)
        e_idx = openpyxl.utils.column_index_from_string(c_end)
        for rr in (4, 5):
            for cc in range(s_idx, e_idx + 1):
                ws.cell(row=rr, column=cc).border = b_cell

    # فعال‌سازی AutoFilter روی جدول پورتفوی
    ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{last_data_row}"

    # Conditional formatting تکمیلی برای درجه بندی و سود و زیان زنده
    c_grade = col_let["درجه بندی"]
    ws.conditional_formatting.add(
        f"{c_grade}{data_start_row}:{c_grade}{last_data_row}",
        CellIsRule(operator="equal", formula=['"A+"'], fill=fill_green, font=f_green),
    )
    for pnl_col in (c_pnl, c_pnl_pct):
        ws.conditional_formatting.add(
            f"{pnl_col}{data_start_row}:{pnl_col}{total_row}",
            FormulaRule(formula=[f"AND(ISNUMBER({pnl_col}{data_start_row}),{pnl_col}{data_start_row}>0)"], fill=fill_green, font=f_pos),
        )
        ws.conditional_formatting.add(
            f"{pnl_col}{data_start_row}:{pnl_col}{total_row}",
            FormulaRule(formula=[f"AND(ISNUMBER({pnl_col}{data_start_row}),{pnl_col}{data_start_row}<0)"], fill=fill_red, font=f_neg),
        )
    ws.conditional_formatting.add(
        "E5:E5",
        FormulaRule(formula=["AND(ISNUMBER(E5),E5>0)"], fill=fill_green, font=f_pos),
    )
    ws.conditional_formatting.add(
        "E5:E5",
        FormulaRule(formula=["AND(ISNUMBER(E5),E5<0)"], fill=fill_red, font=f_neg),
    )

    stats.update({
        "weighted_close_pct": w_chg,
        "weighted_forward_pe": w_fpe,
        "weighted_forward_pd": w_fpd,
        "weighted_div_yield": w_divy,
        "weighted_pnav": w_pnav,
        "weighted_disc_nav": w_disc,
        "weighted_score": w_score,
        "ops_weight_pct": ops_w_pct,
        "inv_weight_pct": inv_w_pct,
        "est_div_mtoman": round(stats["est_div_mtoman"], 2),
    })
    return stats


def find_default_portfolio_file(search_dirs: list[Path] | None = None) -> Path | None:
    dirs = search_dirs or [Path.cwd()]
    for d in dirs:
        for name in DEFAULT_PORTFOLIO_CANDIDATES:
            cand = d / name
            if cand.exists():
                return cand
    return None


def update_excel_with_portfolio(
    workbook_path: str | Path,
    portfolio_path: str | Path,
    output_path: str | Path | None = None,
    jalali_today: str = "",
    fetch_live_close_pct: bool = True,
) -> tuple[Path, dict[str, Any]]:
    wb_path = Path(workbook_path)
    if not wb_path.exists():
        raise FileNotFoundError(f"فایل اکسل یافت نشد: {wb_path}")
    wb = openpyxl.load_workbook(wb_path)
    stats = add_portfolio_sheet_to_workbook(
        wb,
        portfolio_path,
        jalali_today=jalali_today,
        existing_workbook_path=wb_path,
        fetch_live_close_pct=fetch_live_close_pct,
    )
    target = Path(output_path) if output_path else wb_path
    try:
        wb.save(target)
        return target, stats
    except PermissionError:
        alt = target.with_name(target.stem + "_updated" + target.suffix)
        wb.save(alt)
        return alt, stats


def main():
    parser = argparse.ArgumentParser(description="افزودن شیت پورتفوی من با پارامترهای بنیادی در کنار بانک کامل کل بازار")
    parser.add_argument("--workbook", "-w", default="Top30_Forward_Latest.xlsx", help="مسیر فایل اکسل (پیش‌فرض: Top30_Forward_Latest.xlsx)")
    parser.add_argument("--portfolio", "-p", default=None, help="مسیر فایل پورتفوی CSV یا XLSX (در صورت خالی بودن به‌صورت خودکار جستجو می‌شود)")
    parser.add_argument("--output", "-o", default=None, help="مسیر خروجی (در صورت خالی بودن روی فایل ورودی ذخیره می‌شود)")
    parser.add_argument("--date", default="", help="تاریخ شمسی اختیاری برای تیتر")
    parser.add_argument("--no-fetch", action="store_true", help="عدم دریافت آنلاین درصد پایانی امروز از TSETMC (استفاده فقط از کش محلی)")
    args = parser.parse_args()

    portfolio_path = args.portfolio
    if not portfolio_path:
        found = find_default_portfolio_file()
        if not found:
            parser.error("فایل پورتفوی یافت نشد. لطفاً مسیر آن را با --portfolio/-p مشخص کنید یا یکی از فایل‌های پیش‌فرض (مانند portfo-report (1).csv) را در پوشه جاری قرار دهید.")
        portfolio_path = str(found)
        print(f"فایل پورتفوی به‌صورت خودکار شناسایی شد: {portfolio_path}")

    out_path, stats = update_excel_with_portfolio(
        args.workbook,
        portfolio_path,
        args.output,
        jalali_today=args.date,
        fetch_live_close_pct=not args.no_fetch,
    )
    print(f"شیت «{SHEET_NAME}» با موفقیت در فایل ذخیره شد: {out_path}")
    print(f"کل ردیف‌ها: {stats['total_rows']} | تولیدی/بانکی: {stats['ops_count']} ({stats['ops_weight_pct']}%) | هلدینگ: {stats['inv_count']} ({stats['inv_weight_pct']}%) | سایر/تبعی: {stats['other_count']}")
    print(f"ارزش کل: {stats['total_value_rial']/1e7:,.2f} میلیون تومان | سود نقدی تخمینی: {stats['est_div_mtoman']:,.2f} میلیون تومان")
    print(f"میانگین وزنی Forward P/E (تولیدی): {stats['weighted_forward_pe']} | Forward P/D: {stats['weighted_forward_pd']} | بازده نقدی: {stats['weighted_div_yield']}%")
    print(f"میانگین وزنی P/NAV (هلدینگ‌ها): {stats['weighted_pnav']} (تخفیف: {stats['weighted_disc_nav']}%) | امتیاز کل پورتفوی: {stats['weighted_score']}")


if __name__ == "__main__":
    main()
