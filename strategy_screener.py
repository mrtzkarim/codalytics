# -*- coding: utf-8 -*-
"""
استراتژی ترکیبی غربالگری و امتیازدهی سهام بورس ایران (فایل مستقل)
=================================================================
ورودی‌ها (فقط خواندنی — هیچ تغییری در فایل‌های قبلی ایجاد نمی‌کند):
  - Codal_Parsed_Numbers_Latest.csv
  - eps_forecast_history.csv

خروجی (فایل مستقل):
  - Strategy_Portfolio_Report.xlsx

لایه‌های استراتژی:
  1. فیلترهای حذف‌کننده (نقدشوندگی، سلامت مالی، کیفیت سود، عدم شمول ماده ۱۴۱، اطمینان برآورد)
  2. امتیاز ارزندگی و رشد واقعی (Forward P/E مطلق و نسبی، رشد فروش، رشد سود عملیاتی، ROE)
  3. امتیاز کیفیت سود و ترازنامه (جریان نقد عملیاتی، حاشیه سود، نسبت جاری، پوشش هزینه مالی، سود غیرتکرارشونده)
  4. امتیاز سود نقدی هوشمند (Forward DY با شرط پوشش نقدی و رشد عملیاتی — ضد تله DPS)
  5. امتیاز پتانسیل افزایش سرمایه باکیفیت (سود انباشته به سرمایه × بازده حقوق صاحبان سهام)
"""

from __future__ import annotations

import os
import re
import sys
from pathlib import Path
from typing import Optional

import numpy as np
import pandas as pd

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("خطا: کتابخانه openpyxl نصب نیست. لطفاً با دستور `pip install openpyxl` نصب کنید.")
    sys.exit(1)

import tape_reading as tr


# =============================================================================
# تنظیمات قابل ویرایش استراتژی
# =============================================================================
BASE_DIR = Path(__file__).resolve().parent
CODAL_CSV = BASE_DIR / "Codal_Parsed_Numbers_Latest.csv"
EPS_HISTORY_CSV = BASE_DIR / "eps_forecast_history.csv"
OUTPUT_XLSX = BASE_DIR / "Strategy_Portfolio_Report.xlsx"

# آستانه‌های فیلترهای سخت (لایه ۱)
MIN_FORWARD_PE = 1.5
MAX_FORWARD_PE = 20.0
MIN_LIQUIDITY_PERCENTILE = 0.20      # حذف ۲۰٪ کم‌معامله‌ترین نمادهای بازار
MAX_NON_RECURRING_RATIO_PCT = 40.0   # حداکثر سهم سود غیرتکرارشونده از سود خالص

# وزن‌های امتیازدهی ترکیبی (جمع = 1.00)
WEIGHTS = {
    "growth_value": 0.40,   # ارزندگی + رشد واقعی
    "quality": 0.25,        # کیفیت سود و ترازنامه
    "smart_dps": 0.20,      # سود نقدی هوشمند
    "cap_increase": 0.15,   # پتانسیل افزایش سرمایه باکیفیت
}

# آستانه‌های واچ‌لیست‌های تخصصی
TOP_N_PER_BUCKET = 25


# =============================================================================
# توابع کمکی
# =============================================================================
def find_matching_column(columns: list[str], pattern: str) -> Optional[str]:
    """یافتن اولین ستون منطبق با الگوی regex (برای ستون‌های تاریخ‌دار)."""
    regex = re.compile(pattern)
    for col in columns:
        if regex.match(str(col)):
            return col
    return None


def safe_div(num: pd.Series, den: pd.Series, fill: float = np.nan) -> pd.Series:
    """تقسیم امن سری‌ها با مدیریت صفر و مقادیر نامعتبر."""
    den_clean = den.replace(0, np.nan)
    res = num / den_clean
    return res.replace([np.inf, -np.inf], np.nan).fillna(fill)


def pct_rank(series: pd.Series, ascending: bool = True, neutral: float = 50.0) -> pd.Series:
    """تبدیل ستون عددی به امتیاز صدکی ۰ تا ۱۰۰ (مقدار ناموجود = خنثی)."""
    valid = series.dropna()
    if len(valid) < 2:
        return pd.Series(neutral, index=series.index, dtype=float)
    ranked = series.rank(pct=True, ascending=ascending) * 100.0
    return ranked.fillna(neutral)


def to_num(df: pd.DataFrame, col: Optional[str]) -> pd.Series:
    """تبدیل ایمن ستون به float."""
    if col is None or col not in df.columns:
        return pd.Series(np.nan, index=df.index, dtype=float)
    return pd.to_numeric(df[col], errors="coerce")


# =============================================================================
# بارگذاری و ادغام داده‌ها
# =============================================================================
def load_and_merge_data() -> tuple[pd.DataFrame, str]:
    if not CODAL_CSV.exists():
        raise FileNotFoundError(f"فایل یافت نشد: {CODAL_CSV}")
    if not EPS_HISTORY_CSV.exists():
        raise FileNotFoundError(f"فایل یافت نشد: {EPS_HISTORY_CSV}")

    codal_df = pd.read_csv(CODAL_CSV)
    eps_df = pd.read_csv(EPS_HISTORY_CSV)

    # انتخاب آخرین تاریخ موجود در تاریخچه پیش‌بینی EPS
    latest_date = str(eps_df["تاریخ_جلالی"].dropna().astype(str).max())
    eps_latest = (
        eps_df[eps_df["تاریخ_جلالی"].astype(str) == latest_date]
        .drop_duplicates(subset=["نماد"], keep="last")
        .copy()
    )

    # تمیزسازی نام نمادها برای ادغام دقیق
    codal_df["نماد"] = codal_df["نماد"].astype(str).str.strip()
    eps_latest["نماد"] = eps_latest["نماد"].astype(str).str.strip()

    # ادغام با حفظ همه نمادهای کدال
    eps_cols = [
        "نماد",
        "صنعت",
        "قیمت_پایانی",
        "EPS_Forward",
        "Forward_PE",
        "روش_برآورد_EPS",
        "اطمینان_برآورد",
    ]
    eps_cols = [c for c in eps_cols if c in eps_latest.columns]

    merged = codal_df.merge(
        eps_latest[eps_cols],
        on="نماد",
        how="left",
        suffixes=("", "_eps"),
    )

    # ادغام لایه مستقل تابلوخوانی از فایل کش Tape_Reading_Latest.csv (بدون درخواست شبکه اضافه)
    tape_summary_cols = [
        "قدرت_خریدار_حقیقی",
        "خالص_ورود_پول_میلیارد",
        "نسبت_حجم_به_ماهانه",
        "امتیاز_تاییدیه_۴گانه",
        "وضعیت_تابلوخوانی",
        "هشدار_تله_گاوی",
    ]
    tape_df = tr.load_cached_tape_reading()
    if not tape_df.empty:
        merged["_sym_norm"] = merged["نماد"].apply(tr.norm_fa)
        tape_sub = tape_df[["نماد"] + [c for c in tape_summary_cols if c in tape_df.columns]].copy()
        tape_sub = tape_sub.rename(columns={"نماد": "_sym_norm"}).drop_duplicates(subset=["_sym_norm"], keep="first")
        merged = merged.merge(tape_sub, on="_sym_norm", how="left").drop(columns=["_sym_norm"])
    else:
        for c in tape_summary_cols:
            if c not in merged.columns:
                merged[c] = np.nan

    return merged, latest_date


# =============================================================================
# محاسبه شاخص‌های بنیادی و امتیازدهی
# =============================================================================
def compute_metrics_and_scores(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    cols = list(out.columns)

    # شناسایی پویای ستون‌های تاریخ‌دار
    codal_price_col = find_matching_column(cols, r"^قیمت_پایانی_\d+$")
    cum_sales_col = find_matching_column(cols, r"^فروش_تجمعی_14\d{2}$")

    # قیمت نهایی: اولویت با آخرین قیمت فایل eps_forecast_history
    price_eps = to_num(out, "قیمت_پایانی")
    price_codal = to_num(out, codal_price_col)
    out["قیمت_مبنا"] = price_eps.combine_first(price_codal)

    # استخراج ستون‌های عددی پایه (واحد ارقام صورت مالی: میلیون ریال)
    trade_val = to_num(out, "ارزش_معاملات")
    shares = to_num(out, "تعداد_سهام_تابلو")
    capital_mr = to_num(out, "سرمایه_میلیون_ریال")
    eps_fwd = to_num(out, "EPS_Forward")
    fwd_pe = to_num(out, "Forward_PE")

    # محاسبه مجدد Forward P/E در صورت نبودن ولی وجود EPS_Forward مثبت
    calc_pe = safe_div(out["قیمت_مبنا"], eps_fwd.where(eps_fwd > 0))
    out["Forward_PE_نهایی"] = fwd_pe.where(fwd_pe > 0).combine_first(calc_pe)

    # ارزش بازار (میلیون ریال)
    mcap_from_shares = (shares * out["قیمت_مبنا"]) / 1e6
    mcap_from_cap = capital_mr * (out["قیمت_مبنا"] / 1000.0)
    out["ارزش_بازار_میلیارد_تومان"] = (
        mcap_from_shares.combine_first(mcap_from_cap) / 10_000.0
    )

    # صنعت برای مقایسه نسبی
    out["صنعت_نهایی"] = (
        out["صنعت"].fillna("نامشخص")
        if "صنعت" in out.columns
        else out["کد_گروه_بورس"].astype(str)
    )

    # --- 1) شاخص‌های رشد و ارزندگی ---
    # P/E نسبی به میانه صنعت
    valid_pe_mask = out["Forward_PE_نهایی"].between(1.0, 40.0)
    ind_median_pe = (
        out.loc[valid_pe_mask]
        .groupby("صنعت_نهایی")["Forward_PE_نهایی"]
        .median()
    )
    out["میانه_PE_صنعت"] = out["صنعت_نهایی"].map(ind_median_pe)
    out["نسبت_PE_به_صنعت"] = safe_div(out["Forward_PE_نهایی"], out["میانه_PE_صنعت"])

    # رشد فروش تجمعی (و جایگزین رشد درآمد عملیاتی دوره)
    sales_curr = to_num(out, cum_sales_col)
    sales_prev = to_num(out, "فروش_تجمعی_پارسال")
    sales_growth_cum = (safe_div(sales_curr, sales_prev.where(sales_prev > 0)) - 1.0) * 100.0

    rev_curr = to_num(out, "درآمد_عملیاتی_دوره")
    rev_prev = to_num(out, "درآمد_عملیاتی_پارسال")
    rev_growth = (safe_div(rev_curr, rev_prev.where(rev_prev > 0)) - 1.0) * 100.0
    out["رشد_فروش_درصد"] = sales_growth_cum.combine_first(rev_growth).clip(-100, 400)

    # رشد سود عملیاتی
    op_curr = to_num(out, "سود_عملیاتی_دوره")
    op_prev = to_num(out, "سود_عملیاتی_پارسال")
    out["رشد_سود_عملیاتی_درصد"] = (
        (safe_div(op_curr, op_prev.where(op_prev > 0)) - 1.0) * 100.0
    ).clip(-100, 500)

    # حاشیه سود عملیاتی و تغییر آن
    op_margin_curr = safe_div(op_curr, rev_curr.where(rev_curr > 0)) * 100.0
    op_margin_prev = safe_div(op_prev, rev_prev.where(rev_prev > 0)) * 100.0
    out["حاشیه_سود_عملیاتی_درصد"] = op_margin_curr.clip(-100, 100)
    out["تغییر_حاشیه_سود_واحد"] = (op_margin_curr - op_margin_prev).clip(-50, 50)

    # ROE آینده‌نگر (سود خالص سالانه برآوردی به حقوق مالکانه)
    equity = to_num(out, "حقوق_مالکانه")
    fwd_net_income_mr = (eps_fwd * shares) / 1e6
    out["ROE_آینده_نگر_درصد"] = (
        safe_div(fwd_net_income_mr, equity.where(equity > 0)) * 100.0
    ).clip(-100, 200)

    # --- 2) شاخص‌های کیفیت سود و سلامت مالی ---
    net_profit = to_num(out, "سود_خالص_دوره")
    ocf = to_num(out, "جریان_نقد_عملیاتی")
    non_rec = to_num(out, "سود_غیرتکرارشونده").fillna(0.0)
    curr_assets = to_num(out, "دارایی_جاری")
    curr_liab = to_num(out, "بدهی_جاری")
    total_debt = to_num(out, "جمع_بدهی")
    fin_cost = to_num(out, "هزینه_مالی").fillna(0.0)

    out["کیفیت_نقدی_سود_OCF"] = safe_div(ocf, net_profit.where(net_profit > 0)).clip(-1.0, 2.5)
    out["سهم_سود_غیرتکرارشونده_درصد"] = (
        safe_div(non_rec.abs(), net_profit.abs().where(net_profit.abs() > 0), fill=0.0) * 100.0
    ).clip(0, 100)
    out["نسبت_جاری"] = safe_div(curr_assets, curr_liab.where(curr_liab > 0)).clip(0, 10)
    out["نسبت_بدهی_به_حقوق_مالکانه"] = safe_div(total_debt, equity.where(equity > 0)).clip(0, 20)

    # پوشش هزینه مالی (اگر هزینه مالی صفر و سود عملیاتی مثبت باشد، سقف سالم ۲۰)
    icr_raw = safe_div(op_curr, fin_cost.where(fin_cost > 0))
    icr_zero_debt = np.where((fin_cost <= 0) & (op_curr > 0), 20.0, np.nan)
    out["پوشش_هزینه_مالی"] = icr_raw.combine_first(pd.Series(icr_zero_debt, index=out.index)).clip(-5, 25)

    # --- 3) شاخص سود نقدی هوشمند (Forward DY) ---
    payout_pct = to_num(out, "درصد_تقسیم_سود_واقعی").clip(0, 100)
    out["درصد_تقسیم_سود"] = payout_pct
    out["DPS_برآوردی"] = (eps_fwd.where(eps_fwd > 0) * (payout_pct / 100.0)).clip(lower=0)
    out["بازده_سود_نقدی_آینده_درصد"] = (
        safe_div(out["DPS_برآوردی"], out["قیمت_مبنا"].where(out["قیمت_مبنا"] > 0)) * 100.0
    ).clip(0, 60)

    # --- 4) شاخص پتانسیل افزایش سرمایه باکیفیت ---
    retained = to_num(out, "سود_انباشته")
    out["سود_انباشته_به_سرمایه_درصد"] = (
        safe_div(retained, capital_mr.where(capital_mr > 0)) * 100.0
    ).clip(-200, 1000)

    # تشخیص ماده ۱۴۱ (زیان انباشته بیش از ۵۰٪ سرمایه)
    out["وضعیت_ماده_۱۴۱"] = np.where(
        out["سود_انباشته_به_سرمایه_درصد"] <= -50.0,
        "مشمول ماده ۱۴۱ ⚠️",
        "سالم",
    )

    # =========================================================================
    # لایه ۱: اعمال فیلترهای حذف‌کننده و ثبت شفاف دلیل رد
    # =========================================================================
    liq_threshold = trade_val.quantile(MIN_LIQUIDITY_PERCENTILE)
    conf_col = out["اطمینان_برآورد"].fillna("نامشخص").astype(str) if "اطمینان_برآورد" in out.columns else pd.Series("نامشخص", index=out.index)

    reasons = []
    for idx in out.index:
        r = []
        pe_v = out.at[idx, "Forward_PE_نهایی"]
        eps_v = eps_fwd.at[idx]
        tv_v = trade_val.at[idx]
        eq_v = equity.at[idx]
        op_v = op_curr.at[idx]
        np_v = net_profit.at[idx]
        nr_v = out.at[idx, "سهم_سود_غیرتکرارشونده_درصد"]
        ret_v = out.at[idx, "سود_انباشته_به_سرمایه_درصد"]
        cf_v = conf_col.at[idx]

        if pd.isna(eps_v) or eps_v <= 0:
            r.append("نبود یا منفی بودن EPS آینده‌نگر")
        if pd.isna(pe_v) or not (MIN_FORWARD_PE <= pe_v <= MAX_FORWARD_PE):
            r.append(f"Forward P/E خارج از بازه ({MIN_FORWARD_PE} تا {MAX_FORWARD_PE})")
        if "پایین" in cf_v or cf_v == "نامشخص":
            r.append("اطمینان برآورد پایین/نامشخص")
        if pd.isna(tv_v) or tv_v < liq_threshold:
            r.append("نقدشوندگی پایین")
        if pd.isna(eq_v) or eq_v <= 0:
            r.append("حقوق مالکانه منفی")
        if pd.notna(ret_v) and ret_v <= -50.0:
            r.append("مشمول ماده ۱۴۱")
        if pd.isna(op_v) or op_v <= 0 or pd.isna(np_v) or np_v <= 0:
            r.append("زیان عملیاتی یا خالص")
        if pd.notna(nr_v) and nr_v > MAX_NON_RECURRING_RATIO_PCT:
            r.append("وابستگی بالا به سود غیرتکرارشونده")

        reasons.append(" | ".join(r) if r else "تأیید فیلتر اولیه ✅")

    out["نتیجه_فیلتر_اولیه"] = [r == "تأیید فیلتر اولیه ✅" for r in reasons]
    out["توضیح_فیلتر"] = reasons

    # =========================================================================
    # لایه ۲ تا ۵: امتیازدهی صدکی درون نمادهای تأییدشده
    # =========================================================================
    passed_mask = out["نتیجه_فیلتر_اولیه"]
    sub = out.loc[passed_mask].copy()

    # ۱) امتیاز ارزندگی و رشد (0-100)
    s_pe_abs = pct_rank(sub["Forward_PE_نهایی"], ascending=False)       # P/E کمتر = امتیاز بالاتر
    s_pe_rel = pct_rank(sub["نسبت_PE_به_صنعت"], ascending=False)       # ارزان‌تر از صنعت = امتیاز بالاتر
    s_sales_g = pct_rank(sub["رشد_فروش_درصد"], ascending=True)
    s_op_g = pct_rank(sub["رشد_سود_عملیاتی_درصد"], ascending=True)
    s_roe = pct_rank(sub["ROE_آینده_نگر_درصد"], ascending=True)

    sub["امتیاز_ارزندگی_و_رشد"] = (
        0.30 * s_pe_abs
        + 0.15 * s_pe_rel
        + 0.20 * s_sales_g
        + 0.15 * s_op_g
        + 0.20 * s_roe
    ).round(1)

    # ۲) امتیاز کیفیت سود و ترازنامه (0-100)
    s_ocf = pct_rank(sub["کیفیت_نقدی_سود_OCF"].clip(-0.5, 1.5), ascending=True)
    s_margin_d = pct_rank(sub["تغییر_حاشیه_سود_واحد"], ascending=True)
    s_curr_r = pct_rank(sub["نسبت_جاری"].clip(0, 4.0), ascending=True)
    s_icr = pct_rank(sub["پوشش_هزینه_مالی"].clip(0, 20.0), ascending=True)
    s_non_rec = pct_rank(sub["سهم_سود_غیرتکرارشونده_درصد"], ascending=False)

    sub["امتیاز_کیفیت_و_ترازنامه"] = (
        0.35 * s_ocf
        + 0.20 * s_margin_d
        + 0.20 * s_curr_r
        + 0.15 * s_icr
        + 0.10 * s_non_rec
    ).round(1)

    # ۳) امتیاز سود نقدی هوشمند (ضد تله DPS)
    s_dy = pct_rank(sub["بازده_سود_نقدی_آینده_درصد"], ascending=True)
    # پاداش برای تقسیم سود متعادل (۴۰ تا ۸۵٪) تا هم نقدی بدهد و هم پول برای رشد بگذارد
    balanced_payout_bonus = np.where(
        sub["درصد_تقسیم_سود"].between(40, 85),
        100.0,
        np.where(sub["درصد_تقسیم_سود"] > 85, 75.0, np.where(sub["درصد_تقسیم_سود"] >= 20, 50.0, 15.0)),
    )
    # جریمه اگر جریان نقد عملیاتی ضعیف باشد یا رشد فروش منفی باشد
    dps_sustainability = np.where(
        (sub["کیفیت_نقدی_سود_OCF"] >= 0.5) & (sub["رشد_فروش_درصد"] > 0),
        100.0,
        np.where(sub["کیفیت_نقدی_سود_OCF"] >= 0.2, 60.0, 20.0),
    )

    sub["امتیاز_سود_نقدی_هوشمند"] = (
        0.55 * s_dy
        + 0.20 * pd.Series(balanced_payout_bonus, index=sub.index)
        + 0.25 * pd.Series(dps_sustainability, index=sub.index)
    ).round(1)

    # ۴) امتیاز پتانسیل افزایش سرمایه باکیفیت (سود انباشته × کارایی سرمایه)
    s_ret_cap = pct_rank(sub["سود_انباشته_به_سرمایه_درصد"].clip(0, 500), ascending=True)
    # سود انباشته فقط زمانی ارزشمند است که ROE بالا باشد و شرکت در حال رشد باشد
    sub["امتیاز_افزایش_سرمایه"] = (
        0.50 * s_ret_cap
        + 0.30 * s_roe
        + 0.20 * s_sales_g
    ).round(1)

    # امتیاز نهایی ترکیبی
    sub["امتیاز_نهایی_ترکیبی"] = (
        WEIGHTS["growth_value"] * sub["امتیاز_ارزندگی_و_رشد"]
        + WEIGHTS["quality"] * sub["امتیاز_کیفیت_و_ترازنامه"]
        + WEIGHTS["smart_dps"] * sub["امتیاز_سود_نقدی_هوشمند"]
        + WEIGHTS["cap_increase"] * sub["امتیاز_افزایش_سرمایه"]
    ).round(1)

    # انتقال امتیازها به دیتافریم اصلی
    score_cols = [
        "امتیاز_ارزندگی_و_رشد",
        "امتیاز_کیفیت_و_ترازنامه",
        "امتیاز_سود_نقدی_هوشمند",
        "امتیاز_افزایش_سرمایه",
        "امتیاز_نهایی_ترکیبی",
    ]
    for sc in score_cols:
        out[sc] = np.nan
        out.loc[passed_mask, sc] = sub[sc]

    # برچسب‌گذاری سبد پیشنهادی برای هر نماد تأییدشده
    def assign_tag(row: pd.Series) -> str:
        if not row["نتیجه_فیلتر_اولیه"]:
            return "رد شده در فیلتر اولیه"
        tags = []
        if (
            row["امتیاز_نهایی_ترکیبی"] >= 65
            and pd.notna(row["کیفیت_نقدی_سود_OCF"])
            and row["کیفیت_نقدی_سود_OCF"] >= 0.4
            and pd.notna(row["رشد_فروش_درصد"])
            and row["رشد_فروش_درصد"] >= 20
        ):
            tags.append("هسته (Core)")
        if (
            pd.notna(row["بازده_سود_نقدی_آینده_درصد"])
            and row["بازده_سود_نقدی_آینده_درصد"] >= 15
            and pd.notna(row["کیفیت_نقدی_سود_OCF"])
            and row["کیفیت_نقدی_سود_OCF"] >= 0.5
            and pd.notna(row["رشد_فروش_درصد"])
            and row["رشد_فروش_درصد"] >= 15
        ):
            tags.append("سود نقدی هوشمند")
        if (
            pd.notna(row["سود_انباشته_به_سرمایه_درصد"])
            and row["سود_انباشته_به_سرمایه_درصد"] >= 80
            and pd.notna(row["ROE_آینده_نگر_درصد"])
            and row["ROE_آینده_نگر_درصد"] >= 25
            and pd.notna(row["رشد_فروش_درصد"])
            and row["رشد_فروش_درصد"] >= 15
        ):
            tags.append("پتانسیل افزایش سرمایه")
        return " + ".join(tags) if tags else "تأیید بنیادی (ذخیره)"

    out["برچسب_استراتژی"] = out.apply(assign_tag, axis=1)

    return out


# =============================================================================
# ساخت واچ‌لیست‌های تخصصی
# =============================================================================
def build_buckets(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    passed = df[df["نتیجه_فیلتر_اولیه"]].copy()

    # ۱) سبد هسته (Core): تعادل کامل رشد، ارزندگی، کیفیت نقدی و سود پایدار
    core = (
        passed[
            (passed["کیفیت_نقدی_سود_OCF"].fillna(0) >= 0.4)
            & (passed["رشد_فروش_درصد"].fillna(-999) >= 20.0)
        ]
        .sort_values("امتیاز_نهایی_ترکیبی", ascending=False)
        .head(TOP_N_PER_BUCKET)
        .copy()
    )

    # ۲) سبد سود نقدی هوشمند (Smart DPS): بازده نقدی بالا + پوشش نقدی + رشد فروش مثبت
    smart_dps = passed[
        (passed["بازده_سود_نقدی_آینده_درصد"].fillna(0) >= 15.0)
        & (passed["کیفیت_نقدی_سود_OCF"].fillna(0) >= 0.5)
        & (passed["رشد_فروش_درصد"].fillna(-999) >= 15.0)
    ].copy()
    smart_dps["امتیاز_تخصصی_DPS"] = (
        0.50 * smart_dps["امتیاز_سود_نقدی_هوشمند"]
        + 0.30 * smart_dps["امتیاز_کیفیت_و_ترازنامه"]
        + 0.20 * smart_dps["امتیاز_ارزندگی_و_رشد"]
    ).round(1)
    smart_dps = smart_dps.sort_values("امتیاز_تخصصی_DPS", ascending=False).head(TOP_N_PER_BUCKET)

    # ۳) سبد پتانسیل افزایش سرمایه باکیفیت (از سود انباشته + ROE بالا + رشد مثبت)
    cap_inc = passed[
        (passed["سود_انباشته_به_سرمایه_درصد"].fillna(0) >= 80.0)
        & (passed["ROE_آینده_نگر_درصد"].fillna(0) >= 25.0)
        & (passed["رشد_فروش_درصد"].fillna(-999) >= 15.0)
    ].copy()
    cap_inc["امتیاز_تخصصی_افزایش_سرمایه"] = (
        0.50 * cap_inc["امتیاز_افزایش_سرمایه"]
        + 0.30 * cap_inc["امتیاز_ارزندگی_و_رشد"]
        + 0.20 * cap_inc["امتیاز_کیفیت_و_ترازنامه"]
    ).round(1)
    cap_inc = cap_inc.sort_values("امتیاز_تخصصی_افزایش_سرمایه", ascending=False).head(TOP_N_PER_BUCKET)

    return {
        "core": core,
        "smart_dps": smart_dps,
        "cap_inc": cap_inc,
        "all": df.sort_values(
            ["نتیجه_فیلتر_اولیه", "امتیاز_نهایی_ترکیبی"],
            ascending=[False, False],
            na_position="last",
        ),
    }


# =============================================================================
# تولید گزارش اکسل حرفه‌ای (RTL و رنگ‌بندی‌شده)
# =============================================================================
def style_sheet(ws, df: pd.DataFrame, header_fill_hex: str = "1F4E78") -> None:
    ws.views.sheetView[0].rightToLeft = True
    header_font = Font(name="Tahoma", size=10, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color=header_fill_hex, end_color=header_fill_hex, fill_type="solid")
    cell_font = Font(name="Tahoma", size=9)
    zebra_fill = PatternFill(start_color="F5F7FA", end_color="F5F7FA", fill_type="solid")
    thin = Side(border_style="thin", color="D9E1F2")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # نوشتن هدر
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=str(col_name))
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 30

    # نوشتن ردیف‌ها
    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        for col_idx, col_name in enumerate(df.columns, start=1):
            val = row[col_name]
            if pd.isna(val):
                val = None
            elif isinstance(val, (np.floating, float)):
                val = round(float(val), 2)
            elif isinstance(val, (np.integer, int)):
                val = int(val)
            elif isinstance(val, (np.bool_, bool)):
                val = "بله" if val else "خیر"

            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = cell_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if row_idx % 2 == 1:
                cell.fill = zebra_fill

            # فرمت عددی خوانا
            if isinstance(val, (int, float)):
                if any(k in str(col_name) for k in ["قیمت", "EPS", "DPS", "ارزش_معاملات"]):
                    cell.number_format = "#,##0"
                else:
                    cell.number_format = "#,##0.0"

    # تنظیم خودکار عرض ستون‌ها
    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = max(
            [len(str(col_name))]
            + [len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(2, min(len(df) + 2, 100))]
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 34)

    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions


def export_excel(buckets: dict[str, pd.DataFrame], latest_date: str) -> None:
    wb = Workbook()

    # 1) شیت خلاصه مدیریتی
    ws_sum = wb.active
    ws_sum.title = "خلاصه_مدیریتی"
    ws_sum.views.sheetView[0].rightToLeft = True

    all_df = buckets["all"]
    passed_count = int(all_df["نتیجه_فیلتر_اولیه"].sum())

    golden_passed = int(
        (all_df["نتیجه_فیلتر_اولیه"] & (pd.to_numeric(all_df.get("امتیاز_تاییدیه_۴گانه", pd.Series(dtype=float)), errors="coerce") == 4)).sum()
    ) if "امتیاز_تاییدیه_۴گانه" in all_df.columns else 0
    trap_passed = int(
        (all_df["نتیجه_فیلتر_اولیه"] & all_df.get("هشدار_تله_گاوی", pd.Series(dtype=str)).astype(str).str.contains("🚨", na=False)).sum()
    ) if "هشدار_تله_گاوی" in all_df.columns else 0

    summary_rows = [
        ("تاریخ آخرین پیش‌بینی EPS", latest_date),
        ("کل نمادهای بررسی‌شده", len(all_df)),
        ("تعداد نمادهای تأییدشده در فیلتر لایه ۱", passed_count),
        ("تعداد نمادهای سبد هسته (Core)", len(buckets["core"])),
        ("تعداد نمادهای سود نقدی هوشمند (Smart DPS)", len(buckets["smart_dps"])),
        ("تعداد نمادهای پتانسیل افزایش سرمایه باکیفیت", len(buckets["cap_inc"])),
        ("تأییدیه طلایی تابلوخوانی (۴ از ۴) در فیلتر لایه ۱", golden_passed),
        ("هشدار تله گاوی / کد به کد در فیلتر لایه ۱", trap_passed),
        ("", ""),
        ("وزن‌دهی امتیاز ترکیبی", "۴۰٪ ارزندگی و رشد | ۲۵٪ کیفیت سود و ترازنامه | ۲۰٪ سود نقدی هوشمند | ۱۵٪ پتانسیل افزایش سرمایه"),
        ("لایه مستقل تابلوخوانی", "قدرت خریدار حقیقی + خالص ورود پول + نسبت حجم ماهانه + امتیاز تأییدیه ۴گانه (بدون تغییر در فرمول‌های بنیادی)"),
        ("پیشنهاد تخصیص سبد", "۶۰ تا ۷۰٪ سبد هسته (Core) | ۲۰ تا ۳۰٪ فرصت‌های افزایش سرمایه و سود نقدی | ۱۰ تا ۲۰٪ درآمد ثابت/نقد"),
        ("شرط ضد تله DPS", "بازده نقدی آینده ≥ ۱۵٪ + پوشش جریان نقد عملیاتی ≥ ۰.۵ + رشد فروش ≥ ۱۵٪"),
        ("شرط افزایش سرمایه باکیفیت", "سود انباشته به سرمایه ≥ ۸۰٪ + ROE آینده‌نگر ≥ ۲۵٪ + رشد فروش ≥ ۱۵٪ + عدم شمول ماده ۱۴۱"),
    ]

    title_font = Font(name="Tahoma", size=12, bold=True, color="1F4E78")
    bold_font = Font(name="Tahoma", size=10, bold=True)
    normal_font = Font(name="Tahoma", size=10)

    ws_sum["A1"] = "گزارش استراتژی ترکیبی غربالگری سهام (مبتنی بر داده‌های کدال)"
    ws_sum["A1"].font = title_font
    ws_sum.merge_cells("A1:B1")

    for i, (k, v) in enumerate(summary_rows, start=3):
        c1 = ws_sum.cell(row=i, column=1, value=k)
        c2 = ws_sum.cell(row=i, column=2, value=v)
        c1.font = bold_font
        c2.font = normal_font
        c1.alignment = Alignment(horizontal="right", vertical="center")
        c2.alignment = Alignment(horizontal="right", vertical="center")

    ws_sum.column_dimensions["A"].width = 42
    ws_sum.column_dimensions["B"].width = 88

    # ستون‌های نمایشی هر شیت (ستون‌های تابلوخوانی در انتها و بدون تغییر در فرمول‌های بنیادی اضافه می‌شوند)
    tape_tail_cols = [
        "قدرت_خریدار_حقیقی", "خالص_ورود_پول_میلیارد", "نسبت_حجم_به_ماهانه",
        "امتیاز_تاییدیه_۴گانه", "وضعیت_تابلوخوانی", "هشدار_تله_گاوی",
    ]
    core_cols = [
        "نماد", "صنعت_نهایی", "قیمت_مبنا", "EPS_Forward", "Forward_PE_نهایی",
        "نسبت_PE_به_صنعت", "رشد_فروش_درصد", "رشد_سود_عملیاتی_درصد", "ROE_آینده_نگر_درصد",
        "کیفیت_نقدی_سود_OCF", "نسبت_جاری", "بازده_سود_نقدی_آینده_درصد", "درصد_تقسیم_سود",
        "سود_انباشته_به_سرمایه_درصد", "امتیاز_نهایی_ترکیبی", "برچسب_استراتژی", "اطمینان_برآورد",
    ] + tape_tail_cols
    dps_cols = [
        "نماد", "صنعت_نهایی", "قیمت_مبنا", "EPS_Forward", "DPS_برآوردی",
        "بازده_سود_نقدی_آینده_درصد", "درصد_تقسیم_سود", "Forward_PE_نهایی",
        "کیفیت_نقدی_سود_OCF", "رشد_فروش_درصد", "رشد_سود_عملیاتی_درصد",
        "امتیاز_سود_نقدی_هوشمند", "امتیاز_تخصصی_DPS", "امتیاز_نهایی_ترکیبی", "اطمینان_برآورد",
    ] + tape_tail_cols
    cap_cols = [
        "نماد", "صنعت_نهایی", "قیمت_مبنا", "Forward_PE_نهایی",
        "سود_انباشته_به_سرمایه_درصد", "ROE_آینده_نگر_درصد", "رشد_فروش_درصد",
        "رشد_سود_عملیاتی_درصد", "کیفیت_نقدی_سود_OCF", "نسبت_جاری",
        "امتیاز_افزایش_سرمایه", "امتیاز_تخصصی_افزایش_سرمایه", "امتیاز_نهایی_ترکیبی", "اطمینان_برآورد",
    ] + tape_tail_cols
    all_cols = [
        "نماد", "نام", "صنعت_نهایی", "قیمت_مبنا", "ارزش_بازار_میلیارد_تومان",
        "EPS_Forward", "Forward_PE_نهایی", "نسبت_PE_به_صنعت",
        "رشد_فروش_درصد", "رشد_سود_عملیاتی_درصد", "حاشیه_سود_عملیاتی_درصد",
        "ROE_آینده_نگر_درصد", "کیفیت_نقدی_سود_OCF", "سهم_سود_غیرتکرارشونده_درصد",
        "نسبت_جاری", "پوشش_هزینه_مالی", "درصد_تقسیم_سود", "بازده_سود_نقدی_آینده_درصد",
        "سود_انباشته_به_سرمایه_درصد", "وضعیت_ماده_۱۴۱",
        "امتیاز_ارزندگی_و_رشد", "امتیاز_کیفیت_و_ترازنامه", "امتیاز_سود_نقدی_هوشمند",
        "امتیاز_افزایش_سرمایه", "امتیاز_نهایی_ترکیبی",
        "نتیجه_فیلتر_اولیه", "برچسب_استراتژی", "توضیح_فیلتر",
    ] + tape_tail_cols

    sheet_specs = [
        ("سبد_هسته_Core", buckets["core"], core_cols, "1F4E78"),
        ("سود_نقدی_هوشمند_DPS", buckets["smart_dps"], dps_cols, "2E75B6"),
        ("پتانسیل_افزایش_سرمایه", buckets["cap_inc"], cap_cols, "548235"),
        ("کل_نمادها_امتیازدهی", buckets["all"], all_cols, "595959"),
    ]

    for title, sdf, cols, color in sheet_specs:
        ws = wb.create_sheet(title=title)
        existing_cols = [c for c in cols if c in sdf.columns]
        style_sheet(ws, sdf[existing_cols], header_fill_hex=color)

    wb.save(OUTPUT_XLSX)


# =============================================================================
# اجرای اصلی
# =============================================================================
def main() -> None:
    print("در حال بارگذاری داده‌های کدال و پیش‌بینی EPS...")
    merged, latest_date = load_and_merge_data()
    scored = compute_metrics_and_scores(merged)
    buckets = build_buckets(scored)
    export_excel(buckets, latest_date)

    passed_n = int(scored["نتیجه_فیلتر_اولیه"].sum())
    print(f"\nتاریخ مبنا: {latest_date}")
    print(f"کل نمادها: {len(scored)} | تأییدشده در فیلتر اولیه: {passed_n}")
    print(f"فایل گزارش ذخیره شد: {OUTPUT_XLSX}")

    def show_top(name: str, df_b: pd.DataFrame, cols: list[str], n: int = 10) -> None:
        print(f"\n=== {name} (برترین {min(n, len(df_b))} نماد از {len(df_b)}) ===")
        if df_b.empty:
            print("  موردی یافت نشد.")
            return
        view_cols = [c for c in cols if c in df_b.columns]
        print(df_b[view_cols].head(n).to_string(index=False))

    show_top(
        "سبد هسته (Core)",
        buckets["core"],
        ["نماد", "صنعت_نهایی", "Forward_PE_نهایی", "رشد_فروش_درصد", "ROE_آینده_نگر_درصد", "کیفیت_نقدی_سود_OCF", "بازده_سود_نقدی_آینده_درصد", "امتیاز_نهایی_ترکیبی"],
    )
    show_top(
        "سود نقدی هوشمند (Smart DPS)",
        buckets["smart_dps"],
        ["نماد", "صنعت_نهایی", "Forward_PE_نهایی", "بازده_سود_نقدی_آینده_درصد", "درصد_تقسیم_سود", "کیفیت_نقدی_سود_OCF", "رشد_فروش_درصد", "امتیاز_تخصصی_DPS"],
    )
    show_top(
        "پتانسیل افزایش سرمایه باکیفیت",
        buckets["cap_inc"],
        ["نماد", "صنعت_نهایی", "Forward_PE_نهایی", "سود_انباشته_به_سرمایه_درصد", "ROE_آینده_نگر_درصد", "رشد_فروش_درصد", "امتیاز_تخصصی_افزایش_سرمایه"],
    )


if __name__ == "__main__":
    main()
