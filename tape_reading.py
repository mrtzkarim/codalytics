# -*- coding: utf-8 -*-
"""
ماژول تحلیلی تابلوخوانی و جریان پول (Tape Reading & Money Flow)
مبتنی بر چارچوب سند tape-reading-and-money-flow.md:
  1. سرانه خرید و فروش حقیقی (میلیون تومان)
  2. نسبت قدرت خریدار حقیقی و تفسیر سطوح آن
  3. خالص ورود/خروج پول حقیقی (میلیارد تومان) و تفکیک رفتار حقیقی/حقوقی
  4. نسبت حجم معاملات به میانگین ماهانه (۲۰ روز معاملاتی)
  5. موقعیت قیمتی سهم در بازه ۱۲۰ روزه (تشخیص کف حمایتی در برابر سقف هیجانی)
  6. موتور تأییدیه چهارگانه (۰ تا ۴ پایه) و هشدار تله گاوی / کد به کد مشکوک

خروجی استاندارد در فایل Tape_Reading_Latest.csv ذخیره می‌شود تا هم توسط
daily_update.py (برای Top30_Forward_Latest.xlsx) و هم توسط
strategy_screener.py (برای Strategy_Portfolio_Report.xlsx) بدون تکرار درخواست API استفاده شود.
"""
from __future__ import annotations

import argparse
import concurrent.futures
import datetime
import json
import os
import re
import time
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import requests

BASE_DIR = Path(__file__).resolve().parent
TAPE_CSV_PATH = BASE_DIR / "Tape_Reading_Latest.csv"
TAPE_HISTORY_CACHE_DIR = BASE_DIR / "tape_history_cache"
PE_HISTORY_CACHE_DIR = BASE_DIR / "pe_history_cache"

TSE_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Encoding": "gzip, deflate",
    "Referer": "https://www.tsetmc.com/",
    "Origin": "https://www.tsetmc.com",
}

TAPE_COLUMNS = [
    "نماد",
    "کد_تابلو",
    "قیمت_پایانی_تابلو",
    "درصد_پایانی_امروز_%",
    "آخرین_معامله_تابلو",
    "ارزش_معاملات_میلیارد",
    "حجم_معاملات",
    "میانگین_حجم_ماهانه",
    "نسبت_حجم_به_ماهانه",
    "تعداد_خریدار_حقیقی",
    "تعداد_فروشنده_حقیقی",
    "سرانه_خرید_میلیون",
    "سرانه_فروش_میلیون",
    "قدرت_خریدار_حقیقی",
    "تفسیر_قدرت_خریدار",
    "خالص_ورود_پول_میلیارد",
    "نسبت_ورود_پول_%",
    "سهم_خرید_حقیقی_%",
    "سهم_فروش_حقوقی_%",
    "جایگاه_قیمتی_%",
    "بازدهی_۶۰_روزه_%",
    "موقعیت_قیمتی",
    "پایه_۱_موقعیت",
    "پایه_۲_حجم",
    "پایه_۳_ورود_پول",
    "پایه_۴_قدرت_خریدار",
    "امتیاز_تاییدیه_۴گانه",
    "وضعیت_تابلوخوانی",
    "هشدار_تله_گاوی",
    "تاریخ_داده_تابلو",
]


def norm_fa(text: Any) -> str:
    if text is None or (isinstance(text, float) and np.isnan(text)):
        return ""
    s = str(text).strip()
    s = s.replace("ي", "ی").replace("ك", "ک").replace("\u200c", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def to_num(val: Any) -> float:
    if val is None:
        return np.nan
    if isinstance(val, (int, float, np.number)):
        return float(val) if not np.isnan(val) else np.nan
    s = str(val).strip().replace(",", "").replace("،", "")
    if not s or s in {"-", "—", "nan", "None"}:
        return np.nan
    try:
        return float(s)
    except Exception:
        return np.nan


def _pick_num(item: dict[str, Any], *keys: str) -> float:
    """استخراج ایمن عدد با پشتیبانی از نام‌گذاری‌های متفاوت TSETMC (مثل buy_I_Count و buy_CountI)."""
    for k in keys:
        if k in item and item[k] is not None:
            v = to_num(item[k])
            if pd.notna(v):
                return v
    return np.nan


def _get_json_with_retry(session: requests.Session, url: str, timeout=(8, 18), retries: int = 2) -> dict[str, Any] | None:
    for attempt in range(retries):
        try:
            r = session.get(url, timeout=timeout)
            if r.status_code == 200:
                return r.json()
        except Exception:
            pass
        if attempt + 1 < retries:
            time.sleep(0.35 * (attempt + 1))
    return None


def _make_session(trust_env: bool = False) -> requests.Session:
    s = requests.Session()
    s.trust_env = trust_env
    s.headers.update(TSE_HEADERS)
    return s


def _fetch_market_watch_and_client_type() -> tuple[pd.DataFrame, requests.Session | None]:
    """
    دریافت هم‌زمان دیده‌بان بازار (GetMarketWatch) و اطلاعات حقیقی/حقوقی کل بازار
    (GetClientTypeAll) از TSETMC با پشتیبانی از سرور پشتیبان old.tsetmc.com.
    """
    mw_rows: list[dict[str, Any]] = []
    ct_map: dict[str, dict[str, float]] = {}
    working_session: requests.Session | None = None

    for trust_env in (False, True):
        s = _make_session(trust_env=trust_env)
        # 1) MarketWatch از cdn.tsetmc.com
        if not mw_rows:
            try:
                r1 = s.get(
                    "https://cdn.tsetmc.com/api/ClosingPrice/GetMarketWatch"
                    "?market=0&paperTypes%5B0%5D=1&paperTypes%5B1%5D=2&paperTypes%5B2%5D=8"
                    "&showTraded=false&withBestLimits=false",
                    timeout=(10, 25),
                )
                if r1.status_code == 200:
                    for it in r1.json().get("closingPriceDaily", []):
                        sym = norm_fa(it.get("lVal18AFC"))
                        if not sym or re.search(r"\d$|ح$", sym):
                            continue
                        ins_code = str(it.get("insCode") or "").strip()
                        if not ins_code:
                            continue
                        pc_val = to_num(it.get("pClosing"))
                        py_val = to_num(it.get("priceYesterday"))
                        close_pct = (
                            round((pc_val - py_val) / py_val * 100.0, 2)
                            if (not np.isnan(pc_val) and not np.isnan(py_val) and py_val > 0)
                            else np.nan
                        )
                        mw_rows.append({
                            "نماد": sym,
                            "کد_تابلو": ins_code,
                            "قیمت_پایانی_تابلو": pc_val,
                            "درصد_پایانی_امروز_%": close_pct,
                            "آخرین_معامله_تابلو": to_num(it.get("pDrCotVal")),
                            "حجم_معاملات": to_num(it.get("qTotTran5J")),
                            "ارزش_معاملات_ریال": to_num(it.get("qTotCap")),
                        })
                    if len(mw_rows) > 200:
                        working_session = s
            except Exception:
                pass

        # Fallback برای MarketWatch از old.tsetmc.com
        if not mw_rows:
            try:
                r_old = s.get(
                    "http://old.tsetmc.com/tsev2/data/MarketWatchPlus.aspx?h=0&r=0",
                    timeout=(10, 25),
                )
                if r_old.status_code == 200 and "@" in r_old.text:
                    parts = r_old.text.split("@")
                    if len(parts) >= 3 and ";" in parts[2]:
                        for ln in parts[2].split(";"):
                            c = ln.split(",")
                            if len(c) < 18:
                                continue
                            sym = norm_fa(c[2])
                            if not sym or re.search(r"\d$|ح$", sym):
                                continue
                            ins_code = str(c[0]).strip()
                            if not ins_code:
                                continue
                            pc_val = to_num(c[6])
                            py_val = to_num(c[13]) if len(c) > 13 else np.nan
                            close_pct = (
                                round((pc_val - py_val) / py_val * 100.0, 2)
                                if (not np.isnan(pc_val) and not np.isnan(py_val) and py_val > 0)
                                else np.nan
                            )
                            mw_rows.append({
                                "نماد": sym,
                                "کد_تابلو": ins_code,
                                "قیمت_پایانی_تابلو": pc_val,
                                "درصد_پایانی_امروز_%": close_pct,
                                "آخرین_معامله_تابلو": to_num(c[7]),
                                "حجم_معاملات": to_num(c[9]),
                                "ارزش_معاملات_ریال": to_num(c[10]),
                            })
                        if len(mw_rows) > 200:
                            working_session = s
            except Exception:
                pass

        # 2) ClientTypeAll از cdn.tsetmc.com
        if mw_rows and not ct_map:
            try:
                r2 = s.get(
                    "https://cdn.tsetmc.com/api/ClientType/GetClientTypeAll",
                    timeout=(10, 25),
                )
                if r2.status_code == 200:
                    payload = r2.json()
                    ct_list = payload.get("clientTypeAllDto") or payload.get("clientTypeAll") or []
                    for it in ct_list:
                        ins_code = str(it.get("insCode") or "").strip()
                        if not ins_code:
                            continue
                        ct_map[ins_code] = {
                            "buy_CountI": to_num(it.get("buy_CountI")),
                            "buy_CountN": to_num(it.get("buy_CountN")),
                            "sell_CountI": to_num(it.get("sell_CountI")),
                            "sell_CountN": to_num(it.get("sell_CountN")),
                            "buy_I_Volume": to_num(it.get("buy_I_Volume")),
                            "buy_N_Volume": to_num(it.get("buy_N_Volume")),
                            "sell_I_Volume": to_num(it.get("sell_I_Volume")),
                            "sell_N_Volume": to_num(it.get("sell_N_Volume")),
                        }
            except Exception:
                pass

        # Fallback برای ClientTypeAll از old.tsetmc.com
        if mw_rows and not ct_map:
            try:
                r2_old = s.get(
                    "http://old.tsetmc.com/tsev2/data/ClientTypeAll.aspx",
                    timeout=(10, 25),
                )
                if r2_old.status_code == 200 and ";" in r2_old.text:
                    for ln in r2_old.text.split(";"):
                        c = ln.split(",")
                        if len(c) < 9:
                            continue
                        ins_code = str(c[0]).strip()
                        ct_map[ins_code] = {
                            "buy_CountI": to_num(c[1]),
                            "buy_CountN": to_num(c[2]),
                            "buy_I_Volume": to_num(c[3]),
                            "buy_N_Volume": to_num(c[4]),
                            "sell_CountI": to_num(c[5]),
                            "sell_CountN": to_num(c[6]),
                            "sell_I_Volume": to_num(c[7]),
                            "sell_N_Volume": to_num(c[8]),
                        }
            except Exception:
                pass

        if mw_rows and ct_map:
            break

    if not mw_rows:
        return pd.DataFrame(), None

    df_mw = pd.DataFrame(mw_rows).drop_duplicates(subset=["نماد"], keep="first")
    for col in [
        "buy_CountI", "buy_CountN", "sell_CountI", "sell_CountN",
        "buy_I_Volume", "buy_N_Volume", "sell_I_Volume", "sell_N_Volume",
    ]:
        df_mw[col] = df_mw["کد_تابلو"].map(lambda k: ct_map.get(k, {}).get(col, np.nan))
    return df_mw, working_session


def _load_pe_cache_price_context(symbol: str) -> dict[str, float]:
    """
    پشتیبان محلی: در صورت نبود کش سابقه روزانه، از فایل‌های pe_history_cache
    (در صورت موجود بودن) موقعیت قیمتی اخیر را استخراج می‌کند.
    """
    p = PE_HISTORY_CACHE_DIR / f"{symbol}.json"
    if not p.exists():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        series = data.get("series", [])
        prices = [to_num(x.get("price")) for x in series if to_num(x.get("price")) > 0]
        if len(prices) < 3:
            return {}
        recent = prices[-6:] if len(prices) >= 6 else prices
        p_cur = recent[-1]
        p_min, p_max = min(recent), max(recent)
        pos_pct = ((p_cur - p_min) / (p_max - p_min) * 100.0) if p_max > p_min else 50.0
        ret_3m = ((p_cur - recent[-3]) / recent[-3] * 100.0) if len(recent) >= 3 and recent[-3] > 0 else np.nan
        return {
            "جایگاه_قیمتی_%": round(pos_pct, 1),
            "بازدهی_۶۰_روزه_%": round(ret_3m, 1) if pd.notna(ret_3m) else np.nan,
        }
    except Exception:
        return {}


def _fetch_one_symbol_history(
    session: requests.Session,
    symbol: str,
    ins_code: str,
    today_str: str,
    need_client_type: bool = False,
    max_cache_age_days: int = 1,
) -> dict[str, Any]:
    """
    دریافت سابقه ۱۲۰ روز معاملاتی اخیر یک نماد برای محاسبه:
      - میانگین حجم ماهانه (۲۰ روز معاملاتی فعال)
      - جایگاه قیمتی در بازه ۱۲۰ روزه (۰٪ کف تا ۱۰۰٪ سقف)
      - بازدهی ۶۰ روزه (تشخیص اصلاح قبلی در برابر رشد شارپی)
      - اطلاعات آخرین روز معاملاتی فعال (حجم، ارزش، و در صورت نیاز حقیقی/حقوقی)
        برای مواقعی که بازار بسته است یا نماد در روز جاری معامله نشده است.
    با کش محلی در tape_history_cache/.
    """
    TAPE_HISTORY_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file = TAPE_HISTORY_CACHE_DIR / f"{ins_code}.json"

    cached: dict[str, Any] = {}
    if cache_file.exists():
        try:
            cached = json.loads(cache_file.read_text(encoding="utf-8"))
        except Exception:
            cached = {}

    c_date = cached.get("cached_date", "")
    cache_fresh = False
    if c_date:
        try:
            age = (
                datetime.date.fromisoformat(today_str)
                - datetime.date.fromisoformat(c_date)
            ).days
            cache_fresh = age <= max_cache_age_days
        except Exception:
            cache_fresh = False

    has_price_hist = cache_fresh and cached.get("schema_version", 1) >= 2 and (cached.get("last_vol") is not None)
    has_ct = (not need_client_type) or (cached.get("last_buy_CountI") is not None)
    if has_price_hist and has_ct:
        return cached

    if session is None or not ins_code:
        return cached

    res: dict[str, Any] = dict(cached) if has_price_hist else {}

    try:
        if not has_price_hist:
            data_daily = _get_json_with_retry(
                session,
                f"https://cdn.tsetmc.com/api/ClosingPrice/GetClosingPriceDailyList/{ins_code}/120",
                timeout=(8, 18),
                retries=2,
            )
            daily = (data_daily or {}).get("closingPriceDaily", [])
            if not daily:
                return res

            # مرتب‌سازی صعودی بر اساس تاریخ (dEven)
            rows = []
            for d in daily:
                de = int(d.get("dEven") or 0)
                pc = to_num(d.get("pClosing"))
                vol = to_num(d.get("qTotTran5J"))
                val = to_num(d.get("qTotCap"))
                if de > 0 and pd.notna(pc) and pc > 0:
                    rows.append((
                        de,
                        pc,
                        vol if pd.notna(vol) else 0.0,
                        val if pd.notna(val) else 0.0,
                    ))
            rows.sort(key=lambda x: x[0])
            if len(rows) < 5:
                return res

            # فقط اگر افت قیمتی ناگهانی > ۲۵٪ در یک روز دیده شد، افزایش سرمایه را استعلام کن (جلوگیری از محدودیت نرخ سرور)
            has_split_jump = any(
                rows[i][1] > 0 and rows[i - 1][1] > 0 and (rows[i][1] / rows[i - 1][1]) < 0.75
                for i in range(1, len(rows))
            )
            if has_split_jump:
                sc_data = _get_json_with_retry(
                    session,
                    f"https://cdn.tsetmc.com/api/Instrument/GetInstrumentShareChange/{ins_code}",
                    timeout=(6, 12),
                    retries=1,
                )
                sc_list = (sc_data or {}).get("instrumentShareChange", [])
                if sc_list:
                    adj_rows = []
                    for de, pc, vol, val in rows:
                        factor = 1.0
                        for sc in sc_list:
                            sc_d = int(sc.get("dEven") or 0)
                            os_ = float(sc.get("numberOfShareOld") or 0)
                            ns_ = float(sc.get("numberOfShareNew") or 0)
                            if sc_d and de < sc_d and os_ > 0 and ns_ > os_:
                                factor *= (os_ / ns_)
                        adj_rows.append((de, pc * factor, vol, val))
                    rows = adj_rows

            active_rows = [x for x in rows if x[2] > 0]
            vols = [x[2] for x in active_rows]
            # میانگین حجم ۲۰ روز معاملاتی فعال (قبل از آخرین روز معاملاتی تا نسبت روز آخر دقیق باشد)
            vol_window = vols[-21:-1] if len(vols) >= 21 else vols[-20:]
            avg_vol_20 = float(np.mean(vol_window)) if vol_window else np.nan

            last_active = active_rows[-1] if active_rows else rows[-1]
            last_de, last_pc, last_vol, last_val = last_active

            prices = [x[1] for x in rows]
            p_cur = prices[-1]
            p_min = float(np.min(prices))
            p_max = float(np.max(prices))
            pos_pct = ((p_cur - p_min) / (p_max - p_min) * 100.0) if p_max > p_min else 50.0

            idx_60 = max(0, len(prices) - 61)
            p_60 = prices[idx_60]
            ret_60 = ((p_cur - p_60) / p_60 * 100.0) if p_60 > 0 else np.nan

            res.update({
                "schema_version": 2,
                "symbol": symbol,
                "ins_code": ins_code,
                "cached_date": today_str,
                "میانگین_حجم_ماهانه": round(avg_vol_20, 0) if pd.notna(avg_vol_20) else None,
                "جایگاه_قیمتی_%": round(pos_pct, 1),
                "بازدهی_۶۰_روزه_%": round(ret_60, 1) if pd.notna(ret_60) else None,
                "last_dEven": int(last_de),
                "last_vol": float(last_vol),
                "last_val_rials": float(last_val),
                "last_pClosing": float(last_pc),
            })

        # دریافت آخرین روز حقیقی/حقوقی در صورتی که دیده‌بان روزانه خالی/بسته باشد
        # نکته کلیدی API: در GetClientTypeHistory نام فیلدها buy_I_Count / sell_I_Count است (برخلاف GetClientTypeAll که buy_CountI است)
        if need_client_type and res.get("last_buy_CountI") is None:
            ct_data = _get_json_with_retry(
                session,
                f"https://cdn.tsetmc.com/api/ClientType/GetClientTypeHistory/{ins_code}",
                timeout=(8, 18),
                retries=2,
            )
            ct_hist = (ct_data or {}).get("clientType", [])
            ct_hist = sorted(ct_hist, key=lambda x: int(x.get("recDate") or 0), reverse=True)
            for item in ct_hist:
                bi_c = _pick_num(item, "buy_I_Count", "buy_CountI")
                si_c = _pick_num(item, "sell_I_Count", "sell_CountI")
                bi_v = _pick_num(item, "buy_I_Volume", "buy_IVolume")
                si_v = _pick_num(item, "sell_I_Volume", "sell_IVolume")
                if (
                    (pd.notna(bi_c) and bi_c > 0)
                    or (pd.notna(si_c) and si_c > 0)
                    or (pd.notna(bi_v) and bi_v > 0)
                ):
                    res["last_ct_date"] = int(item.get("recDate") or 0)
                    res["last_buy_CountI"] = float(bi_c) if pd.notna(bi_c) else 0.0
                    res["last_sell_CountI"] = float(si_c) if pd.notna(si_c) else 0.0
                    res["last_buy_I_Volume"] = float(bi_v) if pd.notna(bi_v) else 0.0
                    res["last_sell_I_Volume"] = float(si_v) if pd.notna(si_v) else 0.0
                    sn_v = _pick_num(item, "sell_N_Volume", "sell_NVolume")
                    bi_val = _pick_num(item, "buy_I_Value", "buy_IValue")
                    si_val = _pick_num(item, "sell_I_Value", "sell_IValue")
                    res["last_sell_N_Volume"] = float(sn_v) if pd.notna(sn_v) else 0.0
                    res["last_buy_I_Value"] = float(bi_val) if pd.notna(bi_val) else np.nan
                    res["last_sell_I_Value"] = float(si_val) if pd.notna(si_val) else np.nan
                    break

        if res:
            try:
                # تبدیل NaN به None برای JSON استاندارد
                clean_res = {k: (None if isinstance(v, float) and np.isnan(v) else v) for k, v in res.items()}
                cache_file.write_text(json.dumps(clean_res, ensure_ascii=False, indent=2), encoding="utf-8")
            except Exception:
                pass
        return res
    except Exception:
        return res


def interpret_buyer_power(power: float) -> str:
    """تفسیر سطوح قدرت خریدار حقیقی مطابق جدول بخش ۲ سند."""
    if pd.isna(power) or power <= 0:
        return "—"
    if power >= 2.0:
        return "🔥 تمرکز شدید پول هوشمند"
    if power >= 1.5:
        return "🟢 تمرکز پول هوشمند"
    if power >= 1.15:
        return "🟢 برتری خریدار"
    if power >= 0.85:
        return "⚪ آتش‌بس / تعادل"
    return "🔴 برتری فروشنده"


def interpret_price_position(pos_pct: float) -> str:
    """تفسیر موقعیت قیمتی سهم در بازه اخیر (بخش ۵ و ۷ سند)."""
    if pd.isna(pos_pct):
        return "نامشخص (نیاز به سابقه)"
    if pos_pct <= 35.0:
        return "🟢 کف / اصلاحی"
    if pos_pct <= 70.0:
        return "🟡 میانه روند / شکست"
    return "🔴 سقف / اشباع"


def evaluate_tape_signals(row: pd.Series) -> dict[str, Any]:
    """
    محاسبه چارچوب تأییدیه چهارگانه و هشدار تله گاوی (کد به کد مشکوک)
    مطابق فصل‌های ۵، ۶ و ۷ سند tape-reading-and-money-flow.md.
    """
    pos_pct = to_num(row.get("جایگاه_قیمتی_%"))
    ret_60 = to_num(row.get("بازدهی_۶۰_روزه_%"))
    vol_ratio = to_num(row.get("نسبت_حجم_به_ماهانه"))
    net_flow = to_num(row.get("خالص_ورود_پول_میلیارد"))
    power = to_num(row.get("قدرت_خریدار_حقیقی"))
    buy_cap = to_num(row.get("سرانه_خرید_میلیون"))
    val_bt = to_num(row.get("ارزش_معاملات_میلیارد"))
    sell_legal_pct = to_num(row.get("سهم_فروش_حقوقی_%"))

    # پایه ۱: موقعیت قیمتی مناسب (در کف حمایتی یا ناحیه شکست، نه سقف هیجانی)
    p1 = 1 if (pd.notna(pos_pct) and pos_pct <= 65.0 and (pd.isna(ret_60) or ret_60 < 55.0)) else 0

    # پایه ۲: افزایش منطقی حجم نسبت به میانگین ماهانه (>= 1.5 برابر)
    p2 = 1 if (pd.notna(vol_ratio) and vol_ratio >= 1.5) else 0

    # پایه ۳: خالص ورود پول حقیقی مثبت (حداقل ۰.۱ میلیارد تومان برای حذف نویز)
    p3 = 1 if (pd.notna(net_flow) and net_flow >= 0.1) else 0

    # پایه ۴: برتری مطلق سرانه خرید بر فروش (قدرت خریدار >= 1.5 و سرانه خرید >= 20 میلیون)
    p4 = 1 if (pd.notna(power) and power >= 1.5 and pd.notna(buy_cap) and buy_cap >= 20.0) else 0

    score_4 = p1 + p2 + p3 + p4

    # تشخیص تله گاوی / کد به کد مشکوک (فصل ۶ و ۷):
    # ورود پول ظاهری + قدرت خریدار بالا در سقف قیمتی (یا پس از رشد سنگین) همراه با حجم غیرعادی یا فروش سنگین حقوقی
    at_top = (pd.notna(pos_pct) and pos_pct >= 75.0) or (pd.notna(ret_60) and ret_60 >= 45.0)
    apparent_buying = pd.notna(net_flow) and net_flow > 0.2 and pd.notna(power) and power >= 1.3
    heavy_vol_or_legal_dump = (
        (pd.notna(vol_ratio) and vol_ratio >= 2.0)
        or (pd.notna(sell_legal_pct) and sell_legal_pct >= 40.0)
    )

    bull_trap = "—"
    if at_top and apparent_buying and heavy_vol_or_legal_dump:
        bull_trap = "🚨 احتمال تله گاوی / کد به کد"
    elif at_top and apparent_buying:
        bull_trap = "⚠️ ورود پول در سقف (احتیاط فومو)"

    # برچسب وضعیت نهایی تابلوخوانی
    if pd.isna(val_bt) or val_bt < 0.2:
        status = "⚪ کم‌حجم / بی‌تفاوت"
    elif bull_trap.startswith("🚨"):
        status = "🔴 هشدار تله گاوی (سقف)"
    elif score_4 == 4:
        status = "🌟 سیگنال طلایی (جمع‌آوری)"
    elif score_4 == 3 and p3 == 1 and p4 == 1:
        status = "🟢 تأیید قوی ورود پول"
    elif score_4 == 3:
        status = "🟢 تأیید نسبی (۳ از ۴)"
    elif pd.notna(net_flow) and net_flow <= -0.2 and pd.notna(power) and power < 0.85:
        status = "🔴 خروج پول حقیقی"
    elif score_4 == 2 and p3 == 1:
        status = "🟡 ورود پول نیازمند تأیید"
    else:
        status = "⚪ خنثی / بدون سیگنال"

    return {
        "پایه_۱_موقعیت": p1,
        "پایه_۲_حجم": p2,
        "پایه_۳_ورود_پول": p3,
        "پایه_۴_قدرت_خریدار": p4,
        "امتیاز_تاییدیه_۴گانه": score_4,
        "وضعیت_تابلوخوانی": status,
        "هشدار_تله_گاوی": bull_trap,
    }


def compute_tape_reading_df(
    df_raw: pd.DataFrame,
    history_map: dict[str, dict[str, Any]],
    date_label: str,
) -> pd.DataFrame:
    """محاسبه تمام ستون‌های تحلیلی تابلوخوانی روی دیتافریم خام."""
    if df_raw.empty:
        return pd.DataFrame(columns=TAPE_COLUMNS)

    df = df_raw.copy()

    # اتصال سابقه حجم ماهانه، موقعیت قیمتی و پشتیبان آخرین روز معاملاتی فعال (وقتی بازار بسته یا نماد متوقف است)
    avg_vols, pos_pcts, ret_60s = [], [], []
    eff_vols, eff_vals_rials = [], []
    eff_bi_cnt, eff_si_cnt = [], []
    eff_bi_vol, eff_si_vol, eff_sn_vol = [], [], []
    eff_bi_val, eff_si_val = [], []

    for _, r in df.iterrows():
        sym = r["نماد"]
        ins = str(r["کد_تابلو"])
        h = history_map.get(ins) or history_map.get(sym) or {}
        if not h:
            h = _load_pe_cache_price_context(sym)

        avg_vols.append(to_num(h.get("میانگین_حجم_ماهانه")))
        pos_pcts.append(to_num(h.get("جایگاه_قیمتی_%")))
        ret_60s.append(to_num(h.get("بازدهی_۶۰_روزه_%")))

        v_now = to_num(r.get("حجم_معاملات"))
        val_now = to_num(r.get("ارزش_معاملات_ریال"))
        if pd.isna(v_now) or v_now <= 0:
            v_now = to_num(h.get("last_vol"))
        if pd.isna(val_now) or val_now <= 0:
            val_now = to_num(h.get("last_val_rials"))
        eff_vols.append(v_now)
        eff_vals_rials.append(val_now)

        bi_c = to_num(r.get("buy_CountI"))
        si_c = to_num(r.get("sell_CountI"))
        bi_v = to_num(r.get("buy_I_Volume"))
        si_v = to_num(r.get("sell_I_Volume"))
        sn_v = to_num(r.get("sell_N_Volume"))
        bi_val = np.nan
        si_val = np.nan

        # اگر داده‌های حقیقی/حقوقی روز جاری خالی یا صفر است (روز تعطیل/بسته)، از آخرین روز معاملاتی فعال استفاده کن
        if (pd.isna(bi_c) or bi_c <= 0) and (pd.isna(si_c) or si_c <= 0):
            bi_c = to_num(h.get("last_buy_CountI"))
            si_c = to_num(h.get("last_sell_CountI"))
            bi_v = to_num(h.get("last_buy_I_Volume"))
            si_v = to_num(h.get("last_sell_I_Volume"))
            sn_v = to_num(h.get("last_sell_N_Volume"))
            bi_val = to_num(h.get("last_buy_I_Value"))
            si_val = to_num(h.get("last_sell_I_Value"))

        eff_bi_cnt.append(bi_c)
        eff_si_cnt.append(si_c)
        eff_bi_vol.append(bi_v)
        eff_si_vol.append(si_v)
        eff_sn_vol.append(sn_v)
        eff_bi_val.append(bi_val)
        eff_si_val.append(si_val)

    df["حجم_معاملات"] = eff_vols
    vol = pd.Series(eff_vols, index=df.index, dtype=float)
    val_rials = pd.Series(eff_vals_rials, index=df.index, dtype=float)
    p_close = df["قیمت_پایانی_تابلو"].astype(float)
    vwap = np.where((vol > 0) & (val_rials > 0), val_rials / vol, p_close)

    buy_i_vol = pd.Series(eff_bi_vol, index=df.index, dtype=float)
    sell_i_vol = pd.Series(eff_si_vol, index=df.index, dtype=float)
    sell_n_vol = pd.Series(eff_sn_vol, index=df.index, dtype=float)
    buy_i_cnt = pd.Series(eff_bi_cnt, index=df.index, dtype=float)
    sell_i_cnt = pd.Series(eff_si_cnt, index=df.index, dtype=float)

    bi_val_direct = pd.Series(eff_bi_val, index=df.index, dtype=float)
    si_val_direct = pd.Series(eff_si_val, index=df.index, dtype=float)
    buy_i_val_rials = np.where(bi_val_direct.notna() & (bi_val_direct > 0), bi_val_direct, buy_i_vol * vwap)
    sell_i_val_rials = np.where(si_val_direct.notna() & (si_val_direct > 0), si_val_direct, sell_i_vol * vwap)

    df["ارزش_معاملات_میلیارد"] = np.round(val_rials / 1e10, 2)
    df["تعداد_خریدار_حقیقی"] = buy_i_cnt
    df["تعداد_فروشنده_حقیقی"] = sell_i_cnt

    # سرانه به میلیون تومان (تقسیم بر 1e7 ریال)
    df["سرانه_خرید_میلیون"] = np.where(
        buy_i_cnt > 0, np.round((buy_i_val_rials / buy_i_cnt) / 1e7, 1), np.nan
    )
    df["سرانه_فروش_میلیون"] = np.where(
        sell_i_cnt > 0, np.round((sell_i_val_rials / sell_i_cnt) / 1e7, 1), np.nan
    )

    # قدرت خریدار حقیقی = سرانه خرید حقیقی / سرانه فروش حقیقی
    df["قدرت_خریدار_حقیقی"] = np.where(
        (df["سرانه_فروش_میلیون"] > 0) & (df["سرانه_خرید_میلیون"].notna()),
        np.round(df["سرانه_خرید_میلیون"] / df["سرانه_فروش_میلیون"], 2),
        np.nan,
    )
    df["تفسیر_قدرت_خریدار"] = df["قدرت_خریدار_حقیقی"].apply(interpret_buyer_power)

    # خالص ورود پول حقیقی به میلیارد تومان (تقسیم بر 1e10 ریال)
    df["خالص_ورود_پول_میلیارد"] = np.round((buy_i_val_rials - sell_i_val_rials) / 1e10, 2)
    df["نسبت_ورود_پول_%"] = np.where(
        val_rials > 0,
        np.round(((buy_i_val_rials - sell_i_val_rials) / val_rials) * 100.0, 1),
        np.nan,
    )

    # تفکیک سهم حقیقی/حقوقی
    df["سهم_خرید_حقیقی_%"] = np.where(vol > 0, np.round((buy_i_vol / vol) * 100.0, 1), np.nan)
    df["سهم_فروش_حقوقی_%"] = np.where(vol > 0, np.round((sell_n_vol / vol) * 100.0, 1), np.nan)

    df["میانگین_حجم_ماهانه"] = avg_vols
    df["نسبت_حجم_به_ماهانه"] = np.where(
        (df["میانگین_حجم_ماهانه"] > 0) & (vol.notna()),
        np.round(vol / df["میانگین_حجم_ماهانه"], 2),
        np.nan,
    )
    df["جایگاه_قیمتی_%"] = pos_pcts
    df["بازدهی_۶۰_روزه_%"] = ret_60s
    df["موقعیت_قیمتی"] = df["جایگاه_قیمتی_%"].apply(interpret_price_position)

    # ارزیابی تأییدیه چهارگانه و هشدار تله گاوی
    sig_df = pd.DataFrame([evaluate_tape_signals(r) for _, r in df.iterrows()], index=df.index)
    for col in sig_df.columns:
        df[col] = sig_df[col]

    df["تاریخ_داده_تابلو"] = date_label
    return df[TAPE_COLUMNS].copy()


def load_cached_tape_reading(csv_path: Path = TAPE_CSV_PATH) -> pd.DataFrame:
    """بارگذاری آخرین خروجی کش‌شده تابلوخوانی از فایل CSV."""
    if not csv_path.exists():
        return pd.DataFrame(columns=TAPE_COLUMNS)
    try:
        df = pd.read_csv(csv_path, encoding="utf-8-sig")
        if "نماد" in df.columns:
            df["نماد"] = df["نماد"].apply(norm_fa)
        for col in TAPE_COLUMNS:
            if col not in df.columns:
                df[col] = np.nan
        return df[TAPE_COLUMNS].drop_duplicates(subset=["نماد"], keep="first")
    except Exception:
        return pd.DataFrame(columns=TAPE_COLUMNS)


def fetch_and_save_tape_reading(
    target_symbols: list[str] | None = None,
    offline: bool = False,
    fetch_history: bool = True,
    max_workers: int = 6,
    csv_path: Path = TAPE_CSV_PATH,
) -> pd.DataFrame:
    """
    دریافت، محاسبه و ذخیره داده‌های تابلوخوانی کل بازار (یا نمادهای هدف).
    در حالت آفلاین یا قطعی TSETMC، آخرین نسخه کش‌شده را برمی‌گرداند.
    """
    if offline:
        cached = load_cached_tape_reading(csv_path)
        if not cached.empty:
            print(f"📊 تابلوخوانی از کش محلی بارگذاری شد ({len(cached)} نماد).")
        else:
            print("⚠️ فایل کش تابلوخوانی (Tape_Reading_Latest.csv) موجود نیست؛ ستون‌های تابلوخوانی خالی ثبت می‌شوند.")
        return cached

    df_raw, session = _fetch_market_watch_and_client_type()
    if df_raw.empty:
        print("⚠️ اتصال به TSETMC برای دریافت داده‌های تابلوخوانی برقرار نشد؛ استفاده از کش محلی...")
        return load_cached_tape_reading(csv_path)

    today_str = datetime.date.today().isoformat()
    history_map: dict[str, dict[str, Any]] = {}

    # محدودسازی دریافت تاریخچه به نمادهای هدف (در صورت ارسال) برای سرعت بسیار بالا
    if target_symbols:
        target_set = {norm_fa(s) for s in target_symbols if norm_fa(s)}
        hist_df = df_raw[df_raw["نماد"].isin(target_set)]
    else:
        hist_df = df_raw

    if fetch_history and session is not None and not hist_df.empty:
        # بررسی اینکه کدام نمادها در دیده‌بان امروز داده حقیقی/حقوقی ندارند (مثلاً در روز تعطیل/بسته)
        items_to_fetch = []
        for _, rr in hist_df.iterrows():
            bi_c = to_num(rr.get("buy_CountI"))
            si_c = to_num(rr.get("sell_CountI"))
            need_ct = (pd.isna(bi_c) or bi_c <= 0) and (pd.isna(si_c) or si_c <= 0)
            items_to_fetch.append((rr["نماد"], str(rr["کد_تابلو"]), need_ct))

        ct_missing = sum(1 for _, _, n in items_to_fetch if n)
        print(
            f"📊 دریافت/بررسی سابقه ۱۲۰ روزه برای {len(items_to_fetch)} نماد"
            + (f" (همراه با آخرین روز حقیقی/حقوقی برای {ct_missing} نماد به دلیل بسته بودن/عدم معامله)..." if ct_missing else "...")
        )
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as ex:
            futs = {
                ex.submit(_fetch_one_symbol_history, session, sym, ins, today_str, need_ct): ins
                for sym, ins, need_ct in items_to_fetch
            }
            for fut in concurrent.futures.as_completed(futs):
                ins = futs[fut]
                try:
                    res = fut.result()
                    if res:
                        history_map[ins] = res
                except Exception:
                    pass
    else:
        # خواندن کش‌های موجود از دیسک حتی بدون درخواست جدید
        if TAPE_HISTORY_CACHE_DIR.exists():
            for fp in TAPE_HISTORY_CACHE_DIR.glob("*.json"):
                try:
                    data = json.loads(fp.read_text(encoding="utf-8"))
                    ins = str(data.get("ins_code") or fp.stem)
                    history_map[ins] = data
                except Exception:
                    pass

    df_tape = compute_tape_reading_df(df_raw, history_map, date_label=today_str)
    try:
        df_tape.to_csv(csv_path, index=False, encoding="utf-8-sig")
        ct_ok = int(df_tape["قدرت_خریدار_حقیقی"].notna().sum())
        vol_ok = int(df_tape["نسبت_حجم_به_ماهانه"].notna().sum())
        golden_cnt = int((df_tape["امتیاز_تاییدیه_۴گانه"] == 4).sum())
        trap_cnt = int(df_tape["هشدار_تله_گاوی"].astype(str).str.startswith("🚨").sum())
        print(
            f"✅ داده‌های تابلوخوانی ذخیره شد ({len(df_tape)} نماد | "
            f"دارای سرانه/قدرت خریدار: {ct_ok} | دارای نسبت حجم: {vol_ok} | "
            f"سیگنال طلایی ۴/۴: {golden_cnt} | هشدار تله گاوی: {trap_cnt})."
        )
    except Exception as exc:
        print(f"⚠️ خطا در ذخیره {csv_path.name}: {exc}")

    return df_tape


def main():
    parser = argparse.ArgumentParser(description="دریافت و تحلیل داده‌های تابلوخوانی و جریان پول از TSETMC")
    parser.add_argument("--offline", action="store_true", help="فقط خواندن از کش محلی بدون اتصال به اینترنت")
    parser.add_argument("--no-history", action="store_true", help="صرف‌نظر از دریافت تاریخچه ۱۲۰ روزه")
    args = parser.parse_args()
    df = fetch_and_save_tape_reading(offline=args.offline, fetch_history=not args.no_history)
    if not df.empty:
        print(df[["نماد", "ارزش_معاملات_میلیارد", "سرانه_خرید_میلیون", "قدرت_خریدار_حقیقی", "خالص_ورود_پول_میلیارد", "امتیاز_تاییدیه_۴گانه", "وضعیت_تابلوخوانی"]].head(15).to_string(index=False))


if __name__ == "__main__":
    main()
