# -*- coding: utf-8 -*-
"""
قالب HTML/CSS/JS تعاملی برای کارت تحلیلی نماد (مشابه StockArk) و داشبورد مقایسه سریع نمادها.
"""

from __future__ import annotations

import json
from typing import Any


def render_dashboard_html(cards: list[dict[str, Any]]) -> str:
    data_json = json.dumps(cards, ensure_ascii=False)
    return f"""<!DOCTYPE html>
<html lang="fa" dir="rtl">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>سامانه هوشمند تحلیل و مقایسه سریع نمادها | Codalytics</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Vazirmatn:wght@300;400;500;600;700;800&display=swap" rel="stylesheet">
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
  <style>
    :root {{
      --bg: #f3f6fb;
      --surface: #ffffff;
      --border: #e4ecf5;
      --border-strong: #d3dfee;
      --text: #10243e;
      --muted: #64748b;
      --navy: #163a5f;
      --blue: #2563eb;
      --steel: #5a9bd4;
      --teal: #0f9d8a;
      --teal-bg: #e6f7f4;
      --amber: #d97706;
      --amber-bg: #fef5e7;
      --rose: #dc2626;
      --rose-bg: #fdecec;
      --sky-bg: #eef6ff;
      --radius: 16px;
      --shadow: 0 4px 18px rgba(16, 36, 62, 0.045);
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: 'Vazirmatn', Tahoma, 'Segoe UI', sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.6;
      -webkit-font-smoothing: antialiased;
    }}
    /* نوار ابزار بالای صفحه */
    .topbar {{
      position: sticky;
      top: 0;
      z-index: 50;
      background: rgba(255, 255, 255, 0.94);
      backdrop-filter: blur(10px);
      border-bottom: 1px solid var(--border);
      padding: 12px 20px;
    }}
    .topbar-inner {{
      max-width: 1180px;
      margin: 0 auto;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }}
    .brand {{
      display: flex;
      align-items: center;
      gap: 10px;
      font-weight: 800;
      font-size: 16px;
      color: var(--navy);
    }}
    .brand-badge {{
      background: var(--navy);
      color: #fff;
      padding: 4px 10px;
      border-radius: 8px;
      font-size: 12px;
      letter-spacing: 0.5px;
    }}
    .mode-tabs {{
      display: flex;
      background: #edf2f9;
      padding: 4px;
      border-radius: 12px;
      gap: 4px;
    }}
    .mode-btn {{
      border: none;
      background: transparent;
      font-family: inherit;
      font-size: 13px;
      font-weight: 600;
      color: var(--muted);
      padding: 7px 14px;
      border-radius: 9px;
      cursor: pointer;
      transition: all 0.18s ease;
    }}
    .mode-btn.active {{
      background: var(--surface);
      color: var(--navy);
      box-shadow: 0 2px 8px rgba(16, 36, 62, 0.08);
    }}
    .symbol-bar {{
      max-width: 1180px;
      margin: 14px auto 0;
      padding: 0 20px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 8px;
    }}
    .sym-pill {{
      border: 1px solid var(--border-strong);
      background: var(--surface);
      color: var(--navy);
      font-family: inherit;
      font-size: 13px;
      font-weight: 600;
      padding: 6px 14px;
      border-radius: 999px;
      cursor: pointer;
      transition: all 0.15s ease;
    }}
    .sym-pill:hover {{ border-color: var(--blue); color: var(--blue); }}
    .sym-pill.active {{
      background: var(--navy);
      color: #fff;
      border-color: var(--navy);
      box-shadow: 0 4px 10px rgba(22, 58, 95, 0.22);
    }}
    .sym-search {{
      font-family: inherit;
      font-size: 13px;
      padding: 6px 12px;
      border: 1px solid var(--border-strong);
      border-radius: 999px;
      background: var(--surface);
      color: var(--text);
      outline: none;
      width: 170px;
    }}
    .sym-search:focus {{ border-color: var(--blue); }}

    .container {{
      max-width: 1180px;
      margin: 18px auto 48px;
      padding: 0 20px;
    }}

    /* کارت‌های استاندارد */
    .card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      padding: 20px 22px;
      margin-bottom: 16px;
    }}

    /* هدر نماد (مشابه StockArk) */
    .stock-header {{
      display: flex;
      flex-direction: column;
      gap: 14px;
    }}
    .stock-header-top {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }}
    .title-group {{
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
    }}
    .symbol-title {{
      display: flex;
      align-items: center;
      gap: 10px;
    }}
    .symbol-bar-accent {{
      width: 4px;
      height: 36px;
      background: var(--navy);
      border-radius: 4px;
    }}
    .symbol-name-main {{
      font-size: 24px;
      font-weight: 800;
      color: var(--navy);
      line-height: 1.15;
    }}
    .symbol-name-sub {{
      font-size: 12px;
      color: var(--muted);
      font-weight: 500;
    }}
    .pe-box {{
      display: inline-flex;
      align-items: center;
      gap: 8px;
      background: #eef4fc;
      border: 1px solid #d5e4f7;
      border-radius: 12px;
      padding: 6px 14px;
      font-size: 13px;
      color: var(--navy);
    }}
    .pe-box strong {{ font-size: 17px; font-weight: 800; color: var(--navy); }}
    .pe-sub {{ font-size: 11px; color: var(--muted); }}
    .pill {{
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 5px 12px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 600;
      background: #f1f5f9;
      color: #334155;
      border: 1px solid #e2e8f0;
    }}
    .pill.teal {{ background: var(--teal-bg); color: #0a7a6a; border-color: #bfece4; }}
    .pill.amber {{ background: var(--amber-bg); color: #b45309; border-color: #fde3b9; }}
    .pill.blue {{ background: var(--sky-bg); color: #1d4ed8; border-color: #cfe3ff; }}
    .pill.dark {{ background: var(--navy); color: #fff; border-color: var(--navy); }}

    .meta-strip {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding-top: 12px;
      border-top: 1px solid var(--border);
    }}
    .meta-pills {{
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
    }}

    /* شبکه ۳×۳ کارت‌های KPI */
    .kpi-grid {{
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 14px;
      margin-bottom: 16px;
    }}
    @media (max-width: 860px) {{
      .kpi-grid {{ grid-template-columns: repeat(2, 1fr); }}
    }}
    @media (max-width: 560px) {{
      .kpi-grid {{ grid-template-columns: 1fr; }}
    }}
    .kpi-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 15px 18px;
      box-shadow: var(--shadow);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      min-height: 78px;
    }}
    .kpi-label {{
      font-size: 13px;
      font-weight: 600;
      color: #475569;
    }}
    .kpi-val-wrap {{
      text-align: left;
      display: flex;
      flex-direction: column;
      align-items: flex-end;
      gap: 2px;
    }}
    .kpi-val {{
      font-size: 20px;
      font-weight: 800;
      color: var(--navy);
      line-height: 1.2;
      direction: ltr;
    }}
    .kpi-val.teal {{ color: var(--teal); }}
    .kpi-val.amber {{ color: var(--amber); }}
    .kpi-val.rose {{ color: var(--rose); }}
    .kpi-sub {{
      font-size: 11.5px;
      color: var(--muted);
      font-weight: 500;
    }}
    .growth-lines {{
      display: flex;
      flex-direction: column;
      gap: 3px;
      width: 100%;
    }}
    .growth-row {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 12.5px;
      gap: 8px;
    }}
    .growth-val {{ font-weight: 800; direction: ltr; }}
    .growth-val.pos {{ color: var(--teal); }}
    .growth-val.neg {{ color: var(--rose); }}

    /* عنوان بخش‌ها */
    .section-head {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      margin-bottom: 14px;
    }}
    .section-title {{
      font-size: 15px;
      font-weight: 800;
      color: var(--navy);
      display: flex;
      align-items: center;
      gap: 8px;
    }}
    .legend-inline {{
      display: flex;
      flex-wrap: wrap;
      gap: 14px;
      font-size: 12px;
      color: var(--muted);
      font-weight: 600;
    }}
    .legend-dot {{
      display: inline-block;
      width: 10px;
      height: 10px;
      border-radius: 3px;
      margin-left: 5px;
      vertical-align: middle;
    }}
    .chart-box {{
      position: relative;
      height: 310px;
      width: 100%;
    }}

    /* بخش ترکیب سود ناخالص محصولات */
    .mix-layout {{
      display: grid;
      grid-template-columns: 1.45fr 1fr;
      gap: 20px;
      align-items: center;
    }}
    @media (max-width: 860px) {{
      .mix-layout {{ grid-template-columns: 1fr; }}
    }}
    .mix-table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 13px;
    }}
    .mix-table th {{
      text-align: right;
      font-size: 12px;
      color: var(--muted);
      font-weight: 600;
      padding: 8px 6px;
      border-bottom: 1px solid var(--border);
    }}
    .mix-table td {{
      padding: 9px 6px;
      border-bottom: 1px solid #f1f5f9;
      vertical-align: middle;
    }}
    .mix-bar-track {{
      width: 100%;
      min-width: 90px;
      height: 7px;
      background: #edf2f7;
      border-radius: 999px;
      overflow: hidden;
    }}
    .mix-bar-fill {{
      height: 100%;
      border-radius: 999px;
    }}
    .delta-pill {{
      display: inline-block;
      padding: 2px 8px;
      border-radius: 6px;
      font-size: 11.5px;
      font-weight: 700;
      direction: ltr;
    }}
    .delta-pill.pos {{ background: var(--teal-bg); color: #0a7a6a; }}
    .delta-pill.neg {{ background: var(--rose-bg); color: var(--rose); }}
    .delta-pill.flat {{ background: #f1f5f9; color: var(--muted); }}
    .donuts-wrap {{
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 12px;
    }}
    .donut-card {{
      background: #f8fafd;
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 12px;
      text-align: center;
    }}
    .donut-title {{
      font-size: 12px;
      font-weight: 700;
      color: var(--navy);
      margin-bottom: 8px;
    }}
    .donut-canvas-wrap {{
      position: relative;
      height: 145px;
    }}

    /* جدول ۵ فصله صورت سود و زیان */
    .table-scroll {{
      overflow-x: auto;
      border-radius: 12px;
      border: 1px solid var(--border);
    }}
    .pl-table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 13px;
      min-width: 720px;
    }}
    .pl-table thead th {{
      background: #f8fafd;
      padding: 12px 10px;
      font-weight: 700;
      color: var(--navy);
      border-bottom: 2px solid var(--border);
      text-align: center;
    }}
    .pl-table thead th:first-child {{
      text-align: right;
      padding-right: 16px;
      width: 28%;
    }}
    .pl-table thead th.latest-col {{
      background: #e9f3ff;
      color: #0f3d7a;
    }}
    .pl-table td {{
      padding: 10px 10px;
      border-bottom: 1px solid #eef2f7;
      text-align: center;
      direction: ltr;
      font-variant-numeric: tabular-nums;
      color: #334155;
      font-weight: 500;
    }}
    .pl-table td:first-child {{
      text-align: right;
      direction: rtl;
      padding-right: 16px;
      font-weight: 600;
      color: var(--text);
    }}
    .pl-table td.latest-col {{
      background: #f5faff;
      font-weight: 700;
      color: var(--navy);
    }}
    .pl-table tr.row-gp td {{ background: #f1f6fd; font-weight: 800; color: var(--navy); }}
    .pl-table tr.row-gpm td {{ background: #fef7eb; font-weight: 700; color: #b45309; }}
    .pl-table tr.row-op td {{ background: #edf4fc; font-weight: 800; color: var(--navy); }}
    .pl-table tr.row-opm td {{ background: #eef6ff; font-weight: 700; color: #1d4ed8; }}
    .pl-table tr.row-np td {{ background: #e3f7f2; font-weight: 800; color: #065f46; font-size: 14px; }}
    .pl-table tr.row-npm td {{ background: #eefaf7; font-weight: 700; color: #0f766e; }}
    .pl-table tr.row-eps td {{ background: #fdf3e7; font-weight: 800; color: #9a3412; }}
    .neg-num {{ color: #64748b; }}

    /* جدول مقایسه چند نماد */
    .cmp-table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 13px;
      min-width: 980px;
    }}
    .cmp-table thead th {{
      background: #f8fafd;
      padding: 12px 10px;
      font-weight: 700;
      color: var(--navy);
      border-bottom: 2px solid var(--border);
      cursor: pointer;
      user-select: none;
      white-space: nowrap;
      text-align: center;
    }}
    .cmp-table thead th:hover {{ background: #edf4fc; }}
    .cmp-table thead th:first-child {{ text-align: right; padding-right: 14px; }}
    .cmp-table tbody tr {{
      cursor: pointer;
      transition: background 0.14s ease;
    }}
    .cmp-table tbody tr:hover {{ background: #f4f9ff; }}
    .cmp-table td {{
      padding: 11px 10px;
      border-bottom: 1px solid #eef2f7;
      text-align: center;
      direction: ltr;
      font-variant-numeric: tabular-nums;
    }}
    .cmp-table td:first-child {{
      text-align: right;
      direction: rtl;
      padding-right: 14px;
      font-weight: 800;
      color: var(--navy);
    }}
    .cmp-controls {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 14px;
    }}
    .metric-select {{
      font-family: inherit;
      font-size: 13px;
      font-weight: 600;
      padding: 7px 14px;
      border-radius: 10px;
      border: 1px solid var(--border-strong);
      background: var(--surface);
      color: var(--navy);
    }}
    .hidden {{ display: none !important; }}
    .footer-note {{
      text-align: center;
      font-size: 12px;
      color: var(--muted);
      margin-top: 24px;
    }}
  </style>
</head>
<body>

<div class="topbar">
  <div class="topbar-inner">
    <div class="brand">
      <span class="brand-badge">CODALYTICS</span>
      <span>کارت تحلیلی بنیادی و مقایسه سریع نمادها</span>
    </div>
    <div class="mode-tabs">
      <button class="mode-btn active" id="btnModeCard" onclick="switchMode('card')">کارت تحلیلی نماد</button>
      <button class="mode-btn" id="btnModeCompare" onclick="switchMode('compare')">جدول مقایسه سریع نمادها</button>
    </div>
  </div>
</div>

<div class="symbol-bar" id="symbolBar">
  <input type="text" class="sym-search" id="symSearch" placeholder="جستجوی نماد..." oninput="filterSymbolPills()" />
  <div id="symbolPills" style="display:flex;flex-wrap:wrap;gap:8px;"></div>
</div>

<div class="container">
  <!-- نمای کارت تکی StockArk -->
  <div id="viewCard"></div>

  <!-- نمای مقایسه چند نماد -->
  <div id="viewCompare" class="hidden">
    <div class="card">
      <div class="section-head">
        <div class="section-title">جدول مقایسه سریع بنیادی و ارزش‌گذاری نمادها</div>
        <span class="pill blue">روی هر سطر کلیک کنید تا کارت کامل آن نماد باز شود • کلیک روی سرستون برای مرتب‌سازی</span>
      </div>
      <div class="table-scroll">
        <table class="cmp-table" id="cmpTable">
          <thead>
            <tr>
              <th onclick="sortCompare('symbol')">نماد / صنعت</th>
              <th onclick="sortCompare('market_cap_hemmat')">مارکت کپ (همت)</th>
              <th onclick="sortCompare('pe_forward')">Forward P/E</th>
              <th onclick="sortCompare('q_pe_equiv')">P/E فصلی سالانه</th>
              <th onclick="sortCompare('pe_ttm')">TTM P/E</th>
              <th onclick="sortCompare('gp_margin_latest')">حاشیه ناخالص (فصل / ۱۰ف)</th>
              <th onclick="sortCompare('op_margin_latest')">حاشیه عملیاتی</th>
              <th onclick="sortCompare('np_margin_latest')">حاشیه خالص</th>
              <th onclick="sortCompare('quarter_yoy_growth_pct')">رشد سود فصل (YoY)</th>
              <th onclick="sortCompare('ocf_to_np_pct')">جریان نقد / سود</th>
              <th onclick="sortCompare('retained_earnings_to_mcap_pct')">انباشته / مارکت</th>
              <th onclick="sortCompare('finished_inv_months')">موجودی کالا (ماه)</th>
              <th onclick="sortCompare('raw_mat_inv_months')">مواد اولیه (ماه)</th>
              <th onclick="sortCompare('import_weight_pct')">وزن واردات</th>
            </tr>
          </thead>
          <tbody id="cmpTbody"></tbody>
        </table>
      </div>
    </div>

    <div class="card">
      <div class="cmp-controls">
        <div class="section-title">نمودار مقایسه‌ای نمادها</div>
        <select class="metric-select" id="cmpMetricSelect" onchange="renderCompareChart()">
          <option value="pe_forward">Forward P/E (ارزش‌گذاری تحلیلی)</option>
          <option value="q_pe_equiv">P/E متناظر آخرین فصل</option>
          <option value="gp_margin_latest">حاشیه سود ناخالص آخرین فصل (%)</option>
          <option value="op_margin_latest">حاشیه سود عملیاتی آخرین فصل (%)</option>
          <option value="np_margin_latest">حاشیه سود خالص آخرین فصل (%)</option>
          <option value="quarter_yoy_growth_pct">رشد سود خالص فصلی YoY (%)</option>
          <option value="ocf_to_np_pct">جریان نقد عملیاتی به سود خالص (%)</option>
          <option value="retained_earnings_to_mcap_pct">سود انباشته به ارزش بازار (%)</option>
          <option value="market_cap_hemmat">ارزش بازار (همت)</option>
        </select>
      </div>
      <div class="chart-box">
        <canvas id="cmpChartCanvas"></canvas>
      </div>
    </div>
  </div>

  <div class="footer-note">
    سامانه هوشمند پایش کدال و مقایسه بنیادی (Codalytics) — تمامی مبالغ ریالی به میلیارد تومان و سود هر سهم (EPS) به تومان بر مبنای آخرین سرمایه تعدیل شده است.
  </div>
</div>

<script>
const CARDS = {data_json};
let currentIndex = 0;
let currentMode = 'card';
let trendChart = null;
let donutLatestChart = null;
let donutAvgChart = null;
let cmpChart = null;
let cmpSortKey = 'pe_forward';
let cmpSortAsc = true;

const PALETTE = ['#163a5f', '#2563eb', '#0f9d8a', '#d97706', '#8b5cf6', '#64748b'];

function fmtNum(v, dec = 1) {{
  if (v === null || v === undefined || Number.isNaN(v)) return '—';
  const neg = v < 0;
  const abs = Math.abs(v);
  const str = abs.toLocaleString('en-US', {{
    minimumFractionDigits: dec === 0 ? 0 : (abs % 1 === 0 ? 0 : dec),
    maximumFractionDigits: dec,
  }});
  return neg ? `(${{str}})` : str;
}}

function fmtPct(v, dec = 1, signed = false) {{
  if (v === null || v === undefined || Number.isNaN(v)) return '—';
  const sign = signed && v > 0 ? '+' : '';
  return `${{sign}}${{v.toFixed(dec)}}%`;
}}

function switchMode(mode) {{
  currentMode = mode;
  document.getElementById('btnModeCard').classList.toggle('active', mode === 'card');
  document.getElementById('btnModeCompare').classList.toggle('active', mode === 'compare');
  document.getElementById('viewCard').classList.toggle('hidden', mode !== 'card');
  document.getElementById('viewCompare').classList.toggle('hidden', mode !== 'compare');
  document.getElementById('symbolBar').classList.toggle('hidden', mode !== 'card');
  if (mode === 'compare') {{
    renderCompareTable();
    renderCompareChart();
  }} else {{
    renderCard(currentIndex);
  }}
}}

function renderSymbolPills(filterText = '') {{
  const wrap = document.getElementById('symbolPills');
  wrap.innerHTML = '';
  const q = filterText.trim();
  CARDS.forEach((c, idx) => {{
    if (q && !c.symbol.includes(q) && !c.company_name.includes(q)) return;
    const btn = document.createElement('button');
    btn.className = 'sym-pill' + (idx === currentIndex ? ' active' : '');
    btn.textContent = c.symbol;
    btn.onclick = () => {{
      currentIndex = idx;
      renderSymbolPills(document.getElementById('symSearch').value);
      renderCard(idx);
    }};
    wrap.appendChild(btn);
  }});
}}

function filterSymbolPills() {{
  renderSymbolPills(document.getElementById('symSearch').value);
}}

function renderCard(idx) {{
  const c = CARDS[idx];
  const k = c.kpis;
  const view = document.getElementById('viewCard');

  // باکس ارزش‌گذاری اصلی (Forward P/E برای شرکت‌های عملیاتی و P/NAV برای هلدینگ‌ها)
  let valuationHtml = '';
  if (c.is_holding && k.p_nav !== null) {{
    valuationHtml = `
      <div class="pe-box">
        <span>P/NAV سهم</span>
        <strong>${{fmtNum(k.p_nav, 2)}}</strong>
        <span class="pe-sub">(هلدینگ / سرمایه‌گذاری)</span>
      </div>`;
  }} else {{
    valuationHtml = `
      <div class="pe-box">
        <span>Forward P/E</span>
        <strong>${{k.pe_forward !== null ? fmtNum(k.pe_forward, 1) : '—'}}</strong>
        <span class="pe-sub">TTM: ${{k.pe_ttm !== null ? fmtNum(k.pe_ttm, 1) : '—'}}</span>
      </div>`;
  }}

  const gpColor = (k.gp_margin_latest !== null && k.gp_margin_avg10 !== null && k.gp_margin_latest >= k.gp_margin_avg10) ? 'amber' : '';
  const ocfColor = (k.ocf_to_np_pct !== null && k.ocf_to_np_pct >= 60) ? 'teal' : (k.ocf_to_np_pct !== null && k.ocf_to_np_pct < 0 ? 'rose' : '');
  const pGrowCls = (k.period_growth_pct || 0) >= 0 ? 'pos' : 'neg';
  const qGrowCls = (k.quarter_yoy_growth_pct || 0) >= 0 ? 'pos' : 'neg';

  // بخش ترکیب سود ناخالص محصولات
  const mix = c.product_mix || {{ items: [] }};
  let mixHtml = '';
  if (mix.items && mix.items.length > 0) {{
    const rowsHtml = mix.items.map((it, i) => {{
      const col = PALETTE[i % PALETTE.length];
      const dCls = it.diff_pct > 0.2 ? 'pos' : (it.diff_pct < -0.2 ? 'neg' : 'flat');
      return `
        <tr>
          <td><span class="legend-dot" style="background:${{col}}"></span>${{it.name}}</td>
          <td>
            <div class="mix-bar-track">
              <div class="mix-bar-fill" style="width:${{Math.min(100, Math.max(2, it.latest_pct))}}%;background:${{col}}"></div>
            </div>
          </td>
          <td style="font-weight:800;direction:ltr;text-align:center;">${{fmtPct(it.latest_pct, 1)}}</td>
          <td style="color:#64748b;direction:ltr;text-align:center;">${{fmtPct(it.avg_pct, 1)}}</td>
          <td style="text-align:center;"><span class="delta-pill ${{dCls}}">${{fmtPct(it.diff_pct, 1, true)}}</span></td>
        </tr>`;
    }}).join('');
    mixHtml = `
      <div class="card">
        <div class="section-head">
          <div class="section-title">ترکیب و سهم سود ناخالص محصولات (گزارش تفسیری کدال)</div>
          <span class="pill">مقایسه سهم سودآوری محصولات در فصل اخیر با میانگین ${{mix.history_count}} فصل</span>
        </div>
        <div class="mix-layout">
          <div>
            <table class="mix-table">
              <thead>
                <tr>
                  <th>شرح محصول</th>
                  <th>نمودار وزن سهم</th>
                  <th style="text-align:center;">فصل اخیر</th>
                  <th style="text-align:center;">میانگین</th>
                  <th style="text-align:center;">تغییر (%)</th>
                </tr>
              </thead>
              <tbody>${{rowsHtml}}</tbody>
            </table>
          </div>
          <div class="donuts-wrap">
            <div class="donut-card">
              <div class="donut-title">سهم سود - ${{mix.latest_label}}</div>
              <div class="donut-canvas-wrap"><canvas id="donutLatest"></canvas></div>
            </div>
            <div class="donut-card">
              <div class="donut-title">میانگین ${{mix.history_count}} فصل گذشته</div>
              <div class="donut-canvas-wrap"><canvas id="donutAvg"></canvas></div>
            </div>
          </div>
        </div>
      </div>`;
  }}

  // جدول ۵ فصله صورت سود و زیان
  const q5 = c.quarters_5 || [];
  const plHeaders = q5.map((q, i) => `
    <th class="${{i === 0 ? 'latest-col' : ''}}">
      <div>${{q.label}}</div>
      ${{i === 0 ? '<div style="font-size:11px;font-weight:500;color:#2563eb;">فصل اخیر</div>' : ''}}
    </th>`).join('');

  const plSpec = [
    {{ label: 'فروش (درآمدهای عملیاتی)', key: 'revenue', cls: '', pct: false, dec: 1 }},
    {{ label: 'بهای تمام شده درآمدهای عملیاتی', key: 'cogs', cls: '', pct: false, dec: 1 }},
    {{ label: 'سود (زیان) ناخالص', key: 'gross_profit', cls: 'row-gp', pct: false, dec: 1 }},
    {{ label: 'حاشیه سود ناخالص', key: 'gp_margin', cls: 'row-gpm', pct: true, dec: 1 }},
    {{ label: 'هزینه‌های فروش، اداری و عمومی', key: 'sga', cls: '', pct: false, dec: 1 }},
    {{ label: 'سایر درآمدها (هزینه‌ها)ی عملیاتی', key: 'other_op_net', cls: '', pct: false, dec: 1 }},
    {{ label: 'سود (زیان) عملیاتی', key: 'op_profit', cls: 'row-op', pct: false, dec: 1 }},
    {{ label: 'حاشیه سود عملیاتی', key: 'op_margin', cls: 'row-opm', pct: true, dec: 1 }},
    {{ label: 'هزینه‌های مالی', key: 'finance_cost', cls: '', pct: false, dec: 1 }},
    {{ label: 'سایر درآمدهای غیرعملیاتی', key: 'other_non_op', cls: '', pct: false, dec: 1 }},
    {{ label: 'سود (زیان) قبل از کسر مالیات', key: 'pretax_profit', cls: '', pct: false, dec: 1 }},
    {{ label: 'هزینه مالیات بر درآمد', key: 'tax_total', cls: '', pct: false, dec: 1 }},
    {{ label: 'سود (زیان) خالص نهایی', key: 'net_profit', cls: 'row-np', pct: false, dec: 1 }},
    {{ label: 'حاشیه سود خالص', key: 'np_margin', cls: 'row-npm', pct: true, dec: 1 }},
    {{ label: 'سرمایه (بر مبنای آخرین سرمایه)', key: 'capital_b', cls: '', pct: false, dec: 0 }},
    {{ label: 'سود (زیان) هر سهم (تومان - EPS)', key: 'eps_toman', cls: 'row-eps', pct: false, dec: 1 }},
  ];

  const plRowsHtml = plSpec.map(spec => {{
    const tds = q5.map((q, i) => {{
      const val = q[spec.key];
      const txt = spec.pct ? fmtPct(val, spec.dec) : fmtNum(val, spec.dec);
      const negCls = (val !== null && val < 0 && !spec.cls) ? ' neg-num' : '';
      return `<td class="${{i === 0 ? 'latest-col' : ''}}${{negCls}}">${{txt}}</td>`;
    }}).join('');
    return `<tr class="${{spec.cls}}"><td>${{spec.label}}</td>${{tds}}</tr>`;
  }}).join('');

  view.innerHTML = `
    <div class="card stock-header">
      <div class="stock-header-top">
        <div class="title-group">
          <div class="symbol-title">
            <div class="symbol-bar-accent"></div>
            <div>
              <div class="symbol-name-main">${{c.symbol}}</div>
              <div class="symbol-name-sub">${{c.company_name}}</div>
            </div>
          </div>
          ${{valuationHtml}}
          <span class="pill">${{c.market_title}}</span>
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <span class="pill dark">CODALYTICS</span>
          <span class="pill">تاریخ: ${{c.report_date_jalali}}</span>
          <span class="pill blue">قیمت: ${{c.price_close ? fmtNum(c.price_close, 0) + ' ریال' : '—'}} (${{c.price_source}})</span>
        </div>
      </div>
      <div class="meta-strip">
        <div class="meta-pills">
          <span class="pill teal">● آخرین گزارش: ${{c.latest_report_label}}</span>
          <span class="pill">صنعت: ${{c.industry}}</span>
          <span class="pill">${{c.company_type}}</span>
          <span class="pill amber">سال مالی: ${{c.fiscal_year_end}}</span>
        </div>
        <span class="pill">مبالغ به میلیارد تومان</span>
      </div>
    </div>

    <!-- شبکه ۳×۳ کارت‌های KPI -->
    <div class="kpi-grid">
      <div class="kpi-card">
        <div class="kpi-label">ارزش بازار (مارکت کپ)</div>
        <div class="kpi-val-wrap">
          <div class="kpi-val">${{k.market_cap_hemmat !== null ? fmtNum(k.market_cap_hemmat, 1) + ' همت' : '—'}}</div>
          <div class="kpi-sub">${{k.market_cap_b !== null ? fmtNum(k.market_cap_b, 0) + ' م.تومان' : ''}}</div>
        </div>
      </div>

      <div class="kpi-card">
        <div class="kpi-label">حاشیه سود ناخالص فصل</div>
        <div class="kpi-val-wrap">
          <div class="kpi-val ${{gpColor}}">${{fmtPct(k.gp_margin_latest, 1)}}</div>
          <div class="kpi-sub">میانگین ۱۰ فصل: ${{fmtPct(k.gp_margin_avg10, 1)}}</div>
        </div>
      </div>

      <div class="kpi-card">
        <div class="kpi-label">سود فصلی به مارکت</div>
        <div class="kpi-val-wrap">
          <div class="kpi-val teal">${{fmtPct(k.q_np_to_mcap_pct, 1)}}</div>
          <div class="kpi-sub">P/E متناظر سالانه: ${{k.q_pe_equiv !== null ? fmtNum(k.q_pe_equiv, 1) : '—'}}</div>
        </div>
      </div>

      <div class="kpi-card">
        <div class="growth-lines">
          <div class="kpi-label" style="margin-bottom:2px;">رشد سود دوره و فصل</div>
          <div class="growth-row">
            <span class="kpi-sub">دوره (${{c.latest_period_months}} ماهه):</span>
            <span class="growth-val ${{pGrowCls}}">${{fmtPct(k.period_growth_pct, 0, true)}}</span>
          </div>
          <div class="growth-row">
            <span class="kpi-sub">فصل (${{c.latest_report_label}}):</span>
            <span class="growth-val ${{qGrowCls}}">${{fmtPct(k.quarter_yoy_growth_pct, 0, true)}}</span>
          </div>
        </div>
      </div>

      <div class="kpi-card">
        <div class="kpi-label">سود انباشته (ترازنامه)</div>
        <div class="kpi-val-wrap">
          <div class="kpi-val teal">${{k.retained_earnings_hemmat !== null ? fmtNum(k.retained_earnings_hemmat, 1) + ' همت' : '—'}}</div>
          <div class="kpi-sub">${{k.retained_earnings_to_mcap_pct !== null ? fmtPct(k.retained_earnings_to_mcap_pct, 1) + ' از مارکت' : ''}}</div>
        </div>
      </div>

      <div class="kpi-card">
        <div class="kpi-label">جریان نقدی به سود خالص</div>
        <div class="kpi-val-wrap">
          <div class="kpi-val ${{ocfColor}}">${{fmtPct(k.ocf_to_np_pct, 1)}}</div>
          <div class="kpi-sub">${{k.ocf_ytd_b !== null ? fmtNum(k.ocf_ytd_b, 1) + ' م.تومان وجه نقد' : ''}}</div>
        </div>
      </div>

      <div class="kpi-card">
        <div class="kpi-label">موجودی کالا</div>
        <div class="kpi-val-wrap">
          <div class="kpi-val">${{k.finished_inv_months !== null ? fmtNum(k.finished_inv_months, 1) + ' ماه' : '—'}}</div>
          <div class="kpi-sub">نسبت به بهای تمام شده ماهانه</div>
        </div>
      </div>

      <div class="kpi-card">
        <div class="kpi-label">موجودی مواد اولیه</div>
        <div class="kpi-val-wrap">
          <div class="kpi-val">${{k.raw_mat_inv_months !== null ? fmtNum(k.raw_mat_inv_months, 1) + ' ماه' : '—'}}</div>
          <div class="kpi-sub">نسبت به مصرف ماهانه مواد</div>
        </div>
      </div>

      <div class="kpi-card">
        <div class="kpi-label">وزن واردات مواد اولیه</div>
        <div class="kpi-val-wrap">
          <div class="kpi-val amber">${{k.import_weight_pct !== null ? fmtPct(k.import_weight_pct, 1) : '—'}}</div>
          <div class="kpi-sub">سهم مواد وارداتی از کل مصرف</div>
        </div>
      </div>
    </div>

    <!-- نمودار ۸ فصل اخیر -->
    <div class="card">
      <div class="section-head">
        <div class="section-title">روند مقایسه‌ای سود ناخالص، سود عملیاتی و سود خالص ۸ فصل اخیر (میلیارد تومان)</div>
        <div class="legend-inline">
          <span><span class="legend-dot" style="background:#163a5f"></span>سود ناخالص</span>
          <span><span class="legend-dot" style="background:#5a9bd4"></span>سود عملیاتی</span>
          <span><span class="legend-dot" style="background:#0f9d8a"></span>سود خالص</span>
          <span><span class="legend-dot" style="background:#d97706;border-radius:50%"></span>حاشیه سود ناخالص (%)</span>
        </div>
      </div>
      <div class="chart-box">
        <canvas id="trendCanvas"></canvas>
      </div>
    </div>

    ${{mixHtml}}

    <!-- جدول کامل ۵ فصل اخیر صورت سود و زیان -->
    <div class="card">
      <div class="section-head">
        <div class="section-title">شرح اقلام صورت سود و زیان (میلیارد تومان)</div>
        <span class="pill">۵ فصل اخیر منفرد • سرمایه و EPS تعدیل‌شده</span>
      </div>
      <div class="table-scroll">
        <table class="pl-table">
          <thead>
            <tr>
              <th>شرح اقلام صورت سود و زیان (میلیارد تومان)</th>
              ${{plHeaders}}
            </tr>
          </thead>
          <tbody>${{plRowsHtml}}</tbody>
        </table>
      </div>
    </div>
  `;

  drawTrendChart(c.quarters_8 || []);
  if (mix.items && mix.items.length > 0) {{
    drawProductDonuts(mix.items);
  }}
}}

function drawTrendChart(q8) {{
  if (trendChart) trendChart.destroy();
  const ctx = document.getElementById('trendCanvas').getContext('2d');
  Chart.register(ChartDataLabels);

  trendChart = new Chart(ctx, {{
    type: 'bar',
    data: {{
      labels: q8.map(q => q.label),
      datasets: [
        {{
          type: 'line',
          label: 'حاشیه سود ناخالص (%)',
          data: q8.map(q => q.gp_margin),
          borderColor: '#d97706',
          backgroundColor: '#fef5e7',
          borderWidth: 2.5,
          tension: 0.35,
          pointRadius: 4,
          pointBackgroundColor: '#ffffff',
          pointBorderColor: '#d97706',
          pointBorderWidth: 2,
          yAxisID: 'y1',
          order: 0,
          datalabels: {{
            align: 'top',
            offset: 6,
            backgroundColor: '#ffffff',
            borderColor: '#f3d299',
            borderWidth: 1,
            borderRadius: 6,
            padding: {{ top: 2, bottom: 2, left: 5, right: 5 }},
            color: '#92400e',
            font: {{ family: 'Vazirmatn', size: 10.5, weight: '700' }},
            formatter: v => v !== null ? v.toFixed(1) + '%' : '',
          }}
        }},
        {{
          label: 'سود ناخالص',
          data: q8.map(q => q.gross_profit),
          backgroundColor: '#163a5f',
          borderRadius: 5,
          barPercentage: 0.78,
          categoryPercentage: 0.68,
          yAxisID: 'y',
          order: 1,
          datalabels: {{ display: false }},
        }},
        {{
          label: 'سود عملیاتی',
          data: q8.map(q => q.op_profit),
          backgroundColor: '#5a9bd4',
          borderRadius: 5,
          barPercentage: 0.78,
          categoryPercentage: 0.68,
          yAxisID: 'y',
          order: 2,
          datalabels: {{ display: false }},
        }},
        {{
          label: 'سود خالص',
          data: q8.map(q => q.net_profit),
          backgroundColor: '#0f9d8a',
          borderRadius: 5,
          barPercentage: 0.78,
          categoryPercentage: 0.68,
          yAxisID: 'y',
          order: 3,
          datalabels: {{
            anchor: 'end',
            align: 'top',
            offset: 1,
            color: '#0f766e',
            font: {{ family: 'Vazirmatn', size: 10, weight: '700' }},
            formatter: v => v !== null ? Math.round(v).toLocaleString('en-US') : '',
          }},
        }},
      ]
    }},
    options: {{
      responsive: true,
      maintainAspectRatio: false,
      interaction: {{ mode: 'index', intersect: false }},
      plugins: {{
        legend: {{ display: false }},
        tooltip: {{
          rtl: true,
          titleFont: {{ family: 'Vazirmatn', weight: '700' }},
          bodyFont: {{ family: 'Vazirmatn' }},
        }}
      }},
      scales: {{
        x: {{
          grid: {{ display: false }},
          ticks: {{ font: {{ family: 'Vazirmatn', size: 11.5, weight: '600' }}, color: '#334155' }}
        }},
        y: {{
          position: 'right',
          grid: {{ color: '#eef2f7' }},
          ticks: {{ font: {{ family: 'Vazirmatn', size: 11 }}, color: '#64748b' }}
        }},
        y1: {{
          position: 'left',
          grid: {{ display: false }},
          ticks: {{
            font: {{ family: 'Vazirmatn', size: 11 }},
            color: '#d97706',
            callback: v => v + '%'
          }}
        }}
      }}
    }}
  }});
}}

function drawProductDonuts(items) {{
  if (donutLatestChart) donutLatestChart.destroy();
  if (donutAvgChart) donutAvgChart.destroy();

  const labels = items.map(x => x.name);
  const colors = items.map((_, i) => PALETTE[i % PALETTE.length]);
  const commonOpts = {{
    responsive: true,
    maintainAspectRatio: false,
    cutout: '64%',
    plugins: {{
      legend: {{ display: false }},
      datalabels: {{ display: false }},
      tooltip: {{
        rtl: true,
        bodyFont: {{ family: 'Vazirmatn' }},
        callbacks: {{ label: ctx => `${{ctx.label}}: ${{ctx.parsed}}%` }}
      }}
    }}
  }};

  donutLatestChart = new Chart(document.getElementById('donutLatest'), {{
    type: 'doughnut',
    data: {{ labels, datasets: [{{ data: items.map(x => x.latest_pct), backgroundColor: colors, borderWidth: 2, borderColor: '#fff' }}] }},
    options: commonOpts
  }});
  donutAvgChart = new Chart(document.getElementById('donutAvg'), {{
    type: 'doughnut',
    data: {{ labels, datasets: [{{ data: items.map(x => x.avg_pct), backgroundColor: colors, borderWidth: 2, borderColor: '#fff' }}] }},
    options: commonOpts
  }});
}}

// بخش مقایسه چند نماد
function sortCompare(key) {{
  if (cmpSortKey === key) {{
    cmpSortAsc = !cmpSortAsc;
  }} else {{
    cmpSortKey = key;
    cmpSortAsc = (key === 'pe_forward' || key === 'q_pe_equiv' || key === 'pe_ttm' || key === 'symbol');
  }}
  renderCompareTable();
}}

function renderCompareTable() {{
  const tbody = document.getElementById('cmpTbody');
  const rows = CARDS.map((c, idx) => ({{ c, idx }}));
  rows.sort((a, b) => {{
    if (cmpSortKey === 'symbol') {{
      return cmpSortAsc
        ? a.c.symbol.localeCompare(b.c.symbol, 'fa')
        : b.c.symbol.localeCompare(a.c.symbol, 'fa');
    }}
    const va = a.c.kpis[cmpSortKey];
    const vb = b.c.kpis[cmpSortKey];
    if (va === null || va === undefined) return 1;
    if (vb === null || vb === undefined) return -1;
    return cmpSortAsc ? va - vb : vb - va;
  }});

  tbody.innerHTML = rows.map(({{ c, idx }}) => {{
    const k = c.kpis;
    const gpDiff = (k.gp_margin_latest !== null && k.gp_margin_avg10 !== null)
      ? (k.gp_margin_latest - k.gp_margin_avg10) : null;
    const gpBadge = gpDiff !== null
      ? `<span class="delta-pill ${{gpDiff >= 0 ? 'pos' : 'neg'}}" style="margin-right:4px;">${{fmtPct(gpDiff, 1, true)}}</span>`
      : '';
    const gCls = (k.quarter_yoy_growth_pct || 0) >= 0 ? 'pos' : 'neg';
    return `
      <tr onclick="openCardFromCompare(${{idx}})">
        <td>
          <div>${{c.symbol}} <span style="font-size:11px;font-weight:500;color:#64748b;">(${{c.latest_report_label}})</span></div>
          <div style="font-size:11px;font-weight:400;color:#64748b;">${{c.industry}}</div>
        </td>
        <td>${{fmtNum(k.market_cap_hemmat, 1)}}</td>
        <td style="font-weight:800;color:#163a5f;">${{c.is_holding && k.p_nav ? 'P/NAV ' + fmtNum(k.p_nav, 2) : fmtNum(k.pe_forward, 1)}}</td>
        <td style="font-weight:700;color:#0f766e;">${{fmtNum(k.q_pe_equiv, 1)}}</td>
        <td>${{fmtNum(k.pe_ttm, 1)}}</td>
        <td>${{fmtPct(k.gp_margin_latest, 1)}} <span style="color:#94a3b8;font-size:11px;">/ ${{fmtPct(k.gp_margin_avg10, 1)}}</span> ${{gpBadge}}</td>
        <td>${{fmtPct(k.op_margin_latest, 1)}}</td>
        <td>${{fmtPct(k.np_margin_latest, 1)}}</td>
        <td><span class="delta-pill ${{gCls}}">${{fmtPct(k.quarter_yoy_growth_pct, 0, true)}}</span></td>
        <td>${{fmtPct(k.ocf_to_np_pct, 1)}}</td>
        <td>${{fmtPct(k.retained_earnings_to_mcap_pct, 1)}}</td>
        <td>${{k.finished_inv_months !== null ? fmtNum(k.finished_inv_months, 1) : '—'}}</td>
        <td>${{k.raw_mat_inv_months !== null ? fmtNum(k.raw_mat_inv_months, 1) : '—'}}</td>
        <td>${{fmtPct(k.import_weight_pct, 1)}}</td>
      </tr>`;
  }}).join('');
}}

function openCardFromCompare(idx) {{
  currentIndex = idx;
  renderSymbolPills();
  switchMode('card');
}}

function renderCompareChart() {{
  if (cmpChart) cmpChart.destroy();
  const sel = document.getElementById('cmpMetricSelect');
  const key = sel.value;
  const label = sel.options[sel.selectedIndex].text;
  const ctx = document.getElementById('cmpChartCanvas').getContext('2d');
  Chart.register(ChartDataLabels);

  cmpChart = new Chart(ctx, {{
    type: 'bar',
    data: {{
      labels: CARDS.map(c => c.symbol),
      datasets: [{{
        label,
        data: CARDS.map(c => c.kpis[key]),
        backgroundColor: CARDS.map((_, i) => PALETTE[i % PALETTE.length]),
        borderRadius: 8,
        maxBarThickness: 56,
        datalabels: {{
          anchor: 'end',
          align: 'top',
          color: '#163a5f',
          font: {{ family: 'Vazirmatn', size: 12, weight: '700' }},
          formatter: v => v !== null && v !== undefined ? fmtNum(v, 1) : ''
        }}
      }}]
    }},
    options: {{
      responsive: true,
      maintainAspectRatio: false,
      plugins: {{
        legend: {{ display: false }},
        tooltip: {{ rtl: true, bodyFont: {{ family: 'Vazirmatn' }} }}
      }},
      scales: {{
        x: {{ grid: {{ display: false }}, ticks: {{ font: {{ family: 'Vazirmatn', size: 13, weight: '700' }} }} }},
        y: {{ position: 'right', grid: {{ color: '#eef2f7' }}, ticks: {{ font: {{ family: 'Vazirmatn', size: 11 }} }} }}
      }}
    }}
  }});
}}

// شروع اولیه
renderSymbolPills();
if (CARDS.length > 0) {{
  renderCard(0);
}}
</script>
</body>
</html>
"""
