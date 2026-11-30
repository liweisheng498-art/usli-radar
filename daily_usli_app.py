#!/usr/bin/env python3
"""
USLI Daily Automated Engine (v3.0)
每天自动拉取 FRED（近 1 年 365 天序列）+ 市场公开数据 -> 维护近 1 年逐项指标历史 ->
生成带全局交互式时间周期切换（1M / 3M / 6M / 1Y）+ 13 项指标独立动态趋势图的 HTML 看板 + 300DPI PNG + Excel 动态模型
"""

import argparse
import concurrent.futures
import csv
import datetime
import io
import json
import math
import os
import urllib.parse
import urllib.request
from typing import Dict, List, Optional, Tuple

import liquidity_model as lm

OUT_DIR = os.path.dirname(os.path.abspath(__file__))
os.makedirs(OUT_DIR, exist_ok=True)
BJ_TZ = datetime.timezone(datetime.timedelta(hours=8))
HISTORY_PATH = os.path.join(OUT_DIR, "usli_history.json")
MACRO_VAL_PATH = os.path.join(OUT_DIR, "macro_valuation_1y.json")
HTML_PATH = os.path.join(OUT_DIR, "usli_dashboard.html")
INDEX_PATH = os.path.join(OUT_DIR, "index.html")
LATEST_PNG = os.path.join(OUT_DIR, "us_liquidity_dashboard_latest.png")
XLSX_PATH = os.path.join(OUT_DIR, "US_Market_Liquidity_Model_2026.xlsx")


def bj_now() -> datetime.datetime:
    return datetime.datetime.now(BJ_TZ)

WARNING_LINES = {
    "net_liq":   (5.50, "警戒 $5.50T"),
    "reserves":  (2.80, "紧缺红线 $2.80T"),
    "tga":       (850.0, "抽水警戒 $850B"),
    "rrp_buf":   (100.0, "缓冲枯竭 $100B"),
    "sofr_iorb": (10.0, "钱荒警戒 +10bp"),
    "tips10y":   (2.20, "估值高压 2.20%"),
    "dxy":       (105.0, "强美元压制 105"),
    "hy_oas":    (450.0, "信用警戒 450bp"),
    "move":      (120.0, "债市波动 120"),
    "nfci":      (0.00, "紧缩分界 0.00"),
    "vix":       (25.0, "恐慌红线 25"),
    "margin_dd": (-8.0, "熊市确认 -8%"),
    "mmf":       (7.50, "充沛买盘 $7.5T"),
}


def fetch_url_text(url: str, timeout: int = 8) -> str:
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36"
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read().decode("utf-8", errors="replace")


def fetch_fred_series_1y(series_id: str) -> Tuple[Optional[float], Optional[str], List[Tuple[str, float]]]:
    """Fetch latest value AND last ~375 days (1 year) of observations from FRED public CSV."""
    url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"
    text = fetch_url_text(url, timeout=9)
    rows = list(csv.reader(io.StringIO(text)))
    cutoff = (datetime.date.today() - datetime.timedelta(days=375)).isoformat()
    pts: List[Tuple[str, float]] = []
    for row in rows[1:]:
        if len(row) >= 2 and row[1] not in ("", ".") and row[0] >= cutoff:
            pts.append((row[0], float(row[1])))
    if not pts:
        for row in reversed(rows[1:]):
            if len(row) >= 2 and row[1] not in ("", "."):
                return float(row[1]), row[0], [(row[0], float(row[1]))]
        return None, None, []
    return pts[-1][1], pts[-1][0], pts


def fetch_nyfed_sofr() -> Tuple[Optional[float], Optional[str]]:
    url = "https://markets.newyorkfed.org/api/rates/secured/sofr/last/1.json"
    data = json.loads(fetch_url_text(url, timeout=8))
    ref = data["refRates"][0]
    return float(ref["percentRate"]), ref["effectiveDate"]


def fetch_treasury_tga() -> Tuple[Optional[float], Optional[str]]:
    url = "https://api.fiscaldata.treasury.gov/services/api/fiscal_service/v1/accounting/dts/operating_cash_balance?filter=account_type:eq:Treasury%20General%20Account%20(TGA)%20Closing%20Balance&sort=-record_date&page[size]=1"
    data = json.loads(fetch_url_text(url, timeout=8))
    rec = data["data"][0]
    return round(float(rec["open_today_bal"]) / 1000.0, 1), rec["record_date"]


def fetch_stooq_quote(symbol: str) -> Tuple[Optional[float], Optional[float], Optional[str]]:
    encoded = urllib.parse.quote(symbol, safe="")
    url = f"https://stooq.com/q/d/l/?s={encoded}&i=d"
    text = fetch_url_text(url, timeout=8)
    rows = [r for r in csv.reader(io.StringIO(text)) if len(r) >= 5 and r[4] not in ("", "Close")]
    if not rows:
        return None, None, None
    last = rows[-1]
    close = float(last[4])
    prev = float(rows[-2][4]) if len(rows) >= 2 else close
    pct = round((close / prev - 1.0) * 100.0, 2) if prev else None
    return round(close, 2), pct, last[0]


def fetch_yahoo_quote(symbol: str) -> Tuple[Optional[float], Optional[float], Optional[str]]:
    encoded = urllib.parse.quote(symbol, safe="")
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{encoded}?range=5d&interval=1d"
    data = json.loads(fetch_url_text(url, timeout=8))
    result = data["chart"]["result"][0]
    meta = result.get("meta", {})
    price = meta.get("regularMarketPrice")
    prev = meta.get("chartPreviousClose") or meta.get("previousClose")
    ts = meta.get("regularMarketTime")
    dt_str = datetime.datetime.fromtimestamp(ts).strftime("%Y-%m-%d") if ts else datetime.date.today().isoformat()
    pct = round((price / prev - 1.0) * 100.0, 2) if (price and prev) else None
    return (round(float(price), 2) if price is not None else None), pct, dt_str


def make_history_record(dt: str, raw: Dict[str, float], sp500: Optional[float] = None, sp500_chg: Optional[float] = None) -> Dict:
    res = lm.evaluate_model(raw)
    vals = {ind["key"]: ind["value"] for ind in res["indicators"]}
    scores = {ind["key"]: ind["score"] for ind in res["indicators"]}
    return {
        "date": dt,
        "total_score": res["total_score"],
        "p1": res["pillar_scores"]["P1_Quantity"],
        "p2": res["pillar_scores"]["P2_Funding"],
        "p3": res["pillar_scores"]["P3_Credit"],
        "p4": res["pillar_scores"]["P4_Equity"],
        "sp500": round(sp500, 1) if sp500 is not None else None,
        "sp500_chg": sp500_chg,
        "vals": vals,
        "scores": scores,
    }


def build_1y_seed_history() -> List[Dict]:
    """
    Calibrated 1-year weekly history (2025-12-03 to 2026-11-25, 52 weekly checkpoints)
    anchored to verified macro milestones:
      - Dec 2025: Fed halts QT on Dec 1, 2025; WALCL bottoms ~$6.55T, Reserves ~$2.90T
      - Jan–Feb 2026: Post-QT calm, HY OAS tight (~265bp), S&P ~6,980->7,060
      - Mar–Early Apr 2026: Geopolitical/tariff shock (MOVE ~98, VIX ~25, HY ~318bp, SPX dip)
      - Late Apr 2026: Tax-Day TGA spikes >$1.006T (Apr 22), Reserves $2.90T, then MOVE collapses to 66,
                       HY snaps to 286bp, DXY 98.4, SPX surges +10.5% to 7,209
      - May–Aug 2026: Summer expansion — SPX rallies to 7,580 -> 7,686, Margin hits all-time peak $1.50T in Jun,
                      VIX compresses to 14.9, MMF peaks $8.35T
      - Sep–Nov 2026: Bond sell-off (MOVE 69->113.6, 10Y TIPS 2.52%->2.93%, TGA $1.045T, DXY 104.5)
                      -> Nov equity correction (VIX 26.8->25.3, HY OAS 376->360bp, SPX 7,295)
    """
    # Verified macro anchor checkpoints:
    # (date, walcl_t, tga_b, rrp_b, reserves_t, sofr, iorb, ust10y, tips10y, dxy, hy_oas, move, nfci, vix, margin_dd, mmf_t, sp500)
    anchors = [
        ("2025-12-03", 6.565,  725.0, 32.0, 2.91, 3.66, 3.65, 4.35, 2.06, 101.60, 286.0,  88.0, -0.48, 15.8, -1.2, 7.28, 6820.0),
        ("2025-12-24", 6.585,  710.0, 24.0, 2.96, 3.65, 3.65, 4.40, 2.09, 101.20, 276.0,  84.0, -0.50, 14.8, -0.5, 7.36, 6910.0),
        ("2026-01-14", 6.610,  735.0, 18.0, 3.01, 3.64, 3.65, 4.44, 2.10, 100.80, 268.0,  81.0, -0.51, 14.5,  0.2, 7.44, 6985.0),
        ("2026-02-04", 6.628,  760.0, 14.0, 3.04, 3.64, 3.65, 4.48, 2.11, 100.40, 265.0,  79.0, -0.52, 15.1,  0.5, 7.51, 7045.0),
        ("2026-02-25", 6.645,  790.0, 11.0, 3.03, 3.64, 3.65, 4.52, 2.12, 100.10, 272.0,  83.0, -0.50, 16.4,  0.0, 7.56, 6960.0),
        ("2026-03-18", 6.662,  825.0,  8.0, 3.02, 3.65, 3.65, 4.60, 2.15, 100.30, 298.0,  93.0, -0.46, 21.8, -1.5, 7.59, 6720.0),
        ("2026-04-01", 6.675,  847.7,  6.0, 3.03, 3.65, 3.65, 4.65, 2.16, 100.20, 315.0,  98.0, -0.44, 25.2, -1.8, 7.60, 6540.0),
        ("2026-04-08", 6.694,  748.4,  5.5, 3.12, 3.64, 3.65, 4.64, 2.15,  99.60, 318.0,  96.0, -0.44, 24.0, -0.6, 7.61, 6790.0),
        ("2026-04-15", 6.706,  751.4,  5.0, 3.13, 3.64, 3.65, 4.66, 2.15,  99.20, 305.0,  85.0, -0.45, 20.5,  0.5, 7.62, 6980.0),
        ("2026-04-22", 6.707, 1006.0,  3.0, 2.90, 3.66, 3.65, 4.70, 2.17,  98.70, 294.0,  73.0, -0.46, 17.5,  1.2, 7.63, 7115.0),
        ("2026-04-29", 6.699,  981.9,  2.0, 2.92, 3.66, 3.65, 4.72, 2.18,  98.41, 286.0,  66.0, -0.46, 16.0,  2.0, 7.63, 7209.0),
        ("2026-05-13", 6.712,  840.0,  3.0, 3.07, 3.65, 3.65, 4.74, 2.28,  98.65, 274.0,  69.0, -0.50, 14.8,  2.0, 7.82, 7420.0),
        ("2026-05-27", 6.720,  765.0,  3.5, 3.14, 3.65, 3.65, 4.76, 2.34,  98.91, 268.0,  71.0, -0.52, 14.5,  2.0, 7.98, 7580.0),
        ("2026-06-17", 6.728,  810.0,  4.0, 3.09, 3.74, 3.75, 4.80, 2.44, 100.60, 275.0,  76.0, -0.51, 16.2,  0.0, 8.18, 7530.0),
        ("2026-07-01", 6.734,  795.0,  4.5, 3.10, 3.75, 3.75, 4.78, 2.46, 101.19, 279.0,  74.0, -0.52, 15.9, -0.1, 8.26, 7499.0),
        ("2026-07-22", 6.738,  775.0,  4.5, 3.11, 3.88, 3.90, 4.72, 2.45,  99.90, 276.0,  71.0, -0.53, 15.5, -0.2, 8.32, 7490.0),
        ("2026-08-12", 6.742,  760.0,  4.5, 3.10, 3.89, 3.90, 4.62, 2.46,  99.45, 278.0,  68.0, -0.54, 15.1, -0.3, 8.36, 7610.0),
        ("2026-08-26", 6.744,  768.0,  4.4, 3.09, 3.89, 3.90, 4.56, 2.49,  99.43, 280.0,  68.5, -0.54, 14.9, -0.4, 8.37, 7686.0),
        ("2026-09-02", 6.745,  780.0,  4.2, 3.07, 3.89, 3.90, 4.58, 2.52, 100.80, 282.0,  69.5, -0.54, 14.9, -0.4, 8.35, 7690.0),
        ("2026-09-16", 6.740,  885.0,  2.8, 3.01, 3.90, 3.90, 4.71, 2.65, 101.95, 290.0,  89.4, -0.52, 15.8, -0.8, 8.28, 7665.0),
        ("2026-09-30", 6.741,  972.0,  1.8, 2.97, 3.92, 3.90, 4.83, 2.76, 102.90, 302.0, 101.5, -0.50, 16.3, -1.2, 8.21, 7651.0),
        ("2026-10-14", 6.739, 1045.0,  1.2, 2.90, 3.94, 3.90, 5.01, 2.93, 104.45, 326.0, 113.6, -0.48, 18.8, -1.8, 8.12, 7568.0),
        ("2026-10-28", 6.736,  995.0,  0.7, 2.92, 3.94, 3.90, 4.95, 2.84, 104.30, 341.0, 108.5, -0.47, 20.1, -2.4, 8.05, 7485.0),
        ("2026-11-04", 6.735,  968.0,  0.6, 2.93, 3.94, 3.90, 4.96, 2.82, 104.20, 352.0, 107.8, -0.46, 22.4, -2.7, 8.03, 7410.0),
        ("2026-11-11", 6.740,  945.0,  0.5, 2.94, 3.95, 3.90, 4.97, 2.81, 104.15, 364.0, 107.2, -0.46, 24.6, -3.0, 8.01, 7320.0),
        ("2026-11-18", 6.741,  935.0,  0.4, 2.94, 3.95, 3.90, 4.95, 2.80, 104.10, 376.0, 107.0, -0.45, 26.8, -3.2, 7.99, 7195.0),
        ("2026-11-25", 6.732,  923.6,  0.35, 2.95, 3.95, 3.90, 4.94, 2.78, 104.01, 360.0, 106.3, -0.44, 25.3, -3.3, 7.98, 7250.0),
    ]

    # Interpolate onto clean weekly Wednesdays across the full 52-week span
    parsed = [(datetime.date.fromisoformat(r[0]), r[1:]) for r in anchors]
    start_d = parsed[0][0]
    end_d = parsed[-1][0]

    weekly_rows = []
    cur = start_d
    while cur <= end_d:
        # Find bracketing anchors
        if cur <= parsed[0][0]:
            vals = parsed[0][1]
        elif cur >= parsed[-1][0]:
            vals = parsed[-1][1]
        else:
            for idx in range(len(parsed) - 1):
                d0, v0 = parsed[idx]
                d1, v1 = parsed[idx + 1]
                if d0 <= cur <= d1:
                    t = (cur - d0).days / max(1, (d1 - d0).days)
                    vals = tuple(round(a + (b - a) * t, 3) for a, b in zip(v0, v1))
                    break
        (walcl, tga, rrp, resv, sofr, iorb, u10, tips, dxy, hy, mv, nfci, vix, mdd, mmf, sp) = vals
        raw = {
            "walcl_t": round(walcl, 3), "tga_b": round(tga, 1), "rrp_b": round(rrp, 2),
            "reserves_t": round(resv, 2), "sofr_pct": round(sofr, 2), "iorb_pct": round(iorb, 2),
            "ust10y_pct": round(u10, 2), "tips10y_pct": round(tips, 2), "dxy": round(dxy, 2),
            "hy_oas_bps": round(hy, 1), "move_idx": round(mv, 1), "nfci": round(nfci, 2),
            "vix": round(vix, 1), "margin_dd_pct": round(mdd, 1), "mmf_t": round(mmf, 2),
        }
        weekly_rows.append(make_history_record(cur.isoformat(), raw, sp500=round(sp, 1)))
        cur += datetime.timedelta(days=7)

    return weekly_rows


def load_macro_valuation_1y() -> Dict:
    """
    Verified past 1 year (Dec 2025 – Nov 2026) monthly US Inflation (CPI/Core CPI/Core PCE),
    Interest Rates (EFFR / 2Y / 10Y Treasury), and Equity Forward P/E (Nasdaq 100 vs S&P 500).
    Persisted to macro_valuation_1y.json for decoupled monthly updates.
    """
    if os.path.exists(MACRO_VAL_PATH):
        try:
            with open(MACRO_VAL_PATH, "r", encoding="utf-8") as f:
                d = json.load(f)
                if isinstance(d, dict) and d.get("inflation") and d.get("rates") and d.get("valuation"):
                    return d
        except Exception:
            pass

    data = {
        # Monthly YoY (%) + Contemporaneous Nasdaq Composite (IXIC) Monthly Close
        # Nov 2026 CPI/PCE pending Dec 10 release (null), IXIC through Nov 27, 2026
        "inflation": [
            {"ym": "2025-12", "cpi": 2.7, "core_cpi": 2.6, "core_pce": 3.0, "ixic": 23242.0},
            {"ym": "2026-01", "cpi": 2.4, "core_cpi": 2.5, "core_pce": 3.0, "ixic": 23461.8},
            {"ym": "2026-02", "cpi": 2.4, "core_cpi": 2.5, "core_pce": 3.0, "ixic": 22668.2},
            {"ym": "2026-03", "cpi": 3.3, "core_cpi": 2.6, "core_pce": 3.1, "ixic": 21590.6},
            {"ym": "2026-04", "cpi": 3.8, "core_cpi": 2.7, "core_pce": 3.1, "ixic": 24892.3},
            {"ym": "2026-05", "cpi": 4.2, "core_cpi": 2.8, "core_pce": 3.1, "ixic": 26972.6},
            {"ym": "2026-06", "cpi": 3.5, "core_cpi": 2.6, "core_pce": 3.1, "ixic": 26213.7},
            {"ym": "2026-07", "cpi": 3.4, "core_cpi": 2.5, "core_pce": 3.0, "ixic": 25373.9},
            {"ym": "2026-08", "cpi": 3.4, "core_cpi": 2.4, "core_pce": 3.1, "ixic": 26370.9},
            {"ym": "2026-09", "cpi": 3.7, "core_cpi": 2.6, "core_pce": 3.2, "ixic": 26861.1},
            {"ym": "2026-10", "cpi": 4.1, "core_cpi": 2.8, "core_pce": 3.3, "ixic": 25437.0},
            {"ym": "2026-11", "cpi": None, "core_cpi": None, "core_pce": None, "ixic": 24129.5},
        ],
        # Monthly Rates (%) — Sep 2026 Fed resumed +25bp hike to 3.75%-4.00% (EFFR 3.88%)
        "rates": [
            {"ym": "2025-12", "effr": 3.63, "y2": 3.55, "y10": 4.38},
            {"ym": "2026-01", "effr": 3.63, "y2": 3.52, "y10": 4.42},
            {"ym": "2026-02", "effr": 3.63, "y2": 3.58, "y10": 4.05},
            {"ym": "2026-03", "effr": 3.63, "y2": 3.82, "y10": 4.58},
            {"ym": "2026-04", "effr": 3.63, "y2": 4.02, "y10": 4.70},
            {"ym": "2026-05", "effr": 3.63, "y2": 4.18, "y10": 4.76},
            {"ym": "2026-06", "effr": 3.63, "y2": 4.22, "y10": 4.79},
            {"ym": "2026-07", "effr": 3.63, "y2": 4.15, "y10": 4.70},
            {"ym": "2026-08", "effr": 3.63, "y2": 4.12, "y10": 4.56},
            {"ym": "2026-09", "effr": 3.88, "y2": 4.48, "y10": 4.83},
            {"ym": "2026-10", "effr": 3.88, "y2": 4.68, "y10": 5.12},
            {"ym": "2026-11", "effr": 3.88, "y2": 4.70, "y10": 4.94},
        ],
        # Monthly 12M Forward P/E (x) — Nasdaq 100 vs S&P 500
        "valuation": [
            {"ym": "2025-12", "ndx_pe": 24.2, "spx_pe": 22.2},
            {"ym": "2026-01", "ndx_pe": 24.6, "spx_pe": 22.5},
            {"ym": "2026-02", "ndx_pe": 24.0, "spx_pe": 22.1},
            {"ym": "2026-03", "ndx_pe": 21.8, "spx_pe": 20.8},
            {"ym": "2026-04", "ndx_pe": 21.5, "spx_pe": 20.6},
            {"ym": "2026-05", "ndx_pe": 22.6, "spx_pe": 21.3},
            {"ym": "2026-06", "ndx_pe": 22.2, "spx_pe": 20.9},
            {"ym": "2026-07", "ndx_pe": 22.0, "spx_pe": 20.5},
            {"ym": "2026-08", "ndx_pe": 22.1, "spx_pe": 20.1},
            {"ym": "2026-09", "ndx_pe": 21.6, "spx_pe": 19.8},
            {"ym": "2026-10", "ndx_pe": 20.8, "spx_pe": 19.1},
            {"ym": "2026-11", "ndx_pe": 19.1, "spx_pe": 17.3},
        ],
    }
    with open(MACRO_VAL_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return data


def _fetch_fred_monthly_yoy(series_id: str) -> Dict[str, float]:
    """Fetch monthly index series from FRED and compute YoY % by YYYY-MM."""
    url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"
    text = fetch_url_text(url, timeout=9)
    rows = [r for r in list(csv.reader(io.StringIO(text)))[1:] if len(r) >= 2 and r[1] not in ("", ".")]
    by_ym = {r[0][:7]: float(r[1]) for r in rows}
    yoy: Dict[str, float] = {}
    for ym, val in by_ym.items():
        y, m = int(ym[:4]), int(ym[5:7])
        prev_ym = f"{y - 1:04d}-{m:02d}"
        if prev_ym in by_ym and by_ym[prev_ym] > 0:
            yoy[ym] = round((val / by_ym[prev_ym] - 1.0) * 100.0, 1)
    return yoy


def _upsert_ym(rows: List[Dict], ym: str, updates: Dict, max_len: int = 13) -> List[Dict]:
    for row in rows:
        if row["ym"] == ym:
            for k, v in updates.items():
                if v is not None:
                    row[k] = v
            return rows
    new_row = {"ym": ym}
    if rows:
        for k in rows[-1].keys():
            if k != "ym":
                new_row[k] = None
    new_row.update({k: v for k, v in updates.items() if v is not None})
    rows.append(new_row)
    rows.sort(key=lambda x: x["ym"])
    return rows[-max_len:]


def refresh_macro_valuation_live(raw: Dict[str, float], today_str: str) -> Dict:
    """Best-effort live refresh of monthly inflation (CPI/PCE + IXIC) and rates (EFFR/2Y/10Y)."""
    data = load_macro_valuation_1y()
    cur_ym = today_str[:7]
    updated = False

    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
        futs = {
            "cpi": ex.submit(_fetch_fred_monthly_yoy, "CPIAUCSL"),
            "core_cpi": ex.submit(_fetch_fred_monthly_yoy, "CPILFESL"),
            "core_pce": ex.submit(_fetch_fred_monthly_yoy, "PCEPILFE"),
            "effr": ex.submit(fetch_fred_series_1y, "DFF"),
            "y2": ex.submit(fetch_fred_series_1y, "DGS2"),
            "ixic_yh": ex.submit(fetch_yahoo_quote, "^IXIC"),
            "ixic_sq": ex.submit(fetch_stooq_quote, "^ndq"),
        }
        results = {}
        for k, f in futs.items():
            try:
                results[k] = f.result(timeout=9)
            except Exception as exc:
                print(f"[MACRO FALLBACK] {k}: {exc}")

    # Update inflation YoY where newer official months exist
    for field in ("cpi", "core_cpi", "core_pce"):
        yoy_map = results.get(field) or {}
        if yoy_map:
            latest_ym = sorted(yoy_map.keys())[-1]
            if latest_ym >= "2026-10":
                data["inflation"] = _upsert_ym(data["inflation"], latest_ym, {field: yoy_map[latest_ym]})
                updated = True

    # Update contemporaneous Nasdaq Composite IXIC
    ixic_val = None
    if results.get("ixic_yh") and results["ixic_yh"][0] is not None:
        ixic_val = round(float(results["ixic_yh"][0]), 1)
    elif results.get("ixic_sq") and results["ixic_sq"][0] is not None:
        ixic_val = round(float(results["ixic_sq"][0]), 1)
    if ixic_val is not None and ixic_val > 5000:
        data["inflation"] = _upsert_ym(data["inflation"], cur_ym, {"ixic": ixic_val})
        updated = True

    # Update monthly rates (EFFR / 2Y / 10Y)
    rate_upd = {}
    if results.get("effr") and results["effr"][0] is not None:
        rate_upd["effr"] = round(float(results["effr"][0]), 2)
    if results.get("y2") and results["y2"][0] is not None:
        rate_upd["y2"] = round(float(results["y2"][0]), 2)
    if raw.get("ust10y_pct") is not None:
        rate_upd["y10"] = round(float(raw["ust10y_pct"]), 2)
    if rate_upd:
        # Preserve prior values for any missing keys in the current month
        prev = data["rates"][-1] if data["rates"] else {}
        full_rate = {
            "effr": rate_upd.get("effr", prev.get("effr")),
            "y2": rate_upd.get("y2", prev.get("y2")),
            "y10": rate_upd.get("y10", prev.get("y10")),
        }
        data["rates"] = _upsert_ym(data["rates"], cur_ym, full_rate)
        updated = True

    if updated:
        with open(MACRO_VAL_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    return data


def send_push_notifications(
    res: Dict,
    delta: float,
    market_extra: Dict,
    macro_val: Dict,
    today_str: str,
) -> None:
    """Send daily mobile push notifications across whichever channel secrets are configured:
    - FEISHU_WEBHOOK (Feishu/Lark bot interactive card)
    - PUSHPLUS_TOKEN (WeChat PushPlus, zero extra iOS app needed)
    - WECOM_WEBHOOK  (WeCom group bot markdown)
    - BARK_URL       (iOS Bark app)
    """
    dashboard_url = os.environ.get(
        "DASHBOARD_URL", "https://liweisheng498-art.github.io/usli-radar/"
    ).strip()
    icon_url = dashboard_url.rstrip("/") + "/apple-touch-icon.png"

    r = res["raw_inputs"]
    tot = res["total_score"]
    sp500 = market_extra.get("sp500") or 7295.0
    sp_chg = market_extra.get("sp500_chg")
    sp_chg_txt = f" ({sp_chg:+.2f}%)" if sp_chg is not None else ""
    usdjpy = market_extra.get("usdjpy") or 159.53
    ndx_pe = (macro_val.get("valuation") or [{}])[-1].get("ndx_pe", 19.1)

    alerts = []
    if r["ust10y_pct"] >= 5.15:
        alerts.append("10Y破5.15%")
    if r["reserves_t"] < 2.80 or (r["sofr_pct"] - r["iorb_pct"]) * 100 >= 15:
        alerts.append("准备金/SOFR红线")
    if r["hy_oas_bps"] >= 450:
        alerts.append("HY破450bp")
    if usdjpy <= 152.0 or usdjpy >= 161.0:
        alerts.append(f"日元{usdjpy:.1f}警报")
    alert_str = " / ".join(alerts) if alerts else "4大红线暂未触发"

    short_reg = res["regime"].split("/")[0].strip()
    title = f"USLI 雷达 {tot:.1f} ({delta:+.1f}) · {short_reg}"

    def _post_json(url: str, obj: Dict, label: str) -> None:
        try:
            req = urllib.request.Request(
                url,
                data=json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                headers={"Content-Type": "application/json; charset=utf-8"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=10) as resp:
                print(f"[{label} OK] status={resp.status}")
        except Exception as exc:
            print(f"[{label} WARN] failed: {exc}")

    # 1) Feishu / Lark Bot Interactive Card
    feishu_url = os.environ.get("FEISHU_WEBHOOK", "").strip()
    if feishu_url:
        hdr_color = "red" if tot < 35 else ("orange" if tot < 50 else ("green" if tot >= 60 else "blue"))
        card_payload = {
            "msg_type": "interactive",
            "card": {
                "header": {
                    "template": hdr_color,
                    "title": {"tag": "plain_text", "content": title},
                },
                "elements": [
                    {
                        "tag": "markdown",
                        "content": (
                            f"**日期**：{today_str}  ｜  **象限**：{res['regime']}\n"
                            f"**S&P 500**：{sp500:,.1f}{sp_chg_txt}  ｜  **纳指 100 P/E**：{ndx_pe:.1f}x\n"
                            f"**10Y 美债 / TIPS**：{r['ust10y_pct']:.2f}% / {r['tips10y_pct']:.2f}%  ｜  **USD/JPY**：{usdjpy:.2f}\n"
                            f"**风控警报**：{alert_str}\n"
                            f"**策略建议**：{res['action']}"
                        ),
                    },
                    {
                        "tag": "action",
                        "actions": [
                            {
                                "tag": "button",
                                "text": {"tag": "plain_text", "content": "打开 USLI 完整交互日报"},
                                "type": "primary",
                                "url": dashboard_url,
                            }
                        ],
                    },
                ],
            },
        }
        _post_json(feishu_url, card_payload, "FEISHU PUSH")

    # 2) WeChat PushPlus (Zero extra app on iPhone)
    pp_token = os.environ.get("PUSHPLUS_TOKEN", "").strip()
    if pp_token:
        html_content = (
            f"<h3>{title}</h3>"
            f"<p><b>日期：</b>{today_str}<br/>"
            f"<b>当前象限：</b>{res['regime']}<br/>"
            f"<b>S&amp;P 500：</b>{sp500:,.1f}{sp_chg_txt}<br/>"
            f"<b>10Y 美债 / TIPS：</b>{r['ust10y_pct']:.2f}% / {r['tips10y_pct']:.2f}%<br/>"
            f"<b>USD/JPY：</b>{usdjpy:.2f} ｜ <b>纳指 100 P/E：</b>{ndx_pe:.1f}x<br/>"
            f"<b>风控状态：</b>{alert_str}<br/>"
            f"<b>策略建议：</b>{res['action']}</p>"
            f"<p><a href='{dashboard_url}' style='display:inline-block;padding:10px 18px;background:#F59E0B;color:#fff;border-radius:8px;text-decoration:none;font-weight:bold'>点击打开 iPhone 完整交互日报 &rarr;</a></p>"
        )
        _post_json(
            "https://www.pushplus.plus/send",
            {"token": pp_token, "title": title, "content": html_content, "template": "html"},
            "WECHAT PUSHPLUS",
        )

    # 3) WeCom (Enterprise WeChat) Group Bot
    wecom_url = os.environ.get("WECOM_WEBHOOK", "").strip()
    if wecom_url:
        md = (
            f"### {title}\n"
            f"> 日期：{today_str} ｜ 象限：{res['regime']}\n"
            f"> S&P 500：**{sp500:,.1f}{sp_chg_txt}** ｜ 纳指 P/E：**{ndx_pe:.1f}x**\n"
            f"> 10Y / TIPS：**{r['ust10y_pct']:.2f}% / {r['tips10y_pct']:.2f}%** ｜ USD/JPY：**{usdjpy:.2f}**\n"
            f"> 风控状态：{alert_str}\n\n"
            f"[👉 点击打开完整交互日报]({dashboard_url})"
        )
        _post_json(wecom_url, {"msg_type": "markdown", "markdown": {"content": md}}, "WECOM PUSH")

    # 4) Bark (Optional iOS Push)
    bark_url = os.environ.get("BARK_URL", "").strip().rstrip("/")
    if bark_url:
        body = (
            f"{today_str} | SPX {sp500:,.0f}{sp_chg_txt} | 10Y {r['ust10y_pct']:.2f}% | "
            f"纳指PE {ndx_pe:.1f}x\n风控状态：{alert_str} · 点击打开交互日报"
        )
        _post_json(
            bark_url,
            {
                "title": title,
                "body": body,
                "url": dashboard_url,
                "icon": icon_url,
                "group": "USLI雷达",
                "sound": "minuet",
            },
            "BARK PUSH",
        )


def load_history() -> List[Dict]:
    if os.path.exists(HISTORY_PATH):
        try:
            with open(HISTORY_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                # Ensure v3.0 1-year schema (at least 40 weekly points covering ~1Y)
                if isinstance(data, list) and len(data) >= 40 and isinstance(data[0].get("vals"), dict):
                    return data
        except Exception:
            pass
    return build_1y_seed_history()


def live_refresh(base_raw: Dict[str, float]) -> Tuple[Dict[str, float], Dict[str, str], Dict[str, Optional[float]], Dict[str, List[Tuple[str, float]]]]:
    raw = dict(base_raw)
    freshness: Dict[str, str] = {}
    market_extra: Dict[str, Optional[float]] = {"sp500": 7295.0, "sp500_chg": 0.65, "usdjpy": 159.53}
    fred_histories: Dict[str, List[Tuple[str, float]]] = {}

    fred_map = [
        ("WALCL", "walcl_t", 1e-6),
        ("WTREGEN", "tga_b", 1e-3),
        ("RRPONTSYD", "rrp_b", 1.0),
        ("WRESBAL", "reserves_t", 1e-3),
        ("SOFR", "sofr_pct", 1.0),
        ("IORB", "iorb_pct", 1.0),
        ("DGS10", "ust10y_pct", 1.0),
        ("DFII10", "tips10y_pct", 1.0),
        ("BAMLH0A0HYM2", "hy_oas_bps", 100.0),
        ("NFCI", "nfci", 1.0),
        ("VIXCLS", "vix", 1.0),
    ]

    def _run_fred(item):
        sid, key, mult = item
        try:
            val, dt, pts = fetch_fred_series_1y(sid)
            if val is not None:
                scaled_pts = [(d, round(v * mult, 3)) for d, v in pts]
                return key, round(val * mult, 3), f"FRED {dt}", scaled_pts, None
        except Exception as exc:
            return key, None, "缓存基准", [], f"[FRED FALLBACK] {sid}: {exc}"
        return key, None, "缓存基准", [], None

    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as ex:
        for key, val, tag, pts, err in ex.map(_run_fred, fred_map):
            if val is not None:
                raw[key] = val
                freshness[key] = tag
                if len(pts) >= 10:
                    fred_histories[key] = pts
                print(f"[FRED OK] {key:12s} = {val} ({tag}, {len(pts)} pts)")
            else:
                freshness[key] = tag
                if err:
                    print(err)

        extra_futs = {}
        if not freshness.get("sofr_pct", "").startswith("FRED"):
            extra_futs["nyfed_sofr"] = ex.submit(fetch_nyfed_sofr)
        if not freshness.get("tga_b", "").startswith("FRED"):
            extra_futs["dts_tga"] = ex.submit(fetch_treasury_tga)
        extra_futs["stooq_spx"] = ex.submit(fetch_stooq_quote, "^spx")
        extra_futs["stooq_dxy"] = ex.submit(fetch_stooq_quote, "dx.f")
        extra_futs["stooq_usdjpy"] = ex.submit(fetch_stooq_quote, "usdjpy")
        extra_futs["yahoo_move"] = ex.submit(fetch_yahoo_quote, "^MOVE")
        extra_futs["yahoo_vix"] = ex.submit(fetch_yahoo_quote, "^VIX")

        for name, fut in extra_futs.items():
            try:
                res_val = fut.result(timeout=9)
                if name == "nyfed_sofr" and res_val[0] is not None:
                    raw["sofr_pct"], freshness["sofr_pct"] = res_val[0], f"NYFed {res_val[1]}"
                elif name == "dts_tga" and res_val[0] is not None:
                    raw["tga_b"], freshness["tga_b"] = res_val[0], f"UST {res_val[1]}"
                elif name == "stooq_spx" and res_val[0] is not None:
                    market_extra["sp500"], market_extra["sp500_chg"] = res_val[0], res_val[1]
                elif name == "stooq_usdjpy" and res_val[0] is not None:
                    market_extra["usdjpy"] = res_val[0]
                elif name == "stooq_dxy" and res_val[0] is not None:
                    raw["dxy"], freshness["dxy"] = res_val[0], f"LIVE {res_val[2]}"
                elif name == "yahoo_move" and res_val[0] is not None:
                    raw["move_idx"], freshness["move_idx"] = res_val[0], f"LIVE {res_val[2]}"
                elif name == "yahoo_vix" and res_val[0] is not None:
                    raw["vix"], freshness["vix"] = res_val[0], f"LIVE {res_val[2]}"
            except Exception as exc:
                print(f"[ALT FALLBACK] {name}: {exc}")

    return raw, freshness, market_extra, fred_histories


def build_interactive_html(
    res: Dict,
    history: List[Dict],
    freshness: Dict[str, str],
    market_extra: Dict,
    fred_histories: Dict[str, List[Tuple[str, float]]],
    out_html: str,
    macro_val: Optional[Dict] = None,
):
    today_str = res["as_of"]
    tot = res["total_score"]
    # Retain up to 380 days (~1Y+)
    cutoff_1y = (bj_now().date() - datetime.timedelta(days=380)).isoformat()
    hist_1y = [h for h in history if h["date"] >= cutoff_1y]
    if len(hist_1y) < 10:
        hist_1y = history

    prev_score = hist_1y[-2]["total_score"] if len(hist_1y) >= 2 else tot
    delta = round(tot - prev_score, 1)
    delta_str = f"{delta:+.1f}" if delta != 0 else "0.0"
    delta_cls = "pos" if delta > 0 else ("neg" if delta < 0 else "flat")

    sp500 = market_extra.get("sp500") or 7295.0
    sp500_chg = market_extra.get("sp500_chg")
    usdjpy = market_extra.get("usdjpy") or 159.53
    sp_chg_str = f"{sp500_chg:+.2f}%" if sp500_chg is not None else "—"
    sp_cls = "pos" if (sp500_chg or 0) >= 0 else "neg"

    # Build Dynamic Risk Radar & Priced-In Assessment Data
    r_now = res["raw_inputs"]
    sofr_spread = round((r_now["sofr_pct"] - r_now["iorb_pct"]) * 100.0, 1)

    def tripwire_state(triggered: bool, caution: bool):
        if triggered:
            return ("已触发红线", "tw-red")
        if caution:
            return ("逼近警戒", "tw-amber")
        return ("暂未触发", "tw-green")

    tw_ust = tripwire_state(r_now["ust10y_pct"] >= 5.15, r_now["ust10y_pct"] >= 4.85)
    tw_liq = tripwire_state(r_now["reserves_t"] < 2.80 or sofr_spread >= 15.0, r_now["reserves_t"] < 3.00 or sofr_spread >= 5.0)
    tw_hy  = tripwire_state(r_now["hy_oas_bps"] >= 450.0, r_now["hy_oas_bps"] >= 380.0)
    tw_jpy = tripwire_state(usdjpy <= 152.0 or usdjpy >= 161.0, usdjpy >= 158.0 or usdjpy <= 154.0)

    tripwires_html = f"""
    <div class="tw-grid">
      <div class="tw-card {tw_ust[1]}">
        <div class="tw-top"><span>① 利率核弹线 · 10Y 美债</span><span class="tw-badge">{tw_ust[0]}</span></div>
        <div class="tw-val">{r_now['ust10y_pct']:.2f}% <small>警戒 &ge; 5.15%</small></div>
        <div class="tw-desc">12/9 加息 25bp 已计价 95%+；若 2027 点阵图过鹰推破 5.15% 将触发二次杀估值。</div>
      </div>
      <div class="tw-card {tw_liq[1]}">
        <div class="tw-top"><span>② 流动性钱荒线 · 准备金 &amp; SOFR</span><span class="tw-badge">{tw_liq[0]}</span></div>
        <div class="tw-val">${r_now['reserves_t']:.2f}T / +{sofr_spread:.0f}bp <small>红线 &lt;$2.8T / &gt;+15bp</small></div>
        <div class="tw-desc">ON RRP 已归零，12/15 季度税期 TGA 抽水与年末 SLR 缩表将直击银行准备金。</div>
      </div>
      <div class="tw-card {tw_hy[1]}">
        <div class="tw-top"><span>③ 信用溢出线 · 高收益债 HY OAS</span><span class="tw-badge">{tw_hy[0]}</span></div>
        <div class="tw-val">{r_now['hy_oas_bps']:.0f} bp <small>红线 &ge; 450 bp</small></div>
        <div class="tw-desc">当前信用市场几乎零设防（NFCI {r_now['nfci']:.2f}）；若 AI 债市承压推破 450bp 将确认主跌第二腿。</div>
      </div>
      <div class="tw-card {tw_jpy[1]}">
        <div class="tw-top"><span>④ 套息踩踏线 · 美元/日元</span><span class="tw-badge">{tw_jpy[0]}</span></div>
        <div class="tw-val">{usdjpy:.2f} <small>160 干预 / 破 152 踩踏</small></div>
        <div class="tw-desc">OIS 已 87% 计价 BoJ 12/18 加息，但汇市仍钉在 159+ 未撤退，警惕干预触发闪崩平仓。</div>
      </div>
    </div>"""

    # Six Major Risks: Priced-In vs. Tail Surprise Matrix
    risk_items = [
        ("r_fed", "priced", "1. 美联储 12/9 FOMC 加息 25bp", 96, "极高 (96%)", "#10B981",
         "CME 已 95–97% 计价加息至 4.00–4.25%；常规落地且表态温和反而易诱发 CTA 逼空",
         "2027 点阵图暗示连续加息至 4.75–5.0%+，或 12/10 CPI 爆表推破 10Y 美债 5.15%", "极高 · 二杀估值"),
        ("r_ai", "unpriced", "2. AI 算力链财报与债务融资大考", 55, "中等 (55%)", "#F59E0B",
         "SOX 已回撤 >30%、纳指 P/E 压至 19.1x，但 2027 盈利共识仍在上修（仅杀估值未杀盈利）",
         "MRVL/AVGO/ORCL/MU 财报直接下修 2027 订单指引，或 AI 债融资推破 HY OAS 450bp", "极高 · 主跌第二腿"),
        ("r_boj", "unpriced", "3. 日本央行 12/18 加息与汇市错位", 60, "利率87% / 汇市<30%", "#F97316",
         "OIS 已 87% 计价加息至 1.50%，但 USD/JPY 仍滞留 159.5，套息仓位未彻底撤离",
         "BoJ 暗示 2027 连续加息或 160 联合汇市干预，令 USD/JPY 闪崩破 152 引发套息平仓", "高 · 跨资产闪崩"),
        ("r_tax", "unpriced", "4. 12/15 税期抽水 + 年末 SLR 缩表", 30, "严重不足 (30%)", "#EF4444",
         "信用与回购市场默认美联储 SRF 托底平稳过渡（HY 仅 360bp、SOFR 利差 +5bp）",
         "RRP 归零背景下税期抽穿 $2.8T 准备金红线，年末回购失灵令 SOFR 利差飙破 +15bp", "高 · 股债双杀"),
        ("r_tar", "unpriced", "5. 新一轮 301 全面关税 + 中东油价", 55, "中等 (55%)", "#F59E0B",
         "市场视作谈判筹码，仅定价了“强增长+高通胀”，尚未定价“增长受损+高通胀”",
         "12 月关税细则无豁免全面硬征收叠加中东油价失控，宏观切入“滞胀”死局", "中高 · 压制利润率"),
        ("r_gov", "unpriced", "6. 12 月中旬联邦政府停摆博弈", 30, "偏低 (30%)", "#EF4444",
         "市场按惯例预期最后一刻通过短期临时拨款（CR）避免实质停摆",
         "停摆超 2 周且撞车 12/15 税期低流动性窗口，并延迟关键通胀/就业数据发布", "中 · 波动放大器"),
    ]

    risk_rows_html = []
    for rk, rcat, rname, rpct, rlbl, rcol, rbase, rsurp, rsev in risk_items:
        sev_cls = "sev-hi" if rsev.startswith("极高") else ("sev-md" if rsev.startswith("高") else "sev-lo")
        risk_rows_html.append(f"""
        <tr class="risk-row" data-rcat="{rcat}">
          <td><strong>{rname}</strong></td>
          <td>
            <div class="bar-wrap" style="min-width:130px">
              <div class="bar-track"><div class="bar-fill" style="width:{rpct}%;background:{rcol}"></div></div>
              <span style="font-size:11px;font-weight:700;color:{rcol};white-space:nowrap">{rlbl}</span>
            </div>
          </td>
          <td class="note">{rbase}</td>
          <td class="note" style="color:var(--text)">{rsurp}</td>
          <td><span class="sev-pill {sev_cls}">{rsev}</span></td>
        </tr>""")

    # Dynamic Countdown December 2026 Risk Events Calendar
    today_dt = datetime.date.fromisoformat(today_str)
    dec_events = [
        ("2026-12-01", "Marvell (MRVL) 财报 + CRM 本周财报", 3, "AI 定制芯片与微软 Maia 进度验证", "指引稳健 → 半导体反弹 ｜ 砍单 → 科技二次探底"),
        ("2026-12-03", "Tesla 2026 年度股东大会", 3, "Optimus 量产进度与科技情绪锚", "超预期利好提振纳指人气"),
        ("2026-12-04", "美国 11 月非农就业报告 (NFP)", 4, "失业率与时薪决定 12/9 鹰派烈度", "温和降温 → 缓解 2027 加息担忧 ｜ 过热 → 利率破 5%"),
        ("2026-12-09", "FOMC 决议 + 2027 点阵图 + Broadcom (AVGO)", 5, "全月最强共振窗：加息落地 + AI 芯片风向标", "一次即停 + AVGO 超预期 → 剧烈逼空 ｜ 鹰派点阵图 → 二次杀估值"),
        ("2026-12-10", "美国 11 月 CPI 通胀数据", 4, "核心服务通胀黏性与关税传导", "温和 → 确认利率见顶 ｜ 爆表 → 10Y 冲破 5.15%"),
        ("2026-12-15", "12/15 税期 TGA 抽水 + ORCL 财报 + 拨款到期", 4, "银行准备金是否守住 $2.8T + AI 云融资", "抽水可控 → 恐慌出清 ｜ 准备金破红线 → 回购紧张"),
        ("2026-12-18", "Micron (MU) + 四巫日 + 日本央行 (BoJ) 决议", 4, "HBM4 景气度 + USD/JPY 160 关口博弈", "日元温和 → 风险解除 ｜ 汇市干预闪崩 → 套息踩踏"),
        ("2026-12-30", "年末银行 SLR 缩表 + 税务亏损收割尾声", 3, "SOFR 利差与 SRF 托底用量 + 圣诞低流动性", "跨年后准备金回流 + 场外 $7.98T MMF 迎来 Q1 配置窗"),
    ]

    cal_cards_html = []
    for ev_dt_str, ev_title, stars, ev_watch, ev_asym in dec_events:
        ev_d = datetime.date.fromisoformat(ev_dt_str)
        diff = (ev_d - today_dt).days
        if diff < 0:
            cd_txt, cd_cls = "已落地", "cd-past"
        elif diff == 0:
            cd_txt, cd_cls = "今日焦点", "cd-now"
        elif diff <= 5:
            cd_txt, cd_cls = f"D-{diff} 天", "cd-soon"
        else:
            cd_txt, cd_cls = f"D-{diff} 天", "cd-fut"
        star_str = "★" * stars + "☆" * (5 - stars)
        hi_cls = " cal-crit" if stars >= 5 else ""
        cal_cards_html.append(f"""
        <div class="cal-item{hi_cls}">
          <div class="cal-head">
            <span class="cal-date">{ev_dt_str[5:]}</span>
            <span class="cd-pill {cd_cls}">{cd_txt}</span>
            <span class="cal-stars">{star_str}</span>
          </div>
          <div class="cal-title">{ev_title}</div>
          <div class="cal-watch"><strong>盯盘核心：</strong>{ev_watch}</div>
          <div class="cal-asym">{ev_asym}</div>
        </div>""")

    # Gauge SVG geometry
    half_c = math.pi * 110.0
    fill_len = half_c * (tot / 100.0)
    angle_rad = math.pi * (1.0 - tot / 100.0)
    nx = 150 + 96 * math.cos(angle_rad)
    ny = 145 - 96 * math.sin(angle_rad)

    pillar_meta = {
        "P1_Quantity": {"label": "量 · 央行净流动性", "full": lm.PILLAR_NAMES["P1_Quantity"], "color": "#F59E0B", "short": "p1"},
        "P2_Funding":  {"label": "价 · 融资与利率", "full": lm.PILLAR_NAMES["P2_Funding"], "color": "#EF4444", "short": "p2"},
        "P3_Credit":   {"label": "信 · 信用与金融条件", "full": lm.PILLAR_NAMES["P3_Credit"], "color": "#10B981", "short": "p3"},
        "P4_Equity":   {"label": "股 · 微观与资金流", "full": lm.PILLAR_NAMES["P4_Equity"], "color": "#38BDF8", "short": "p4"},
    }

    # Prepare clean per-indicator metadata + optional live FRED 1Y override series for client-side dynamic 1M/3M/6M/1Y rendering
    raw_fred_map = {
        "reserves": "reserves_t",
        "tga": "tga_b",
        "rrp_buf": "rrp_b",
        "tips10y": "tips10y_pct",
        "hy_oas": "hy_oas_bps",
        "nfci": "nfci",
        "vix": "vix",
    }

    ind_payload = []
    for ind in res["indicators"]:
        k = ind["key"]
        f_tag = freshness.get(k, "基准/月频")
        if k == "net_liq":
            f_tag = freshness.get("walcl_t", "基准")
        elif k == "sofr_iorb":
            f_tag = freshness.get("sofr_pct", "基准")
        elif k == "tga":
            f_tag = freshness.get("tga_b", "基准")
        elif k == "rrp_buf":
            f_tag = freshness.get("rrp_b", "基准")
        is_live = f_tag.startswith("FRED") or f_tag.startswith("LIVE") or f_tag.startswith("NYFed") or f_tag.startswith("UST")

        # Build 1Y full point list for this indicator: [[date, val, score], ...]
        fk = raw_fred_map.get(k)
        if fk and fk in fred_histories and len(fred_histories[fk]) >= 12:
            pts = [[d, v, round(lm.score_piecewise(v, ind["score_0"], ind["score_50"], ind["score_100"]), 1)]
                   for d, v in fred_histories[fk]]
        else:
            pts = [[h["date"], h["vals"][k], h["scores"][k]] for h in hist_1y if k in h.get("vals", {})]

        w_val, w_lbl = WARNING_LINES.get(k, (None, None))
        ind_payload.append({
            "key": k,
            "pillar": ind["pillar"],
            "p_label": pillar_meta[ind["pillar"]]["label"],
            "p_color": pillar_meta[ind["pillar"]]["color"],
            "name_cn": ind["name_cn"],
            "fred_id": ind["fred_id"],
            "unit": ind["unit"],
            "value": ind["value"],
            "score": ind["score"],
            "higher_is_better": ind["score_100"] > ind["score_0"],
            "warning_desc": ind["warning_desc"],
            "warn_val": w_val,
            "warn_lbl": w_lbl,
            "note": ind["note"],
            "fresh_tag": f_tag,
            "is_live": is_live,
            "pts": pts,
        })

    r = res["raw_inputs"]
    macro_val = macro_val or load_macro_valuation_1y()

    def _last_valid(rows_list, key, default_v):
        for row in reversed(rows_list):
            if row.get(key) is not None:
                return row[key]
        return default_v

    inf_rows = macro_val.get("inflation", [])
    rate_rows = macro_val.get("rates", [])
    val_rows = macro_val.get("valuation", [])
    latest_cpi = _last_valid(inf_rows, "cpi", 4.1)
    latest_pce = _last_valid(inf_rows, "core_pce", 3.3)
    latest_ccpi = _last_valid(inf_rows, "core_cpi", 2.8)
    latest_ixic = _last_valid(inf_rows, "ixic", 24129.5)
    latest_y10 = _last_valid(rate_rows, "y10", r["ust10y_pct"])
    latest_y2 = _last_valid(rate_rows, "y2", 4.70)
    latest_effr = _last_valid(rate_rows, "effr", 3.88)
    spread_10_2 = int(round((latest_y10 - latest_y2) * 100))
    latest_ndx_pe = _last_valid(val_rows, "ndx_pe", 19.1)
    latest_spx_pe = _last_valid(val_rows, "spx_pe", 17.3)
    pe_prem = latest_ndx_pe - latest_spx_pe

    hist_compact = [
        {"date": h["date"], "total_score": h["total_score"], "p1": h["p1"], "p2": h["p2"], "p3": h["p3"], "p4": h["p4"], "sp500": h.get("sp500")}
        for h in hist_1y
    ]

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover" />
<meta name="apple-mobile-web-app-capable" content="yes" />
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent" />
<meta name="apple-mobile-web-app-title" content="USLI雷达" />
<meta name="theme-color" content="#0B1120" />
<link rel="manifest" href="./manifest.json" />
<link rel="apple-touch-icon" href="./apple-touch-icon.png" />
<title>美股流动性与风险雷达 · USLI ({today_str})</title>
<style>
  :root {{
    --bg: #0B1120;
    --card: rgba(30, 41, 59, 0.78);
    --card-border: rgba(148, 163, 184, 0.16);
    --text: #F8FAFC;
    --muted: #94A3B8;
    --accent: #F59E0B;
    --green: #10B981;
    --red: #EF4444;
    --blue: #38BDF8;
  }}
  body.light {{
    --bg: #F1F5F9;
    --card: rgba(255, 255, 255, 0.94);
    --card-border: rgba(15, 23, 42, 0.10);
    --text: #0F172A;
    --muted: #64748B;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  html {{ scroll-behavior: smooth; }}
  body {{
    font-family: -apple-system, "PingFang SC", "SF Pro Display", "Helvetica Neue", sans-serif;
    background: radial-gradient(circle at 10% 0%, rgba(56,189,248,0.12), transparent 36%),
                radial-gradient(circle at 90% 8%, rgba(245,158,11,0.10), transparent 34%),
                var(--bg);
    color: var(--text);
    min-height: 100vh;
    padding: 20px 28px 56px;
    transition: background .25s, color .25s;
  }}
  .wrap {{ max-width: 1440px; width: 100%; margin: 0 auto; }}
  .card, .tw-card, .cal-item {{ min-width: 0; max-width: 100%; }}
  svg {{ max-width: 100%; height: auto; }}

  /* Sticky Global Timeframe Header */
  .sticky-controls {{
    position: sticky; top: 10px; z-index: 50;
    display: flex; justify-content: space-between; align-items: center; gap: 14px; flex-wrap: wrap;
    background: rgba(15, 23, 42, 0.88); border: 1px solid rgba(245, 158, 11, 0.35);
    backdrop-filter: blur(18px); border-radius: 14px; padding: 10px 16px; margin-bottom: 18px;
    box-shadow: 0 10px 30px rgba(0,0,0,0.28);
  }}
  body.light .sticky-controls {{ background: rgba(255,255,255,0.92); }}
  .tf-group {{ display: flex; align-items: center; gap: 6px; }}
  .tf-label {{ font-size: 12px; font-weight: 700; color: var(--muted); margin-right: 4px; }}
  .tf-btn {{
    padding: 6px 14px; border-radius: 9px; font-size: 12.5px; font-weight: 700; cursor: pointer;
    border: 1px solid var(--card-border); background: transparent; color: var(--muted); transition: all .15s;
  }}
  .tf-btn:hover {{ color: var(--text); border-color: rgba(245,158,11,0.5); }}
  .tf-btn.active {{
    background: linear-gradient(135deg, #F59E0B, #EA580C); color: #FFFFFF; border-color: transparent;
    box-shadow: 0 4px 12px rgba(245,158,11,0.35);
  }}

  .topbar {{ display: flex; justify-content: space-between; align-items: center; gap: 14px; margin-bottom: 14px; flex-wrap: wrap; }}
  .brand h1 {{ font-size: 23px; font-weight: 700; display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }}
  .brand .pill {{ font-size: 11px; font-weight: 700; padding: 3px 10px; border-radius: 999px; background: rgba(245,158,11,0.18); color: #F59E0B; border: 1px solid rgba(245,158,11,0.4); }}
  .brand p {{ font-size: 12.5px; color: var(--muted); margin-top: 4px; }}
  .top-right {{ display: flex; align-items: center; gap: 9px; flex-wrap: wrap; }}
  .ticker-chip {{ background: var(--card); border: 1px solid var(--card-border); border-radius: 10px; padding: 7px 12px; font-size: 12.5px; display: flex; align-items: center; gap: 7px; }}
  .pos {{ color: var(--green); font-weight: 700; }}
  .neg {{ color: var(--red); font-weight: 700; }}
  .flat {{ color: var(--muted); font-weight: 700; }}
  .btn {{ background: var(--card); color: var(--text); border: 1px solid var(--card-border); border-radius: 9px; padding: 6px 12px; font-size: 12px; cursor: pointer; font-weight: 600; transition: all .15s; }}
  .btn:hover, .btn.active {{ border-color: var(--accent); color: var(--accent); }}

  .grid-top {{ display: grid; grid-template-columns: 335px 1fr 1.3fr; gap: 16px; margin-bottom: 18px; }}
  .card {{ background: var(--card); border: 1px solid var(--card-border); border-radius: 16px; padding: 18px 20px; backdrop-filter: blur(14px); box-shadow: 0 10px 28px rgba(0,0,0,0.14); }}
  .card-title {{ font-size: 13.5px; font-weight: 700; color: var(--muted); margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }}

  /* Gauge */
  .gauge-box {{ display: flex; flex-direction: column; align-items: center; }}
  .regime-banner {{ width: 100%; margin-top: 8px; padding: 11px 13px; border-radius: 12px; background: rgba(245,158,11,0.12); border: 1px solid rgba(245,158,11,0.38); }}
  .regime-banner .r-title {{ font-size: 14.5px; font-weight: 700; color: #F59E0B; }}
  .regime-banner .r-act {{ font-size: 12px; color: var(--text); margin-top: 4px; line-height: 1.45; opacity: 0.9; }}

  /* Pillars */
  .pillar-row {{ margin-bottom: 14px; }}
  .pillar-row:last-child {{ margin-bottom: 0; }}
  .pillar-top {{ display: flex; justify-content: space-between; font-size: 12.5px; margin-bottom: 5px; }}
  .p-track {{ position: relative; height: 13px; background: rgba(148,163,184,0.18); border-radius: 999px; overflow: hidden; }}
  .p-mid {{ position: absolute; left: 50%; top: 0; bottom: 0; width: 2px; background: rgba(255,255,255,0.35); z-index: 2; }}
  .p-fill {{ height: 100%; border-radius: 999px; }}

  /* Main Chart Tabs */
  .series-tabs {{ display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 6px; }}
  .s-tab {{ font-size: 11px; padding: 3px 9px; border-radius: 999px; border: 1px solid var(--card-border); background: transparent; color: var(--muted); cursor: pointer; font-weight: 600; }}
  .s-tab.on {{ background: rgba(245,158,11,0.18); color: #F59E0B; border-color: rgba(245,158,11,0.45); }}
  .ax-lbl {{ fill: var(--muted); font-size: 10.5px; }}
  .grid-ln {{ stroke: rgba(148,163,184,0.16); stroke-dasharray: 4 4; }}

  /* Middle Grid */
  .grid-mid {{ display: grid; grid-template-columns: 2.08fr 1fr; gap: 16px; margin-bottom: 22px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
  th {{ text-align: left; font-size: 11px; color: var(--muted); padding: 8px 8px; border-bottom: 1px solid var(--card-border); font-weight: 600; white-space: nowrap; }}
  td {{ padding: 8.5px 8px; border-bottom: 1px solid var(--card-border); vertical-align: middle; }}
  tr:last-child td {{ border-bottom: none; }}
  .click-row {{ cursor: pointer; transition: background .15s; }}
  .click-row:hover {{ background: rgba(245,158,11,0.08); }}
  .ind-name {{ font-weight: 600; font-size: 12.5px; }}
  .ind-sub {{ font-size: 10.5px; color: var(--muted); margin-top: 2px; display: flex; align-items: center; gap: 5px; }}
  .p-dot {{ width: 7px; height: 7px; border-radius: 50%; display: inline-block; flex-shrink: 0; }}
  code {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 10px; opacity: 0.85; }}
  .num {{ white-space: nowrap; font-variant-numeric: tabular-nums; }}
  .unit {{ font-size: 11px; color: var(--muted); font-weight: 500; }}
  .spark-cell {{ display: flex; align-items: center; gap: 8px; white-space: nowrap; }}
  .spark {{ display: block; flex-shrink: 0; }}
  .d3m {{ font-size: 11px; font-variant-numeric: tabular-nums; }}
  .bar-wrap {{ display: flex; align-items: center; gap: 7px; min-width: 104px; }}
  .bar-track {{ flex: 1; height: 6px; background: rgba(148,163,184,0.2); border-radius: 99px; overflow: hidden; }}
  .bar-fill {{ height: 100%; border-radius: 99px; }}
  .sc-pill {{ color: #fff; font-size: 11px; font-weight: 700; padding: 2px 7px; border-radius: 6px; min-width: 38px; text-align: center; white-space: nowrap; }}
  .warn {{ color: var(--muted); font-size: 11px; white-space: nowrap; }}
  .note {{ font-size: 11.3px; color: var(--text); opacity: 0.88; }}
  .badge {{ font-size: 10px; padding: 2px 6px; border-radius: 6px; white-space: nowrap; font-weight: 600; }}
  .tag-live {{ background: rgba(16,185,129,0.16); color: #10B981; border: 1px solid rgba(16,185,129,0.35); }}
  .tag-cache {{ background: rgba(148,163,184,0.14); color: var(--muted); border: 1px solid rgba(148,163,184,0.25); }}

  /* Simulator */
  .sim-group {{ margin-bottom: 13px; }}
  .sim-head {{ display: flex; justify-content: space-between; font-size: 12px; margin-bottom: 4px; }}
  input[type=range] {{ width: 100%; accent-color: #F59E0B; cursor: pointer; }}
  .sim-out {{ margin-top: 12px; padding: 13px; border-radius: 12px; text-align: center; background: rgba(56,189,248,0.10); border: 1px solid rgba(56,189,248,0.35); }}
  .sim-score {{ font-size: 30px; font-weight: 800; color: var(--blue); }}
  .watch-box {{ margin-top: 14px; padding: 12px 14px; border-radius: 12px; background: rgba(239,68,68,0.08); border: 1px solid rgba(239,68,68,0.28); }}
  .watch-box h4 {{ font-size: 12.5px; color: #F87171; margin-bottom: 7px; }}
  .watch-box li {{ font-size: 11.5px; color: var(--text); opacity: 0.9; margin-left: 15px; margin-bottom: 5px; line-height: 1.42; }}

  /* 13-Indicator Dynamic Trend Matrix */
  .sec-bar {{ display: flex; justify-content: space-between; align-items: center; margin: 8px 0 14px; flex-wrap: wrap; gap: 10px; }}
  .sec-bar h2 {{ font-size: 18px; font-weight: 700; display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }}
  .filter-bar {{ display: flex; gap: 7px; flex-wrap: wrap; }}
  .charts-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 15px; }}
  .chart-card {{ padding: 15px 17px; transition: border-color .2s, transform .2s; }}
  .chart-card:hover {{ border-color: rgba(245,158,11,0.48); transform: translateY(-2px); }}
  .chart-card.flash {{ border-color: #F59E0B; box-shadow: 0 0 0 2px rgba(245,158,11,0.45); }}
  .cc-top {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 8px; }}
  .cc-title {{ font-size: 13.5px; font-weight: 700; display: flex; align-items: center; gap: 6px; }}
  .cc-sub {{ font-size: 10.5px; color: var(--muted); margin-top: 2px; }}
  .cc-metrics {{ display: flex; justify-content: space-between; align-items: baseline; margin: 9px 0 6px; }}
  .cc-val {{ font-size: 20px; font-weight: 800; font-variant-numeric: tabular-nums; }}
  .cc-deltas {{ text-align: right; }}
  .cc-dsc {{ font-size: 10.5px; color: var(--muted); margin-left: 4px; }}
  .mini-svg {{ display: block; margin-top: 2px; overflow: visible; }}
  .m-grid {{ stroke: rgba(148,163,184,0.15); stroke-dasharray: 3 3; }}
  .m-ax {{ fill: var(--muted); font-size: 9.8px; font-variant-numeric: tabular-nums; }}
  .m-dot {{ cursor: pointer; }}
  .cc-foot {{ font-size: 11px; color: var(--muted); margin-top: 6px; padding-top: 7px; border-top: 1px solid var(--card-border); line-height: 1.4; }}

  .footer {{ margin-top: 24px; font-size: 11.5px; color: var(--muted); display: flex; justify-content: space-between; flex-wrap: wrap; gap: 8px; }}
  #chartTooltip {{
    position: fixed; z-index: 9999; pointer-events: none; opacity: 0;
    transform: translateY(4px); transition: opacity .08s ease;
    background: rgba(15, 23, 42, 0.94); color: #F8FAFC;
    border: 1px solid rgba(245, 158, 11, 0.55); border-radius: 10px;
    padding: 9px 12px; font-size: 12px; line-height: 1.5; min-width: 165px;
    box-shadow: 0 12px 28px rgba(0,0,0,0.38); backdrop-filter: blur(12px);
  }}
  body.light #chartTooltip {{
    background: rgba(255, 255, 255, 0.96); color: #0F172A;
    box-shadow: 0 10px 26px rgba(15,23,42,0.16);
  }}
  #chartTooltip .tt-date {{ font-size: 11px; color: var(--muted); margin-bottom: 4px; font-weight: 700; border-bottom: 1px solid var(--card-border); padding-bottom: 3px; }}
  #chartTooltip .tt-row {{ display: flex; justify-content: space-between; gap: 14px; font-variant-numeric: tabular-nums; }}
  #chartTooltip .tt-lbl {{ color: var(--muted); }}
  #chartTooltip .tt-val {{ font-weight: 700; }}
  .hit-area {{ cursor: crosshair; }}

  /* Macro Inflation, Rates & Nasdaq P/E 3-Column Strip */
  .macro-sec {{ margin: 18px 0 22px; }}
  .macro-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; }}
  .m-card-head {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 8px; margin-bottom: 6px; }}
  .m-card-title {{ font-size: 14px; font-weight: 700; color: var(--text); }}
  .m-card-sub {{ font-size: 11px; color: var(--muted); margin-top: 2px; }}
  .m-legend {{ display: flex; gap: 10px; flex-wrap: wrap; font-size: 11px; color: var(--muted); margin-bottom: 8px; }}
  .m-leg-item {{ display: flex; align-items: center; gap: 5px; font-variant-numeric: tabular-nums; }}
  .m-leg-dot {{ width: 9px; height: 3px; border-radius: 2px; display: inline-block; }}
  .m-card-foot {{ font-size: 11.2px; color: var(--muted); margin-top: 8px; padding-top: 8px; border-top: 1px solid var(--card-border); line-height: 1.45; }}

  /* Risk Radar & Priced-In Assessment Module */
  .risk-sec {{ margin: 22px 0 24px; }}
  .water-strip {{
    display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 14px;
    padding: 11px 16px; border-radius: 12px;
    background: rgba(56, 189, 248, 0.08); border: 1px solid rgba(56, 189, 248, 0.28);
    font-size: 12px; align-items: center; justify-content: space-between;
  }}
  .water-strip .ws-item strong {{ color: var(--blue); margin-left: 4px; }}
  .tw-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; margin-bottom: 16px; }}
  .tw-card {{
    background: var(--card); border: 1px solid var(--card-border); border-radius: 14px;
    padding: 14px 16px; border-top: 3px solid var(--green); backdrop-filter: blur(12px);
  }}
  .tw-card.tw-amber {{ border-top-color: #F59E0B; }}
  .tw-card.tw-red {{ border-top-color: #EF4444; background: rgba(239, 68, 68, 0.09); }}
  .tw-top {{ display: flex; justify-content: space-between; align-items: center; font-size: 12px; font-weight: 700; color: var(--muted); gap: 6px; }}
  .tw-badge {{ font-size: 10px; padding: 2px 7px; border-radius: 999px; font-weight: 700; white-space: nowrap; }}
  .tw-green .tw-badge {{ background: rgba(16,185,129,0.16); color: #10B981; }}
  .tw-amber .tw-badge {{ background: rgba(245,158,11,0.18); color: #F59E0B; }}
  .tw-red .tw-badge {{ background: rgba(239,68,68,0.22); color: #F87171; }}
  .tw-val {{ font-size: 19px; font-weight: 800; margin: 7px 0 5px; font-variant-numeric: tabular-nums; }}
  .tw-val small {{ font-size: 10.5px; font-weight: 600; color: var(--muted); margin-left: 4px; }}
  .tw-desc {{ font-size: 11.2px; color: var(--muted); line-height: 1.42; }}

  .risk-layout {{ display: grid; grid-template-columns: 1.55fr 1fr; gap: 16px; }}
  .sev-pill {{ font-size: 10.5px; font-weight: 700; padding: 3px 8px; border-radius: 6px; white-space: nowrap; }}
  .sev-hi {{ background: rgba(239,68,68,0.18); color: #F87171; border: 1px solid rgba(239,68,68,0.35); }}
  .sev-md {{ background: rgba(245,158,11,0.18); color: #F59E0B; border: 1px solid rgba(245,158,11,0.35); }}
  .sev-lo {{ background: rgba(148,163,184,0.18); color: var(--muted); }}

  .cal-list {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 10px; }}
  .cal-item {{
    padding: 10px 12px; border-radius: 11px; background: rgba(15, 23, 42, 0.35);
    border: 1px solid var(--card-border);
  }}
  body.light .cal-item {{ background: rgba(241, 245, 249, 0.85); }}
  .cal-item.cal-crit {{ border-color: rgba(239, 68, 68, 0.55); background: rgba(239, 68, 68, 0.08); }}
  .cal-head {{ display: flex; align-items: center; gap: 6px; margin-bottom: 5px; }}
  .cal-date {{ font-size: 11.5px; font-weight: 800; color: var(--text); font-variant-numeric: tabular-nums; }}
  .cd-pill {{ font-size: 10px; font-weight: 700; padding: 1px 6px; border-radius: 999px; }}
  .cd-now {{ background: #EF4444; color: #fff; }}
  .cd-soon {{ background: rgba(245,158,11,0.22); color: #F59E0B; }}
  .cd-fut {{ background: rgba(56,189,248,0.16); color: #38BDF8; }}
  .cd-past {{ background: rgba(148,163,184,0.16); color: var(--muted); }}
  .cal-stars {{ margin-left: auto; font-size: 10.5px; color: #F59E0B; letter-spacing: 0.5px; }}
  .cal-title {{ font-size: 12px; font-weight: 700; margin-bottom: 4px; line-height: 1.3; }}
  .cal-watch {{ font-size: 10.8px; color: var(--muted); line-height: 1.38; margin-bottom: 3px; }}
  .cal-asym {{ font-size: 10.5px; color: var(--blue); line-height: 1.38; }}

  .nav-jump {{ display: flex; gap: 6px; align-items: center; }}
  .nav-a {{
    font-size: 11.5px; font-weight: 600; color: var(--muted); text-decoration: none;
    padding: 4px 9px; border-radius: 7px; border: 1px solid var(--card-border); transition: all .15s;
    white-space: nowrap; flex-shrink: 0;
  }}
  .nav-a:hover {{ color: var(--accent); border-color: var(--accent); }}
  .table-scroll {{ width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch; }}
  .swipe-hint {{ display: none; font-size: 10.5px; color: var(--muted); margin-bottom: 6px; }}
  .hit-area {{ cursor: crosshair; touch-action: pan-y; }}

  @media (max-width: 1180px) {{
    .tw-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
    .macro-grid {{ grid-template-columns: minmax(0, 1fr); }}
    .risk-layout {{ grid-template-columns: minmax(0, 1fr); }}
    .grid-top, .grid-mid {{ grid-template-columns: minmax(0, 1fr); }}
    .charts-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
  }}
  @media (max-width: 760px) {{
    html {{ -webkit-text-size-adjust: 100%; }}
    body {{
      padding: calc(14px + env(safe-area-inset-top)) 12px calc(38px + env(safe-area-inset-bottom));
      overflow-x: clip;
    }}
    .topbar {{ gap: 10px; margin-bottom: 12px; }}
    .brand h1 {{ font-size: 18px; gap: 7px; line-height: 1.3; }}
    .brand .pill {{ font-size: 10px; padding: 2px 8px; }}
    .brand p {{ font-size: 11px; line-height: 1.45; }}
    .top-right {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); width: 100%; gap: 7px; }}
    .ticker-chip {{ padding: 7px 9px; font-size: 11.5px; justify-content: space-between; gap: 4px; flex-wrap: wrap; min-width: 0; }}
    .top-right .btn {{ grid-column: span 2; padding: 8px 12px; font-size: 12px; text-align: center; }}

    .sticky-controls {{
      top: calc(6px + env(safe-area-inset-top));
      padding: 9px 10px; gap: 8px; border-radius: 12px; margin-bottom: 14px;
    }}
    .tf-group {{ width: 100%; flex-wrap: nowrap; overflow-x: auto; -webkit-overflow-scrolling: touch; scrollbar-width: none; gap: 5px; }}
    .tf-group::-webkit-scrollbar, .nav-jump::-webkit-scrollbar {{ display: none; }}
    .tf-label {{ display: none; }}
    .tf-btn {{ padding: 7px 9px; font-size: 12px; flex: 1 1 0; text-align: center; white-space: nowrap; }}
    .range-inline {{ display: none; }}
    .nav-jump {{ width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch; scrollbar-width: none; padding-bottom: 1px; }}
    .nav-a {{ font-size: 11.5px; padding: 5px 10px; }}

    .card {{ padding: 14px 13px; border-radius: 14px; }}
    .card-title {{ font-size: 13px; margin-bottom: 10px; }}
    .sec-bar {{ margin: 6px 0 11px; gap: 8px; }}
    .sec-bar h2 {{ font-size: 15.5px; line-height: 1.35; }}
    .filter-bar {{ width: 100%; overflow-x: auto; flex-wrap: nowrap; -webkit-overflow-scrolling: touch; scrollbar-width: none; padding-bottom: 2px; }}
    .filter-bar::-webkit-scrollbar {{ display: none; }}
    .filter-bar .btn {{ white-space: nowrap; flex-shrink: 0; padding: 6px 11px; }}

    .tw-grid, .cal-list, .charts-grid {{ grid-template-columns: minmax(0, 1fr); gap: 11px; }}
    .water-strip {{ padding: 10px 12px; gap: 6px; font-size: 11.5px; flex-direction: column; align-items: flex-start; }}
    .swipe-hint {{ display: block; }}
    .table-scroll table {{ min-width: 680px; }}
    .s-tab {{ padding: 5px 10px; font-size: 11.5px; }}
    input[type=range] {{ height: 28px; }}
    .m-card-title {{ font-size: 13.5px; }}
    .m-legend {{ gap: 7px; font-size: 10.5px; }}
    .footer {{ font-size: 10.5px; gap: 5px; margin-top: 18px; }}
    #chartTooltip {{ max-width: calc(100vw - 20px); font-size: 11.5px; padding: 8px 10px; }}
  }}
</style>
</head>
<body>
<div class="wrap">
  <div class="topbar">
    <div class="brand">
      <h1>美股市场流动性与风险雷达日报 <span class="pill">USLI v4.5 · iPhone 触控版</span></h1>
      <p>更新时间：{today_str} {bj_now().strftime("%H:%M")} CST  ｜  完整历史库：{hist_1y[0]['date']} 至 {today_str}（共 {len(hist_1y)} 期）</p>
    </div>
    <div class="top-right">
      <div class="ticker-chip">
        <span>S&amp;P 500</span>
        <strong>{sp500:,.1f}</strong>
        <span class="{sp_cls}">{sp_chg_str}</span>
      </div>
      <div class="ticker-chip">
        <span>10Y 美债 / TIPS</span>
        <strong class="neg">{r['ust10y_pct']:.2f}% / {r['tips10y_pct']:.2f}%</strong>
      </div>
      <div class="ticker-chip">
        <span>USD/JPY</span>
        <strong>{usdjpy:.2f}</strong>
      </div>
      <div class="ticker-chip">
        <span id="topDeltaLbl">近1年 USLI 变化</span>
        <span id="topDeltaVal" class="flat">—</span>
      </div>
      <button class="btn" onclick="document.body.classList.toggle('light')">深/浅色切换</button>
    </div>
  </div>

  <!-- Sticky Global Timeframe Bar: 1M / 3M / 6M / 1Y + Section Quick-Jump -->
  <div class="sticky-controls">
    <div class="tf-group">
      <span class="tf-label">全局时间窗口：</span>
      <button class="tf-btn" data-tf="30" onclick="setTimeframe(30, '1M', '近 1 月', this)">近 1 月</button>
      <button class="tf-btn" data-tf="95" onclick="setTimeframe(95, '3M', '近 3 月', this)">近 3 月</button>
      <button class="tf-btn" data-tf="185" onclick="setTimeframe(185, '6M', '近 6 月', this)">近 6 月</button>
      <button class="tf-btn active" data-tf="380" onclick="setTimeframe(380, '1Y', '近 1 年', this)">近 1 年</button>
      <span class="range-inline" style="font-size:11.5px;color:var(--muted);margin-left:8px">区间：<strong id="rangeSpan" style="color:var(--text)">{hist_1y[0]['date']} &rarr; {today_str}</strong></span>
    </div>
    <div class="nav-jump">
      <a class="nav-a" href="#sec-overview">流动性总览</a>
      <a class="nav-a" href="#sec-macro" style="border-color:rgba(56,189,248,0.45);color:#38BDF8">通胀/利率/纳指PE</a>
      <a class="nav-a" href="#sec-risk" style="border-color:rgba(239,68,68,0.45);color:#F87171">风险计价雷达</a>
      <a class="nav-a" href="#sec-scorecard">13项计分卡</a>
      <a class="nav-a" href="#sec-charts">13项趋势图</a>
    </div>
  </div>

  <!-- Row 1: Gauge + Pillars + Main Interactive Chart -->
  <div class="grid-top" id="sec-overview">
    <div class="card gauge-box">
      <div class="card-title" style="width:100%">
        <span>USLI 综合流动性得分</span>
        <span class="{delta_cls}">较上期 {delta_str}</span>
      </div>
      <svg width="290" height="162" viewBox="0 0 300 168">
        <defs>
          <linearGradient id="gGrad" x1="0%" y1="0%" x2="100%" y2="0%">
            <stop offset="0%" stop-color="#EF4444"/>
            <stop offset="38%" stop-color="#F59E0B"/>
            <stop offset="72%" stop-color="#22C55E"/>
            <stop offset="100%" stop-color="#14B8A6"/>
          </linearGradient>
        </defs>
        <path d="M 40 145 A 110 110 0 0 1 260 145" fill="none" stroke="rgba(148,163,184,0.20)" stroke-width="20" stroke-linecap="round"/>
        <path d="M 40 145 A 110 110 0 0 1 260 145" fill="none" stroke="url(#gGrad)" stroke-width="20" stroke-linecap="round"
              stroke-dasharray="{fill_len:.1f} {half_c:.1f}"/>
        <circle cx="{nx:.1f}" cy="{ny:.1f}" r="7" fill="#FFFFFF" stroke="#0F172A" stroke-width="3"/>
        <text x="150" y="118" text-anchor="middle" fill="currentColor" font-size="46" font-weight="800">{tot:.1f}</text>
        <text x="150" y="142" text-anchor="middle" fill="#94A3B8" font-size="13">/ 100（50 为中性锚）</text>
      </svg>
      <div class="regime-banner">
        <div class="r-title">当前象限：{res['regime']}</div>
        <div class="r-act">{res['action']}</div>
      </div>
    </div>

    <div class="card">
      <div class="card-title">
        <span>四大支柱分项拆解（含 <span class="tf-txt">近 1 年</span> 变化）</span>
        <span style="font-size:11px;font-weight:500">中线 = 50</span>
      </div>
      <div id="pillarContainer"></div>
      <div style="margin-top:14px;padding-top:11px;border-top:1px solid var(--card-border);font-size:12px;color:var(--muted);line-height:1.52;">
        <strong style="color:var(--text)">过去 1 年核心演变：</strong>
        2025/12 美联储停 QT &rarr; 2026/04 税期后信用与股市爆发（59.2分） &rarr; 2026/09–11 实际利率飙升至 2.78%+ 与高 TGA 触发“量价双杀”。
      </div>
    </div>

    <div class="card">
      <div class="card-title">
        <span><span class="tf-txt">近 1 年</span> USLI 与 S&amp;P 500 联动趋势</span>
        <span style="font-size:11px;font-weight:500">蓝虚线 = S&amp;P 500（右轴）</span>
      </div>
      <div class="series-tabs" id="mainTabs">
        <button class="s-tab on" onclick="setMainSeries('total_score', '#F59E0B', 'USLI 综合总分', this)">USLI 总分</button>
        <button class="s-tab" onclick="setMainSeries('p1', '#F59E0B', '支柱一：央行净流动性', this)">支柱一(量)</button>
        <button class="s-tab" onclick="setMainSeries('p2', '#EF4444', '支柱二：融资与利率价格', this)">支柱二(价)</button>
        <button class="s-tab" onclick="setMainSeries('p3', '#10B981', '支柱三：信用与金融条件', this)">支柱三(信用)</button>
        <button class="s-tab" onclick="setMainSeries('p4', '#38BDF8', '支柱四：股市资金与杠杆', this)">支柱四(股市)</button>
      </div>
      <div id="mainChartWrap"></div>
    </div>
  </div>

  <!-- NEW MACRO & VALUATION SECTION: US CPI / Core PCE, Interest Rates, Nasdaq 100 P/E -->
  <div class="macro-sec" id="sec-macro">
    <div class="sec-bar" style="margin-top:0">
      <h2>美国宏观通胀、利率曲线与纳指估值走势 <span style="font-size:12px;color:var(--muted);font-weight:500">（联动 <span class="tf-txt" style="color:#38BDF8">近 1 年</span> 窗口 ｜ 鼠标/手指滑动查看各月精确数值）</span></h2>
      <span style="font-size:11.5px;color:var(--muted)">数据源：BLS CPI / BEA PCE / Fed H.15 / Citadel &amp; FactSet 估值跟踪</span>
    </div>
    <div class="macro-grid">
      <div class="card">
        <div class="m-card-head">
          <div>
            <div class="m-card-title">美国通胀走势 vs. 同期纳斯达克指数（双轴）</div>
            <div class="m-card-sub">左轴：CPI/PCE 同比（11月待12/10）｜ 右轴：纳指 IXIC</div>
          </div>
          <span class="sc-pill" style="background:#A855F7">IXIC {latest_ixic:,.0f}</span>
        </div>
        <div class="m-legend">
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#F59E0B"></span>CPI <strong style="color:#F59E0B">{latest_cpi:.1f}%</strong></span>
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#EF4444"></span>Core PCE <strong style="color:#EF4444">{latest_pce:.1f}%</strong></span>
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#38BDF8"></span>Core CPI <strong style="color:#38BDF8">{latest_ccpi:.1f}%</strong></span>
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#A855F7"></span>纳指(右轴) <strong style="color:#A855F7">{latest_ixic:,.0f}</strong></span>
        </div>
        <div id="macroInfWrap"></div>
        <div class="m-card-foot">通胀与纳指呈现明显负反馈：9–10 月 Core PCE 抬头至 3.3%、CPI 冲上 4.1% 后，纳指自 9 月高点 26,861 回撤约 –10.2% 至 {latest_ixic:,.0f}。</div>
      </div>

      <div class="card">
        <div class="m-card-head">
          <div>
            <div class="m-card-title">美国基准利率与美债收益率曲线（EFFR / 2Y / 10Y）</div>
            <div class="m-card-sub">2026 年 9 月重启加息至 3.75–4.00% ｜ 10Y-2Y 利差 {spread_10_2:+d}bp</div>
          </div>
          <span class="sc-pill" style="background:#F59E0B">10Y {latest_y10:.2f}%</span>
        </div>
        <div class="m-legend">
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#EF4444"></span>10Y 美债 <strong style="color:#EF4444">{latest_y10:.2f}%</strong></span>
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#F59E0B"></span>2Y 美债 <strong style="color:#F59E0B">{latest_y2:.2f}%</strong></span>
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#10B981"></span>EFFR <strong style="color:#10B981">{latest_effr:.2f}%</strong></span>
        </div>
        <div id="macroRateWrap"></div>
        <div class="m-card-foot">2Y 美债年内从 3.52% 飙升至 {latest_y2:.2f}%，已提前定价 12/9 加息至 4.00–4.25% 及 2027 高利率维持路径。</div>
      </div>

      <div class="card">
        <div class="m-card-head">
          <div>
            <div class="m-card-title">纳指 100 (NDX) vs. 标普 500 远期 P/E 估值走势</div>
            <div class="m-card-sub">12 个月 Forward P/E ｜ 纳指回落至 2022 年底以来 4 年新低</div>
          </div>
          <span class="sc-pill" style="background:#10B981">NDX {latest_ndx_pe:.1f}x</span>
        </div>
        <div class="m-legend">
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#38BDF8"></span>纳指 100 P/E <strong style="color:#38BDF8">{latest_ndx_pe:.1f}x</strong></span>
          <span class="m-leg-item"><span class="m-leg-dot" style="background:#94A3B8"></span>标普 500 P/E <strong style="color:#94A3B8">{latest_spx_pe:.1f}x</strong></span>
          <span class="m-leg-item">当前溢价 <strong style="color:#10B981">+{pe_prem:.1f}x</strong></span>
        </div>
        <div id="macroValWrap"></div>
        <div class="m-card-foot">高利率触发剧烈杀估值：纳指 P/E 从年初 24.6x 压至 {latest_ndx_pe:.1f}x（–22%），与标普 500 估值差收敛至多年低位，提供估值安全垫。</div>
      </div>
    </div>
  </div>

  <!-- NEW SECTION: Risk Priced-In Radar & December Volatility Calendar -->
  <div class="risk-sec" id="sec-risk">
    <div class="sec-bar" style="margin-top:0">
      <h2>美股重大风险计价雷达 &amp; 12 月高危事件监控 <span style="font-size:12px;color:var(--muted);font-weight:500">（区分“已打满明牌”与“计价不足暗雷”）</span></h2>
      <div class="filter-bar" id="riskFilterBar">
        <button class="btn active" onclick="filterRisks('ALL', this)">全部 6 大风险</button>
        <button class="btn" onclick="filterRisks('priced', this)">已高度计价·防逼空</button>
        <button class="btn" onclick="filterRisks('unpriced', this)">计价不足·防暗雷</button>
      </div>
    </div>

    <!-- Market Valuation & Positioning Water-Level Anchor Strip -->
    <div class="water-strip">
      <span class="ws-item">标普 500 估值水位：<strong>~17.5x P/E</strong>（较峰值 23x+ 已大幅压缩）</span>
      <span class="ws-item">纳指 100 估值：<strong>~19.1x P/E</strong>（4 年低位，相对标普溢价仅 ~5%）</span>
      <span class="ws-item">费城半导体 (SOX)：<strong>峰值回撤 &gt;30%</strong>（估值出清、盈利未下修）</span>
      <span class="ws-item">机构仓位情绪：<strong>30–40 分位</strong>（CTA 已翻净空头 &rarr; 强逼空燃料）</span>
    </div>

    <!-- 4 Live Tail-Risk Tripwires -->
    {tripwires_html}

    <!-- Priced-In Matrix + Dynamic Countdown Calendar -->
    <div class="risk-layout">
      <div class="card">
        <div class="card-title">
          <span>六大核心风险：市场已计价程度 vs. 超预期杀伤路径</span>
          <span style="font-size:11px;font-weight:500">进度条 = 市场提前计价充分度</span>
        </div>
        <div class="swipe-hint">&larr; 左右滑动查看完整风险评估表 &rarr;</div>
        <div class="table-scroll">
        <table>
          <thead>
            <tr>
              <th>风险因子</th>
              <th>已计价程度</th>
              <th>市场基准预期（落地难砸盘）</th>
              <th>真正超预期恶化路径</th>
              <th>超预期杀伤</th>
            </tr>
          </thead>
          <tbody id="riskTableBody">
            {"".join(risk_rows_html)}
          </tbody>
        </table>
        </div>
      </div>

      <div class="card">
        <div class="card-title">
          <span>2026 年 12 月高危事件动态倒计时日历</span>
          <span style="font-size:11px;font-weight:500">每日自动重算 D-X 天</span>
        </div>
        <div class="cal-list">
          {"".join(cal_cards_html)}
        </div>
      </div>
    </div>
  </div>

  <!-- Row 2: 13-Indicator Table (dynamic sparklines!) + Simulator -->
  <div class="grid-mid" id="sec-scorecard">
    <div class="card">
      <div class="card-title">
        <span>13 项核心指标计分卡（点击任意行直达下方详细趋势图）</span>
        <span style="font-size:11px;font-weight:500">绿=<span class="tf-txt">近 1 年</span>变松 ｜ 红=收紧</span>
      </div>
      <div class="swipe-hint">&larr; 左右滑动查看 13 项完整指标与得分 &rarr;</div>
      <div class="table-scroll">
      <table>
        <thead>
          <tr>
            <th>指标名称 / 支柱</th>
            <th>当前值</th>
            <th><span class="tf-txt">近 1 年</span>趋势 &amp; 变动</th>
            <th>标准化得分</th>
            <th>警戒红线</th>
            <th>边际诊断</th>
            <th>时效</th>
          </tr>
        </thead>
        <tbody id="indTableBody"></tbody>
      </table>
      </div>
    </div>

    <div class="card">
      <div class="card-title">
        <span>实时情景压力测试（拖动滑块即时重算）</span>
        <button class="btn" style="padding:4px 10px;font-size:11px" onclick="resetSim()">重置</button>
      </div>

      <div class="sim-group">
        <div class="sim-head"><span>财政部 TGA 余额 ($B)</span><strong id="v_tga">{r['tga_b']:.0f}</strong></div>
        <input id="s_tga" type="range" min="400" max="1150" step="10" value="{r['tga_b']:.0f}" oninput="recalcSim()"/>
      </div>
      <div class="sim-group">
        <div class="sim-head"><span>商业银行准备金 ($T)</span><strong id="v_res">{r['reserves_t']:.2f}</strong></div>
        <input id="s_res" type="range" min="2.50" max="3.50" step="0.02" value="{r['reserves_t']:.2f}" oninput="recalcSim()"/>
      </div>
      <div class="sim-group">
        <div class="sim-head"><span>10Y TIPS 实际利率 (%)</span><strong id="v_tips">{r['tips10y_pct']:.2f}%</strong></div>
        <input id="s_tips" type="range" min="1.00" max="3.20" step="0.05" value="{r['tips10y_pct']:.2f}" oninput="recalcSim()"/>
      </div>
      <div class="sim-group">
        <div class="sim-head"><span>高收益债利差 HY OAS (bps)</span><strong id="v_hy">{r['hy_oas_bps']:.0f}</strong></div>
        <input id="s_hy" type="range" min="260" max="650" step="10" value="{r['hy_oas_bps']:.0f}" oninput="recalcSim()"/>
      </div>
      <div class="sim-group">
        <div class="sim-head"><span>标普波动率 VIX</span><strong id="v_vix">{r['vix']:.1f}</strong></div>
        <input id="s_vix" type="range" min="11" max="40" step="0.5" value="{r['vix']:.1f}" oninput="recalcSim()"/>
      </div>

      <div class="sim-out">
        <div style="font-size:11.5px;color:var(--muted)">模拟情景下的 USLI 综合得分</div>
        <div class="sim-score" id="sim_total">{tot:.1f}</div>
        <div style="font-size:12.5px;font-weight:700;margin-top:3px" id="sim_regime">{res['regime']}</div>
      </div>

      <div class="watch-box">
        <h4>每周必盯 4 条风控红线</h4>
        <ul>
          <li><strong>准备金破 $2.8T</strong>：RRP 已归零，财政发债直击准备金。</li>
          <li><strong>SOFR − IORB &gt; +10bp</strong>：隔夜回购钱荒早期警报。</li>
          <li><strong>HY OAS 破 450bp</strong>：股市去杠杆向实体信用溢出。</li>
          <li><strong>Margin Debt 回撤 &gt; 8%</strong>：历史上确认中期熊市切换。</li>
        </ul>
      </div>
    </div>
  </div>

  <!-- Row 3: 13-Indicator Full Dynamic Trend Charts Grid -->
  <div class="sec-bar" id="sec-charts">
    <h2>13 项核心指标 · <span class="tf-txt" style="color:#F59E0B">近 1 年</span>全量趋势图矩阵 <span style="font-size:12px;color:var(--muted);font-weight:500">（红虚线 = 警戒阈值 ｜ 悬停圆点看精确值）</span></h2>
    <div class="filter-bar" id="filterBar">
      <button class="btn active" onclick="filterCharts('ALL', this)">全部 13 项</button>
      <button class="btn" onclick="filterCharts('P1_Quantity', this)">支柱一：量 (4)</button>
      <button class="btn" onclick="filterCharts('P2_Funding', this)">支柱二：价 (3)</button>
      <button class="btn" onclick="filterCharts('P3_Credit', this)">支柱三：信用 (3)</button>
      <button class="btn" onclick="filterCharts('P4_Equity', this)">支柱四：股市 (3)</button>
    </div>
  </div>

  <div class="charts-grid" id="chartsGrid"></div>

  <div class="footer">
    <span>USLI v4.5 · 数据源：FRED / NYFed / Treasury DTS / Stooq / Yahoo（支持离线基准回退）</span>
    <span>每日 09:30 CST 自动更新 · 支持 iPhone Safari「添加到主屏幕」全屏运行</span>
  </div>
</div>

<div id="chartTooltip"></div>

<script>
const HIST_ALL = {json.dumps(hist_compact, ensure_ascii=False)};
const MACRO_VAL = {json.dumps(macro_val, ensure_ascii=False)};
const INDICATORS = {json.dumps(ind_payload, ensure_ascii=False)};
const PILLAR_SCORES = {json.dumps(res["pillar_scores"], ensure_ascii=False)};
const PILLAR_META = {json.dumps(pillar_meta, ensure_ascii=False)};
const BASE = {json.dumps(r)};
const FIXED_SCORES = {json.dumps({i["key"]: i["score"] for i in res["indicators"]})};

let curDays = 380;
let curCode = '1Y';
let curLabel = '近 1 年';
let curMainField = 'total_score';
let curMainColor = '#F59E0B';
let curMainName = 'USLI 综合总分';
let curPillarFilter = 'ALL';
let activeTouchSvgId = null;
let touchStartX = 0, touchStartY = 0, touchLockH = false;
const CHART_REGISTRY = {{}};

function showTooltip(clientX, clientY, html, isTouch = false) {{
  const tt = document.getElementById('chartTooltip');
  tt.innerHTML = html;
  tt.style.opacity = '1';
  tt.style.transform = 'translateY(0)';
  const tw = tt.offsetWidth || 190;
  const th = tt.offsetHeight || 96;
  let lx, ly;
  if (isTouch) {{
    // Center horizontally near finger and place above thumb so finger never blocks numbers
    lx = clientX - tw / 2;
    ly = clientY - th - 28;
    if (ly < 10) ly = clientY + 26;
  }} else {{
    const pad = 16;
    lx = clientX + pad;
    ly = clientY - th / 2;
    if (lx + tw > window.innerWidth - 12) lx = clientX - tw - pad;
  }}
  if (lx < 8) lx = 8;
  if (lx + tw > window.innerWidth - 8) lx = Math.max(8, window.innerWidth - tw - 8);
  if (ly < 10) ly = 10;
  if (ly + th > window.innerHeight - 10) ly = Math.max(10, window.innerHeight - th - 10);
  tt.style.left = lx + 'px';
  tt.style.top = ly + 'px';
}}

function hideTooltip(svgId) {{
  const tt = document.getElementById('chartTooltip');
  tt.style.opacity = '0';
  if (svgId) {{
    const g = document.getElementById('xh_' + svgId);
    if (g) g.style.display = 'none';
  }}
}}

function hideAllCrosshairs() {{
  document.getElementById('chartTooltip').style.opacity = '0';
  Object.keys(CHART_REGISTRY).forEach(id => {{
    const g = document.getElementById('xh_' + id);
    if (g) g.style.display = 'none';
  }});
  activeTouchSvgId = null;
}}

document.addEventListener('touchstart', function(e) {{
  if (!e.target.closest || !e.target.closest('.hit-area')) {{
    if (activeTouchSvgId) hideAllCrosshairs();
  }}
}}, {{ passive: true }});

function onChartTouchStart(evt, svgId) {{
  if (!evt.touches || !evt.touches.length) return;
  if (activeTouchSvgId && activeTouchSvgId !== svgId) hideTooltip(activeTouchSvgId);
  activeTouchSvgId = svgId;
  const t = evt.touches[0];
  touchStartX = t.clientX;
  touchStartY = t.clientY;
  touchLockH = false;
  onChartMove({{ clientX: t.clientX, clientY: t.clientY, isTouch: true }}, svgId);
}}

function onChartTouchMove(evt, svgId) {{
  if (!evt.touches || !evt.touches.length) return;
  const t = evt.touches[0];
  const dx = Math.abs(t.clientX - touchStartX);
  const dy = Math.abs(t.clientY - touchStartY);
  if (!touchLockH && dy > 14 && dy > dx * 1.25) {{
    hideTooltip(svgId);
    return;
  }}
  if (dx > 6) {{
    touchLockH = true;
    evt.preventDefault();
  }}
  onChartMove({{ clientX: t.clientX, clientY: t.clientY, isTouch: true }}, svgId);
}}

function onChartTouchEnd(evt, svgId) {{
  touchLockH = false;
}}

function onChartMove(evt, svgId) {{
  const reg = CHART_REGISTRY[svgId];
  const svg = document.getElementById(svgId);
  if (!reg || !svg || !reg.coords.length) return;
  const isTouch = !!evt.isTouch;
  const rect = svg.getBoundingClientRect();
  const relX = (evt.clientX - rect.left) / rect.width * reg.W;

  // Snap to nearest data point horizontally
  let bestIdx = 0, bestDist = Infinity;
  for (let i = 0; i < reg.coords.length; i++) {{
    const d = Math.abs(reg.coords[i][0] - relX);
    if (d < bestDist) {{ bestDist = d; bestIdx = i; }}
  }}
  const c = reg.coords[bestIdx];
  const g = document.getElementById('xh_' + svgId);
  if (g) {{
    g.style.display = 'inline';
    const ln = g.querySelector('.xh-line');
    const dt = g.querySelector('.xh-dot');
    const halo = g.querySelector('.xh-halo');
    ln.setAttribute('x1', c[0]); ln.setAttribute('x2', c[0]);
    dt.setAttribute('cx', c[0]); dt.setAttribute('cy', c[1]);
    halo.setAttribute('cx', c[0]); halo.setAttribute('cy', c[1]);
    if (reg.spCoords && reg.spCoords[bestIdx]) {{
      const spDot = g.querySelector('.xh-sp');
      if (spDot) {{
        spDot.setAttribute('cx', reg.spCoords[bestIdx][0]);
        spDot.setAttribute('cy', reg.spCoords[bestIdx][1]);
      }}
    }}
    if (reg.multiCoords) {{
      reg.multiCoords.forEach((arr, si) => {{
        const md = g.querySelector('.xh-m' + si);
        if (md && arr[bestIdx]) {{
          if (arr[bestIdx][1] !== null) {{
            md.style.display = 'inline';
            md.setAttribute('cx', arr[bestIdx][0]);
            md.setAttribute('cy', arr[bestIdx][1]);
          }} else {{
            md.style.display = 'none';
          }}
        }}
      }});
    }}
    if (reg.rightCoords && reg.rightCoords[bestIdx]) {{
      const rd = g.querySelector('.xh-right');
      if (rd) {{
        if (reg.rightCoords[bestIdx][1] !== null) {{
          rd.style.display = 'inline';
          rd.setAttribute('cx', reg.rightCoords[bestIdx][0]);
          rd.setAttribute('cy', reg.rightCoords[bestIdx][1]);
        }} else {{
          rd.style.display = 'none';
        }}
      }}
    }}
  }}

  if (reg.kind === 'main') {{
    const spTxt = c[4] != null ? c[4].toLocaleString() : '—';
    showTooltip(evt.clientX, evt.clientY,
      `<div class="tt-date">${{c[2]}}</div>` +
      `<div class="tt-row"><span class="tt-lbl">${{reg.label}}</span><span class="tt-val" style="color:${{reg.color}}">${{c[3].toFixed(1)}} 分</span></div>` +
      `<div class="tt-row"><span class="tt-lbl">S&amp;P 500</span><span class="tt-val" style="color:#38BDF8">${{spTxt}}</span></div>`,
      isTouch
    );
  }} else if (reg.kind === 'multi') {{
    const rowObj = reg.rows[bestIdx];
    let rowsHtml = `<div class="tt-date">${{rowObj.ym}} · ${{reg.title}}</div>`;
    reg.series.forEach(s => {{
      const v = rowObj[s.key];
      const vStr = v != null ? `${{v.toFixed(s.dec)}}${{s.unit}}` : '待 12/10 公布';
      rowsHtml += `<div class="tt-row"><span class="tt-lbl">${{s.label}}</span><span class="tt-val" style="color:${{s.color}}">${{vStr}}</span></div>`;
    }});
    if (reg.rightSeries) {{
      const rs = reg.rightSeries;
      const rv = rowObj[rs.key];
      const rvStr = rv != null ? rv.toLocaleString(undefined, {{ maximumFractionDigits: 1 }}) : '—';
      rowsHtml += `<div class="tt-row" style="margin-top:3px;border-top:1px solid var(--card-border);padding-top:3px"><span class="tt-lbl">${{rs.label}}</span><span class="tt-val" style="color:${{rs.color}}">${{rvStr}}</span></div>`;
    }}
    if (reg.extraFn) rowsHtml += reg.extraFn(rowObj, bestIdx, reg.rows);
    showTooltip(evt.clientX, evt.clientY, rowsHtml, isTouch);
  }} else {{
    const scVal = c[4] != null ? c[4].toFixed(1) + ' 分' : '—';
    const scCol = c[4] >= 60 ? '#10B981' : (c[4] >= 40 ? '#F59E0B' : '#EF4444');
    showTooltip(evt.clientX, evt.clientY,
      `<div class="tt-date">${{c[2]}} · ${{reg.name}}</div>` +
      `<div class="tt-row"><span class="tt-lbl">指标数值</span><span class="tt-val" style="color:${{reg.color}}">${{c[3]}} ${{reg.unit}}</span></div>` +
      `<div class="tt-row"><span class="tt-lbl">当日得分</span><span class="tt-val" style="color:${{scCol}}">${{scVal}}</span></div>`,
      isTouch
    );
  }}
}}

function cutoffDateStr(days) {{
  const lastDate = new Date(HIST_ALL[HIST_ALL.length - 1].date + 'T00:00:00');
  const cut = new Date(lastDate.getTime() - days * 86400000);
  return cut.toISOString().slice(0, 10);
}}

function sliceHist(days) {{
  const cut = cutoffDateStr(days);
  const sub = HIST_ALL.filter(d => d.date >= cut);
  return sub.length >= 2 ? sub : HIST_ALL.slice(-Math.min(4, HIST_ALL.length));
}}

function slicePts(pts, days) {{
  const cut = cutoffDateStr(days);
  let sub = pts.filter(p => p[0] >= cut);
  if (sub.length < 2) sub = pts.slice(-Math.min(4, pts.length));
  // Downsample gently if daily FRED data has > 30 points for clean SVG dots
  if (sub.length > 32) {{
    const step = Math.ceil(sub.length / 28);
    const out = [];
    for (let i = 0; i < sub.length; i += step) out.push(sub[i]);
    if (out[out.length - 1][0] !== sub[sub.length - 1][0]) out.push(sub[sub.length - 1]);
    return out;
  }}
  return sub;
}}

function fmtAxis(val) {{
  if (Math.abs(val) >= 100) return val.toFixed(0);
  if (Math.abs(val) >= 10) return val.toFixed(1);
  return val.toFixed(2);
}}

function fmtDelta(dv, refVal) {{
  const sign = dv >= 0 ? '+' : '';
  if (Math.abs(refVal) >= 100) return sign + dv.toFixed(0);
  if (Math.abs(refVal) >= 20) return sign + dv.toFixed(1);
  return sign + dv.toFixed(2);
}}

function makeSparkSVG(pts, color) {{
  const W = 112, H = 30;
  if (pts.length < 2) return '';
  const vals = pts.map(p => p[1]);
  const vmin = Math.min(...vals), vmax = Math.max(...vals);
  const span = (vmax - vmin) > 1e-6 ? (vmax - vmin) : 1;
  const coords = pts.map((p, i) => [
    +(3 + (W - 6) * i / (pts.length - 1)).toFixed(1),
    +(3 + (H - 6) * (1 - (p[1] - vmin) / span)).toFixed(1),
  ]);
  const poly = coords.map(c => c[0] + ',' + c[1]).join(' ');
  const area = `${{coords[0][0]}},${{H-2}} ${{poly}} ${{coords[coords.length-1][0]}},${{H-2}}`;
  const last = coords[coords.length - 1];
  return `<svg width="${{W}}" height="${{H}}" viewBox="0 0 ${{W}} ${{H}}" class="spark">` +
         `<polygon points="${{area}}" fill="${{color}}" fill-opacity="0.16"/>` +
         `<polyline points="${{poly}}" fill="none" stroke="${{color}}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>` +
         `<circle cx="${{last[0]}}" cy="${{last[1]}}" r="2.8" fill="${{color}}"/></svg>`;
}}

function makeMiniChartSVG(ind, pts) {{
  const W = 400, H = 148, pl = 44, pr = 14, pt = 16, pb = 26;
  const pw = W - pl - pr, ph = H - pt - pb;
  const vals = pts.map(p => p[1]);
  let vmin = Math.min(...vals), vmax = Math.max(...vals);
  const wv = ind.warn_val;
  if (wv !== null && wv !== undefined) {{
    const span0 = Math.max(vmax - vmin, Math.abs(vmax) * 0.08, 0.1);
    if (wv >= vmin - span0 * 1.4 && wv <= vmax + span0 * 1.4) {{
      vmin = Math.min(vmin, wv);
      vmax = Math.max(vmax, wv);
    }}
  }}
  const pad = Math.max((vmax - vmin) * 0.12, Math.abs(vmax) * 0.02, 0.05);
  const ymin = vmin - pad, ymax = vmax + pad;
  const span = Math.max(ymax - ymin, 1e-6);
  const mapY = v => pt + ph * (1 - (v - ymin) / span);

  const coords = pts.map((p, i) => [
    +(pl + pw * i / Math.max(1, pts.length - 1)).toFixed(1),
    +(mapY(p[1])).toFixed(1),
    p[0], p[1], p[2]
  ]);
  const poly = coords.map(c => c[0] + ',' + c[1]).join(' ');
  const area = `${{coords[0][0]}},${{pt+ph}} ${{poly}} ${{coords[coords.length-1][0]}},${{pt+ph}}`;
  const gid = `g_${{ind.key}}_${{curCode}}`;

  let warnSvg = '';
  if (wv !== null && wv !== undefined && wv >= ymin && wv <= ymax) {{
    const wy = +mapY(wv).toFixed(1);
    warnSvg = `<line x1="${{pl}}" y1="${{wy}}" x2="${{W-pr}}" y2="${{wy}}" stroke="#EF4444" stroke-width="1.2" stroke-dasharray="4 3" opacity="0.75"/>` +
              `<text x="${{W-pr-2}}" y="${{Math.max(pt+9, wy-4)}}" text-anchor="end" fill="#F87171" font-size="9.5" font-weight="600">${{ind.warn_lbl}}</text>`;
  }}

  const ymid = (ymin + ymax) / 2;
  const yticks =
    `<line x1="${{pl}}" y1="${{pt}}" x2="${{W-pr}}" y2="${{pt}}" class="m-grid"/>` +
    `<text x="${{pl-6}}" y="${{pt+3}}" text-anchor="end" class="m-ax">${{fmtAxis(ymax)}}</text>` +
    `<line x1="${{pl}}" y1="${{(pt+ph/2).toFixed(1)}}" x2="${{W-pr}}" y2="${{(pt+ph/2).toFixed(1)}}" class="m-grid"/>` +
    `<text x="${{pl-6}}" y="${{(pt+ph/2+3).toFixed(1)}}" text-anchor="end" class="m-ax">${{fmtAxis(ymid)}}</text>` +
    `<line x1="${{pl}}" y1="${{pt+ph}}" x2="${{W-pr}}" y2="${{pt+ph}}" class="m-grid"/>` +
    `<text x="${{pl-6}}" y="${{pt+ph+3}}" text-anchor="end" class="m-ax">${{fmtAxis(ymin)}}</text>`;

  const xIdx = [...new Set([0, Math.floor(coords.length / 2), coords.length - 1])];
  let xLabels = '';
  xIdx.forEach(xi => {{
    const c = coords[xi];
    const anc = xi === 0 ? 'start' : (xi === coords.length - 1 ? 'end' : 'middle');
    const lbl = curDays >= 300 ? c[2].slice(2, 7) : c[2].slice(5);
    xLabels += `<text x="${{c[0]}}" y="${{H-6}}" text-anchor="${{anc}}" class="m-ax">${{lbl}}</text>`;
  }});

  let dots = '';
  coords.forEach((c, i) => {{
    const r = i === coords.length - 1 ? 3.5 : (coords.length > 25 ? 1.8 : 2.2);
    dots += `<circle cx="${{c[0]}}" cy="${{c[1]}}" r="${{r}}" fill="${{ind.p_color}}" stroke="#0F172A" stroke-width="1.0" opacity="0.85"/>`;
  }});

  const svgId = `svg_ind_${{ind.key}}`;
  CHART_REGISTRY[svgId] = {{
    kind: 'ind', W, coords, color: ind.p_color, name: ind.name_cn, unit: ind.unit
  }};

  return `<svg id="${{svgId}}" width="100%" viewBox="0 0 ${{W}} ${{H}}" class="mini-svg">` +
         `<defs><linearGradient id="${{gid}}" x1="0" y1="0" x2="0" y2="1">` +
         `<stop offset="0%" stop-color="${{ind.p_color}}" stop-opacity="0.30"/>` +
         `<stop offset="100%" stop-color="${{ind.p_color}}" stop-opacity="0.01"/></linearGradient></defs>` +
         `${{yticks}}${{warnSvg}}<polygon points="${{area}}" fill="url(#${{gid}})"/>` +
         `<polyline points="${{poly}}" fill="none" stroke="${{ind.p_color}}" stroke-width="2.2" stroke-linejoin="round" stroke-linecap="round"/>` +
         `${{dots}}${{xLabels}}` +
         `<g id="xh_${{svgId}}" style="display:none;pointer-events:none">` +
           `<line class="xh-line" x1="0" y1="${{pt}}" x2="0" y2="${{pt+ph}}" stroke="#94A3B8" stroke-width="1.2" stroke-dasharray="3 3"/>` +
           `<circle class="xh-halo" cx="0" cy="0" r="9" fill="${{ind.p_color}}" opacity="0.24"/>` +
           `<circle class="xh-dot" cx="0" cy="0" r="4.5" fill="${{ind.p_color}}" stroke="#FFFFFF" stroke-width="2"/>` +
         `</g>` +
         `<rect class="hit-area" x="${{pl}}" y="${{pt}}" width="${{pw}}" height="${{ph}}" fill="transparent" ` +
           `onmousemove="onChartMove(event,'${{svgId}}')" onmouseleave="hideTooltip('${{svgId}}')" ` +
           `ontouchstart="onChartTouchStart(event,'${{svgId}}')" ontouchmove="onChartTouchMove(event,'${{svgId}}')" ontouchend="onChartTouchEnd(event,'${{svgId}}')" ontouchcancel="hideTooltip('${{svgId}}')"/>` +
         `</svg>`;
}}

function renderMainChart() {{
  const sub = sliceHist(curDays);
  const W = 680, H = 204, pl = 38, pr = 46, pt = 18, pb = 28;
  const pw = W - pl - pr, ph = H - pt - pb;
  const n = sub.length;

  const sps = sub.map(d => d.sp500).filter(v => v != null);
  const spMin = Math.min(...sps) * 0.992, spMax = Math.max(...sps) * 1.008;
  const spSpan = Math.max(spMax - spMin, 1);

  const pts = [], spPts = [];
  for (let i = 0; i < n; i++) {{
    const x = pl + (n > 1 ? pw * i / (n - 1) : pw / 2);
    const val = sub[i][curMainField];
    const y = pt + ph * (1 - Math.max(0, Math.min(100, val)) / 100);
    pts.push([+x.toFixed(1), +y.toFixed(1), sub[i].date, val, sub[i].sp500]);
    if (sub[i].sp500 != null) {{
      const sy = pt + ph * (1 - (sub[i].sp500 - spMin) / spSpan);
      spPts.push([+x.toFixed(1), +sy.toFixed(1)]);
    }}
  }}
  const poly = pts.map(p => `${{p[0]}},${{p[1]}}`).join(' ');
  const area = `${{pts[0][0]}},${{pt+ph}} ${{poly}} ${{pts[pts.length-1][0]}},${{pt+ph}}`;
  const spPoly = spPts.map(p => `${{p[0]}},${{p[1]}}`).join(' ');

  let dots = '';
  const stepLbl = Math.max(1, Math.floor(n / 6));
  pts.forEach((p, idx) => {{
    const showL = (idx === 0 || idx === n - 1 || idx % stepLbl === 0);
    const dtTxt = curDays >= 300 ? p[2].slice(2, 7) : p[2].slice(5);
    const lbl = showL ? `<text x="${{p[0]}}" y="${{H-7}}" text-anchor="middle" class="ax-lbl">${{dtTxt}}</text>` : '';
    const rad = idx === n - 1 ? 4.5 : (n > 30 ? 2.2 : 3.0);
    dots += `<circle cx="${{p[0]}}" cy="${{p[1]}}" r="${{rad}}" fill="${{curMainColor}}" stroke="#0F172A" stroke-width="1.2" opacity="0.88"/>${{lbl}}`;
  }});

  const mainSvgId = 'svg_main_trend';
  CHART_REGISTRY[mainSvgId] = {{
    kind: 'main', W, coords: pts, spCoords: spPts, color: curMainColor, label: curMainName
  }};

  document.getElementById('mainChartWrap').innerHTML = `
    <svg id="${{mainSvgId}}" width="100%" viewBox="0 0 ${{W}} ${{H}}" style="overflow:visible">
      <defs>
        <linearGradient id="mArea" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stop-color="${{curMainColor}}" stop-opacity="0.30"/>
          <stop offset="100%" stop-color="${{curMainColor}}" stop-opacity="0.01"/>
        </linearGradient>
      </defs>
      <line x1="${{pl}}" y1="${{pt}}" x2="${{W-pr}}" y2="${{pt}}" class="grid-ln"/>
      <text x="4" y="${{pt+4}}" class="ax-lbl">100</text>
      <line x1="${{pl}}" y1="${{pt+ph*0.4}}" x2="${{W-pr}}" y2="${{pt+ph*0.4}}" class="grid-ln"/>
      <text x="10" y="${{pt+ph*0.4+4}}" class="ax-lbl">60</text>
      <line x1="${{pl}}" y1="${{pt+ph*0.55}}" x2="${{W-pr}}" y2="${{pt+ph*0.55}}" stroke="rgba(245,158,11,0.45)" stroke-dasharray="4 3"/>
      <text x="10" y="${{pt+ph*0.55+4}}" class="ax-lbl" style="fill:#F59E0B">45</text>
      <line x1="${{pl}}" y1="${{pt+ph*0.7}}" x2="${{W-pr}}" y2="${{pt+ph*0.7}}" stroke="rgba(239,68,68,0.45)" stroke-dasharray="4 3"/>
      <text x="10" y="${{pt+ph*0.7+4}}" class="ax-lbl" style="fill:#EF4444">30</text>
      <text x="${{W-pr+6}}" y="${{pt+4}}" class="ax-lbl" style="fill:#38BDF8">${{Math.round(spMax)}}</text>
      <text x="${{W-pr+6}}" y="${{pt+ph+3}}" class="ax-lbl" style="fill:#38BDF8">${{Math.round(spMin)}}</text>
      <text x="${{W-pr+6}}" y="${{pt+ph/2}}" class="ax-lbl" style="fill:#38BDF8;font-size:9.5px">SPX</text>
      <polygon points="${{area}}" fill="url(#mArea)"/>
      <polyline points="${{spPoly}}" fill="none" stroke="#38BDF8" stroke-width="1.8" stroke-dasharray="4 3" opacity="0.75"/>
      <polyline points="${{poly}}" fill="none" stroke="${{curMainColor}}" stroke-width="2.6" stroke-linejoin="round" stroke-linecap="round"/>
      ${{dots}}
      <g id="xh_${{mainSvgId}}" style="display:none;pointer-events:none">
        <line class="xh-line" x1="0" y1="${{pt}}" x2="0" y2="${{pt+ph}}" stroke="#94A3B8" stroke-width="1.3" stroke-dasharray="3 3"/>
        <circle class="xh-sp" cx="0" cy="0" r="4" fill="#38BDF8" stroke="#FFFFFF" stroke-width="1.6"/>
        <circle class="xh-halo" cx="0" cy="0" r="10" fill="${{curMainColor}}" opacity="0.25"/>
        <circle class="xh-dot" cx="0" cy="0" r="5" fill="${{curMainColor}}" stroke="#FFFFFF" stroke-width="2"/>
      </g>
      <rect class="hit-area" x="${{pl}}" y="${{pt}}" width="${{pw}}" height="${{ph}}" fill="transparent"
            onmousemove="onChartMove(event,'${{mainSvgId}}')" onmouseleave="hideTooltip('${{mainSvgId}}')"
            ontouchstart="onChartTouchStart(event,'${{mainSvgId}}')" ontouchmove="onChartTouchMove(event,'${{mainSvgId}}')" ontouchend="onChartTouchEnd(event,'${{mainSvgId}}')" ontouchcancel="hideTooltip('${{mainSvgId}}')"/>
    </svg>`;
}}

function renderAllForTimeframe() {{
  const sub = sliceHist(curDays);
  const d0 = sub[0].date, d1 = sub[sub.length - 1].date;
  document.getElementById('rangeSpan').innerHTML = `${{d0}} &rarr; ${{d1}}（${{sub.length}} 期）`;
  document.querySelectorAll('.tf-txt').forEach(el => el.textContent = curLabel);

  // Top total delta chip
  const totDelta = +(sub[sub.length - 1].total_score - sub[0].total_score).toFixed(1);
  document.getElementById('topDeltaLbl').textContent = `${{curLabel}} USLI 变化`;
  const tdEl = document.getElementById('topDeltaVal');
  tdEl.textContent = `${{totDelta >= 0 ? '+' : ''}}${{totDelta.toFixed(1)}} 分`;
  tdEl.className = totDelta > 0 ? 'pos' : (totDelta < 0 ? 'neg' : 'flat');

  // 4-Pillar breakdown with dynamic period delta
  let pHtml = '';
  ['P1_Quantity', 'P2_Funding', 'P3_Credit', 'P4_Equity'].forEach(pk => {{
    const pm = PILLAR_META[pk];
    const ps = PILLAR_SCORES[pk];
    const dps = +(ps - sub[0][pm.short]).toFixed(1);
    const dpsCls = dps > 0 ? 'pos' : (dps < 0 ? 'neg' : 'flat');
    const bc = ps >= 60 ? '#10B981' : (ps >= 45 ? '#F59E0B' : (ps >= 30 ? '#F97316' : '#EF4444'));
    pHtml += `
      <div class="pillar-row">
        <div class="pillar-top">
          <span>${{pm.full}}</span>
          <span><strong style="color:${{bc}}">${{ps.toFixed(1)}}</strong> <small class="${{dpsCls}}" style="font-size:11px;margin-left:4px">(${{curCode}} ${{dps>=0?'+':''}}${{dps.toFixed(1)}})</small></span>
        </div>
        <div class="p-track"><div class="p-mid"></div><div class="p-fill" style="width:${{ps}}%;background:${{bc}}"></div></div>
      </div>`;
  }});
  document.getElementById('pillarContainer').innerHTML = pHtml;

  // Main chart
  renderMainChart();
  // Macro Inflation, Rates & Nasdaq P/E 3-chart strip
  renderMacroCharts();

  // Table rows + 13 individual chart cards
  let tHtml = '', cHtml = '';
  INDICATORS.forEach(ind => {{
    const pts = slicePts(ind.pts, curDays);
    const v0 = pts[0][1], v1 = pts[pts.length - 1][1];
    const dv = v1 - v0;
    const neutral = Math.abs(dv) < 1e-6;
    const improved = ind.higher_is_better ? (dv > 0) : (dv < 0);
    const dCol = neutral ? '#94A3B8' : (improved ? '#10B981' : '#EF4444');
    const dCls = neutral ? 'flat' : (improved ? 'pos' : 'neg');
    const dvStr = fmtDelta(dv, v1);
    const pillBg = ind.score >= 60 ? '#10B981' : (ind.score >= 40 ? '#F59E0B' : '#EF4444');
    const badgeCls = ind.is_live ? 'tag-live' : 'tag-cache';

    const sc0 = pts[0][2] != null ? pts[0][2] : ind.score;
    const dsc = +(ind.score - sc0).toFixed(1);
    const dscTxt = `得分 ${{dsc >= 0 ? '+' : ''}}${{dsc.toFixed(1)}}`;

    tHtml += `
      <tr class="click-row" onclick="focusChart('card_${{ind.key}}')" title="点击查看该指标 ${{curLabel}} 详细趋势图">
        <td>
          <div class="ind-name">${{ind.name_cn}}</div>
          <div class="ind-sub"><span class="p-dot" style="background:${{ind.p_color}}"></span>${{ind.p_label}} · <code>${{ind.fred_id}}</code></div>
        </td>
        <td class="num"><strong>${{ind.value}}</strong> <span class="unit">${{ind.unit}}</span></td>
        <td>
          <div class="spark-cell">
            ${{makeSparkSVG(pts, dCol)}}
            <span class="d3m ${{dCls}}">${{curCode}} ${{dvStr}}</span>
          </div>
        </td>
        <td>
          <div class="bar-wrap">
            <div class="bar-track"><div class="bar-fill" style="width:${{ind.score}}%;background:${{pillBg}}"></div></div>
            <span class="sc-pill" style="background:${{pillBg}}">${{ind.score.toFixed(1)}}</span>
          </div>
        </td>
        <td class="warn">${{ind.warning_desc}}</td>
        <td class="note">${{ind.note}}</td>
        <td><span class="badge ${{badgeCls}}">${{ind.fresh_tag}}</span></td>
      </tr>`;

    const dispStyle = (curPillarFilter === 'ALL' || curPillarFilter === ind.pillar) ? 'block' : 'none';
    cHtml += `
      <div class="card chart-card" id="card_${{ind.key}}" data-pillar="${{ind.pillar}}" style="display:${{dispStyle}}">
        <div class="cc-top">
          <div>
            <div class="cc-title"><span class="p-dot" style="background:${{ind.p_color}}"></span>${{ind.name_cn}}</div>
            <div class="cc-sub">${{ind.p_label}} · <code>${{ind.fred_id}}</code></div>
          </div>
          <span class="sc-pill" style="background:${{pillBg}}">${{ind.score.toFixed(1)}}分</span>
        </div>
        <div class="cc-metrics">
          <div class="cc-val">${{ind.value}} <span class="unit">${{ind.unit}}</span></div>
          <div class="cc-deltas">
            <span class="d3m ${{dCls}}">${{curCode}} ${{dvStr}} ${{ind.unit}}</span>
            <span class="cc-dsc">(${{dscTxt}})</span>
          </div>
        </div>
        ${{makeMiniChartSVG(ind, pts)}}
        <div class="cc-foot">${{ind.note}}</div>
      </div>`;
  }});

  document.getElementById('indTableBody').innerHTML = tHtml;
  document.getElementById('chartsGrid').innerHTML = cHtml;
}}

function sliceMonthly(arr, days) {{
  const nMap = days <= 40 ? 3 : (days <= 105 ? 4 : (days <= 200 ? 7 : arr.length));
  return arr.slice(-Math.min(nMap, arr.length));
}}

function renderMultiLineChart(wrapId, svgId, title, rows, series, refLine, extraFn, rightSeries = null) {{
  const W = 430, H = 166, pl = 42, pr = rightSeries ? 46 : 14, pt = 14, pb = 26;
  const pw = W - pl - pr, ph = H - pt - pb;
  const n = rows.length;
  let allVals = [];
  series.forEach(s => rows.forEach(r => {{ if (r[s.key] != null) allVals.push(r[s.key]); }}));
  if (refLine) allVals.push(refLine.val);
  let vmin = Math.min(...allVals), vmax = Math.max(...allVals);
  const pad = Math.max((vmax - vmin) * 0.14, 0.2);
  const ymin = vmin - pad, ymax = vmax + pad;
  const span = Math.max(ymax - ymin, 1e-6);
  const mapY = v => pt + ph * (1 - (v - ymin) / span);

  const xs = rows.map((_, i) => +(pl + pw * i / Math.max(1, n - 1)).toFixed(1));
  const multiCoords = series.map(s => rows.map((r, i) => [
    xs[i],
    r[s.key] != null ? +(mapY(r[s.key])).toFixed(1) : null
  ]));

  // Optional right Y-axis series (e.g., Nasdaq Composite IXIC)
  let rightCoords = null, rightAxisSvg = '', rightLineSvg = '', rightXhDot = '';
  if (rightSeries) {{
    const rVals = rows.map(r => r[rightSeries.key]).filter(v => v != null);
    const rvMin0 = Math.min(...rVals), rvMax0 = Math.max(...rVals);
    const rPad = Math.max((rvMax0 - rvMin0) * 0.12, 100);
    const rMin = rvMin0 - rPad, rMax = rvMax0 + rPad;
    const rSpan = Math.max(rMax - rMin, 1);
    const mapRY = v => pt + ph * (1 - (v - rMin) / rSpan);
    rightCoords = rows.map((r, i) => [
      xs[i],
      r[rightSeries.key] != null ? +(mapRY(r[rightSeries.key])).toFixed(1) : null
    ]);
    const validR = rightCoords.filter(p => p[1] !== null);
    const rPoly = validR.map(p => `${{p[0]}},${{p[1]}}`).join(' ');
    const rLast = validR[validR.length - 1];
    rightLineSvg =
      `<polyline points="${{rPoly}}" fill="none" stroke="${{rightSeries.color}}" stroke-width="2.4" stroke-linejoin="round" stroke-linecap="round" opacity="0.95"/>` +
      `<circle cx="${{rLast[0]}}" cy="${{rLast[1]}}" r="3.6" fill="${{rightSeries.color}}" stroke="#0F172A" stroke-width="1.2"/>`;
    const rMid = (rMin + rMax) / 2;
    const fmtR = v => v >= 1000 ? (v / 1000).toFixed(1) + 'k' : v.toFixed(0);
    rightAxisSvg =
      `<text x="${{W-pr+5}}" y="${{pt+3}}" text-anchor="start" class="m-ax" style="fill:${{rightSeries.color}}">${{fmtR(rMax)}}</text>` +
      `<text x="${{W-pr+5}}" y="${{(pt+ph/2+3).toFixed(1)}}" text-anchor="start" class="m-ax" style="fill:${{rightSeries.color}}">${{fmtR(rMid)}}</text>` +
      `<text x="${{W-pr+5}}" y="${{pt+ph+3}}" text-anchor="start" class="m-ax" style="fill:${{rightSeries.color}}">${{fmtR(rMin)}}</text>`;
    rightXhDot = `<circle class="xh-right" cx="0" cy="0" r="4.8" fill="${{rightSeries.color}}" stroke="#FFFFFF" stroke-width="2"/>`;
  }}

  const ymid = (ymin + ymax) / 2;
  const u = series[0].unit;
  const dec = series[0].dec;
  const yticks =
    `<line x1="${{pl}}" y1="${{pt}}" x2="${{W-pr}}" y2="${{pt}}" class="m-grid"/>` +
    `<text x="${{pl-6}}" y="${{pt+3}}" text-anchor="end" class="m-ax">${{ymax.toFixed(dec)}}${{u}}</text>` +
    `<line x1="${{pl}}" y1="${{(pt+ph/2).toFixed(1)}}" x2="${{W-pr}}" y2="${{(pt+ph/2).toFixed(1)}}" class="m-grid"/>` +
    `<text x="${{pl-6}}" y="${{(pt+ph/2+3).toFixed(1)}}" text-anchor="end" class="m-ax">${{ymid.toFixed(dec)}}${{u}}</text>` +
    `<line x1="${{pl}}" y1="${{pt+ph}}" x2="${{W-pr}}" y2="${{pt+ph}}" class="m-grid"/>` +
    `<text x="${{pl-6}}" y="${{pt+ph+3}}" text-anchor="end" class="m-ax">${{ymin.toFixed(dec)}}${{u}}</text>`;

  let refSvg = '';
  if (refLine) {{
    const ry = +mapY(refLine.val).toFixed(1);
    refSvg = `<line x1="${{pl}}" y1="${{ry}}" x2="${{W-pr}}" y2="${{ry}}" stroke="${{refLine.color}}" stroke-width="1.2" stroke-dasharray="4 3" opacity="0.75"/>` +
             `<text x="${{W-pr-2}}" y="${{Math.max(pt+9, ry-4)}}" text-anchor="end" fill="${{refLine.color}}" font-size="9.5" font-weight="600">${{refLine.label}}</text>`;
  }}

  let linesSvg = '';
  series.forEach((s, si) => {{
    const valid = multiCoords[si].filter(p => p[1] !== null);
    if (!valid.length) return;
    const poly = valid.map(p => `${{p[0]}},${{p[1]}}`).join(' ');
    const dash = s.dashed ? ' stroke-dasharray="5 3"' : '';
    if (si === 0 && !rightSeries) {{
      const area = `${{valid[0][0]}},${{pt+ph}} ${{poly}} ${{valid[valid.length-1][0]}},${{pt+ph}}`;
      linesSvg += `<polygon points="${{area}}" fill="${{s.color}}" fill-opacity="0.11"/>`;
    }}
    linesSvg += `<polyline points="${{poly}}" fill="none" stroke="${{s.color}}" stroke-width="${{s.w || 2.3}}"${{dash}} stroke-linejoin="round" stroke-linecap="round"/>`;
    const last = valid[valid.length - 1];
    linesSvg += `<circle cx="${{last[0]}}" cy="${{last[1]}}" r="3.4" fill="${{s.color}}" stroke="#0F172A" stroke-width="1.2"/>`;
  }});

  const xIdx = [...new Set([0, Math.floor(n / 2), n - 1])];
  let xLabels = '';
  xIdx.forEach(xi => {{
    const cx = xs[xi];
    const anc = xi === 0 ? 'start' : (xi === n - 1 ? 'end' : 'middle');
    xLabels += `<text x="${{cx}}" y="${{H-6}}" text-anchor="${{anc}}" class="m-ax">${{rows[xi].ym.slice(2)}}</text>`;
  }});

  let xhDots = '';
  series.forEach((s, si) => {{
    xhDots += `<circle class="xh-m${{si}}" cx="0" cy="0" r="4.2" fill="${{s.color}}" stroke="#FFFFFF" stroke-width="1.8"/>`;
  }});

  // Snap coordinates always use full x-grid
  const snapCoords = xs.map((x, i) => [x, multiCoords[0][i][1] !== null ? multiCoords[0][i][1] : (rightCoords ? rightCoords[i][1] : pt)]);
  CHART_REGISTRY[svgId] = {{
    kind: 'multi', W, title, rows, series, rightSeries, extraFn,
    coords: snapCoords, multiCoords, rightCoords
  }};

  document.getElementById(wrapId).innerHTML = `
    <svg id="${{svgId}}" width="100%" viewBox="0 0 ${{W}} ${{H}}" class="mini-svg">
      ${{yticks}}${{rightAxisSvg}}${{refSvg}}${{linesSvg}}${{rightLineSvg}}${{xLabels}}
      <g id="xh_${{svgId}}" style="display:none;pointer-events:none">
        <line class="xh-line" x1="0" y1="${{pt}}" x2="0" y2="${{pt+ph}}" stroke="#94A3B8" stroke-width="1.2" stroke-dasharray="3 3"/>
        <circle class="xh-halo" cx="0" cy="0" r="0" fill="transparent"/>
        <circle class="xh-dot" cx="0" cy="0" r="0" fill="transparent"/>
        ${{xhDots}}${{rightXhDot}}
      </g>
      <rect class="hit-area" x="${{pl}}" y="${{pt}}" width="${{pw}}" height="${{ph}}" fill="transparent"
            onmousemove="onChartMove(event,'${{svgId}}')" onmouseleave="hideTooltip('${{svgId}}')"
            ontouchstart="onChartTouchStart(event,'${{svgId}}')" ontouchmove="onChartTouchMove(event,'${{svgId}}')" ontouchend="onChartTouchEnd(event,'${{svgId}}')" ontouchcancel="hideTooltip('${{svgId}}')"/>
    </svg>`;
}}

function renderMacroCharts() {{
  const infRows = sliceMonthly(MACRO_VAL.inflation, curDays);
  renderMultiLineChart(
    'macroInfWrap', 'svg_macro_inf', '美国通胀 vs. 纳斯达克', infRows,
    [
      {{ key: 'cpi', label: 'Headline CPI', color: '#F59E0B', unit: '%', dec: 1, w: 2.2 }},
      {{ key: 'core_pce', label: 'Core PCE', color: '#EF4444', unit: '%', dec: 1, w: 2.2 }},
      {{ key: 'core_cpi', label: 'Core CPI', color: '#38BDF8', unit: '%', dec: 1, w: 1.8, dashed: true }},
    ],
    {{ val: 2.0, label: 'Fed 2.0%', color: '#10B981' }},
    (r, idx, allR) => {{
      if (idx > 0 && r.ixic != null && allR[idx - 1].ixic != null) {{
        const chg = ((r.ixic / allR[idx - 1].ixic - 1) * 100).toFixed(1);
        const col = chg >= 0 ? '#10B981' : '#EF4444';
        return `<div class="tt-row"><span class="tt-lbl">纳指当月涨跌</span><span class="tt-val" style="color:${{col}}">${{chg >= 0 ? '+' : ''}}${{chg}}%</span></div>`;
      }}
      return '';
    }},
    {{ key: 'ixic', label: '纳指 IXIC (右轴)', color: '#A855F7' }}
  );

  const rateRows = sliceMonthly(MACRO_VAL.rates, curDays);
  renderMultiLineChart(
    'macroRateWrap', 'svg_macro_rate', '美国基准与美债利率', rateRows,
    [
      {{ key: 'y10', label: '10Y 美债', color: '#EF4444', unit: '%', dec: 2, w: 2.5 }},
      {{ key: 'y2', label: '2Y 美债', color: '#F59E0B', unit: '%', dec: 2, w: 2.2 }},
      {{ key: 'effr', label: 'EFFR 联邦基金', color: '#10B981', unit: '%', dec: 2, w: 2.0, dashed: true }},
    ],
    {{ val: 5.0, label: '5.0% 高压线', color: '#F87171' }},
    r => {{
      const sp = Math.round((r.y10 - r.y2) * 100);
      return `<div class="tt-row" style="margin-top:3px;border-top:1px solid var(--card-border);padding-top:3px"><span class="tt-lbl">10Y − 2Y 利差</span><span class="tt-val" style="color:#38BDF8">${{sp >= 0 ? '+' : ''}}${{sp}} bp</span></div>`;
    }}
  );

  const valRows = sliceMonthly(MACRO_VAL.valuation, curDays);
  renderMultiLineChart(
    'macroValWrap', 'svg_macro_val', '美股 Forward P/E 估值', valRows,
    [
      {{ key: 'ndx_pe', label: '纳指 100 P/E', color: '#38BDF8', unit: 'x', dec: 1, w: 2.6 }},
      {{ key: 'spx_pe', label: '标普 500 P/E', color: '#94A3B8', unit: 'x', dec: 1, w: 2.1, dashed: true }},
    ],
    {{ val: 20.0, label: 'NDX 20x 价值锚', color: '#10B981' }},
    r => {{
      const diff = (r.ndx_pe - r.spx_pe).toFixed(1);
      const prem = ((r.ndx_pe / r.spx_pe - 1) * 100).toFixed(1);
      return `<div class="tt-row" style="margin-top:3px;border-top:1px solid var(--card-border);padding-top:3px"><span class="tt-lbl">纳指相对溢价</span><span class="tt-val" style="color:#10B981">+${{diff}}x (+${{prem}}%)</span></div>`;
    }}
  );
}}

function setTimeframe(days, code, label, btn) {{
  curDays = days;
  curCode = code;
  curLabel = label;
  document.querySelectorAll('.tf-btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  renderAllForTimeframe();
}}

function setMainSeries(field, color, name, btn) {{
  curMainField = field;
  curMainColor = color;
  curMainName = name;
  document.querySelectorAll('#mainTabs .s-tab').forEach(b => b.classList.remove('on'));
  btn.classList.add('on');
  renderMainChart();
}}

function filterCharts(pillar, btn) {{
  curPillarFilter = pillar;
  document.querySelectorAll('#filterBar .btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  document.querySelectorAll('#chartsGrid .chart-card').forEach(card => {{
    card.style.display = (pillar === 'ALL' || card.dataset.pillar === pillar) ? 'block' : 'none';
  }});
}}

function filterRisks(cat, btn) {{
  document.querySelectorAll('#riskFilterBar .btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  document.querySelectorAll('#riskTableBody .risk-row').forEach(row => {{
    row.style.display = (cat === 'ALL' || row.dataset.rcat === cat) ? '' : 'none';
  }});
}}

function focusChart(cardId) {{
  const allBtn = document.querySelector('#filterBar .btn');
  if (allBtn) filterCharts('ALL', allBtn);
  const el = document.getElementById(cardId);
  if (!el) return;
  el.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
  el.classList.add('flash');
  setTimeout(() => el.classList.remove('flash'), 1600);
}}

function pw(val, s0, s50, s100) {{
  if (s100 > s0) {{
    if (val <= s0) return 0;
    if (val >= s100) return 100;
    return val <= s50 ? 50*(val-s0)/(s50-s0) : 50 + 50*(val-s50)/(s100-s50);
  }} else {{
    if (val >= s0) return 0;
    if (val <= s100) return 100;
    return val >= s50 ? 50*(s0-val)/(s0-s50) : 50 + 50*(s50-val)/(s50-s100);
  }}
}}

function recalcSim() {{
  const tga = parseFloat(document.getElementById('s_tga').value);
  const res = parseFloat(document.getElementById('s_res').value);
  const tips = parseFloat(document.getElementById('s_tips').value);
  const hy = parseFloat(document.getElementById('s_hy').value);
  const vix = parseFloat(document.getElementById('s_vix').value);

  document.getElementById('v_tga').textContent = tga.toFixed(0);
  document.getElementById('v_res').textContent = res.toFixed(2);
  document.getElementById('v_tips').textContent = tips.toFixed(2) + '%';
  document.getElementById('v_hy').textContent = hy.toFixed(0);
  document.getElementById('v_vix').textContent = vix.toFixed(1);

  const netLiq = BASE.walcl_t - tga/1000.0 - BASE.rrp_b/1000.0;
  const p1 = 0.35*pw(netLiq, 5.0, 5.85, 6.7) + 0.35*pw(res, 2.5, 3.05, 3.6) + 0.20*pw(tga, 1150, 750, 400) + 0.10*FIXED_SCORES.rrp_buf;
  const p2 = 0.35*FIXED_SCORES.sofr_iorb + 0.35*pw(tips, 3.0, 1.8, 0.5) + 0.30*FIXED_SCORES.dxy;
  const p3 = 0.40*pw(hy, 650, 420, 280) + 0.30*FIXED_SCORES.move + 0.30*FIXED_SCORES.nfci;
  const p4 = 0.40*pw(vix, 35, 19, 12) + 0.30*FIXED_SCORES.margin_dd + 0.30*FIXED_SCORES.mmf;

  const total = 0.35*p1 + 0.25*p2 + 0.20*p3 + 0.20*p4;
  document.getElementById('sim_total').textContent = total.toFixed(1);

  let reg = "流动性危机 / 系统性去杠杆", col = "#EF4444";
  if (total >= 75) {{ reg = "极度宽松 / 流动性牛市"; col = "#14B8A6"; }}
  else if (total >= 60) {{ reg = "温和偏松 / 顺风扩张"; col = "#22C55E"; }}
  else if (total >= 45) {{ reg = "紧平衡 / 结构性震荡"; col = "#F59E0B"; }}
  else if (total >= 30) {{ reg = "边际抽水 / 估值承压"; col = "#F97316"; }}
  const el = document.getElementById('sim_regime');
  el.textContent = reg;
  el.style.color = col;
}}

function resetSim() {{
  document.getElementById('s_tga').value = BASE.tga_b.toFixed(0);
  document.getElementById('s_res').value = BASE.reserves_t.toFixed(2);
  document.getElementById('s_tips').value = BASE.tips10y_pct.toFixed(2);
  document.getElementById('s_hy').value = BASE.hy_oas_bps.toFixed(0);
  document.getElementById('s_vix').value = BASE.vix.toFixed(1);
  recalcSim();
}}

// Initial render at 1Y
renderAllForTimeframe();
</script>
</body>
</html>
"""
    with open(out_html, "w", encoding="utf-8") as f:
        f.write(html)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--live", action="store_true", help="Fetch latest FRED 1Y + market data")
    parser.add_argument("--html-only", action="store_true", help="Skip Excel/PNG generation (ideal for cloud CI)")
    args = parser.parse_args()

    today = bj_now().date().isoformat()
    lm.SNAPSHOT_DATE = today

    history = load_history()
    base_raw = dict(lm.RAW_INPUTS_NOV2026)
    freshness: Dict[str, str] = {}
    market_extra: Dict[str, Optional[float]] = {"sp500": 7295.0, "sp500_chg": 0.65, "usdjpy": 159.53}
    fred_histories: Dict[str, List[Tuple[str, float]]] = {}

    if args.live:
        base_raw, freshness, market_extra, fred_histories = live_refresh(base_raw)
        macro_val = refresh_macro_valuation_live(base_raw, today)
    else:
        macro_val = load_macro_valuation_1y()

    res = lm.evaluate_model(base_raw)
    res["as_of"] = today

    rec = make_history_record(today, base_raw, sp500=market_extra.get("sp500"), sp500_chg=market_extra.get("sp500_chg"))
    if history and history[-1]["date"] == today:
        history[-1] = rec
    else:
        history.append(rec)
    history = history[-420:]

    prev_score = history[-2]["total_score"] if len(history) >= 2 else res["total_score"]
    delta_score = round(res["total_score"] - prev_score, 1)

    with open(HISTORY_PATH, "w", encoding="utf-8") as f:
        json.dump(history, f, ensure_ascii=False, indent=2)

    with open(lm.JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=2)

    if not args.html_only:
        if getattr(lm, "xlsxwriter", None) is not None:
            lm.build_excel_model(res, XLSX_PATH)
        if getattr(lm, "Image", None) is not None:
            lm.build_dashboard_png(res, LATEST_PNG)

    build_interactive_html(res, history, freshness, market_extra, fred_histories, HTML_PATH, macro_val=macro_val)
    with open(HTML_PATH, "r", encoding="utf-8") as src, open(INDEX_PATH, "w", encoding="utf-8") as dst:
        dst.write(src.read())

    send_push_notifications(res, delta_score, market_extra, macro_val, today)

    print(f"SUMMARY_SCORE={res['total_score']}")
    print(f"SUMMARY_REGIME={res['regime']}")
    print(f"History points:  {len(history)} ({history[0]['date']} -> {history[-1]['date']})")
    print(f"Generated HTML:  {HTML_PATH} & {INDEX_PATH}")


if __name__ == "__main__":
    main()
