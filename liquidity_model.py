#!/usr/bin/env python3
"""
US Equity Market Liquidity Index (USLI v1.0)
美股市场流动性四支柱量化评估模型（含 FRED 实时拉取、Excel 动态公式表与高清仪表盘输出）

Usage:
  python liquidity_model.py                  # 使用内置 2026年11月底校准数据运行并生成 Excel + Dashboard
  python liquidity_model.py --fetch-fred     # 联网从 FRED 公开 CSV 自动更新最新周度/日度数据（无需 API Key）
"""

import argparse
import csv
import io
import json
import os
import urllib.request
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

try:
    import xlsxwriter
except ImportError:
    xlsxwriter = None

try:
    from PIL import Image, ImageDraw, ImageFont
except ImportError:
    Image = ImageDraw = ImageFont = None

OUT_DIR = os.path.dirname(os.path.abspath(__file__))
os.makedirs(OUT_DIR, exist_ok=True)
XLSX_PATH = os.path.join(OUT_DIR, "US_Market_Liquidity_Model_2026.xlsx")
DASH_PNG = os.path.join(OUT_DIR, "us_liquidity_dashboard_2026_11.png")
JSON_PATH = os.path.join(OUT_DIR, "usli_snapshot_2026_11.json")


@dataclass
class Indicator:
    key: str
    pillar: str
    name_cn: str
    fred_id: Optional[str]
    unit: str
    value: float
    # Scoring anchors: linear interpolation clipped to [0, 100]
    # score_0 = extreme tight/crisis, score_50 = neutral, score_100 = ample/loose
    score_0: float
    score_50: float
    score_100: float
    weight_in_pillar: float
    warning_desc: str
    note: str


# Pillar weights (sum = 1.00)
PILLAR_WEIGHTS = {
    "P1_Quantity": 0.35,   # 美联储基础美元净流动性（量）
    "P2_Funding":  0.25,   # 货币市场融资压力与无风险利率/美元（价）
    "P3_Credit":   0.20,   # 信用利差与广义金融条件（信用与抵押品）
    "P4_Equity":   0.20,   # 美股微观结构、杠杆与场外现金（股市资金面）
}

PILLAR_NAMES = {
    "P1_Quantity": "支柱一：央行基础净流动性 (35%)",
    "P2_Funding":  "支柱二：融资压力与利率价格 (25%)",
    "P3_Credit":   "支柱三：信用利差与金融条件 (20%)",
    "P4_Equity":   "支柱四：股市微观结构与资金流 (20%)",
}

# Late November 2026 calibrated live snapshot (Week ending Nov 25–27, 2026)
SNAPSHOT_DATE = "2026-11-28"
RAW_INPUTS_NOV2026 = {
    "walcl_t":      6.732,  # Fed Total Assets ($T), H.4.1 Nov 25, 2026
    "tga_b":        923.6,  # Treasury General Account ($B)
    "rrp_b":        0.35,   # Overnight Reverse Repo ($B)
    "reserves_t":   2.95,   # Bank Reserves ($T, range 2.93-2.98T)
    "qt_mode":      1.0,    # 1 = QT ended / T-bill reserve management, 0 = passive QT, -1 = aggressive QT
    "sofr_pct":     3.95,   # SOFR (%)
    "iorb_pct":     3.90,   # IORB (%)
    "ust10y_pct":   4.94,   # 10Y Treasury Yield (%)
    "tips10y_pct":  2.78,   # 10Y TIPS Real Yield (%)
    "dxy":          104.01, # US Dollar Index
    "hy_oas_bps":   360.0,  # ICE BofA US High Yield OAS (bps, range 347-376)
    "move_idx":     106.3,  # ICE BofA MOVE Index
    "nfci":         -0.44,  # Chicago Fed NFCI (Nov 20, 2026)
    "vix":          25.3,   # CBOE VIX (late Nov range 23.8-26.8)
    "margin_dd_pct": -3.3,  # Margin Debt drawdown from Jun 2026 peak ($1.50T -> $1.45T)
    "mmf_t":        7.98,   # ICI US Money Market Fund Assets ($T)
}


def score_piecewise(val: float, s0: float, s50: float, s100: float) -> float:
    """Piecewise linear map: s0 -> 0, s50 -> 50, s100 -> 100 (supports both ascending and descending metrics)."""
    if s100 > s0:  # higher is more liquid
        if val <= s0:
            return 0.0
        if val >= s100:
            return 100.0
        if val <= s50:
            return 50.0 * (val - s0) / (s50 - s0)
        return 50.0 + 50.0 * (val - s50) / (s100 - s50)
    else:  # lower is more liquid (e.g., spreads, yields, VIX, TGA)
        if val >= s0:
            return 0.0
        if val <= s100:
            return 100.0
        if val >= s50:
            return 50.0 * (s0 - val) / (s0 - s50)
        return 50.0 + 50.0 * (s50 - val) / (s50 - s100)


def build_indicators(raw: Dict[str, float]) -> List[Indicator]:
    net_liq_t = round(raw["walcl_t"] - raw["tga_b"] / 1000.0 - raw["rrp_b"] / 1000.0, 3)
    sofr_iorb_bps = round((raw["sofr_pct"] - raw["iorb_pct"]) * 100.0, 1)

    return [
        # Pillar 1: Central Bank Quantity (35%)
        Indicator("net_liq", "P1_Quantity", "美联储净流动性 (WALCL−TGA−RRP)", "WALCL/WTREGEN/RRP", "$T",
                  net_liq_t, 5.00, 5.85, 6.70, 0.35, "< $5.5T 警戒", "QT已停，但高TGA压制总量"),
        Indicator("reserves", "P1_Quantity", "商业银行准备金 (WRESBAL)", "WRESBAL", "$T",
                  raw["reserves_t"], 2.50, 3.05, 3.60, 0.35, "< $2.8T 紧缺红线", "贴近 $3.0T 充足准备金敏感带"),
        Indicator("tga", "P1_Quantity", "财政部一般账户 (TGA 抽水)", "WTREGEN", "$B",
                  raw["tga_b"], 1150.0, 750.0, 400.0, 0.20, "> $850B 显著抽水", "高位 $924B 叠加 RRP 归零直击准备金"),
        Indicator("rrp_buf", "P1_Quantity", "ON RRP 缓冲池余额", "RRPONTSYD", "$B",
                  raw["rrp_b"], 0.0, 300.0, 800.0, 0.10, "归零 = 无缓冲垫", "已耗尽至 $0.35B，失去财政发债减震器"),

        # Pillar 2: Money Market Funding & Price of Money (25%)
        Indicator("sofr_iorb", "P2_Funding", "SOFR − IORB 回购利差", "SOFR/IORB", "bps",
                  sofr_iorb_bps, 20.0, 2.0, -8.0, 0.35, "> +10bps 融资吃紧", "当前 +5bps，轻度偏紧但未失控"),
        Indicator("tips10y", "P2_Funding", "10Y TIPS 实际利率", "DFII10", "%",
                  raw["tips10y_pct"], 3.00, 1.80, 0.50, 0.35, "> 2.2% 强压科技估值", "2.78% 处于高压区，压制长久期资产"),
        Indicator("dxy", "P2_Funding", "美元指数 (DXY)", "DTWEXBGS", "点",
                  raw["dxy"], 112.0, 102.0, 94.0, 0.30, "> 105 全球美元收紧", "104.0 偏强，抑制离岸风险偏好"),

        # Pillar 3: Credit Spreads & Financial Conditions (20%)
        Indicator("hy_oas", "P3_Credit", "美国高收益债利差 (HY OAS)", "BAMLH0A0HYM2", "bps",
                  raw["hy_oas_bps"], 650.0, 420.0, 280.0, 0.40, "> 500bps 信用压力", "360bps 温和走阔但仍低于历史中位数"),
        Indicator("move", "P3_Credit", "美债波动率 (MOVE Index)", "MOVE", "点",
                  raw["move_idx"], 150.0, 100.0, 65.0, 0.30, "> 120 抵押品折扣扩大", "106.3 温和偏高，债市有序波动"),
        Indicator("nfci", "P3_Credit", "芝加哥联储金融条件 (NFCI)", "NFCI", "指数",
                  raw["nfci"], 0.50, -0.25, -0.75, 0.30, "> 0.0 紧于历史均值", "-0.44 仍处宽松区，无系统性冻结"),

        # Pillar 4: Equity Microstructure & Flows (20%)
        Indicator("vix", "P4_Equity", "标普波动率 (CBOE VIX)", "VIXCLS", "点",
                  raw["vix"], 35.0, 19.0, 12.0, 0.40, "> 25 盘口深度骤降", "25.3 反映 AI 仓位去化与高波动"),
        Indicator("margin_dd", "P4_Equity", "融资余额距峰值回撤 (Margin)", "FINRA", "%",
                  raw["margin_dd_pct"], -12.0, -4.0, 2.0, 0.30, "< -8% 确认熊市去杠杆", "-3.3% 温和降温，未现恐慌强平"),
        Indicator("mmf", "P4_Equity", "货币基金场外现金 (MMF)", "ICI_MMF", "$T",
                  raw["mmf_t"], 4.50, 6.50, 8.20, 0.30, "> $7.5T 潜在买盘厚", "$7.98T 天量现金构成中期逢低托底"),
    ]


def classify_regime(score: float) -> Tuple[str, str, str]:
    if score >= 75:
        return "极度宽松 / 流动性牛市", "积极进攻：超配高弹性成长、AI 科技与小盘股", "#0D9488"
    if score >= 60:
        return "温和偏松 / 顺风扩张", "偏多配置：标配/超配大盘科技与周期成长", "#16A34A"
    if score >= 45:
        return "紧平衡 / 结构性震荡", "均衡防御：精选高确定性盈利资产，逢急跌分批布局，控制杠杆", "#D97706"
    if score >= 30:
        return "边际抽水 / 估值承压", "谨慎防御：降杠杆、增配现金/短债与高股息防御板块", "#EA580C"
    return "流动性危机 / 系统性去杠杆", "极端避险：现金与国债为王，等待美联储紧急注入流动性拐点", "#DC2626"


def evaluate_model(raw: Dict[str, float]) -> Dict:
    indicators = build_indicators(raw)
    pillar_scores: Dict[str, float] = {}
    ind_results = []

    for ind in indicators:
        sc = round(score_piecewise(ind.value, ind.score_0, ind.score_50, ind.score_100), 1)
        ind_results.append({
            "key": ind.key,
            "pillar": ind.pillar,
            "name_cn": ind.name_cn,
            "fred_id": ind.fred_id or "-",
            "unit": ind.unit,
            "value": ind.value,
            "score_0": ind.score_0,
            "score_50": ind.score_50,
            "score_100": ind.score_100,
            "weight_in_pillar": ind.weight_in_pillar,
            "score": sc,
            "warning_desc": ind.warning_desc,
            "note": ind.note,
        })

    for p_key in PILLAR_WEIGHTS:
        p_inds = [x for x in ind_results if x["pillar"] == p_key]
        pillar_scores[p_key] = round(sum(x["score"] * x["weight_in_pillar"] for x in p_inds), 1)

    total_score = round(sum(pillar_scores[p] * w for p, w in PILLAR_WEIGHTS.items()), 1)
    regime, action, color = classify_regime(total_score)

    # Stress-test scenarios
    bull_raw = dict(raw, tga_b=650.0, reserves_t=3.20, tips10y_pct=2.10, sofr_pct=3.88, vix=16.0, hy_oas_bps=310.0)
    bear_raw = dict(raw, tga_b=1050.0, reserves_t=2.68, tips10y_pct=3.05, sofr_pct=4.08, vix=33.0, hy_oas_bps=520.0, nfci=0.15, margin_dd_pct=-9.5)

    def quick_total(r):
        inds = build_indicators(r)
        ps = {pk: sum(score_piecewise(i.value, i.score_0, i.score_50, i.score_100) * i.weight_in_pillar
                      for i in inds if i.pillar == pk) for pk in PILLAR_WEIGHTS}
        return round(sum(ps[pk] * w for pk, w in PILLAR_WEIGHTS.items()), 1)

    return {
        "as_of": SNAPSHOT_DATE,
        "total_score": total_score,
        "regime": regime,
        "action": action,
        "color": color,
        "pillar_scores": pillar_scores,
        "indicators": ind_results,
        "stress_tests": {
            "bull_easing": {"label": "乐观：TGA 回落至 $650B + 实际利率降至 2.1% + VIX 回落至 16", "score": quick_total(bull_raw)},
            "current":     {"label": "当前基准（2026年11月底实际状态）", "score": total_score},
            "bear_crunch": {"label": "压力测试：准备金破 $2.7T + SOFR 跳升 +18bp + HY OAS 破 520bp", "score": quick_total(bear_raw)},
        },
        "raw_inputs": raw,
    }


def fetch_fred_latest(series_id: str) -> Optional[float]:
    url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"
    req = urllib.request.Request(url, headers={"User-Agent": "USLI-Model/1.0"})
    with urllib.request.urlopen(req, timeout=12) as resp:
        text = resp.read().decode("utf-8")
    reader = list(csv.reader(io.StringIO(text)))
    for row in reversed(reader[1:]):
        if len(row) >= 2 and row[1] not in ("", "."):
            return float(row[1])
    return None


def update_from_fred(raw: Dict[str, float]) -> Dict[str, float]:
    mapping = [
        ("WALCL", "walcl_t", 1e-6),       # Millions -> Trillions
        ("WTREGEN", "tga_b", 1e-3),       # Millions -> Billions
        ("RRPONTSYD", "rrp_b", 1.0),      # Billions
        ("WRESBAL", "reserves_t", 1e-3),  # Billions -> Trillions
        ("SOFR", "sofr_pct", 1.0),
        ("IORB", "iorb_pct", 1.0),
        ("DGS10", "ust10y_pct", 1.0),
        ("DFII10", "tips10y_pct", 1.0),
        ("BAMLH0A0HYM2", "hy_oas_bps", 100.0),  # % -> bps
        ("NFCI", "nfci", 1.0),
        ("VIXCLS", "vix", 1.0),
    ]
    out = dict(raw)
    for sid, key, mult in mapping:
        try:
            v = fetch_fred_latest(sid)
            if v is not None:
                out[key] = round(v * mult, 3)
                print(f"[FRED OK] {sid} -> {key} = {out[key]}")
        except Exception as exc:
            print(f"[FRED SKIP] {sid}: {exc}")
    return out


# =========================================================
# Generate Live-Formula Excel Workbook (.xlsx)
# =========================================================
def build_excel_model(res: Dict, xlsx_path: str):
    wb = xlsxwriter.Workbook(xlsx_path)

    # Formats
    f_title = wb.add_format({"bold": True, "font_size": 15, "font_color": "#FFFFFF", "bg_color": "#0F172A", "valign": "vcenter", "indent": 1})
    f_sub   = wb.add_format({"font_size": 10, "font_color": "#CBD5E1", "bg_color": "#0F172A", "valign": "vcenter", "indent": 1})
    f_sec   = wb.add_format({"bold": True, "font_size": 11, "font_color": "#FFFFFF", "bg_color": "#1E293B", "valign": "vcenter", "indent": 1})
    f_hdr   = wb.add_format({"bold": True, "font_size": 10, "font_color": "#FFFFFF", "bg_color": "#334155", "align": "center", "valign": "vcenter", "border": 1})
    f_txt   = wb.add_format({"font_size": 10, "valign": "vcenter", "border": 1})
    f_inp   = wb.add_format({"font_size": 10, "bold": True, "font_color": "#1D4ED8", "bg_color": "#EFF6FF", "align": "right", "valign": "vcenter", "border": 1, "num_format": "0.00"})
    f_calc  = wb.add_format({"font_size": 10, "bold": True, "font_color": "#0F172A", "bg_color": "#F8FAFC", "align": "right", "valign": "vcenter", "border": 1, "num_format": "0.00"})
    f_pct   = wb.add_format({"font_size": 10, "align": "center", "valign": "vcenter", "border": 1, "num_format": "0%"})
    f_sc    = wb.add_format({"font_size": 10, "bold": True, "align": "center", "valign": "vcenter", "border": 1, "num_format": "0.0"})
    f_tot   = wb.add_format({"font_size": 13, "bold": True, "font_color": "#B45309", "bg_color": "#FEF3C7", "align": "center", "valign": "vcenter", "border": 2, "num_format": "0.0"})
    f_reg   = wb.add_format({"font_size": 11, "bold": True, "font_color": "#92400E", "bg_color": "#FEF3C7", "align": "left", "valign": "vcenter", "border": 2, "indent": 1})

    # Sheet 1: Live Liquidity Scorecard (100% live formulas!)
    ws = wb.add_worksheet("美股流动性打分模型")
    ws.hide_gridlines(2)
    ws.set_column("A:A", 28)
    ws.set_column("B:B", 16)
    ws.set_column("C:C", 13)
    ws.set_column("D:D", 9)
    ws.set_column("E:G", 11)
    ws.set_column("H:H", 11)
    ws.set_column("I:I", 12)
    ws.set_column("J:J", 22)
    ws.set_column("K:K", 34)

    ws.set_row(0, 30)
    ws.set_row(1, 20)
    ws.merge_range("A1:K1", "美股市场流动性四支柱量化评估模型 (USLI v1.0) — 实时公式版", f_title)
    ws.merge_range("A2:K2", f"数据基准：{res['as_of']}（蓝色单元格为每周可手动更新的输入项，其余得分与状态均由公式自动实时重算）", f_sub)

    # Raw Fed H.4.1 / Market Inputs block (Rows 4–7)
    ws.merge_range("A4:K4", "一、核心原始输入（每周四美东 16:30 联储 H.4.1 公布后更新蓝色格）", f_sec)
    ws.write_row("A5", ["WALCL 总资产($T)", "TGA 余额($B)", "ON RRP ($B)", "SOFR (%)", "IORB (%)",
                        "自动计算: 净流动性($T)", "自动计算: SOFR-IORB(bps)", "", "", "", ""], f_hdr)
    r = res["raw_inputs"]
    ws.write("A6", r["walcl_t"], f_inp)
    ws.write("B6", r["tga_b"], f_inp)
    ws.write("C6", r["rrp_b"], f_inp)
    ws.write("D6", r["sofr_pct"], f_inp)
    ws.write("E6", r["iorb_pct"], f_inp)
    ws.write_formula("F6", "=A6-B6/1000-C6/1000", f_calc)
    ws.write_formula("G6", "=(D6-E6)*100", f_calc)

    # Main Indicator Scoring Table (Rows 9–23)
    ws.merge_range("A8:K8", "二、四支柱 13 项指标明细与 0–100 标准化打分（0=极度紧缩，50=中性，100=极度宽松）", f_sec)
    headers = ["指标名称", "数据代码(FRED)", "当前值", "单位", "0分(危机)", "50分(中性)", "100分(宽松)", "支柱内权重", "指标得分", "警戒阈值", "当前状态解读"]
    ws.write_row("A9", headers, f_hdr)
    ws.set_row(8, 22)

    row_idx = 10  # 1-based Excel row
    pillar_row_ranges: Dict[str, List[int]] = {k: [] for k in PILLAR_WEIGHTS}

    for ind in res["indicators"]:
        ws.set_row(row_idx - 1, 20)
        ws.write(row_idx - 1, 0, ind["name_cn"], f_txt)
        ws.write(row_idx - 1, 1, ind["fred_id"], f_txt)

        # Link derived cells to Row 6, others are editable blue inputs
        if ind["key"] == "net_liq":
            ws.write_formula(row_idx - 1, 2, "=F6", f_calc)
        elif ind["key"] == "tga":
            ws.write_formula(row_idx - 1, 2, "=B6", f_calc)
        elif ind["key"] == "rrp_buf":
            ws.write_formula(row_idx - 1, 2, "=C6", f_calc)
        elif ind["key"] == "sofr_iorb":
            ws.write_formula(row_idx - 1, 2, "=G6", f_calc)
        else:
            ws.write(row_idx - 1, 2, ind["value"], f_inp)

        ws.write(row_idx - 1, 3, ind["unit"], f_txt)
        ws.write(row_idx - 1, 4, ind["score_0"], f_calc)
        ws.write(row_idx - 1, 5, ind["score_50"], f_calc)
        ws.write(row_idx - 1, 6, ind["score_100"], f_calc)
        ws.write(row_idx - 1, 7, ind["weight_in_pillar"], f_pct)

        # Piecewise linear Excel formula handling both ascending (G>E) and descending (G<E) indicators
        c_ref, e_ref, f_ref, g_ref = f"C{row_idx}", f"E{row_idx}", f"F{row_idx}", f"G{row_idx}"
        if ind["score_100"] > ind["score_0"]:
            formula = f"=IF({c_ref}<={e_ref},0,IF({c_ref}>={g_ref},100,IF({c_ref}<={f_ref},50*({c_ref}-{e_ref})/({f_ref}-{e_ref}),50+50*({c_ref}-{f_ref})/({g_ref}-{f_ref}))))"
        else:
            formula = f"=IF({c_ref}>={e_ref},0,IF({c_ref}<={g_ref},100,IF({c_ref}>={f_ref},50*({e_ref}-{c_ref})/({e_ref}-{f_ref}),50+50*({f_ref}-{c_ref})/({f_ref}-{g_ref}))))"
        ws.write_formula(row_idx - 1, 8, formula, f_sc)
        ws.write(row_idx - 1, 9, ind["warning_desc"], f_txt)
        ws.write(row_idx - 1, 10, ind["note"], f_txt)

        pillar_row_ranges[ind["pillar"]].append(row_idx)
        row_idx += 1

    # Conditional formatting on score column I10:I22
    ws.conditional_format(f"I10:I{row_idx-1}", {"type": "3_color_scale",
                                                "min_color": "#FCA5A5", "mid_color": "#FDE68A", "max_color": "#86EFAC"})

    # Pillar Summary & Total USLI Score (Rows 24–30)
    sum_start = row_idx + 1
    ws.merge_range(f"A{sum_start}:K{sum_start}", "三、四大支柱汇总与综合流动性状态判定", f_sec)
    ws.write_row(f"A{sum_start+1}", ["流动性支柱", "模型权重", "支柱得分 (0-100)", "加权贡献", "状态判定", "", "", "", "", "", ""], f_hdr)

    p_rows = []
    cur = sum_start + 2
    for pk, pw in PILLAR_WEIGHTS.items():
        r_list = pillar_row_ranges[pk]
        r_min, r_max = min(r_list), max(r_list)
        ws.write(cur - 1, 0, PILLAR_NAMES[pk], f_txt)
        ws.write(cur - 1, 1, pw, f_pct)
        ws.write_formula(cur - 1, 2, f"=SUMPRODUCT(H{r_min}:H{r_max},I{r_min}:I{r_max})", f_sc)
        ws.write_formula(cur - 1, 3, f"=B{cur}*C{cur}", f_sc)
        ws.merge_range(cur - 1, 4, cur - 1, 10,
                       f'=IF(C{cur}>=65,"宽松顺风",IF(C{cur}>=45,"紧平衡 / 中性偏紧",IF(C{cur}>=30,"明显偏紧 / 承压","危机警戒")))',
                       f_txt)
        p_rows.append(cur)
        cur += 1

    # Total USLI Row
    ws.set_row(cur - 1, 28)
    ws.write(cur - 1, 0, "USLI 美股流动性综合评分", f_tot)
    ws.write_formula(cur - 1, 1, f"=SUM(B{p_rows[0]}:B{p_rows[-1]})", f_pct)
    ws.write_formula(cur - 1, 2, f"=SUM(D{p_rows[0]}:D{p_rows[-1]})", f_tot)
    ws.write_formula(cur - 1, 3, f"=C{cur}", f_tot)
    ws.merge_range(cur - 1, 4, cur - 1, 10,
                   f'=IF(C{cur}>=75,"极度宽松：积极进攻高弹性成长",IF(C{cur}>=60,"温和偏松：顺风配置风险资产",IF(C{cur}>=45,"紧平衡/结构性震荡：精选盈利+逢跌分批布局、控杠杆",IF(C{cur}>=30,"边际抽水：降杠杆防御","流动性危机：现金国债为王"))))',
                   f_reg)

    # Sheet 2: Weekly Tracking Log Template
    ws2 = wb.add_worksheet("周度跟踪日志")
    ws2.set_column("A:L", 14)
    ws2.write_row("A1", ["日期", "WALCL($T)", "TGA($B)", "RRP($B)", "净流动性($T)", "准备金($T)",
                         "SOFR-IORB(bp)", "10Y TIPS(%)", "HY OAS(bp)", "VIX", "USLI总分", "市场备注"], f_hdr)
    ws2.write_row("A2", [res["as_of"], r["walcl_t"], r["tga_b"], r["rrp_b"],
                         round(r["walcl_t"] - r["tga_b"]/1000 - r["rrp_b"]/1000, 3),
                         r["reserves_t"], round((r["sofr_pct"] - r["iorb_pct"])*100, 1),
                         r["tips10y_pct"], r["hy_oas_bps"], r["vix"], res["total_score"],
                         "高实际利率+高TGA压制，信用未恶化"], f_txt)

    wb.close()


# =========================================================
# Generate High-DPI Visual Dashboard PNG via Pillow
# =========================================================
def build_dashboard_png(res: Dict, png_path: str):
    W, H = 2000, 1280
    img = Image.new("RGB", (W, H), (248, 250, 252))
    draw = ImageDraw.Draw(img)

    fp = "/System/Library/Fonts/PingFang.ttc"
    f_h1   = ImageFont.truetype(fp, 38, index=8)
    f_h2   = ImageFont.truetype(fp, 24, index=8)
    f_h3   = ImageFont.truetype(fp, 20, index=8)
    f_big  = ImageFont.truetype(fp, 66, index=8)
    f_body = ImageFont.truetype(fp, 19, index=2)
    f_bold = ImageFont.truetype(fp, 19, index=5)
    f_sm   = ImageFont.truetype(fp, 16, index=2)

    # Top dark executive banner
    draw.rectangle([(0, 0), (W, 118)], fill=(15, 23, 42))
    draw.rectangle([(0, 0), (W, 8)], fill=(217, 119, 6))
    draw.text((44, 24), "美股市场流动性量化评估仪表盘（USLI v1.0）", fill=(255, 255, 255), font=f_h1)
    draw.text((44, 76), f"评估基准日期：{res['as_of']}  |  数据来源：美联储 H.4.1 / NY Fed SOFR / ICE BofA / 芝加哥联储 NFCI / ICI", fill=(148, 163, 184), font=f_body)

    # Left Top Card: Total Score Gauge Card
    draw.rounded_rectangle([(44, 142), (620, 470)], radius=14, fill=(255, 255, 255), outline=(226, 232, 240), width=2)
    draw.rectangle([(44, 142), (620, 150)], fill=(217, 119, 6))
    draw.text((70, 168), "USLI 综合流动性得分（0–100）", fill=(71, 85, 105), font=f_h3)

    tot = res["total_score"]
    draw.text((70, 208), f"{tot:.1f}", fill=(15, 23, 42), font=f_big)
    draw.text((235, 248), "/ 100", fill=(148, 163, 184), font=f_h2)

    # Horizontal gauge bar (0 -> 100)
    gx0, gx1, gy = 70, 590, 315
    seg_cols = [(220, 38, 38), (234, 88, 12), (217, 119, 6), (22, 163, 74), (13, 148, 136)]
    seg_w = (gx1 - gx0) // 5
    for idx, sc in enumerate(seg_cols):
        draw.rectangle([(gx0 + idx * seg_w, gy), (gx0 + (idx + 1) * seg_w - 3, gy + 20)], fill=sc)
    # Marker triangle/pin
    mx = int(gx0 + (tot / 100.0) * (gx1 - gx0))
    draw.polygon([(mx, gy - 4), (mx - 10, gy - 18), (mx + 10, gy - 18)], fill=(15, 23, 42))
    draw.text((gx0, gy + 26), "0 危机", fill=(100, 116, 139), font=f_sm)
    draw.text(((gx0 + gx1)//2 - 28, gy + 26), "50 中性", fill=(100, 116, 139), font=f_sm)
    draw.text((gx1 - 66, gy + 26), "100 宽松", fill=(100, 116, 139), font=f_sm)

    # Regime badge
    draw.rounded_rectangle([(70, 376), (590, 448)], radius=10, fill=(254, 243, 199), outline=(217, 119, 6), width=2)
    draw.text((88, 386), f"当前象限：{res['regime']}", fill=(146, 64, 14), font=f_h3)
    draw.text((88, 418), f"配置建议：{res['action'][:30]}", fill=(120, 53, 15), font=f_sm)

    # Right Top Card: 4-Pillar Score Bars
    draw.rounded_rectangle([(648, 142), (1956, 470)], radius=14, fill=(255, 255, 255), outline=(226, 232, 240), width=2)
    draw.text((678, 166), "四大支柱分项得分拆解（结构分化：价格紧、信用稳、总量贴红线）", fill=(15, 23, 42), font=f_h2)

    p_order = ["P1_Quantity", "P2_Funding", "P3_Credit", "P4_Equity"]
    bx0, bx1 = 1090, 1850
    for idx, pk in enumerate(p_order):
        py = 222 + idx * 58
        ps = res["pillar_scores"][pk]
        draw.text((678, py + 4), PILLAR_NAMES[pk], fill=(30, 41, 59), font=f_bold)
        # Track
        draw.rounded_rectangle([(bx0, py + 4), (bx1, py + 34)], radius=8, fill=(241, 245, 249))
        # Midline at 50
        mid_x = (bx0 + bx1) // 2
        draw.line([(mid_x, py), (mid_x, py + 38)], fill=(148, 163, 184), width=2)
        # Bar color
        if ps >= 60:
            bc = (13, 148, 136)
        elif ps >= 45:
            bc = (217, 119, 6)
        elif ps >= 30:
            bc = (234, 88, 12)
        else:
            bc = (220, 38, 38)
        bw = int((ps / 100.0) * (bx1 - bx0))
        draw.rounded_rectangle([(bx0, py + 4), (bx0 + max(10, bw), py + 34)], radius=8, fill=bc)
        draw.text((bx1 + 18, py + 4), f"{ps:.1f}", fill=bc, font=f_h2)

    # Bottom Left: 13-Indicator Full Scorecard Table
    draw.rounded_rectangle([(44, 496), (1380, 1228)], radius=14, fill=(255, 255, 255), outline=(226, 232, 240), width=2)
    draw.text((70, 516), "13 项核心流动性观测指标实时计分卡", fill=(15, 23, 42), font=f_h2)

    cols = [(70, "核心指标"), (430, "当前值"), (565, "得分"), (655, "警戒线"), (885, "当前边际诊断")]
    ty = 560
    draw.rectangle([(64, ty), (1360, ty + 38)], fill=(15, 23, 42))
    for cx, ct in cols:
        draw.text((cx, ty + 8), ct, fill=(255, 255, 255), font=f_bold)

    ry = ty + 42
    row_h = 47
    for idx, ind in enumerate(res["indicators"]):
        bg = (248, 250, 252) if idx % 2 == 0 else (255, 255, 255)
        draw.rectangle([(64, ry), (1360, ry + row_h)], fill=bg)
        draw.line([(64, ry + row_h), (1360, ry + row_h)], fill=(226, 232, 240), width=1)
        sc = ind["score"]
        sc_col = (13, 148, 136) if sc >= 60 else ((217, 119, 6) if sc >= 40 else (220, 38, 38))

        val_str = f"{ind['value']} {ind['unit']}"
        draw.text((70, ry + 12), ind["name_cn"], fill=(15, 23, 42), font=f_body)
        draw.text((430, ry + 12), val_str, fill=(15, 23, 42), font=f_bold)
        # Score pill
        draw.rounded_rectangle([(560, ry + 8), (636, ry + 38)], radius=6, fill=sc_col)
        draw.text((575, ry + 11), f"{sc:4.1f}", fill=(255, 255, 255), font=f_bold)
        draw.text((655, ry + 12), ind["warning_desc"], fill=(100, 116, 139), font=f_sm)
        draw.text((885, ry + 12), ind["note"], fill=(51, 65, 85), font=f_sm)
        ry += row_h

    # Bottom Right: Stress Test + Key Diagnosis Box
    draw.rounded_rectangle([(1408, 496), (1956, 868)], radius=14, fill=(255, 255, 255), outline=(226, 232, 240), width=2)
    draw.text((1434, 516), "情景压力测试（未来 1–2 季度）", fill=(15, 23, 42), font=f_h2)

    st_list = [
        ("乐观宽松情景", res["stress_tests"]["bull_easing"]["score"], (13, 148, 136), (240, 253, 250),
         "TGA 回落至 $650B + 10Y TIPS 回落至 2.1%\n准备金回升至 $3.2T，美股重启顺风主升"),
        ("当前基准状态", res["stress_tests"]["current"]["score"], (217, 119, 6), (254, 243, 199),
         "QT 已结束 + 信用稳健，但高利率 & 高 TGA 压制\n属“技术去杠杆”而非系统性流动性危机"),
        ("极端抽水压力", res["stress_tests"]["bear_crunch"]["score"], (220, 38, 38), (254, 242, 242),
         "准备金破 $2.7T + SOFR 利差破 +18bp + HY 破 520\n触发系统性去杠杆，需果断降仓避险"),
    ]
    for idx, (st_n, st_sc, st_c, st_bg, st_d) in enumerate(st_list):
        sy = 566 + idx * 96
        draw.rounded_rectangle([(1434, sy), (1930, sy + 84)], radius=10, fill=st_bg, outline=st_c, width=2)
        draw.text((1452, sy + 10), st_n, fill=st_c, font=f_h3)
        draw.text((1830, sy + 8), f"{st_sc:.1f}", fill=st_c, font=f_h2)
        draw.text((1452, sy + 40), st_d, fill=(51, 65, 85), font=f_sm)

    # Bottom Right Key Watchlist Card
    draw.rounded_rectangle([(1408, 892), (1956, 1228)], radius=14, fill=(15, 23, 42))
    draw.rectangle([(1408, 892), (1956, 900)], fill=(237, 28, 36))
    draw.text((1434, 916), "核心风控红线（每周必盯 4 信号）", fill=(255, 255, 255), font=f_h2)
    watch = [
        "1. 准备金红线：WRESBAL 若有效跌破 $2.8T，",
        "   回购市场极易复现 2019 年钱荒冲击。",
        "2. 融资利差：SOFR − IORB 若持续 > +10bps，",
        "   且 SRF 常备回购激增，即发危机预警。",
        "3. 信用溢出：HY OAS 若从 360bp 突破 450bp，",
        "   意味着股市回调正向实体信用蔓延。",
        "4. 杠杆拐点：Margin Debt 若较峰值回撤 > 8%，",
        "   历史上高概率确认中期熊市切换。",
    ]
    wy = 964
    for ln in watch:
        col = (248, 250, 252) if ln[0].isdigit() else (148, 163, 184)
        draw.text((1434, wy), ln, fill=col, font=f_sm)
        wy += 30

    draw.text((44, 1244), "USLI v1.0  |  注：支持运行 python liquidity_model.py --fetch-fred 自动从 FRED 拉取最新数据并刷新 Excel 与仪表盘", fill=(100, 116, 139), font=f_sm)
    img.save(png_path, dpi=(300, 300))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--fetch-fred", action="store_true", help="Fetch latest live series from FRED CSV endpoints")
    args = parser.parse_args()

    raw = dict(RAW_INPUTS_NOV2026)
    if args.fetch_fred:
        raw = update_from_fred(raw)

    res = evaluate_model(raw)
    with open(JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=2)

    build_excel_model(res, XLSX_PATH)
    build_dashboard_png(res, DASH_PNG)

    print("=== USLI v1.0 EVALUATION SUMMARY ===")
    print(f"As of: {res['as_of']}")
    print(f"TOTAL SCORE: {res['total_score']} / 100  |  Regime: {res['regime']}")
    for pk, ps in res["pillar_scores"].items():
        print(f"  - {PILLAR_NAMES[pk]}: {ps}")
    print("Stress Tests:")
    for k, v in res["stress_tests"].items():
        print(f"  - {v['label']}: {v['score']}")
    print("Outputs:")
    print("  Excel:", XLSX_PATH)
    print("  PNG:  ", DASH_PNG)
    print("  JSON: ", JSON_PATH)


if __name__ == "__main__":
    main()
