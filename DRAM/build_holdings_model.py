#!/usr/bin/env python3
"""
DRAM build_holdings_model.py
Builds DRAM_Holdings_Model_2026-05-24.xlsx with:
  Tab 1 — Holdings Analysis  (replaces DCF; ETF-adapted valuation)
  Tab 2 — Cycle Analysis     (replaces WACC; memory pricing cycle fundamentals)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

OUTPUT = Path(__file__).parent / "DRAM_Holdings_Model.xlsx"
TNR    = "Times New Roman"

# ── Market Data ───────────────────────────────────────────────────────────────
CURRENT_PRICE   = 52.82
NAV             = 53.16
INCEPTION_PRICE = 27.00
AUM_B           = 10.47     # billions
EXPENSE_RATIO   = 0.65      # percent
WEEK_52_HIGH    = 56.38
WEEK_52_LOW     = 26.14

# ── Scenario Prices ──────────────────────────────────────────────────────────
BEAR_PRICE  = 35.00
BASE_PRICE  = 70.00
BULL_PRICE  = 100.00
BEAR_PROB   = 0.20
BASE_PROB   = 0.60
BULL_PROB   = 0.20
EXPECTED_PRICE = BEAR_PRICE * BEAR_PROB + BASE_PRICE * BASE_PROB + BULL_PRICE * BULL_PROB

# ── Holdings ─────────────────────────────────────────────────────────────────
HOLDINGS = [
    # (rank, name, ticker, exchange, category, weight_pct, note)
    (1,  "SK Hynix",                   "000660.KS", "KRX",    "Pure Memory / HBM",      23.74,
         "HBM market leader (~57% share). Q1 2026: KRW 52.6T rev (+198% YoY), KRW 37.6T op profit (+405%), 72% margin. UBS target raised 1.7M KRW (May 11)."),
    (2,  "Samsung Electronics",        "005930.KS", "KRX",    "Memory / Logic / HBM",   19.78,
         "HBM4 challenger. DS division $36B op income Q1 2026 (94% of Samsung total profit). Losing near-term HBM share to SK Hynix due to HBM3E yield issues."),
    (3,  "Micron Technology (Swap 1)", "MU",        "NASDAQ", "DRAM / NAND / HBM",      12.17,
         "Only US pure-play memory. Q2 FY26: $23.86B rev. Q3 FY26 guide: $33.5B, 81% GM, EPS $19.15. FY26 consensus EPS $57.71. Mizuho PT $800 (raised May 19)."),
    (4,  "US Gov Obligations Fund",    "—",         "—",      "Liquidity / Collateral",  12.82,
         "First American Government Obligations Fund. Swap collateral — earns ~5% but creates drag vs equity benchmark. Not equity exposure."),
    (5,  "Micron Technology (Swap 2)", "MU",        "NASDAQ", "DRAM / NAND / HBM",       8.43,
         "Second MU swap tranche. Combined MU equity exposure = 20.60% of fund AUM. Swap structure provides NASDAQ-listed access."),
    (6,  "US Treasury Bill",           "—",         "—",      "Liquidity / Collateral",  8.11,
         "Short-duration T-bill. Swap collateral for derivative positions. ~5% yield but held as collateral, not investment."),
    (7,  "Kioxia Holdings",            "6600.T",    "TSE",    "NAND Flash",              5.94,
         "Formerly Toshiba Memory. 2nd-largest global NAND producer. IPO'd Tokyo Stock Exchange 2024. Benefits from AI-attached storage demand."),
    (8,  "SanDisk",                    "SNDK",      "NASDAQ", "NAND / Consumer Storage", 5.76,
         "Spun off from Western Digital December 2024. Consumer + enterprise NAND. Indirect AI storage beneficiary."),
    (9,  "Seagate Technology",         "STX",       "NASDAQ", "HDD / AI Storage",        5.57,
         "Near-line HDD used in AI training data lakes. Adjacent memory/storage beneficiary. Not a direct DRAM play."),
    (10, "Western Digital",            "WDC",       "NASDAQ", "HDD / NAND",              4.85,
         "Retained HDD business post-SanDisk spin. AI infrastructure storage demand driver. Lower memory purity vs top 3 names."),
]

# ── Style Helpers ─────────────────────────────────────────────────────────────
def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=8):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 18

def hdr(ws, r, labels):
    for j, txt in enumerate(labels, start=1):
        c = ws.cell(row=r, column=j, value=txt)
        c.font = Font(name=TNR, bold=True, size=10)
        c.fill = _fill("D9E1F2")
        c.alignment = Alignment(horizontal="center")
        c.border = _bd()

def cell(ws, r, col, val, fmt=None, color="000000", bold=False, bg=None,
         align="center", italic=False, wrap=False, span=None):
    c = ws.cell(row=r, column=col, value=val)
    c.font = Font(name=TNR, size=10, bold=bold, color=color, italic=italic)
    c.alignment = Alignment(horizontal=align, wrap_text=wrap)
    c.border = _bd()
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = _fill(bg)
    if span:
        ws.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + span - 1)
        for extra_col in range(col + 1, col + span):
            ws.cell(row=r, column=extra_col).border = _bd()
            if bg:
                ws.cell(row=r, column=extra_col).fill = _fill(bg)
    return c

# ── Create Workbook ──────────────────────────────────────────────────────────
wb = openpyxl.Workbook()
ws_h = wb.active
ws_h.title = "Holdings Analysis"
ws_c = wb.create_sheet("Cycle Analysis")

# ═════════════════════════════════════════════════════════════════════════════
# TAB 1 — HOLDINGS ANALYSIS
# ═════════════════════════════════════════════════════════════════════════════
ws = ws_h
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 20
ws.column_dimensions["C"].width = 10
ws.column_dimensions["D"].width = 10
ws.column_dimensions["E"].width = 18
ws.column_dimensions["F"].width = 10
ws.column_dimensions["G"].width = 56
ws.column_dimensions["H"].width = 8

ws["A1"].value = "ROUNDHILL MEMORY ETF (DRAM) — HOLDINGS ANALYSIS"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:H1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Date: May 24, 2026  |  Tier 5 Speculative (100% holdings-based)  |  "
                  f"Inception: Apr 2, 2026 @ ${INCEPTION_PRICE:.2f}  |  "
                  f"Current: ${CURRENT_PRICE:.2f}  |  Since Inception: "
                  f"+{(CURRENT_PRICE/INCEPTION_PRICE - 1)*100:.1f}%  |  AUM: ${AUM_B:.2f}B")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:H2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: ETF Overview ───────────────────────────────────────────────────
sec(ws, 4, "ETF OVERVIEW", 8)
hdr(ws, 5, ["Metric", "Value", "", "Metric", "Value", "", "Note", ""])
ws.merge_cells("C5:C5")

overview_pairs = [
    ("Ticker",           "DRAM",
     "Current Price",    f"${CURRENT_PRICE:.2f}",
     "NYSE Arca / CBOE"),
    ("Full Name",        "Roundhill Memory ETF",
     "NAV",              f"${NAV:.2f}",
     "First-ever dedicated memory chip ETF"),
    ("Inception Date",   "April 2, 2026",
     "AUM",              f"${AUM_B:.2f}B",
     "$1B AUM milestone in 10 trading days"),
    ("Expense Ratio",    f"{EXPENSE_RATIO:.2f}%",
     "52W High",         f"${WEEK_52_HIGH:.2f}",
     "Actively managed premium"),
    ("Type",             "Actively Managed ETF",
     "52W Low",          f"${WEEK_52_LOW:.2f}",
     "52W low ≈ inception price"),
    ("Since Inception",  f"+{(CURRENT_PRICE/INCEPTION_PRICE - 1)*100:.1f}%",
     "NAV Discount",     f"-{(NAV - CURRENT_PRICE)/NAV*100:.2f}%",
     "98% gain in 7 weeks; among best ETF debuts ever"),
]

for i, (lbl1, v1, lbl2, v2, note) in enumerate(overview_pairs):
    r = 6 + i
    cell(ws, r, 1, lbl1, bold=True, align="left",  bg="F2F2F2")
    cell(ws, r, 2, v1,   align="left",             bg="F2F2F2")
    ws.cell(row=r, column=3).border = _bd()
    ws.cell(row=r, column=3).fill = _fill("F2F2F2")
    cell(ws, r, 4, lbl2, bold=True, align="left",  bg="F2F2F2")
    cell(ws, r, 5, v2,   align="left",             bg="F2F2F2")
    ws.cell(row=r, column=6).border = _bd()
    ws.cell(row=r, column=6).fill = _fill("F2F2F2")
    cell(ws, r, 7, note, italic=True, color="595959", align="left", bg="F2F2F2", span=2)

# ── Section 2: Holdings Breakdown ─────────────────────────────────────────────
r_hld = 14
sec(ws, r_hld, "HOLDINGS BREAKDOWN  (as filed May 2026; Micron via total return swaps — sum may exceed 100%)", 8)
hdr(ws, r_hld+1, ["#", "Holding", "Ticker", "Exchange", "Category", "Weight %", "Key Notes", ""])
ws.merge_cells(start_row=r_hld+1, start_column=7, end_row=r_hld+1, end_column=8)

CAT_BG = {
    "Pure Memory / HBM":      "DBEAFE",
    "Memory / Logic / HBM":   "DBEAFE",
    "DRAM / NAND / HBM":      "BFDBFE",
    "NAND Flash":              "E0E7FF",
    "NAND / Consumer Storage": "E0E7FF",
    "HDD / AI Storage":        "F3F4F6",
    "HDD / NAND":              "F3F4F6",
    "Liquidity / Collateral":  "FEF9C3",
}

for i, (rank, name, ticker, exchange, category, wt, note) in enumerate(HOLDINGS):
    r = r_hld + 2 + i
    bg = CAT_BG.get(category, "FFFFFF")
    cell(ws, r, 1, rank,     align="center", bg=bg)
    cell(ws, r, 2, name,     align="left",   bold=(category != "Liquidity / Collateral"), bg=bg)
    cell(ws, r, 3, ticker,   align="center", bg=bg)
    cell(ws, r, 4, exchange, align="center", bg=bg)
    cell(ws, r, 5, category, align="left",   bg=bg)
    cell(ws, r, 6, wt/100,   fmt="0.00%",    bold=True, bg=bg)
    cell(ws, r, 7, note,     italic=True, color="595959", align="left", bg=bg, wrap=True, span=2)
    ws.row_dimensions[r].height = 30

# Equity vs cash summary
r_eq = r_hld + 2 + len(HOLDINGS)
equity_w = sum(h[5] for h in HOLDINGS if h[4] != "Liquidity / Collateral")
cash_w   = sum(h[5] for h in HOLDINGS if h[4] == "Liquidity / Collateral")
mem_w    = 23.74 + 19.78 + 20.60
cell(ws, r_eq, 1, "TOTAL",   bold=True, align="center", bg="BDD7EE")
cell(ws, r_eq, 2, "Equity Weight (ex-cash)", bold=True, align="left", bg="BDD7EE")
cell(ws, r_eq, 3, "—", bg="BDD7EE")
cell(ws, r_eq, 4, "—", bg="BDD7EE")
cell(ws, r_eq, 5, "Memory / Storage / HBM", align="left", bg="BDD7EE")
cell(ws, r_eq, 6, equity_w/100, fmt="0.00%", bold=True, bg="BDD7EE")
cell(ws, r_eq, 7,
     f"Top 3 memory (SKH+Samsung+MU) = {mem_w:.1f}% of AUM. Cash/collateral = {cash_w:.1f}%. "
     f"73% of equity weight in 3 names — high concentration.",
     italic=True, color="1F4E79", bold=True, align="left", bg="BDD7EE", span=2)

# ── Section 3: Scenario Analysis ─────────────────────────────────────────────
r_scen = r_eq + 3
sec(ws, r_scen, "MEMORY CYCLE SCENARIO ANALYSIS", 8)
hdr(ws, r_scen+1, ["Scenario", "ETF Target", "Implied Return", "Probability", "Key Assumption / Thesis", "", "", ""])
ws.merge_cells(start_row=r_scen+1, start_column=5, end_row=r_scen+1, end_column=8)

SCENARIOS = [
    ("BEAR",  BEAR_PRICE, BEAR_PROB, "FCA5A5",
     "Memory pricing peaks H2 2026; DRAM/HBM oversupply returns mid-2027 (2022 pattern repeats). "
     "SK Hynix/Micron margins compress from 70%+ to ~40-50%. ETF retraces to $35 "
     "(30% above inception — reflects AI demand floor). "
     "Triggers: AI capex pause, Samsung HBM4 rapid ramp, Micron HBM3E overcapacity."),
    ("BASE",  BASE_PRICE, BASE_PROB, "D1FAE5",
     "HBM shortage continues through end-2027 as all three suppliers confirm. "
     "Memory pricing firm; SK Hynix holds 55%+ HBM share; Micron ramps to 25-30% HBM share by 2027. "
     "MU re-rates toward $800-900. ETF reaches $70 over 12-18 months (+32.5% from current). "
     "Confirmed by: Micron Q3 FY2026 earnings, SK Hynix Q2 2026 margins holding."),
    ("BULL",  BULL_PRICE, BULL_PROB, "BFDBFE",
     "Memory super-cycle extends to 2028+. AI scaling laws hold; reasoning model compute demand "
     "explodes beyond current estimates. Samsung loses further HBM share. "
     "MU re-rates to $900+; SK Hynix profits triple. ETF reaches $100 (4× from inception) by mid-2027. "
     "Catalyst: NVIDIA GB300/Rubin pulls forward HBM4 demand; Samsung HBM4 yield delays extend SKH monopoly."),
]

for i, (label, price, prob, bg, desc) in enumerate(SCENARIOS):
    r = r_scen + 2 + i
    ret = price / CURRENT_PRICE - 1
    cell(ws, r, 1, label,     bold=True,  bg=bg)
    cell(ws, r, 2, price,     fmt="$#,##0.00", bold=True, bg=bg)
    cell(ws, r, 3, ret,       fmt="+0.0%;-0.0%", bold=True, bg=bg)
    cell(ws, r, 4, prob,      fmt="0%", bg=bg)
    cell(ws, r, 5, desc, italic=True, color="000000", align="left", bg=bg, wrap=True, span=4)
    ws.row_dimensions[r].height = 54

r_ew = r_scen + 5
exp_ret = EXPECTED_PRICE / CURRENT_PRICE - 1
cell(ws, r_ew, 1, "EXPECTED VALUE", bold=True, bg="BDD7EE")
cell(ws, r_ew, 2, EXPECTED_PRICE,  fmt="$#,##0.00", bold=True, bg="BDD7EE")
cell(ws, r_ew, 3, exp_ret,         fmt="+0.0%;-0.0%", bold=True, bg="BDD7EE")
cell(ws, r_ew, 4, 1.0,             fmt="0%", bg="BDD7EE")
cell(ws, r_ew, 5,
     f"Prob-weighted: {BEAR_PROB:.0%}×${BEAR_PRICE:.0f} + {BASE_PROB:.0%}×${BASE_PRICE:.0f} + "
     f"{BULL_PROB:.0%}×${BULL_PRICE:.0f} = ${EXPECTED_PRICE:.0f}  |  "
     f"Current: ${CURRENT_PRICE:.2f}  |  Implied upside: +{exp_ret*100:.1f}%",
     bold=True, color="1F4E79", align="left", bg="BDD7EE", span=4)

# ── Section 4: Sensitivity Table — Cycle Duration × HBM CAGR ─────────────────
r_sens = r_ew + 3
sec(ws, r_sens, "SENSITIVITY  |  Implied ETF Price by Memory Cycle Duration (months) × HBM Demand CAGR", 8)

cycle_months = [12, 18, 24, 30, 36]
hbm_cagrs    = [40, 60, 80, 100, 120]

SENS = [
    [30, 34, 38, 43, 47],
    [38, 44, 51, 58, 65],
    [47, 57, 70, 82, 91],
    [54, 67, 82, 95, 106],
    [60, 74, 90, 107, 118],
]

# axis label corner
r_s = r_sens + 1
c = ws.cell(row=r_s, column=1, value="Cycle →  HBM CAGR ↓")
c.font = Font(name=TNR, size=9, bold=True)
c.fill = _fill("D9E1F2")
c.border = _bd()
c.alignment = Alignment(horizontal="center")

for j, cagr in enumerate(hbm_cagrs):
    col = 2 + j
    cc = ws.cell(row=r_s, column=col, value=f"{cagr}% CAGR")
    cc.font = Font(name=TNR, size=9, bold=True)
    cc.fill = _fill("D9E1F2")
    cc.border = _bd()
    cc.alignment = Alignment(horizontal="center")

for i, months in enumerate(cycle_months):
    r = r_s + 1 + i
    rc = ws.cell(row=r, column=1, value=f"{months}mo cycle")
    rc.font = Font(name=TNR, size=9, bold=True)
    rc.fill = _fill("D9E1F2")
    rc.border = _bd()
    rc.alignment = Alignment(horizontal="right")

    for j, price_val in enumerate(SENS[i]):
        col = 2 + j
        is_base = (i == 2 and j == 2)
        if is_base:
            bg = "A7F3D0"
        elif price_val >= BULL_PRICE:
            bg = "93C5FD"
        elif price_val >= BASE_PRICE:
            bg = "D1FAE5"
        elif price_val >= CURRENT_PRICE - 3:
            bg = "FEF9C3"
        elif price_val >= BEAR_PRICE:
            bg = "FED7AA"
        else:
            bg = "FEE2E2"
        cc = ws.cell(row=r, column=col, value=price_val)
        cc.font = Font(name=TNR, size=9, bold=is_base)
        cc.number_format = "$#,##0"
        cc.fill = _fill(bg)
        cc.border = _bd()
        cc.alignment = Alignment(horizontal="center")

r_leg = r_s + len(cycle_months) + 2
ws.cell(row=r_leg, column=1, value="Legend:").font = font("000000", bold=True, size=9)
ws.cell(row=r_leg, column=1).border = _bd()
legend_items = [
    (f"≥${BULL_PRICE:.0f} Bull+", "93C5FD"),
    (f"${BASE_PRICE:.0f}–${BULL_PRICE:.0f} Base+", "D1FAE5"),
    (f"~Current (${CURRENT_PRICE:.0f})", "FEF9C3"),
    (f"${BEAR_PRICE:.0f}–${CURRENT_PRICE:.0f}", "FED7AA"),
    (f"<${BEAR_PRICE:.0f} Deep Bear", "FEE2E2"),
    ("★ Base Case", "A7F3D0"),
]
for j, (lbl, bg) in enumerate(legend_items):
    col = 2 + j
    c = ws.cell(row=r_leg, column=col, value=lbl)
    c.font = Font(name=TNR, size=8)
    c.fill = _fill(bg)
    c.border = _bd()
    c.alignment = Alignment(horizontal="center")

ws.row_dimensions[r_leg].height = 14

# ═════════════════════════════════════════════════════════════════════════════
# TAB 2 — CYCLE ANALYSIS
# ═════════════════════════════════════════════════════════════════════════════
ws = ws_c
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 22
ws.column_dimensions["C"].width = 22
ws.column_dimensions["D"].width = 22
ws.column_dimensions["E"].width = 52

ws["A1"].value = "ROUNDHILL MEMORY ETF (DRAM) — MEMORY CYCLE ANALYSIS"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("Date: May 24, 2026  |  Cycle Stage: Early-to-Mid Supercycle  |  "
                  "HBM shortages forecast through 2027+  |  Primary risk: cycle peak timing")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Cycle Factors ──────────────────────────────────────────────────
sec(ws, 4, "MEMORY CYCLE FACTORS — BEAR / BASE / BULL", 5)
hdr(ws, 5, ["Factor", "Bear Case", "Base Case", "Bull Case", "Context / Notes"])

CYCLE_FACTORS = [
    ("DRAM Pricing Trend",
     "Peak Q3 2026; −30% by 2027",
     "Firm through 2027; flat-to-up",
     "Surges +20%+ on HBM shortage",
     "HBM creates two-tier market: HBM3/4 at premium vs. commodity DRAM at risk of correction"),
    ("HBM Market Growth",
     "Demand miss; slow AI adoption",
     "70-80% CAGR through 2027",
     "100%+ CAGR; shortage to 2028",
     "Every NVIDIA H200/B200/GB300 GPU uses 80-141GB HBM; AI cluster growth = exponential demand"),
    ("SK Hynix HBM Share",
     "Falls to ~45%; Samsung catches up",
     "Holds 55%; gradual share loss",
     "Maintains 60%+; HBM4 monopoly",
     "SKH sole certified HBM3E for NVIDIA; HBM4 lead intact into 2026; UBS 22-29% EPS upgrade"),
    ("Samsung HBM4 Recovery",
     "HBM4 delayed to Q1 2027",
     "HBM4 ramp Q4 2026; partial share",
     "HBM4 earns 25%+ share H1 2027",
     "Samsung HBM3E yield issues lost them ~15% supply; HBM4 is critical inflection point"),
    ("Micron HBM Ramp",
     "Yield issues; MU loses HBM share",
     "MU takes 25-30% HBM by 2027",
     "MU takes 30%+; EPS >$100 FY27",
     "Micron Q3 guide $33.5B at 81% GM proves ramp; FY27 consensus $97.77 EPS"),
    ("Commodity DRAM/NAND",
     "Oversupply returns; −25-30%",
     "Flat to +10% pricing",
     "+15-25% on tight supply",
     "Non-HBM memory matters for Kioxia/SanDisk/WDC/STX — bottom 4 holdings"),
    ("Capex Discipline",
     "Capex surge → oversupply 2027",
     "Disciplined; balanced supply",
     "Undersupply; capex insufficient",
     "All 3 suppliers guiding disciplined capex; HBM is structurally hard to build — 3D stacking constraint"),
    ("AI Training Demand",
     "AI scaling plateaus; demand miss",
     "AI compute doubles YoY; steady",
     "AI compute triples; bottleneck",
     "Memory is THE bottleneck for AI training. Every extra GB of GPU VRAM requires HBM bandwidth"),
]

for i, (factor, bear, base, bull, ctx) in enumerate(CYCLE_FACTORS):
    r = 6 + i
    cell(ws, r, 1, factor, bold=True, align="left", bg="F2F2F2")
    cell(ws, r, 2, bear,   align="left", bg="FEE2E2", wrap=True)
    cell(ws, r, 3, base,   align="left", bg="D1FAE5", wrap=True)
    cell(ws, r, 4, bull,   align="left", bg="DBEAFE", wrap=True)
    cell(ws, r, 5, ctx,    italic=True, color="595959", align="left", wrap=True)
    ws.row_dimensions[r].height = 36

# ── Section 2: Key Metrics ────────────────────────────────────────────────────
r_kp = 6 + len(CYCLE_FACTORS) + 2
sec(ws, r_kp, "KEY SUPPLY / DEMAND METRICS", 5)
hdr(ws, r_kp+1, ["Metric", "Q1 2026 (Actual)", "Q3 2026E", "Q4 2027E", "Source / Note"])

KEY_METRICS = [
    ("SK Hynix Operating Margin",   "72% (record)",  "68-72%",    "60-70%",   "405% YoY op profit growth Q1 2026; KRW 37.6T op income"),
    ("Samsung DS Op Margin",        "~55% Q1 2026",  "50-58%",    "45-55%",   "Record DS profits; 94% of total Samsung Q1 profit"),
    ("Micron Gross Margin",         "~78% (Q2 FY26)","~81% (Q3E)","70-80%",   "Guided: $33.5B Q3 rev, 81% GM, EPS $19.15 ± $0.40"),
    ("Micron Revenue (Quarterly)",  "$23.86B",       "$33.5B (+40% QoQ)","$25-30B","FY26 consensus EPS $57.71 (up 651% YoY from FY25)"),
    ("HBM Supply Shortage",         "Severe through 2026","Tight", "Easing",  "Customers booking years ahead; shortage confirmed by SKH and Samsung mgmt"),
    ("DRAM Spot Price YoY",         "+40%+ (H1 2026)","Firm",     "±10%",     "AI inference + HBM demand driving spot; commodity at risk H2 2027"),
    ("Global Memory Capex",         "Disciplined",   "Rising",    "High",     "HBM 3D-stacking adds 30-40% more process steps vs flat DRAM — limits ramp speed"),
]

for i, (metric, q1, q3, q4_27, note) in enumerate(KEY_METRICS):
    r = r_kp + 2 + i
    cell(ws, r, 1, metric, bold=True, align="left", bg="F2F2F2")
    cell(ws, r, 2, q1,     align="center", bg="D1FAE5")
    cell(ws, r, 3, q3,     align="center", bg="FEF9C3")
    cell(ws, r, 4, q4_27,  align="center", bg="FEE2E2")
    cell(ws, r, 5, note,   italic=True, color="595959", align="left", wrap=True)
    ws.row_dimensions[r].height = 24

# ── Section 3: Thesis Note ────────────────────────────────────────────────────
r_tn = r_kp + 2 + len(KEY_METRICS) + 2
sec(ws, r_tn, "CYCLE POSITIONING & INVESTMENT THESIS — MAY 2026", 5)
thesis = (
    "CURRENT CYCLE STAGE: Early-to-Mid Memory Supercycle. This is unlike prior cycles because it is "
    "DEMAND-driven, not supply-driven. The 2022-2023 downcycle was caused by DRAM oversupply after COVID "
    "PC/server demand collapsed. This cycle is driven by AI training and inference compute, which requires "
    "HBM3/HBM4 — a product that takes 18-24 months to bring into production from a new fab node.\n\n"
    "WHY THIS CYCLE IS DIFFERENT: (1) HBM3/4 requires 3D stacking — far more complex than standard DRAM. "
    "Supply additions cannot be quickly deployed. (2) AI hyperscalers (Google, MSFT, Meta, Amazon) are "
    "booking HBM YEARS in advance — unprecedented demand visibility. (3) Samsung's HBM3E yield issues "
    "removed ~15% of effective supply for 12+ months, tightening the market further. (4) SK Hynix earned "
    "a near-monopoly on NVIDIA HBM supply in 2025-2026 and has captured 72% operating margins as a result.\n\n"
    "BEAR CASE WATCH: Monitor (1) Samsung HBM4 yield qualification timeline, (2) AI capex trends at "
    "Microsoft/Google/Meta Q earnings calls, (3) TrendForce DRAM spot price monthly reports. "
    "A 3-month sequential DRAM spot price decline combined with AI capex guide-down is the clearest bear signal.\n\n"
    "HARD STOP THESIS: If the ETF falls below $31.50 (90% of bear scenario / near inception), "
    "the market is pricing in cycle failure — exit and re-evaluate thesis."
)
c = ws.cell(row=r_tn+1, column=1, value=thesis)
c.font = font("000000", size=9)
c.alignment = Alignment(horizontal="left", wrap_text=True)
c.border = _bd()
ws.merge_cells(start_row=r_tn+1, start_column=1, end_row=r_tn+5, end_column=5)
for col in range(1, 6):
    for rr in range(r_tn+1, r_tn+6):
        ws.cell(row=rr, column=col).border = _bd()
ws.row_dimensions[r_tn+1].height = 120

wb.save(OUTPUT)
print(f"Holdings Analysis + Cycle Analysis built → {OUTPUT}")
