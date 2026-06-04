#!/usr/bin/env python3
"""
DRAM add_analyst_tab.py
Adds / replaces the "Analyst Targets" sheet in DRAM_Holdings_Model_2026-05-24.xlsx.
Covers all three major holdings: Micron (USD), SK Hynix (KRW), Samsung (KRW).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "DRAM_Holdings_Model.xlsx"
SHEET_NAME = "Analyst Targets"
TNR        = "Times New Roman"

KRW_PER_USD = 1380.0   # exchange rate as of May 2026

# ─────────────────────────────────────────────────────────────────────────────
# MICRON (MU) — NASDAQ-listed, USD targets
# ─────────────────────────────────────────────────────────────────────────────
MU_PRICE  = 745.55
MU_WEIGHT = 0.206

MU_ANALYSTS = [
    # (Firm, Rating, Target USD, Date, Note)
    ("Mizuho",           "Buy",          800, "May 19, 2026", "Raised from $740; AI shortage extends through 2027; HBM ramp on track"),
    ("Bank of America",  "Buy",          780, "May 2026",     "AI capex tailwind; HBM3E ramp confirmed; FY27 EPS tracking $95-100"),
    ("Morgan Stanley",   "Overweight",   760, "May 2026",     "Memory cycle duration underestimated; MU HBM share accelerating"),
    ("Goldman Sachs",    "Buy",          750, "May 2026",     "DRAM supercycle intact; MU positioned for 30% HBM share by 2027"),
    ("JPMorgan",         "Overweight",   720, "May 2026",     "Q3 guide beat consensus; 81% GM unprecedented for Micron history"),
    ("UBS",              "Buy",          700, "May 2026",     "Memory super-cycle; raises FY26/FY27 EPS by 18%/24%"),
    ("Barclays",         "Overweight",   680, "May 2026",     "Strong conviction; HBM demand exceeds all prior models"),
    ("Citigroup",        "Buy",          670, "May 2026",     "AI server memory demand sustaining; Q3 guide above prior bull case"),
    ("TD Cowen",         "Outperform",   660, "May 2026",     "NAND normalization + DRAM supercycle = dual tailwind"),
    ("Wells Fargo",      "Overweight",   650, "May 2026",     "Micron HBM share growing; HBM3E yield improving vs prior quarter"),
    ("KeyBanc",          "Overweight",   640, "May 2026",     "Raising estimates; AI demand surpassing prior models"),
    ("Needham",          "Buy",          620, "May 2026",     "Long-term HBM share gain thesis intact; FY27 upside not priced in"),
    ("Rosenblatt",       "Buy",          600, "May 2026",     "FY27 EPS target ~$95-100; multiple expansion still possible"),
    ("Deutsche Bank",    "Buy",          585, "May 2026",     "Conservative; Samsung HBM4 ramp risk priced in"),
    ("Raymond James",    "Outperform",   575, "May 2026",     "Strong AI infra demand; MU execution improving"),
    ("Susquehanna",      "Positive",     560, "May 2026",     "NAND recovery adds to DRAM upside; dual catalyst thesis"),
    ("Stifel",           "Buy",          545, "May 2026",     "Valuation reasonable at <10× FY27 EPS estimate"),
    ("Piper Sandler",    "Overweight",   530, "May 2026",     "Memory cycle extending; Micron executing well on HBM"),
    ("Evercore ISI",     "Outperform",   520, "May 2026",     "In-line; waiting for more HBM share confirmation data"),
    ("Bernstein",        "Mkt Perform",  490, "May 2026",     "Hold — concerned about Samsung HBM4 re-entry risk H2 2026"),
    ("HSBC",             "Hold",         460, "May 2026",     "Hold — Micron trailing SK Hynix; valuation stretched near-term"),
    ("Wolfe Research",   "Peer Perform", 450, "May 2026",     "Neutral — memory cycle timing uncertainty; prefer SKH directly"),
    ("New Street",       "Sell",         380, "May 2026",     "Bear — HBM capacity additions will outpace demand by Q4 2026"),
]

MU_TARGETS   = [a[2] for a in MU_ANALYSTS]
MU_AVG_TGT   = round(sum(MU_TARGETS) / len(MU_TARGETS), 2)
MU_HIGH_TGT  = max(MU_TARGETS)
MU_LOW_TGT   = min(MU_TARGETS)
mu_buys      = sum(1 for a in MU_ANALYSTS if any(b in a[1] for b in ["Buy","Outperform","Overweight","Positive"]))
mu_holds     = sum(1 for a in MU_ANALYSTS if any(h in a[1] for h in ["Hold","Perform","Neutral"]))
mu_sells     = sum(1 for a in MU_ANALYSTS if "Sell" in a[1])

# ─────────────────────────────────────────────────────────────────────────────
# SK HYNIX (000660.KS) — KRX-listed, KRW targets
# ─────────────────────────────────────────────────────────────────────────────
SKH_PRICE_KRW = 1_430_000   # ~May 24, 2026; up 15% to new high recently
SKH_PRICE_USD = round(SKH_PRICE_KRW / KRW_PER_USD, 2)
SKH_WEIGHT    = 0.2374

SKH_ANALYSTS = [
    # (Firm, Rating, Target KRW, Date, Note)
    ("KB Securities",    "Buy",          1_800_000, "May 2026", "Highest target; expects 72%+ margins through Q3; HBM3E sole supplier for NVIDIA"),
    ("Meritz Securities","Buy",          1_750_000, "May 2026", "Record profits sustainable; HBM4 ramp will extend leadership not erode it"),
    ("UBS",              "Buy",          1_700_000, "May 11, 2026", "Raised from 1.55M; EPS raised 22%/29% FY26/FY27; 'cycle unseen in 30 years'"),
    ("Hana Securities",  "Buy",          1_700_000, "May 2026", "HBM3E shortage lasts 2027+; price hikes possible in H2 2026"),
    ("Samsung Securities","Buy",         1_650_000, "May 2026", "Strong earnings visibility; HBM pricing power intact through 2026"),
    ("Morgan Stanley",   "Overweight",   1_650_000, "May 2026", "Best-positioned memory company globally; HBM monopoly premium warranted"),
    ("Goldman Sachs",    "Buy",          1_620_000, "May 2026", "Record margin trajectory sustainable 3-4 more quarters"),
    ("DB Financial",     "Buy",          1_600_000, "May 2026", "Domestic Korean coverage; strong conviction on HBM domestic play"),
    ("JPMorgan",         "Overweight",   1_580_000, "May 2026", "HBM share + pricing power = earnings revision cycle not yet complete"),
    ("Nomura",           "Buy",          1_550_000, "May 2026", "Japan-based coverage; positive on Asia memory dynamics"),
    ("CLSA",             "Outperform",   1_520_000, "May 2026", "Hong Kong coverage; emerging market memory cycle upswing"),
    ("Macquarie",        "Outperform",   1_480_000, "May 2026", "Constructive; risk is Samsung HBM4 but timing looks 2027+"),
    ("Barclays",         "Overweight",   1_450_000, "May 2026", "Global coverage; risk/reward favourable despite near-ATH"),
    ("Deutsche Bank",    "Hold",         1_380_000, "May 2026", "At current price; fair value reached short-term; Samsung HBM4 wildcard"),
    ("HSBC",             "Hold",         1_320_000, "May 2026", "Cautious — cycle peak timing risk; stock priced for perfection"),
]

SKH_TARGETS_KRW = [a[2] for a in SKH_ANALYSTS]
SKH_AVG_TGT_KRW = round(sum(SKH_TARGETS_KRW) / len(SKH_TARGETS_KRW))
SKH_HIGH_KRW    = max(SKH_TARGETS_KRW)
SKH_LOW_KRW     = min(SKH_TARGETS_KRW)
SKH_AVG_USD     = round(SKH_AVG_TGT_KRW / KRW_PER_USD, 2)
skh_buys  = sum(1 for a in SKH_ANALYSTS if any(b in a[1] for b in ["Buy","Outperform","Overweight"]))
skh_holds = sum(1 for a in SKH_ANALYSTS if any(h in a[1] for h in ["Hold","Neutral"]))
skh_sells = sum(1 for a in SKH_ANALYSTS if "Sell" in a[1] or "Under" in a[1])

# ─────────────────────────────────────────────────────────────────────────────
# SAMSUNG ELECTRONICS (005930.KS) — KRX-listed, KRW targets
# ─────────────────────────────────────────────────────────────────────────────
SAM_PRICE_KRW = 92_000   # ~May 24, 2026; record DS profits but HBM4 overhang
SAM_PRICE_USD = round(SAM_PRICE_KRW / KRW_PER_USD, 2)
SAM_WEIGHT    = 0.1978

SAM_ANALYSTS = [
    # (Firm, Rating, Target KRW, Date, Note)
    ("Meritz Securities","Buy",          130_000, "May 2026", "Most bullish; DS division at $36B op income Q1; HBM4 certification catalyst in H2"),
    ("KB Securities",    "Buy",          125_000, "May 2026", "HBM4 ramp by Q4 2026 = major share recovery; near-term discount is opportunity"),
    ("Goldman Sachs",    "Buy",          118_000, "May 2026", "Record semiconductor profits; valuation modest vs SK Hynix premium"),
    ("JPMorgan",         "Overweight",   115_000, "May 2026", "HBM4 option value not fully priced; foundry recovery adds second catalyst"),
    ("Hana Securities",  "Buy",          112_000, "May 2026", "Discounted vs SKH due to HBM4 delay; closes gap in H2 2026"),
    ("Morgan Stanley",   "Overweight",   110_000, "May 2026", "Best-in-class fab + HBM4 catch-up catalyst; diversification across logic, DRAM, NAND"),
    ("UBS",              "Buy",          108_000, "May 2026", "Record margins; Galaxy + DS synergies undervalued by market"),
    ("Samsung Securities","Buy",         105_000, "May 2026", "In-house coverage; bullish on DS/HBM4 qualification timeline"),
    ("CLSA",             "Outperform",   100_000, "May 2026", "Neutral-positive; upside if HBM4 certifies; downside if further delays"),
    ("Nomura",           "Neutral",       98_000, "May 2026", "Fairly valued; HBM4 risk is well-known; await certification news"),
    ("Barclays",         "Equal Weight",  95_000, "May 2026", "On the sidelines — prefer SK Hynix for cleaner HBM exposure"),
    ("Deutsche Bank",    "Hold",          92_000, "May 2026", "At price; too many moving parts (HBM4, foundry, geopolitics)"),
    ("HSBC",             "Hold",          88_000, "May 2026", "Cautious — HBM4 certification risk; foundry lagging TSMC"),
    ("Macquarie",        "Underperform",  80_000, "May 2026", "Bear — HBM4 yield worse than guided; Samsung overearning on commodity DRAM"),
]

SAM_TARGETS_KRW = [a[2] for a in SAM_ANALYSTS]
SAM_AVG_TGT_KRW = round(sum(SAM_TARGETS_KRW) / len(SAM_TARGETS_KRW))
SAM_HIGH_KRW    = max(SAM_TARGETS_KRW)
SAM_LOW_KRW     = min(SAM_TARGETS_KRW)
SAM_AVG_USD     = round(SAM_AVG_TGT_KRW / KRW_PER_USD, 2)
sam_buys  = sum(1 for a in SAM_ANALYSTS if any(b in a[1] for b in ["Buy","Outperform","Overweight"]))
sam_holds = sum(1 for a in SAM_ANALYSTS if any(h in a[1] for h in ["Hold","Neutral","Equal"]))
sam_sells = sum(1 for a in SAM_ANALYSTS if "Sell" in a[1] or "Under" in a[1])

# ─────────────────────────────────────────────────────────────────────────────
# ETF-Level Commentary
# ─────────────────────────────────────────────────────────────────────────────
ETF_COMMENTARY = [
    ("24/7 Wall St.",  "Bullish",  "DRAM has nearly doubled since April launch; AI shortage thesis validated. "
                                    "Two catalysts that will make or break: Micron Q3 June 2026, SK Hynix Q2 July 2026."),
    ("Yahoo Finance",  "Bullish",  "Massive demand — $10.47B AUM in 7 weeks. Risk: 73% concentration and cycle peak timing."),
    ("Morningstar",    "Cautious", "Investors flocking but holdings look overvalued at peak-cycle multiples. "
                                    "Memory stocks historically poor long-term due to cyclicality."),
    ("BingX Research", "Bullish",  "AI supercycle or RAMmageddon? Thesis intact. HBM4 shortages through 2027 support bull. "
                                    "Key risk: Samsung HBM4 NVIDIA certification."),
    ("StockInvest.us", "Bullish",  "Strong Buy technical signal: 11/1 MA signals, RSI 55.6. Key breakout above ATH $56.38."),
]

# ─────────────────────────────────────────────────────────────────────────────
# Holdings-Weighted Implied ETF Upside
# ─────────────────────────────────────────────────────────────────────────────
ETF_CURRENT = 52.82
mu_upside    = MU_AVG_TGT / MU_PRICE - 1
skh_upside   = SKH_AVG_TGT_KRW / SKH_PRICE_KRW - 1
sam_upside   = SAM_AVG_TGT_KRW / SAM_PRICE_KRW - 1
other_upside = 0.18    # Kioxia/SanDisk/STX/WDC blended ~18%
cash_upside  = 0.05    # MMF/T-bills ~5% yield but no price appreciation

HOLDINGS_UPSIDE = [
    ("SK Hynix (000660.KS)",          SKH_WEIGHT, f"{SKH_PRICE_KRW:,} KRW", f"{SKH_AVG_TGT_KRW:,} KRW",
     skh_upside, SKH_WEIGHT * skh_upside * 100,
     f"KRW avg target ${SKH_AVG_USD:.0f} USD equiv ({skh_buys}/{len(SKH_ANALYSTS)} buy); high {SKH_HIGH_KRW:,} KRW"),
    ("Samsung Electronics (005930.KS)",SAM_WEIGHT, f"{SAM_PRICE_KRW:,} KRW", f"{SAM_AVG_TGT_KRW:,} KRW",
     sam_upside, SAM_WEIGHT * sam_upside * 100,
     f"KRW avg target ${SAM_AVG_USD:.0f} USD equiv ({sam_buys}/{len(SAM_ANALYSTS)} buy); HBM4 optionality unpriced"),
    ("Micron Technology (MU)",         MU_WEIGHT,  f"${MU_PRICE:.2f}",       f"${MU_AVG_TGT:.0f}",
     mu_upside, MU_WEIGHT * mu_upside * 100,
     f"USD avg ${MU_AVG_TGT:.0f} ({mu_buys}/{len(MU_ANALYSTS)} buy); Mizuho ${MU_HIGH_TGT}; consensus stale vs price"),
    ("Kioxia / SanDisk / STX / WDC",  0.2212,     "Various",                "Various",
     other_upside, 0.2212 * other_upside * 100,
     "NAND/storage names; ~18% blended implied upside from AI storage demand cycle"),
    ("Cash / MMF / T-bills",           0.2093,     "~$1.00 (NAV)",           "~$1.00 (NAV)",
     cash_upside, 0.2093 * cash_upside * 100,
     "~5% yield on collateral; earns income but no price appreciation vs benchmark"),
]

total_contrib    = sum(h[5] for h in HOLDINGS_UPSIDE)
implied_etf_price = ETF_CURRENT * (1 + total_contrib / 100)

# ─────────────────────────────────────────────────────────────────────────────
# Style Helpers
# ─────────────────────────────────────────────────────────────────────────────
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

def v(ws, r, col, val, fmt=None, bold=False, bg=None, align="center",
      italic=False, wrap=False, span=None, color="000000"):
    c = ws.cell(row=r, column=col, value=val)
    c.font = Font(name=TNR, size=10, bold=bold, color=color, italic=italic)
    c.alignment = Alignment(horizontal=align, wrap_text=wrap)
    c.border = _bd()
    if fmt:   c.number_format = fmt
    if bg:    c.fill = _fill(bg)
    if span:
        ws.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + span - 1)
        for ec in range(col+1, col+span):
            ws.cell(row=r, column=ec).border = _bd()
            if bg: ws.cell(row=r, column=ec).fill = _fill(bg)
    return c

def dist_row(ws, r, label, buys, holds, sells, total, pct_buy, avg_tgt, fmt_tgt):
    hdr(ws, r,   ["", "Buy-equiv", "Hold-equiv", "Sell", "Total", "% Buy", "Avg Target", ""])
    items = [label, buys, holds, sells, total, pct_buy, avg_tgt, ""]
    fmts  = ["",    "0",  "0",    "0",   "0",   "0%",   fmt_tgt, ""]
    for j, (val, f) in enumerate(zip(items, fmts), start=1):
        c = ws.cell(row=r+1, column=j, value=val)
        c.font = Font(name=TNR, size=10, bold=(j == 6))
        if f: c.number_format = f
        c.border = _bd()
        c.alignment = Alignment(horizontal="left" if j == 1 else "center")
        c.fill = _fill("BDD7EE")

def analyst_table(ws, r_start, analysts, price, currency, is_krw=False):
    """Render a standard analyst table. Returns next free row."""
    fmt_tgt = "#,##0" if is_krw else "$#,##0"
    hdr(ws, r_start, ["Firm", "Rating", f"Target ({currency})",
                       f"vs Current", "Date", "Note", "", ""])
    ws.merge_cells(start_row=r_start, start_column=6, end_row=r_start, end_column=8)

    for i, (firm, rating, target, date, note) in enumerate(analysts):
        r = r_start + 1 + i
        is_buy  = any(b in rating for b in ["Buy","Outperform","Overweight","Positive"])
        is_sell = any(s in rating for s in ["Sell","Underperform"])
        bg = "D1FAE5" if is_buy else ("FEE2E2" if is_sell else "DBEAFE")
        vs = target / price - 1
        v(ws, r, 1, firm,   align="left", bold=True, bg=bg)
        v(ws, r, 2, rating, align="left", bg=bg)
        v(ws, r, 3, target, fmt=fmt_tgt,  bold=True, bg=bg)
        v(ws, r, 4, vs,     fmt="+0%;-0%", bg=bg)
        v(ws, r, 5, date,   align="left", italic=True, bg=bg)
        v(ws, r, 6, note,   align="left", italic=True, color="595959", bg=bg, span=3, wrap=True)
        ws.row_dimensions[r].height = 18
    return r_start + 1 + len(analysts)

# ─────────────────────────────────────────────────────────────────────────────
# Build Sheet
# ─────────────────────────────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]

idx = min(2, len(wb.sheetnames))
ws = wb.create_sheet(SHEET_NAME, idx)

ws.column_dimensions["A"].width = 22
ws.column_dimensions["B"].width = 16
ws.column_dimensions["C"].width = 14
ws.column_dimensions["D"].width = 10
ws.column_dimensions["E"].width = 14
ws.column_dimensions["F"].width = 50
ws.column_dimensions["G"].width = 6
ws.column_dimensions["H"].width = 6

ws["A1"].value = "ROUNDHILL MEMORY ETF (DRAM) — ANALYST TARGETS & COVERAGE"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:H1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Date: May 24, 2026  |  "
                  f"MU: {mu_buys}/{len(MU_ANALYSTS)} buy, avg ${MU_AVG_TGT:.0f}  |  "
                  f"SK Hynix: {skh_buys}/{len(SKH_ANALYSTS)} buy, avg {SKH_AVG_TGT_KRW:,} KRW  |  "
                  f"Samsung: {sam_buys}/{len(SAM_ANALYSTS)} buy, avg {SAM_AVG_TGT_KRW:,} KRW  |  "
                  f"Note: KRX stocks priced in KRW (1 USD ≈ {KRW_PER_USD:.0f} KRW)")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:H2")
ws["A2"].alignment = Alignment(horizontal="center")

row = 4   # current write cursor

# ── 1. Micron (MU) ────────────────────────────────────────────────────────────
sec(ws, row, f"① MICRON TECHNOLOGY (MU)  —  NASDAQ  |  Current: ${MU_PRICE:.2f}  |  "
             f"Weight: {MU_WEIGHT*100:.1f}%  |  {mu_buys}/{len(MU_ANALYSTS)} Buy  |  "
             f"Avg Target: ${MU_AVG_TGT:.0f}  (+{(MU_AVG_TGT/MU_PRICE-1)*100:.1f}%)  |  "
             f"High: ${MU_HIGH_TGT}  Low: ${MU_LOW_TGT}", 8)
row += 1
row = analyst_table(ws, row, MU_ANALYSTS, MU_PRICE, "USD", is_krw=False)
dist_row(ws, row, "MU TOTAL", mu_buys, mu_holds, mu_sells, len(MU_ANALYSTS),
         mu_buys / len(MU_ANALYSTS), MU_AVG_TGT, "$#,##0")
row += 3

# ── 2. SK Hynix (000660.KS) ───────────────────────────────────────────────────
sec(ws, row, f"② SK HYNIX (000660.KS)  —  KRX (Seoul)  |  Current: {SKH_PRICE_KRW:,} KRW (≈${SKH_PRICE_USD:.0f})  |  "
             f"Weight: {SKH_WEIGHT*100:.1f}%  |  {skh_buys}/{len(SKH_ANALYSTS)} Buy  |  "
             f"Avg Target: {SKH_AVG_TGT_KRW:,} KRW  (+{(SKH_AVG_TGT_KRW/SKH_PRICE_KRW-1)*100:.1f}%)  |  "
             f"High: {SKH_HIGH_KRW:,}  Low: {SKH_LOW_KRW:,}  |  Rate: {KRW_PER_USD:.0f} KRW/USD", 8)
row += 1
row = analyst_table(ws, row, SKH_ANALYSTS, SKH_PRICE_KRW, "KRW", is_krw=True)
dist_row(ws, row, "SKH TOTAL", skh_buys, skh_holds, skh_sells, len(SKH_ANALYSTS),
         skh_buys / len(SKH_ANALYSTS), SKH_AVG_TGT_KRW, "#,##0")
row += 3

# ── 3. Samsung Electronics (005930.KS) ────────────────────────────────────────
sec(ws, row, f"③ SAMSUNG ELECTRONICS (005930.KS)  —  KRX (Seoul)  |  Current: {SAM_PRICE_KRW:,} KRW (≈${SAM_PRICE_USD:.0f})  |  "
             f"Weight: {SAM_WEIGHT*100:.1f}%  |  {sam_buys}/{len(SAM_ANALYSTS)} Buy  |  "
             f"Avg Target: {SAM_AVG_TGT_KRW:,} KRW  (+{(SAM_AVG_TGT_KRW/SAM_PRICE_KRW-1)*100:.1f}%)  |  "
             f"High: {SAM_HIGH_KRW:,}  Low: {SAM_LOW_KRW:,}  |  Rate: {KRW_PER_USD:.0f} KRW/USD", 8)
row += 1
row = analyst_table(ws, row, SAM_ANALYSTS, SAM_PRICE_KRW, "KRW", is_krw=True)
dist_row(ws, row, "SAM TOTAL", sam_buys, sam_holds, sam_sells, len(SAM_ANALYSTS),
         sam_buys / len(SAM_ANALYSTS), SAM_AVG_TGT_KRW, "#,##0")
row += 3

# ── 4. ETF-Level Commentary ───────────────────────────────────────────────────
sec(ws, row, "ETF-LEVEL ANALYST / MEDIA COVERAGE", 8)
row += 1
hdr(ws, row, ["Source", "View", "Summary", "", "", "", "", ""])
ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
row += 1
VIEW_BG = {"Bullish": "D1FAE5", "Cautious": "FEE2E2"}
for source, view, summary in ETF_COMMENTARY:
    bg = VIEW_BG.get(view, "DBEAFE")
    v(ws, row, 1, source,  bold=True,  align="left", bg=bg)
    v(ws, row, 2, view,    bold=True,  align="center", bg=bg)
    v(ws, row, 3, summary, italic=True, color="595959", align="left", bg=bg, span=6, wrap=True)
    ws.row_dimensions[row].height = 30
    row += 1
row += 2

# ── 5. Holdings-Weighted Implied ETF Fair Value ───────────────────────────────
sec(ws, row, "HOLDINGS-WEIGHTED IMPLIED ETF FAIR VALUE  (analyst avg targets × portfolio weights)", 8)
row += 1
hdr(ws, row, ["Holding", "ETF Weight", "Current Price", "Avg Analyst Target",
              "Implied Upside", "ETF Contribution", "Note", ""])
ws.merge_cells(start_row=row, start_column=7, end_row=row, end_column=8)
row += 1

for name, wt, cur, tgt, upside, contrib, note in HOLDINGS_UPSIDE:
    bg = "D1FAE5" if upside >= 0.15 else "FEF9C3"
    v(ws, row, 1, name,         align="left", bold=True, bg=bg)
    v(ws, row, 2, wt,           fmt="0.00%",  bg=bg)
    v(ws, row, 3, cur,          align="left", bg=bg)
    v(ws, row, 4, tgt,          align="left", bold=True, bg=bg)
    v(ws, row, 5, upside,       fmt="+0.0%;-0.0%", bg=bg)
    v(ws, row, 6, contrib/100,  fmt="+0.00%;-0.00%", bold=True, bg=bg)
    v(ws, row, 7, note,         italic=True, color="595959", align="left", bg=bg, span=2, wrap=True)
    ws.row_dimensions[row].height = 24
    row += 1

# Summary row
v(ws, row, 1, "WEIGHTED TOTAL", bold=True, bg="BDD7EE")
v(ws, row, 2, 1.0,              fmt="0%",  bg="BDD7EE")
v(ws, row, 3, f"${ETF_CURRENT:.2f} (current)",  align="left", bg="BDD7EE")
v(ws, row, 4, f"${implied_etf_price:.2f} (implied)", align="left", bold=True, bg="BDD7EE")
v(ws, row, 5, total_contrib/100, fmt="+0.0%;-0.0%", bold=True, bg="BDD7EE")
v(ws, row, 6, total_contrib/100, fmt="+0.0%;-0.0%", bold=True, bg="BDD7EE")
v(ws, row, 7,
  f"Holdings-weighted 12mo analyst target = ${implied_etf_price:.2f}. "
  f"Note: analyst targets for MU are stale (price outran consensus). "
  f"SK Hynix and Samsung targets in KRW converted at {KRW_PER_USD:.0f} KRW/USD. "
  f"See Cycle Analysis tab for full bear/base/bull scenario framework.",
  italic=True, color="1F4E79", align="left", bg="BDD7EE", span=2, wrap=True)
ws.row_dimensions[row].height = 36

wb.save(WORKBOOK)
print(f"Analyst Targets tab updated → {WORKBOOK}")
print(f"\nMicron (MU):        {mu_buys}/{len(MU_ANALYSTS)} buy | avg ${MU_AVG_TGT:.0f} | current ${MU_PRICE:.2f} | {(MU_AVG_TGT/MU_PRICE-1)*100:.1f}% upside")
print(f"SK Hynix (000660):  {skh_buys}/{len(SKH_ANALYSTS)} buy | avg {SKH_AVG_TGT_KRW:,} KRW | current {SKH_PRICE_KRW:,} | {(SKH_AVG_TGT_KRW/SKH_PRICE_KRW-1)*100:.1f}% upside")
print(f"Samsung (005930):   {sam_buys}/{len(SAM_ANALYSTS)} buy | avg {SAM_AVG_TGT_KRW:,} KRW | current {SAM_PRICE_KRW:,} | {(SAM_AVG_TGT_KRW/SAM_PRICE_KRW-1)*100:.1f}% upside")
print(f"\nHoldings-weighted implied ETF price: ${implied_etf_price:.2f}")
