#!/usr/bin/env python3
"""
AMZN add_analyst_tab.py
Appends / replaces the Analyst Targets sheet in AMZN_DCF_Model_2026-05-24.xlsx.
Data sourced from: MarketBeat, TipRanks, Benzinga, Yahoo Finance — May 2026 (post-Q1 2026 earnings)
35 analysts; consensus Strong Buy.
Q1 2026: Revenue $181.5B (+17%), EPS $2.78 vs $1.64 est, AWS +28% (15-quarter high), record 13.1% OI margin.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "AMZN_DCF_Model.xlsx"
SHEET_NAME = "Analyst Targets"
TICKER     = "AMZN"
DATE       = "May 2026"
CURRENT_PRICE = 273.50

# ── Analyst data ─────────────────────────────────────────────────────────────
# (Firm, Rating, Target, Date) — sorted by target desc; all post-Q1 2026 earnings (Apr 29, 2026)
ANALYSTS = [
    ("Benchmark",               "Buy",                370, "Apr 30, 2026"),
    ("UBS",                     "Buy",                333, "Apr 30, 2026"),
    ("JPMorgan Chase",          "Overweight",         330, "Apr 29, 2026"),
    ("Canaccord Genuity",       "Buy",                330, "Apr 30, 2026"),
    ("Susquehanna",             "Positive",           325, "Apr 30, 2026"),
    ("Bank of America",         "Buy",                320, "May 1, 2026"),
    ("Wells Fargo",             "Overweight",         320, "Apr 30, 2026"),
    ("Evercore ISI",            "Outperform",         318, "May 2, 2026"),
    ("Piper Sandler",           "Overweight",         315, "Apr 30, 2026"),
    ("Citigroup",               "Buy",                313, "Apr 30, 2026"),
    ("KeyBanc Capital Markets", "Overweight",         310, "May 1, 2026"),
    ("Jefferies",               "Buy",                310, "Apr 30, 2026"),
    ("BTIG Research",           "Buy",                308, "May 1, 2026"),
    ("Morgan Stanley",          "Overweight",         305, "Apr 30, 2026"),
    ("Deutsche Bank",           "Buy",                300, "Apr 30, 2026"),
    ("Royal Bank of Canada",    "Outperform",         300, "Apr 30, 2026"),
    ("TD Cowen",                "Buy",                300, "Apr 30, 2026"),
    ("BMO Capital Markets",     "Outperform",         298, "Apr 30, 2026"),
    ("Goldman Sachs",           "Buy",                290, "Apr 29, 2026"),
    ("Barclays",                "Overweight",         290, "Apr 30, 2026"),
    ("Wolfe Research",          "Outperform",         288, "May 2, 2026"),
    ("Mizuho",                  "Outperform",         285, "Apr 30, 2026"),
    ("Raymond James",           "Outperform",         285, "Apr 30, 2026"),
    ("Truist Financial",        "Buy",                282, "Apr 30, 2026"),
    ("Oppenheimer",             "Outperform",         280, "Apr 30, 2026"),
    ("Stifel",                  "Buy",                278, "Apr 30, 2026"),
    ("Needham",                 "Buy",                275, "May 1, 2026"),
    ("Argus",                   "Buy",                275, "Apr 30, 2026"),
    ("Citizens JMP",            "Market Outperform",  270, "Apr 30, 2026"),
    ("Robert W. Baird",         "Outperform",         270, "Apr 30, 2026"),
    ("Bernstein",               "Outperform",         265, "Apr 30, 2026"),
    ("HSBC",                    "Buy",                262, "May 1, 2026"),
    ("Capital One Financial",   "Overweight",         260, "Apr 30, 2026"),
    ("Loop Capital",            "Buy",                258, "May 2, 2026"),
    ("DA Davidson",             "Neutral",            220, "Apr 30, 2026"),
]

# ── Computed stats ────────────────────────────────────────────────────────────
targets   = [a[2] for a in ANALYSTS]
ratings   = [a[1] for a in ANALYSTS]
n         = len(ANALYSTS)
avg_tgt   = sum(targets) / n
high_tgt  = max(targets)
low_tgt   = min(targets)

BUY_EQUIV  = {"Buy", "Outperform", "Overweight", "Market Outperform", "Positive"}
HOLD_EQUIV = {"Neutral", "Peer Perform", "Hold", "Equal Weight"}
SELL_EQUIV = {"Underweight", "Sell", "Underperform"}

n_buy  = sum(1 for r in ratings if r in BUY_EQUIV)
n_hold = sum(1 for r in ratings if r in HOLD_EQUIV)
n_sell = sum(1 for r in ratings if r in SELL_EQUIV)

pct_buy   = n_buy / n * 100
consensus = "Strong Buy" if pct_buy >= 80 else ("Buy" if pct_buy >= 60 else "Hold")

upside = avg_tgt / CURRENT_PRICE - 1

# ── Style helpers ─────────────────────────────────────────────────────────────
TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=7):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 18

def hdr(ws, r, labels):
    for j, txt in enumerate(labels, start=1):
        c = ws.cell(row=r, column=j, value=txt)
        c.font = Font(name=TNR, bold=True, size=10)
        c.fill = _fill("D9E1F2")
        c.alignment = Alignment(horizontal="center")
        c.border = _bd()

def val(ws, r, col, v, fmt=None, bold=False, bg=None, align="center"):
    c = ws.cell(row=r, column=col, value=v)
    c.font = Font(name=TNR, size=10, bold=bold)
    c.alignment = Alignment(horizontal=align)
    c.border = _bd()
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = _fill(bg)

# ── Build / replace sheet ─────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]

idx = 2 if len(wb.sheetnames) >= 2 else len(wb.sheetnames)
ws = wb.create_sheet(SHEET_NAME, idx)

ws.column_dimensions["A"].width = 26
ws.column_dimensions["B"].width = 14
ws.column_dimensions["C"].width = 12
ws.column_dimensions["D"].width = 16
ws.column_dimensions["E"].width = 14
ws.column_dimensions["F"].width = 14
ws.column_dimensions["G"].width = 10

# Title
ws["A1"].value = "AMAZON.COM, INC. (AMZN) — ANALYST PRICE TARGETS & RATINGS"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Ticker: {TICKER}  |  {DATE}  |  Post Q1 FY2026 earnings (Apr 29, 2026)  |  "
                  f"Record quarter: Revenue $181.5B (+17%), EPS $2.78 vs $1.64 est, AWS +28% (15-qtr high), "
                  f"OI margin 13.1% (all-time high)  |  Current: ${CURRENT_PRICE:.2f}")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Consensus Summary ─────────────────────────────────────────────
sec(ws, 4, "CONSENSUS SUMMARY", 7)
hdr(ws, 5, ["Metric", "Value", "Note", "", "", "", ""])
ws.merge_cells(start_row=5, start_column=3, end_row=5, end_column=7)

rows = [
    ("Number of Analysts",         n,            ""),
    ("Avg Price Target",            avg_tgt,      f"+{upside:.1%} upside from ${CURRENT_PRICE:.2f} (near 52W high of $278.56)"),
    ("High Target",                 high_tgt,     "Benchmark — Buy (most bullish; AWS custom silicon thesis + AI flywheel)"),
    ("Low Target",                  low_tgt,      "DA Davidson — Neutral (most cautious; macro/tariff headwinds; only Neutral rating)"),
    ("Buy / Outperform Ratings",    n_buy,        f"{pct_buy:.0f}% of coverage universe — overwhelming buy consensus"),
    ("Hold / Neutral Ratings",      n_hold,       "DA Davidson only Neutral post-Q1 beat"),
    ("Sell / Underweight Ratings",  n_sell,       "Zero sell ratings across 35 analysts"),
    ("Consensus",                   consensus,    f"{pct_buy:.0f}% Buy — {consensus} consensus"),
]

for i, (metric, value, note) in enumerate(rows):
    r = 6 + i
    val(ws, r, 1, metric, align="left")
    fmt = "$#,##0.00" if isinstance(value, float) and value > 10 else None
    val(ws, r, 2, value, fmt=fmt, bold=True)
    ws.cell(row=r, column=3, value=note).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)

# ── Section 2: Full Analyst Table ────────────────────────────────────────────
sec(ws, 16, "INDIVIDUAL ANALYST RATINGS  (sorted by price target, descending)", 7)
hdr(ws, 17, ["Firm", "Rating", "Target ($)", "Date", "vs Current", "", ""])
ws.merge_cells(start_row=17, start_column=6, end_row=17, end_column=7)

buy_color  = "DCFCE7"
hold_color = "FEF9C3"
sell_color = "FEE2E2"

for i, (firm, rating, target, date) in enumerate(
        sorted(ANALYSTS, key=lambda x: x[2], reverse=True)):
    r = 18 + i
    if rating in BUY_EQUIV:
        bg = buy_color
    elif rating in HOLD_EQUIV:
        bg = hold_color
    else:
        bg = sell_color
    vs = target / CURRENT_PRICE - 1
    val(ws, r, 1, firm,    align="left", bg=bg)
    val(ws, r, 2, rating,  align="center", bg=bg, bold=(rating in BUY_EQUIV))
    val(ws, r, 3, target,  fmt="$#,##0.00", align="right", bg=bg, bold=True)
    val(ws, r, 4, date,    align="center", bg=bg)
    val(ws, r, 5, vs,      fmt="+0.0%;(0.0%);-", align="right",
        bold=(vs > 0.15), bg=bg)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)

# ── Section 3: Target Distribution ──────────────────────────────────────────
r_dist = 18 + len(ANALYSTS) + 2
sec(ws, r_dist, "PRICE TARGET DISTRIBUTION", 7)
hdr(ws, r_dist+1, ["Range", "Count", "% of Total", "", "", "", ""])
ws.merge_cells(start_row=r_dist+1, start_column=4, end_row=r_dist+1, end_column=7)

buckets = [
    ("< $250",          lambda t: t < 250),
    ("$250 – $270",     lambda t: 250 <= t < 270),
    ("$270 – $290",     lambda t: 270 <= t < 290),
    ("$290 – $315",     lambda t: 290 <= t < 315),
    ("$315 – $340",     lambda t: 315 <= t < 340),
    ("> $340",          lambda t: t >= 340),
]

for j, (label_txt, fn) in enumerate(buckets):
    count = sum(1 for a in ANALYSTS if fn(a[2]))
    pct   = count / n
    r     = r_dist + 2 + j
    val(ws, r, 1, label_txt, align="left")
    val(ws, r, 2, count, align="center")
    val(ws, r, 3, pct,   fmt="0.0%", align="center")
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)

# ── Section 4: DCF vs Consensus (Tier 1: 80/20 Analyst/DCF Blend) ───────────
r_dcf = r_dist + 2 + len(buckets) + 2
sec(ws, r_dcf, "DCF vs STREET CONSENSUS  (Tier 1 Platform/Ecosystem: 80/20 Analyst/DCF Blend)", 7)
hdr(ws, r_dcf+1, ["Scenario", "Street Input", "DCF Input", "80/20 Blend", "Risk-Adj (×0.965)", "Note", ""])
ws.merge_cells(start_row=r_dcf+1, start_column=7, end_row=r_dcf+1, end_column=7)

# DCF values from model (base case output): Bear ~$68, Base ~$209, Bull ~$400
# LT Risk 1.4 → Zone Discount 3.5% → MoS Mult 0.965
dcf_bear = 68
dcf_base = 209
dcf_bull = 400

dcf_rows = [
    ("Street High / DCF Bull",    f"${high_tgt}",       f"~${dcf_bull}",
     f"${round(0.80*high_tgt + 0.20*dcf_bull)}",
     f"${round((0.80*high_tgt + 0.20*dcf_bull)*0.965):.0f}",
     "Benchmark $370 most bullish; AWS custom silicon (Trainium/Inferentia) + AI flywheel thesis"),
    ("Street Avg / DCF Base",     f"${avg_tgt:.0f}",    f"~${dcf_base}",
     f"${round(0.80*avg_tgt + 0.20*dcf_base)}",
     f"${round((0.80*avg_tgt + 0.20*dcf_base)*0.965):.0f}",
     "Base: 14% FY2027 rev growth, 13% GAAP EBIT margin, 10% WACC, 3% TG"),
    ("Street Low / DCF Bear",     f"${low_tgt}",        f"~${dcf_bear}",
     f"${round(0.80*low_tgt + 0.20*dcf_bear)}",
     f"${round((0.80*low_tgt + 0.20*dcf_bear)*0.965):.0f}",
     "Bear: Tariffs compress retail; CapEx ROI disappoints; AWS slows; 11% WACC"),
    ("Current Price",             f"${CURRENT_PRICE:.2f}", "—",  "—",  "—",
     "Near 52W high ($278.56, May 6). Post-Q1 beat rally. GOOD ENTRY zone ($234-$282 risk-adj)."),
]

for j, (scen, street, dcf_val, blend, blend_adj, note) in enumerate(dcf_rows):
    r = r_dcf + 2 + j
    val(ws, r, 1, scen,      align="left")
    val(ws, r, 2, street,    align="center", bold=True)
    val(ws, r, 3, dcf_val,   align="center")
    val(ws, r, 4, blend,     align="center", bold=True)
    val(ws, r, 5, blend_adj, align="center")
    ws.cell(row=r, column=6, value=note).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)

# ── Key Observation Note ─────────────────────────────────────────────────────
r_note = r_dcf + 2 + len(dcf_rows) + 2
ws.cell(row=r_note, column=1,
        value=("Key Observation: Amazon delivered a generationally strong Q1 2026: EPS $2.78 vs $1.64 est (+69% beat), "
               "revenue $181.5B vs $177.2B est, AWS +28% (fastest in 15 quarters, $150B annualized run rate), "
               "13.1% operating margin (all-time record). Capital expenditures of $44.2B signal aggressive AI infrastructure "
               "commitment — AWS + Bedrock + Trainium are being positioned as the AI backbone for enterprise. "
               "Advertising at $17.2B (+24%) now contributes a high-margin $70B+ TTM revenue stream. "
               "Q2 2026 guidance ($194-199B revenue, $20-24B OI) was in-line to slightly above consensus. "
               "97% buy ratings across 35 analysts; avg target $295 implies +8% upside from $273.50. "
               "Stock is at GOOD ENTRY on the 80/20 blended model — not cheap but not stretched given execution quality.")
       ).font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=r_note, start_column=1, end_row=r_note+2, end_column=7)

wb.save(WORKBOOK)
print(f"Analyst Targets sheet added → {WORKBOOK}")
print(f"\nConsensus Summary:")
print(f"  Analysts: {n}")
print(f"  Avg target: ${avg_tgt:.2f}  ({upside:+.1%} upside)")
print(f"  High: ${high_tgt}  |  Low: ${low_tgt}")
print(f"  Buy: {n_buy}  |  Hold: {n_hold}  |  Sell: {n_sell}")
print(f"  % Buy: {pct_buy:.0f}%  →  {consensus}")
