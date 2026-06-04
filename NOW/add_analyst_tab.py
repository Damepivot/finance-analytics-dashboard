#!/usr/bin/env python3
"""
NOW add_analyst_tab.py
Appends / replaces the Analyst Targets sheet in NOW_DCF_Model_2026-05-23.xlsx.
Data sourced from: Cerbat Gem, MarketBeat, Benzinga, Yahoo Finance — May 2026
35 analysts; consensus Strong Buy
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

WORKBOOK   = Path(__file__).parent / "NOW_DCF_Model.xlsx"
SHEET_NAME = "Analyst Targets"
TICKER     = "NOW"
DATE       = "May 2026"
CURRENT_PRICE = 101.81

# ── Analyst data ─────────────────────────────────────────────────────────────
# (Firm, Rating, Target, Date)  — sorted by target desc
ANALYSTS = [
    ("Sanford C. Bernstein",      "Outperform",         236, "May 6, 2026"),
    ("DA Davidson",               "Buy",                190, "May 5, 2026"),
    ("Morgan Stanley",            "Overweight",         180, "Apr 23, 2026"),
    ("HSBC",                      "Buy",                171, "Apr 16, 2026"),
    ("Wells Fargo",               "Overweight",         160, "Apr 23, 2026"),
    ("Citigroup",                 "Buy",                158, "Apr 30, 2026"),
    ("Citizens JMP",              "Market Outperform",  157, "May 5, 2026"),
    ("Evercore ISI",              "Outperform",         150, "May 5, 2026"),
    ("BTIG Research",             "Buy",                150, "May 4, 2026"),
    ("Goldman Sachs",             "Buy",                163, "Apr 23, 2026"),
    ("JPMorgan Chase",            "Overweight",         145, "Apr 23, 2026"),
    ("Canaccord Genuity",         "Buy",                145, "Apr 23, 2026"),
    ("TD Cowen",                  "Buy",                140, "Apr 23, 2026"),
    ("Mizuho",                    "Outperform",         140, "Apr 23, 2026"),
    ("Piper Sandler",             "Overweight",         140, "Apr 23, 2026"),
    ("Jefferies",                 "Buy",                135, "Apr 23, 2026"),
    ("Deutsche Bank",             "Buy",                135, "Apr 16, 2026"),
    ("Argus",                     "Buy",                134, "Apr 24, 2026"),
    ("Barclays",                  "Overweight",         134, "May 5, 2026"),
    ("Bank of America",           "Buy",                130, "May 18, 2026"),
    ("Raymond James",             "Outperform",         130, "Apr 23, 2026"),
    ("Oppenheimer",               "Outperform",         130, "Apr 15, 2026"),
    ("Wolfe Research",            "Peer Perform",       125, "Apr 23, 2026"),
    ("Benchmark",                 "Buy",                125, "Apr 1, 2026"),
    ("Cantor Fitzgerald",         "Overweight",         122, "Apr 23, 2026"),
    ("Royal Bank of Canada",      "Outperform",         121, "May 5, 2026"),
    ("Capital One",               "Overweight",         120, "May 5, 2026"),
    ("FBN Securities",            "Outperform",         120, "Apr 23, 2026"),
    ("Stifel",                    "Buy",                120, "Apr 23, 2026"),
    ("Truist Financial",          "Buy",                120, "Apr 23, 2026"),
    ("Robert W. Baird",           "Outperform",         118, "Apr 23, 2026"),
    ("Needham",                   "Buy",                115, "May 5, 2026"),
    ("BMO Capital Markets",       "Outperform",         115, "Apr 23, 2026"),
    ("UBS",                       "Neutral",            100, "Apr 10, 2026"),
    ("KeyCorp",                   "Underweight",         85, "Apr 23, 2026"),
]

# ── Computed stats ────────────────────────────────────────────────────────────
targets   = [a[2] for a in ANALYSTS]
ratings   = [a[1] for a in ANALYSTS]
n         = len(ANALYSTS)
avg_tgt   = sum(targets) / n
high_tgt  = max(targets)
low_tgt   = min(targets)

BUY_EQUIV  = {"Buy", "Outperform", "Overweight", "Market Outperform"}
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
ws["A1"].value = "SERVICENOW, INC. (NOW) — ANALYST PRICE TARGETS & RATINGS"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = (f"Ticker: {TICKER}  |  {DATE}  |  Post Q1 FY2026 earnings  |  "
                  f"Stock fell ~17% post-earnings (Apr 23, 2026) on Q2 guide optics + DOGE macro  |  "
                  f"5-for-1 split; post-split basis")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Consensus Summary ─────────────────────────────────────────────
sec(ws, 4, "CONSENSUS SUMMARY", 7)
hdr(ws, 5, ["Metric", "Value", "Note", "", "", "", ""])
ws.merge_cells(start_row=5, start_column=3, end_row=5, end_column=7)

rows = [
    ("Number of Analysts",         n,            ""),
    ("Avg Price Target",            avg_tgt,      f"+{upside:.1%} upside from ${CURRENT_PRICE:.2f}"),
    ("High Target",                 high_tgt,     "Bernstein — Outperform (post-Analyst Day, May 6)"),
    ("Low Target",                  low_tgt,      "KeyCorp — Underweight (only sell rating)"),
    ("Buy / Outperform Ratings",    n_buy,        f"{pct_buy:.0f}% of coverage universe"),
    ("Hold / Neutral Ratings",      n_hold,       "UBS Neutral + Wolfe Research Peer Perform"),
    ("Sell / Underweight Ratings",  n_sell,       "KeyCorp only"),
    ("Consensus",                   consensus,    f"{pct_buy:.0f}% Buy — Strong Buy consensus"),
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
        bold=(vs > 0.30), bg=bg)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)

# ── Section 3: Target Distribution ──────────────────────────────────────────
r_dist = 18 + len(ANALYSTS) + 2
sec(ws, r_dist, "PRICE TARGET DISTRIBUTION", 7)
hdr(ws, r_dist+1, ["Range", "Count", "% of Total", "", "", "", ""])
ws.merge_cells(start_row=r_dist+1, start_column=4, end_row=r_dist+1, end_column=7)

buckets = [
    ("< $100",          lambda t: t < 100),
    ("$100 – $115",     lambda t: 100 <= t < 115),
    ("$115 – $130",     lambda t: 115 <= t < 130),
    ("$130 – $150",     lambda t: 130 <= t < 150),
    ("$150 – $175",     lambda t: 150 <= t < 175),
    ("> $175",          lambda t: t >= 175),
]

for j, (label_txt, fn) in enumerate(buckets):
    count = sum(1 for a in ANALYSTS if fn(a[2]))
    pct   = count / n
    r     = r_dist + 2 + j
    val(ws, r, 1, label_txt, align="left")
    val(ws, r, 2, count, align="center")
    val(ws, r, 3, pct,   fmt="0.0%", align="center")
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)

# ── Section 4: DCF vs Consensus (75/25 Blend — Tier 3 Standard Growth) ───────
r_dcf = r_dist + 2 + len(buckets) + 2
sec(ws, r_dcf, "DCF vs STREET CONSENSUS  (Standard Tier 3: 75/25 Analyst/DCF Blend)", 7)
hdr(ws, r_dcf+1, ["Scenario", "Street Input", "DCF Input", "75/25 Blend", "Risk-Adj (×0.95)", "Note", ""])
ws.merge_cells(start_row=r_dcf+1, start_column=7, end_row=r_dcf+1, end_column=7)

dcf_rows = [
    ("Street High / DCF Bull",    f"${high_tgt}",       "~$199",
     f"${round(0.75*high_tgt + 0.25*199)}",
     f"${round((0.75*high_tgt + 0.25*199)*0.9475):.0f}",
     "Bernstein ($236) outlier + AI inflection; Morgan Stanley $180 more typical high"),
    ("Street Avg / DCF Base",     f"${avg_tgt:.0f}",    "~$127",
     f"${round(0.75*avg_tgt + 0.25*127)}",
     f"${round((0.75*avg_tgt + 0.25*127)*0.9475):.0f}",
     "Base: 18% FY2027 rev growth, 33% non-GAAP EBIT, 10% WACC, 3% terminal growth"),
    ("Street Low / DCF Bear",     f"${low_tgt}",        "~$66",
     f"${round(0.75*low_tgt + 0.25*66)}",
     f"${round((0.75*low_tgt + 0.25*66)*0.9475):.0f}",
     "Bear: DOGE cuts federal 15% rev, margin compression, 12% WACC"),
    ("Current Price",             f"${CURRENT_PRICE:.2f}", "—",  "—",  "—",
     "Post-earnings -17% gap-down. GOOD ENTRY zone ($90–$129 risk-adjusted)"),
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
        value=("Key Observation: NOW trades at ~25x NTM non-GAAP EPS at $101.81 — at the low end of its 5-year range "
               "(historical 30–60x in growth environments). The post-Q1 earnings selloff was driven by Q2 guide optics "
               "(slightly below street consensus), DOGE federal IT spending uncertainty (~15% of revenues), and "
               "macro tariff headwinds affecting IT budget timing. The fundamental thesis is intact: "
               "cRPO +21% YoY, Now Assist AI ACV target raised to $1.5B (from $1B), FCF margin guided 36%, "
               "and full-year subscription revenue guidance raised by $205M at midpoint. "
               "Strong Buy consensus (89% buy ratings) across 35 analysts; avg target $139 implies +36% upside. "
               "Current price is solidly in GOOD ENTRY zone per the 75/25 blended model.")
       ).font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=r_note, start_column=1, end_row=r_note+1, end_column=7)

wb.save(WORKBOOK)
print(f"Analyst Targets sheet added → {WORKBOOK}")
print(f"\nConsensus Summary:")
print(f"  Analysts: {n}")
print(f"  Avg target: ${avg_tgt:.2f}  ({upside:+.1%} upside)")
print(f"  High: ${high_tgt}  |  Low: ${low_tgt}")
print(f"  Buy: {n_buy}  |  Hold: {n_hold}  |  Sell: {n_sell}")
print(f"  % Buy: {pct_buy:.0f}%  →  {consensus}")
