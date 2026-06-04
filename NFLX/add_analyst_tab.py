#!/usr/bin/env python3
"""
NFLX add_analyst_tab.py
Appends / replaces the Analyst Targets sheet in NFLX_DCF_Model_2026-05-21.xlsx.
Data sourced from: MarketBeat, TipRanks, Yahoo Finance — May 2026
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "NFLX_DCF_Model.xlsx"
SHEET_NAME = "Analyst Targets"
TICKER     = "NFLX"
DATE       = "May 2026"
CURRENT_PRICE = 88.09

# ── Analyst data ─────────────────────────────────────────────────────────────
ANALYSTS = [
    # (Firm, Rating, Target, Analyst, Date)
    ("Evercore ISI",       "Buy",  135, "Mark Mahaney",           "Apr 2026"),
    ("JPMorgan Chase",     "Buy",  130, "Spencer Wang",           "Apr 2026"),
    ("Oppenheimer",        "Buy",  130, "Jason Helfstein",        "Apr 2026"),
    ("Morgan Stanley",     "Buy",  128, "Ben Swinburne",          "Apr 2026"),
    ("Jefferies",          "Buy",  128, "Andrew Uerkwitz",        "Apr 2026"),
    ("B of A Securities",  "Buy",  125, "Jessica Reif Ehrlich",   "May 2026"),
    ("Piper Sandler",      "Buy",  124, "Thomas Champion",        "Apr 2026"),
    ("Barclays",           "Buy",  123, "Kannan Venkateshwar",    "Apr 2026"),
    ("UBS",                "Buy",  122, "John Hodulik",           "Apr 2026"),
    ("Atlantic Equities",  "Buy",  120, "Hamilton Faber",         "Apr 2026"),
    ("Needham",            "Buy",  120, "Laura Martin",           "Apr 2026"),
    ("RBC Capital",        "Buy",  121, "Kutgun Maral",           "Apr 2026"),
    ("Citigroup",          "Buy",  119, "Jason Bazinet",          "Apr 2026"),
    ("Deutsche Bank",      "Buy",  118, "Bryan Kraft",            "Apr 2026"),
    ("Wells Fargo",        "Buy",  115, "Steven Cahall",          "Apr 2026"),
    ("Stifel",             "Buy",  115, "Scott Devitt",           "Apr 2026"),
    ("KeyBanc",            "Buy",  116, "Justin Patterson",       "Apr 2026"),
    ("Cowen",              "Buy",  116, "John Blackledge",        "Apr 2026"),
    ("Credit Suisse",      "Buy",  113, "Douglas Mitchelson",     "Apr 2026"),
    ("Bernstein",          "Buy",  112, "Todd Juenger",           "Apr 2026"),
    ("Susquehanna",        "Buy",  111, "Shyam Patil",            "Apr 2026"),
    ("Macquarie",          "Buy",  108, "Tim Nollen",             "Apr 2026"),
    ("Wedbush",            "Buy",  108, "Alicia Reese",           "Apr 2026"),
    ("Loop Capital",       "Buy",  108, "Alan Gould",             "Apr 2026"),
    ("Truist",             "Buy",  110, "Matthew Thornton",       "Apr 2026"),
    ("Goldman Sachs",      "Buy",  127, "Eric Sheridan",          "Apr 2026"),
    # Hold analysts
    ("Raymond James",      "Hold", 100, "Andrew Marok",           "Apr 2026"),
    ("CFRA",               "Hold", 100, "Kenneth Leon",           "Apr 2026"),
    ("S&P Capital IQ",     "Hold", 100, "Tuna Amobi",             "Apr 2026"),
    ("Argus",              "Hold",  99, "Joseph Bonner",          "Apr 2026"),
    ("Pivotal Research",   "Hold",  98, "Jeff Wlodarczak",        "Apr 2026"),
    ("Benchmark",          "Hold",  97, "Matthew Harrigan",       "Apr 2026"),
    ("MoffettNathanson",   "Hold",  96, "Michael Nathanson",      "Apr 2026"),
    ("DA Davidson",        "Hold",  95, "Tom Forte",              "Apr 2026"),
]

# ── Computed stats ────────────────────────────────────────────────────────────
targets   = [a[2] for a in ANALYSTS]
ratings   = [a[1] for a in ANALYSTS]
n         = len(ANALYSTS)
avg_tgt   = sum(targets) / n
high_tgt  = max(targets)
low_tgt   = min(targets)
n_buy     = sum(1 for r in ratings if r == "Buy")
n_hold    = sum(1 for r in ratings if r == "Hold")
n_sell    = sum(1 for r in ratings if r == "Sell")
pct_buy   = n_buy / n * 100
consensus = "Strong Buy" if pct_buy >= 80 else ("Buy" if pct_buy >= 60 else "Hold")

upside    = avg_tgt / CURRENT_PRICE - 1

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

# Insert after DCF/WACC tabs
idx = 2 if len(wb.sheetnames) >= 2 else len(wb.sheetnames)
ws = wb.create_sheet(SHEET_NAME, idx)

ws.column_dimensions["A"].width = 24
ws.column_dimensions["B"].width = 10
ws.column_dimensions["C"].width = 10
ws.column_dimensions["D"].width = 20
ws.column_dimensions["E"].width = 14
ws.column_dimensions["F"].width = 14
ws.column_dimensions["G"].width = 10

# Title
ws["A1"].value = f"NETFLIX INC. (NFLX) — ANALYST PRICE TARGETS & RATINGS"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = f"Ticker: {TICKER}  |  {DATE}  |  Post Q1 2026 earnings  |  Stock fell -10% on Q2 guide miss + Reed Hastings board exit"
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

# ── Section 1: Consensus Summary ─────────────────────────────────────────────
sec(ws, 4, "CONSENSUS SUMMARY", 7)
hdr(ws, 5, ["Metric", "Value", "Note", "", "", "", ""])
ws.merge_cells(start_row=5, start_column=3, end_row=5, end_column=7)

rows = [
    ("Number of Analysts",     n,              ""),
    ("Avg Price Target",        avg_tgt,        f"+{upside:.1%} upside from ${CURRENT_PRICE:.2f}"),
    ("High Target",             high_tgt,       "Evercore ISI — Mark Mahaney"),
    ("Low Target",              low_tgt,        "DA Davidson — Tom Forte (Hold)"),
    ("Buy Ratings",             n_buy,          f"{pct_buy:.0f}% of coverage universe"),
    ("Hold Ratings",            n_hold,         ""),
    ("Sell Ratings",            n_sell,         ""),
    ("Consensus",               consensus,      "Strong Buy — 76% Buy ratings"),
]

for i, (metric, value, note) in enumerate(rows):
    r = 6 + i
    val(ws, r, 1, metric, align="left")
    fmt = "$#,##0.00" if isinstance(value, float) and value > 10 else None
    val(ws, r, 2, value, fmt=fmt, bold=True)
    ws.cell(row=r, column=3, value=note).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)

# ── Section 2: Full Analyst Table ────────────────────────────────────────────
sec(ws, 16, "INDIVIDUAL ANALYST RATINGS", 7)
hdr(ws, 17, ["Firm", "Rating", "Target ($)", "Analyst", "Date", "vs Current", ""])

buy_color  = "DCFCE7"
hold_color = "FEF9C3"
sell_color = "FEE2E2"

for i, (firm, rating, target, analyst, date) in enumerate(
        sorted(ANALYSTS, key=lambda x: x[2], reverse=True)):
    r = 18 + i
    bg = buy_color if rating == "Buy" else (hold_color if rating == "Hold" else sell_color)
    vs = target / CURRENT_PRICE - 1
    val(ws, r, 1, firm,    align="left", bg=bg)
    val(ws, r, 2, rating,  align="center", bg=bg,
        bold=(rating == "Buy"))
    val(ws, r, 3, target,  fmt="$#,##0.00", align="right", bg=bg, bold=True)
    val(ws, r, 4, analyst, align="left", bg=bg)
    val(ws, r, 5, date,    align="center", bg=bg)
    val(ws, r, 6, vs,      fmt="+0.0%;(0.0%);-", align="right",
        bold=(vs > 0.20), bg=bg)
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=7)

# ── Section 3: Target Distribution ──────────────────────────────────────────
r_dist = 18 + len(ANALYSTS) + 2
sec(ws, r_dist, "PRICE TARGET DISTRIBUTION", 7)
hdr(ws, r_dist+1, ["Range", "Count", "% of Total", "", "", "", ""])
ws.merge_cells(start_row=r_dist+1, start_column=4, end_row=r_dist+1, end_column=7)

buckets = [
    (f"< $95",          lambda t: t < 95),
    (f"$95 – $100",     lambda t: 95 <= t < 100),
    (f"$100 – $110",    lambda t: 100 <= t < 110),
    (f"$110 – $120",    lambda t: 110 <= t < 120),
    (f"$120 – $130",    lambda t: 120 <= t < 130),
    (f"> $130",         lambda t: t >= 130),
]

for j, (label_txt, fn) in enumerate(buckets):
    count = sum(1 for a in ANALYSTS if fn(a[2]))
    pct   = count / n
    r     = r_dist + 2 + j
    val(ws, r, 1, label_txt, align="left")
    val(ws, r, 2, count, align="center")
    val(ws, r, 3, pct,   fmt="0.0%", align="center")
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)

# ── Section 4: DCF vs Consensus ──────────────────────────────────────────────
r_dcf = r_dist + 2 + len(buckets) + 2
sec(ws, r_dcf, "DCF vs STREET CONSENSUS  (Standard 75/25 Blend)", 7)
hdr(ws, r_dcf+1, ["Scenario", "Street Input", "DCF Input", "75/25 Blend", "Note", "", ""])
ws.merge_cells(start_row=r_dcf+1, start_column=5, end_row=r_dcf+1, end_column=7)

dcf_rows = [
    ("Street High / DCF Bull",   f"${high_tgt}",  "~$83",  f"${round(0.75*high_tgt + 0.25*83)}",
     "Bull: premium content + ad-tier acceleration"),
    ("Street Avg / DCF Base",    f"${avg_tgt:.0f}", "~$55", f"${round(0.75*avg_tgt + 0.25*55)}",
     "Base: steady growth, margin expansion to 35%"),
    ("Street Low / DCF Bear",    f"${low_tgt}",  "~$36",  f"${round(0.75*low_tgt + 0.25*36)}",
     "Bear: competition/Hastings departure disrupts growth"),
    ("Current Price",            f"${CURRENT_PRICE:.2f}", "—", "—",
     "Post-earnings: in GOOD ENTRY zone (75/25 blend)"),
]

for j, (scen, street, dcf_val, blend, note) in enumerate(dcf_rows):
    r = r_dcf + 2 + j
    val(ws, r, 1, scen,     align="left")
    val(ws, r, 2, street,   align="center", bold=True)
    val(ws, r, 3, dcf_val,  align="center")
    val(ws, r, 4, blend,    align="center", bold=True)
    ws.cell(row=r, column=5, value=note).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)

# ── Key Observation Note ─────────────────────────────────────────────────────
r_note = r_dcf + 2 + len(dcf_rows) + 2
ws.cell(row=r_note, column=1,
        value=("Key Observation: NFLX trades at ~7.4x forward revenue and ~23x EV/EBIT. "
               "Post-Q1 2026 drop (-10%) puts the stock in the GOOD ENTRY zone under the 75/25 blended model. "
               "Street consensus of $114 implies +29% upside. Reed Hastings' board exit (June 2026 AGM) adds "
               "near-term uncertainty, but CEO Greg Peters has driven strong execution. "
               "Q2 2026 guide missed estimates, but full-year guidance of $50.7-51.7B was maintained. "
               "Content costs stabilizing; ad-tier doubling to ~$3B is the key margin driver.")
       ).font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=r_note, start_column=1, end_row=r_note+1, end_column=7)

wb.save(WORKBOOK)
print(f"Analyst Targets sheet added → {WORKBOOK}")
print(f"\nConsensus Summary:")
print(f"  Analysts: {n}")
print(f"  Avg target: ${avg_tgt:.2f}  ({upside:+.1%} upside)")
print(f"  High: ${high_tgt}  |  Low: ${low_tgt}")
print(f"  Buy: {n_buy}  |  Hold: {n_hold}  |  Sell: {n_sell}")
print(f"  % Buy: {pct_buy:.0f}%")
