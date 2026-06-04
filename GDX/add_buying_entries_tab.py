#!/usr/bin/env python3
"""
GDX — add_buying_entries_tab.py
Buying Entries & Position Sizing — $4,600/oz gold basis, recalibrated May 2026.
Tier 5 ETF: 100% Analyst / 0% DCF
"""
import glob
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BG_DARK   = "0D1117"; BG_CARD   = "161B22"; BG_HEADER = "1C2128"
GOLD_1    = "D4A017"; GOLD_2    = "F5C842"
GREEN_POS = "3FB950"; RED_NEG   = "F85149"; BLUE_ACC  = "58A6FF"
TEXT_PRI  = "E6EDF3"; TEXT_SEC  = "8B949E"; BORDER_CLR = "30363D"

def thin():
    s = Side(style="thin", color=BORDER_CLR)
    return Border(left=s, right=s, top=s, bottom=s)

def hdr(c=GOLD_1, s=11):
    return Font(name="Times New Roman", color=c, size=s, bold=True)

def body(c=TEXT_PRI, s=10, bold=False):
    return Font(name="Times New Roman", color=c, size=s, bold=bold)

def fill(h):
    return PatternFill("solid", fgColor=h)

def ctr():  return Alignment(horizontal="center", vertical="center", wrap_text=True)
def lft():  return Alignment(horizontal="left",   vertical="center", wrap_text=True)

def wc(ws, row, col, val, font=None, fill_=None, align=None, border=None):
    c = ws.cell(row=row, column=col, value=val)
    if font:   c.font = font
    if fill_:  c.fill = fill_
    if align:  c.alignment = align
    if border: c.border = border
    return c

def sec_hdr(ws, row, col, text, span=6):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+span-1)
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name="Times New Roman", color=GOLD_1, size=12, bold=True)
    c.fill = fill(BG_HEADER)
    c.alignment = lft()
    c.border = thin()


def add_buying_entries(wb):
    SHEET = "Buying Entries"
    if SHEET in wb.sheetnames:
        del wb[SHEET]

    ws = wb.create_sheet(SHEET)
    ws.sheet_view.showGridLines = False

    widths = [2, 26, 14, 14, 14, 22, 2]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in range(1, 80):
        ws.row_dimensions[row].height = 18
    ws.row_dimensions[1].height = 8

    r = 2
    ws.merge_cells(f"B{r}:F{r}")
    c = ws.cell(row=r, column=2, value="GDX — Buying Entries & Position Sizing")
    c.font = Font(name="Times New Roman", color=GOLD_2, size=14, bold=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 1
    ws.merge_cells(f"B{r}:F{r}")
    c = ws.cell(row=r, column=2, value="Gold $4,600/oz Basis  ·  Tier 5 ETF  ·  Max 1–2% Portfolio")
    c.font = Font(name="Times New Roman", color=TEXT_SEC, size=10, italic=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 2

    # ── Zone Inputs ────────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Zone Calculation Inputs")
    r += 1

    inputs = [
        ("Analyst High Target",    "$150",  "Goldman bull at $5,200/oz gold"),
        ("Analyst Base Target",    "$108",  "JPM/Citi base at $4,600/oz gold"),
        ("Analyst Low Target",     "$68",   "Bear consensus at $3,500/oz gold"),
        ("Weighted Avg Target",    "$99",   "20/50/30 weighted: Bull/Base/Bear"),
        ("Blending Ratio",         "100/0", "Tier 5 ETF: 100% Analyst / 0% DCF"),
        ("LT Risk Score",          "3/5",   "Moderate: macro/gold price exposure, no earnings"),
        ("ST Risk Score",          "3/5",   "Moderate: gold volatility, ETF tracking risk"),
        ("Zone Discount (LT)",     "17.5%", "(3-1)/4 × 35% = 17.5%"),
        ("Size Multiplier (ST)",   "67.5%", "1 - (3-1)/4 × 0.65 = 67.5%"),
    ]

    for label, val, note in inputs:
        wc(ws, r, 2, label, font=body(TEXT_PRI, bold=True), fill_=fill(BG_CARD), align=lft(),  border=thin())
        wc(ws, r, 3, val,   font=body(GOLD_2,   bold=True), fill_=fill(BG_CARD), align=ctr(), border=thin())
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        wc(ws, r, 4, note,  font=body(TEXT_SEC),            fill_=fill(BG_CARD), align=lft(),  border=thin())
        r += 1

    r += 1

    # ── Zone Map ───────────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Conviction Zone Map (Operative — Risk-Adjusted)")
    r += 1

    zone_hdrs = ["Zone", "Raw Level", "After Discount", "Operative", "Action"]
    for i, h in enumerate(zone_hdrs):
        wc(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    zones = [
        ("TRIM",         "$108 (base)", "$108",  "$132", "3D1212", RED_NEG,
         "At/above base target; no new buys; begin trimming"),
        ("HOLD",         "$99 (wtd)",   "$99",   "$95",  "484848", TEXT_SEC,
         "Fairly valued at weighted target; hold existing"),
        ("GOOD ENTRY",   "$72",         "$72",   "$60",  "1F4E79", BLUE_ACC,
         "Below bear consensus; standard entry ← CURRENT ZONE"),
        ("ELITE BUY",    "$54",         "$54",   "$45",  "1A4731", GREEN_POS,
         "Maximum conviction; add aggressively at these levels"),
        ("GENERATIONAL", "$39",         "$39",   "$32",  "0D2B1E", GOLD_2,
         "Structural opportunity; back up the truck"),
    ]

    for zname, raw, disc, op, zbg, ztxt, znote in zones:
        wc(ws, r, 2, zname, font=body(ztxt, bold=True), fill_=fill(zbg), align=ctr(), border=thin())
        wc(ws, r, 3, raw,   font=body(TEXT_SEC),         fill_=fill(zbg), align=ctr(), border=thin())
        wc(ws, r, 4, disc,  font=body(TEXT_SEC),         fill_=fill(zbg), align=ctr(), border=thin())
        wc(ws, r, 5, op,    font=body(ztxt, bold=True),  fill_=fill(zbg), align=ctr(), border=thin())
        wc(ws, r, 6, znote, font=body(TEXT_PRI),         fill_=fill(zbg), align=lft(),  border=thin())
        r += 1

    r += 1

    # ── Position Sizing ────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Position Sizing Framework (Max 1–2% Portfolio — ETF Tier)")
    r += 1

    sz_hdrs = ["Zone", "Base Size", "After ST Mult (0.675×)", "Shares @ $89", "Notes"]
    for i, h in enumerate(sz_hdrs):
        wc(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    sizing = [
        ("GOOD ENTRY",   "1.0%", "0.7%",  "~8 per $1K invested", "Initial tranche; current zone"),
        ("ELITE BUY",    "1.5%", "1.0%",  "~11 per $1K invested","Add second tranche"),
        ("GENERATIONAL", "2.0%", "1.35%", "~15 per $1K invested","Full position; rare opportunity"),
    ]

    for zname, base, adj, shares, note in sizing:
        wc(ws, r, 2, zname,  font=body(BLUE_ACC, bold=True), fill_=fill(BG_CARD), align=ctr(), border=thin())
        wc(ws, r, 3, base,   font=body(TEXT_PRI),            fill_=fill(BG_CARD), align=ctr(), border=thin())
        wc(ws, r, 4, adj,    font=body(GREEN_POS,bold=True), fill_=fill(BG_CARD), align=ctr(), border=thin())
        wc(ws, r, 5, shares, font=body(TEXT_SEC),            fill_=fill(BG_CARD), align=ctr(), border=thin())
        wc(ws, r, 6, note,   font=body(TEXT_SEC),            fill_=fill(BG_CARD), align=lft(),  border=thin())
        r += 1

    r += 1

    # ── Current Status ─────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Current Status (May 2026)")
    r += 1

    status = [
        ("Current Price",      "~$89",     "Live — real-time via yfinance"),
        ("Current Zone",       "GOOD ENTRY","Between $60 and $95 operative levels"),
        ("Gold Price",         "~$4,600/oz","ATH — structural bid intact (de-dollarization)"),
        ("GDX P/NAV",          "~1.18×",   "Slightly above 1.0× NAV; lagging gold performance"),
        ("Recommended Action", "BUY 0.7%", "Initial position; add on dips toward $60"),
        ("Hard Stop",          "$50",       "Below Elite Buy zone; thesis broken"),
        ("Price Target",       "$108",      "Base case at current gold; 21% upside"),
        ("Bull Target",        "$150",      "If gold reaches $5,200; 69% upside"),
    ]

    status_colors = {
        "Current Price": TEXT_PRI,
        "Current Zone": BLUE_ACC,
        "Recommended Action": GREEN_POS,
        "Hard Stop": RED_NEG,
        "Price Target": GOLD_2,
        "Bull Target": GOLD_2,
    }

    for label, val, note in status:
        clr = status_colors.get(label, TEXT_PRI)
        wc(ws, r, 2, label, font=body(TEXT_PRI, bold=True), fill_=fill(BG_CARD), align=lft(),  border=thin())
        wc(ws, r, 3, val,   font=body(clr,       bold=True), fill_=fill(BG_CARD), align=ctr(), border=thin())
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        wc(ws, r, 4, note,  font=body(TEXT_SEC),             fill_=fill(BG_CARD), align=lft(),  border=thin())
        r += 1

    for row_idx in range(1, r+3):
        ws.cell(row=row_idx, column=1).fill = fill(BG_DARK)
        ws.cell(row=row_idx, column=7).fill = fill(BG_DARK)

    return ws


def main():
    files = sorted(glob.glob("GDX_DCF_Model_*.xlsx"))
    if not files:
        print("No GDX_DCF_Model_*.xlsx found. Run build_dcf.py first.")
        return
    fname = files[-1]
    wb = openpyxl.load_workbook(fname)
    add_buying_entries(wb)
    wb.save(fname)
    print(f"Updated: {fname}")


if __name__ == "__main__":
    main()
