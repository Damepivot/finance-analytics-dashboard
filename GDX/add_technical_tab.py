#!/usr/bin/env python3
"""
GDX — add_technical_tab.py
Key Levels tab — weekly chart technicals.
Calibrated to $4,600/oz gold ATH basis, GDX ~$89, May 2026.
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

def kv_row(ws, row, label, val, note, note_color=None):
    wc(ws, row, 2, label, font=body(TEXT_PRI, bold=True), fill_=fill(BG_CARD), align=lft(),  border=thin())
    wc(ws, row, 3, val,   font=body(GOLD_2,   bold=True), fill_=fill(BG_CARD), align=ctr(), border=thin())
    ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=7)
    wc(ws, row, 4, note,  font=body(note_color or TEXT_SEC), fill_=fill(BG_CARD), align=lft(), border=thin())


def add_technical_sheet(wb):
    SHEET = "Key Levels"
    if SHEET in wb.sheetnames:
        del wb[SHEET]

    ws = wb.create_sheet(SHEET)
    ws.sheet_view.showGridLines = False

    widths = [2, 26, 12, 12, 12, 20, 2]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in range(1, 90):
        ws.row_dimensions[row].height = 18
    ws.row_dimensions[1].height = 8

    r = 2
    ws.merge_cells(f"B{r}:F{r}")
    c = ws.cell(row=r, column=2, value="GDX — Key Technical Levels (Weekly Chart)")
    c.font = Font(name="Times New Roman", color=GOLD_2, size=14, bold=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 1
    ws.merge_cells(f"B{r}:F{r}")
    c = ws.cell(row=r, column=2, value="Gold $4,600/oz ATH  ·  GDX ~$89  ·  May 2026")
    c.font = Font(name="Times New Roman", color=TEXT_SEC, size=10, italic=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 2

    # ── Price Overview ─────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Price Overview & Trend")
    r += 1
    kv_row(ws, r, "Current Price",       "~$89",   "As of May 2026 — multi-year high"); r += 1
    kv_row(ws, r, "52-Week Range",        "$29–$89","Decade-plus low <$30 when gold ~$2,000"); r += 1
    kv_row(ws, r, "YTD Performance",     "+198%",  "Gold ATH + miner re-rating driving historic run"); r += 1
    kv_row(ws, r, "Weekly Trend",        "UPTREND","Higher highs and higher lows on weekly since Jan 2026"); r += 1
    kv_row(ws, r, "Relative to Gold",    "Lagging", "Gold +105% YTD; GDX +198% shows operating leverage kick-in"); r += 1
    kv_row(ws, r, "Conviction Zone",     "GOOD ENTRY", "Between $60 (GE) and $95 (HOLD) operative zones", BLUE_ACC); r += 1
    r += 1

    # ── Support Levels ─────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Support Levels (Weekly Chart)")
    r += 1

    sup_hdrs = ["Level", "Price", "Type", "Significance", "Action on Test"]
    for i, h in enumerate(sup_hdrs):
        wc(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    supports = [
        ("S1 — Near Support",    "$83",  "Weekly close support",  "Very Strong",  "Add on bounce; first buy zone on pullback"),
        ("S2 — Key Support",     "$76",  "Prior breakout + 20W MA","Strong",      "Major add level; 200D MA region"),
        ("S3 — Deep Support",    "$60",  "GOOD ENTRY zone floor",  "Structural",  "Elite accumulation; matches conviction zone"),
        ("S4 — Bull Case Floor", "$45",  "ELITE BUY zone",         "Multi-month", "Maximum position if gold thesis intact"),
        ("S5 — Hard Stop",       "$50",  "Emergency stop",         "Risk mgmt",   "Exit below — thesis broken"),
    ]

    for name, price, stype, sig, action in supports:
        wc(ws, r, 2, name,   font=body(GREEN_POS, bold=True), fill_=fill("0C2410"), align=lft(),  border=thin())
        wc(ws, r, 3, price,  font=body(GREEN_POS, bold=True), fill_=fill("0C2410"), align=ctr(), border=thin())
        wc(ws, r, 4, stype,  font=body(TEXT_SEC),             fill_=fill("0C2410"), align=ctr(), border=thin())
        wc(ws, r, 5, sig,    font=body(GOLD_1),               fill_=fill("0C2410"), align=ctr(), border=thin())
        wc(ws, r, 6, action, font=body(TEXT_PRI),             fill_=fill("0C2410"), align=lft(),  border=thin())
        r += 1

    r += 1

    # ── Resistance Levels ──────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Resistance Levels (Weekly Chart)")
    r += 1

    res_hdrs = ["Level", "Price", "Type", "Significance", "Action on Approach"]
    for i, h in enumerate(res_hdrs):
        wc(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    resistances = [
        ("R1 — Near Resistance", "$95",  "HOLD zone onset / 2016 peak area", "Strong",  "Stop new buys; trim if overbought"),
        ("R2 — Key Resistance",  "$100", "Round number + prior ATH zone",    "Strong",  "Partial trim 20–30% of position"),
        ("R3 — TRIM Zone",       "$132", "Full re-rating at 2.0× P/NAV",     "Terminal","Trim 40–50%; approaching bull peak"),
        ("R4 — Bull Target",     "$150", "Goldman bull case at $5,200 gold", "Cycle top","Full trim; reassess thesis"),
    ]

    for name, price, rtype, sig, action in resistances:
        wc(ws, r, 2, name,   font=body(RED_NEG, bold=True), fill_=fill("1E0A0A"), align=lft(),  border=thin())
        wc(ws, r, 3, price,  font=body(RED_NEG, bold=True), fill_=fill("1E0A0A"), align=ctr(), border=thin())
        wc(ws, r, 4, rtype,  font=body(TEXT_SEC),           fill_=fill("1E0A0A"), align=ctr(), border=thin())
        wc(ws, r, 5, sig,    font=body(GOLD_1),             fill_=fill("1E0A0A"), align=ctr(), border=thin())
        wc(ws, r, 6, action, font=body(TEXT_PRI),           fill_=fill("1E0A0A"), align=lft(),  border=thin())
        r += 1

    r += 1

    # ── Moving Averages ────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Weekly Moving Averages (Estimates — May 2026)")
    r += 1

    ma_hdrs = ["MA", "Est. Level", "Price vs MA", "Signal"]
    for i, h in enumerate(ma_hdrs):
        wc(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    wc(ws, r, 6, "Context", font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    mas = [
        ("10W MA",  "~$84",  "Price above",  "Bullish",  "Short-term momentum strong"),
        ("20W MA",  "~$76",  "Price above",  "Bullish",  "Mid-term trend intact"),
        ("50W MA",  "~$58",  "Price above",  "Bullish",  "Long-term bull trend; S3 support"),
        ("200W MA", "~$38",  "Price above",  "Bullish",  "Secular bull — gold ATH driving historic miners run"),
    ]

    for ma, lvl, vs, sig, ctx in mas:
        is_bull = "above" in vs
        clr = GREEN_POS if is_bull else RED_NEG
        wc(ws, r, 2, ma,  font=body(GOLD_1),         fill_=fill(BG_CARD), align=ctr(), border=thin())
        wc(ws, r, 3, lvl, font=body(GOLD_2),         fill_=fill(BG_CARD), align=ctr(), border=thin())
        wc(ws, r, 4, vs,  font=body(clr),            fill_=fill(BG_CARD), align=ctr(), border=thin())
        wc(ws, r, 5, sig, font=body(clr, bold=True), fill_=fill(BG_CARD), align=ctr(), border=thin())
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        wc(ws, r, 6, ctx, font=body(TEXT_SEC),       fill_=fill(BG_CARD), align=lft(),  border=thin())
        r += 1

    r += 1

    # ── Price Scenarios ────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  12-Month Price Scenarios")
    r += 1

    sc_hdrs = ["Scenario", "Price Target", "Gold Assumed", "Probability", "Trigger"]
    for i, h in enumerate(sc_hdrs):
        wc(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    scenarios = [
        ("BULL",    "$130–$150", "$5,000–$5,200", "20%", GREEN_POS, "0D2B1E",
         "Fed cuts; DXY weakens; miners re-rate to 2.0× NAV"),
        ("BASE",    "$95–$108",  "$4,400–$4,800", "50%", BLUE_ACC,  "0C1E30",
         "Gold holds ATH; GDX closes NAV discount over 12 months"),
        ("BEAR",    "$60–$75",   "$3,200–$3,800", "30%", RED_NEG,   "1E0A0A",
         "Gold corrects; Fed more hawkish; AISC inflation narrows margins"),
    ]

    for sc, tgt, gold_a, prob, clr, bg, trigger in scenarios:
        wc(ws, r, 2, sc,      font=body(clr, bold=True), fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 3, tgt,     font=body(GOLD_2, bold=True), fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 4, gold_a,  font=body(TEXT_SEC),         fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 5, prob,    font=body(GOLD_2),           fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 6, trigger, font=body(TEXT_PRI),         fill_=fill(bg), align=lft(),  border=thin())
        r += 1

    r += 1

    # ── Quick Reference ────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Quick Reference Price Map")
    r += 1

    ref_rows = [
        ("$150",  "BULL TARGET",    GOLD_2,    "Goldman bull case / TRIM zone upper"),
        ("$132",  "TRIM ZONE",      RED_NEG,   "Begin trimming; 2.0× P/NAV reached"),
        ("$100",  "KEY RESISTANCE", "E3A04E",  "Round number + prior ATH cluster"),
        ("$95",   "HOLD ZONE",      TEXT_SEC,  "Fairly valued at current gold; stop adds"),
        ("$89",   "CURRENT PRICE",  GOLD_2,    "← GDX as of May 2026  |  GOOD ENTRY zone"),
        ("$83",   "S1 SUPPORT",     GREEN_POS, "Near support; first pullback buy zone"),
        ("$76",   "S2 SUPPORT",     GREEN_POS, "20W MA / breakout level; major add"),
        ("$60",   "GOOD ENTRY FLOOR", BLUE_ACC,"Conviction zone lower boundary"),
        ("$50",   "HARD STOP",      RED_NEG,   "Exit below — thesis invalidated"),
        ("$45",   "ELITE BUY",      GREEN_POS, "Max position if gold thesis intact"),
        ("$32",   "GENERATIONAL",   GOLD_2,    "Multi-decade low; structural bull entry"),
    ]

    for price, label, clr, note in ref_rows:
        is_curr = ("CURRENT" in label)
        bg = "1C2D1C" if "ENTRY" in label or "BUY" in label or "SUPPORT" in label else \
             "2D1212" if "TRIM" in label or "STOP" in label or "RESISTANCE" in label else \
             BG_HEADER if is_curr else BG_CARD
        wc(ws, r, 2, price, font=body(clr, bold=True),    fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 3, label, font=body(clr, bold=is_curr), fill_=fill(bg), align=lft(),  border=thin())
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        wc(ws, r, 4, note,  font=body(TEXT_SEC),          fill_=fill(bg), align=lft(),  border=thin())
        r += 1

    for row_idx in range(1, r+3):
        ws.cell(row=row_idx, column=1).fill = fill(BG_DARK)

    ws.freeze_panes = "B5"
    return ws


def main():
    files = sorted(glob.glob("GDX_DCF_Model_*.xlsx"))
    if not files:
        print("No GDX_DCF_Model_*.xlsx found. Run build_dcf.py first.")
        return
    fname = files[-1]
    wb = openpyxl.load_workbook(fname)
    add_technical_sheet(wb)
    wb.save(fname)
    print(f"Updated: {fname}")


if __name__ == "__main__":
    main()
