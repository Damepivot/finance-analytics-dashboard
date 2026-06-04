#!/usr/bin/env python3
"""
GDX — VanEck Gold Miners ETF
Scenario Analysis (Tier 5: ETF — no traditional DCF)
Gold baseline: $4,600/oz (current ATH), AISC ~$1,400/oz
Analyst scenario targets: High $150 | Base $108 | Low $68

Run: python3 build_dcf.py
"""
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from datetime import date

TODAY = date.today().isoformat()
FILENAME = f"GDX_DCF_Model_{TODAY}.xlsx"

# ── Palette ──────────────────────────────────────────────────────────────────
BG_DARK    = "0D1117"
BG_CARD    = "161B22"
BG_HEADER  = "1C2128"
GOLD_1     = "D4A017"
GOLD_2     = "F5C842"
GREEN_POS  = "3FB950"
RED_NEG    = "F85149"
BLUE_ACC   = "58A6FF"
TEXT_PRI   = "E6EDF3"
TEXT_SEC   = "8B949E"
BORDER_CLR = "30363D"
TRIM_CLR   = "8B2020"
HOLD_CLR   = "484848"
GE_CLR     = "1F4E79"
EB_CLR     = "1A4731"
GEN_CLR    = "0D2B1E"

def thin(color=BORDER_CLR):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def hdr(color=GOLD_1, size=11, bold=True):
    return Font(name="Times New Roman", color=color, size=size, bold=bold)

def body(color=TEXT_PRI, size=10, bold=False):
    return Font(name="Times New Roman", color=color, size=size, bold=bold)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def ctr():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def lft():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)

def write_cell(ws, row, col, value, font=None, fill_=None, align=None, border=None):
    c = ws.cell(row=row, column=col, value=value)
    if font:   c.font = font
    if fill_:  c.fill = fill_
    if align:  c.alignment = align
    if border: c.border = border
    return c

def section_header(ws, row, col, text, width_cols=7):
    ws.merge_cells(start_row=row, start_column=col,
                   end_row=row, end_column=col + width_cols - 1)
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name="Times New Roman", color=GOLD_1, size=12, bold=True)
    c.fill = fill(BG_HEADER)
    c.alignment = lft()
    c.border = thin()


def build_scenario_sheet(wb):
    ws = wb.create_sheet("Scenario Analysis")
    ws.sheet_view.showGridLines = False

    col_widths = [2, 26, 14, 14, 14, 14, 14, 2]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for r in range(1, 85):
        ws.row_dimensions[r].height = 18
    ws.row_dimensions[1].height = 8

    r = 2
    ws.merge_cells(f"B{r}:G{r}")
    c = ws.cell(row=r, column=2, value="GDX — VanEck Gold Miners ETF")
    c.font = Font(name="Times New Roman", color=GOLD_2, size=16, bold=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 1

    ws.merge_cells(f"B{r}:G{r}")
    c = ws.cell(row=r, column=2,
                value="Scenario Analysis  ·  Tier 5 ETF  ·  100% Analyst Weight  ·  Gold $4,600/oz Basis")
    c.font = Font(name="Times New Roman", color=TEXT_SEC, size=10, italic=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 2

    # ── Gold Fundamentals ──────────────────────────────────────────────────
    section_header(ws, r, 2, "  Gold Market Fundamentals", 6)
    r += 1

    def fund_row(label, val, note, row):
        write_cell(ws, row, 2, label, font=body(TEXT_PRI, bold=True), fill_=fill(BG_CARD),
                   align=lft(), border=thin())
        write_cell(ws, row, 3, val, font=body(GOLD_2, bold=True), fill_=fill(BG_CARD),
                   align=ctr(), border=thin())
        ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=7)
        write_cell(ws, row, 4, note, font=body(TEXT_SEC), fill_=fill(BG_CARD),
                   align=lft(), border=thin())

    fund_row("Gold Spot Price",         "$4,600/oz",  "ATH 2026; driven by de-dollarization & central bank accumulation", r); r += 1
    fund_row("All-In Sustaining Cost",  "~$1,400/oz", "GDX weighted-average AISC across Newmont, Barrick, Agnico", r); r += 1
    fund_row("Net Miner Margin/oz",     "~$3,200/oz", "Extraordinary: $1 gold move ≈ $0.70 NAV impact per GDX share", r); r += 1
    fund_row("GDX NAV Estimate",        "~$75/share", "Proxy at 1.0× P/NAV multiple; GDX trading at ~1.18× NAV vs ~$89", r); r += 1
    fund_row("GDX Current Price",       "~$89",       "As of May 2026 — lagging gold ATH; miner execution risk discount", r); r += 1
    fund_row("52-Week Range",           "$29 – $89",  "GDX was <$30 when gold ~$2,000; now at decade-plus highs", r); r += 1
    r += 1

    # ── Analyst Scenario Targets ───────────────────────────────────────────
    section_header(ws, r, 2, "  Analyst Scenario Targets (Gold-Price Anchored)", 6)
    r += 1

    hdrs = ["Scenario", "Gold Assumption", "GDX Target", "vs Current", "Rationale", "Weight"]
    for i, h in enumerate(hdrs):
        write_cell(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER),
                   align=ctr(), border=thin())
    r += 1

    scenarios = [
        ("BULL — Breakout",   "$5,200/oz", "$150", "+69%",
         "Gold surges; miners fully re-rate to historical P/NAV premiums of 1.8–2.0×",
         "20%", GOLD_2, EB_CLR),
        ("BASE — Elevated",   "$4,600/oz", "$108", "+21%",
         "Gold holds ATH; GDX narrows discount to NAV as earnings beat consensus",
         "50%", GREEN_POS, GE_CLR),
        ("BEAR — Correction", "$3,500/oz", "$68",  "-24%",
         "Gold corrects ~25%; margin compresses to ~$2,100/oz; miners de-rate",
         "30%", RED_NEG, TRIM_CLR),
    ]

    for sc_name, gold_px, gdx_tgt, vs_curr, rationale, weight, txt_clr, bg_clr in scenarios:
        write_cell(ws, r, 2, sc_name,   font=body(txt_clr, bold=True), fill_=fill(bg_clr), align=lft(),  border=thin())
        write_cell(ws, r, 3, gold_px,   font=body(GOLD_2, bold=True),  fill_=fill(bg_clr), align=ctr(), border=thin())
        write_cell(ws, r, 4, gdx_tgt,   font=body(txt_clr, bold=True), fill_=fill(bg_clr), align=ctr(), border=thin())
        write_cell(ws, r, 5, vs_curr,   font=body(txt_clr),             fill_=fill(bg_clr), align=ctr(), border=thin())
        write_cell(ws, r, 6, rationale, font=body(TEXT_PRI),            fill_=fill(bg_clr), align=lft(),  border=thin())
        write_cell(ws, r, 7, weight,    font=body(txt_clr, bold=True),  fill_=fill(bg_clr), align=ctr(), border=thin())
        r += 1

    write_cell(ws, r, 2, "WEIGHTED TARGET", font=hdr(GOLD_2, 11), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    write_cell(ws, r, 3, "",  fill_=fill(BG_HEADER), border=thin())
    write_cell(ws, r, 4, "$99",  font=hdr(GOLD_2, 11), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    write_cell(ws, r, 5, "+11%", font=hdr(GREEN_POS, 11), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    write_cell(ws, r, 6, "20%×$150 + 50%×$108 + 30%×$68 = $99.40",
               font=body(TEXT_SEC), fill_=fill(BG_HEADER), align=lft(), border=thin())
    r += 2

    # ── Conviction Zone Map ────────────────────────────────────────────────
    section_header(ws, r, 2, "  Conviction Zone Map  (Operative — $4,600 Gold Basis)", 6)
    r += 1

    zone_hdrs = ["Zone", "Price Level", "Gold Implied", "Action", "Context"]
    col_spans = [1, 1, 1, 1, 2]
    col_start = 2
    for i, h in enumerate(zone_hdrs):
        if col_spans[i] > 1:
            ws.merge_cells(start_row=r, start_column=col_start,
                           end_row=r, end_column=col_start+col_spans[i]-1)
        write_cell(ws, r, col_start, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER),
                   align=ctr(), border=thin())
        col_start += col_spans[i]
    r += 1

    zones = [
        ("TRIM",         "≥ $132", "Gold > $5,500", TRIM_CLR, RED_NEG,
         "Miners fully re-rated at 2.0× NAV; take 30–50% profits"),
        ("HOLD",         "$95–$131", "Gold $4,200–$5,500", HOLD_CLR, TEXT_SEC,
         "Fair value at current gold; hold position, no adds"),
        ("GOOD ENTRY",   "$60–$94", "Gold $3,500–$4,200", GE_CLR, BLUE_ACC,
         "Below base-case NAV; standard entry 1–2% portfolio max ← CURRENT"),
        ("ELITE BUY",    "$45–$59", "Gold $2,800–$3,500", EB_CLR, GREEN_POS,
         "Below bear-case analyst target; maximum position"),
        ("GENERATIONAL", "< $45",  "Gold < $2,800",     GEN_CLR, GOLD_2,
         "Multi-decade opportunity if structural gold bid intact"),
    ]

    for zname, zprice, zgold, zbg, ztxt, znote in zones:
        write_cell(ws, r, 2, zname,  font=body(ztxt, bold=True), fill_=fill(zbg), align=ctr(), border=thin())
        write_cell(ws, r, 3, zprice, font=body(GOLD_2, bold=True), fill_=fill(zbg), align=ctr(), border=thin())
        write_cell(ws, r, 4, zgold,  font=body(TEXT_SEC), fill_=fill(zbg), align=ctr(), border=thin())
        write_cell(ws, r, 5, zname,  font=body(ztxt), fill_=fill(zbg), align=ctr(), border=thin())
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        write_cell(ws, r, 6, znote, font=body(TEXT_PRI), fill_=fill(zbg), align=lft(), border=thin())
        r += 1

    r += 1
    # ── Gold Sensitivity Table ─────────────────────────────────────────────
    section_header(ws, r, 2, "  GDX Price Sensitivity — Gold Spot vs. P/NAV Multiple", 6)
    r += 1

    gold_prices   = [3000, 3500, 4000, 4600, 5000, 5500]
    p_nav_multiples = [0.70, 0.85, 1.00, 1.15, 1.30]
    base_nav = 75  # NAV proxy at $4,600 gold

    write_cell(ws, r, 2, "Gold ↓  /  P/NAV →",
               font=hdr(GOLD_1, 9), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    for j, pnav in enumerate(p_nav_multiples):
        write_cell(ws, r, 3+j, f"{pnav:.2f}×",
                   font=hdr(GOLD_1, 9), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    for gp in gold_prices:
        nav = base_nav * max(0.0, (gp - 1400) / 3200)
        is_curr = (gp == 4600)
        row_bg = BG_HEADER if is_curr else BG_CARD
        lbl_clr = GOLD_2 if is_curr else TEXT_SEC
        write_cell(ws, r, 2, f"${gp:,}/oz",
                   font=body(lbl_clr, bold=is_curr), fill_=fill(row_bg),
                   align=ctr(), border=thin())
        for j, pnav in enumerate(p_nav_multiples):
            price = nav * pnav
            if price <= 0:
                txt, c_color = "N/A", TEXT_SEC
            elif price >= 132:
                txt, c_color = f"${price:.0f}", RED_NEG
            elif price >= 95:
                txt, c_color = f"${price:.0f}", TEXT_SEC
            elif price >= 60:
                txt, c_color = f"${price:.0f}", BLUE_ACC
            elif price >= 45:
                txt, c_color = f"${price:.0f}", GREEN_POS
            else:
                txt, c_color = f"${price:.0f}", GOLD_2
            write_cell(ws, r, 3+j, txt,
                       font=body(c_color, bold=is_curr), fill_=fill(row_bg),
                       align=ctr(), border=thin())
        r += 1

    r += 1
    ws.merge_cells(f"B{r}:G{r}")
    c = ws.cell(row=r, column=2,
                value="Basis: Gold $4,600/oz ATH | AISC ~$1,400/oz | NAV proxy $75 @ 1.0× P/NAV | Current GDX ~$89 = GOOD ENTRY")
    c.font = Font(name="Times New Roman", color=TEXT_SEC, size=9, italic=True)
    c.fill = fill(BG_DARK)
    c.alignment = lft()

    for row_idx in range(1, r+3):
        ws.cell(row=row_idx, column=1).fill = fill(BG_DARK)
        ws.cell(row=row_idx, column=8).fill = fill(BG_DARK)

    ws.freeze_panes = "B5"
    return ws


def build_cost_structure_sheet(wb):
    ws = wb.create_sheet("Cost Structure")
    ws.sheet_view.showGridLines = False

    for i, w in enumerate([2, 28, 14, 14, 16, 14, 2], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for r in range(1, 55):
        ws.row_dimensions[r].height = 18
    ws.row_dimensions[1].height = 8

    r = 2
    ws.merge_cells(f"B{r}:F{r}")
    c = ws.cell(row=r, column=2, value="GDX — Top Holdings Cost Structure  ($4,600/oz Basis)")
    c.font = Font(name="Times New Roman", color=GOLD_2, size=14, bold=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 2

    section_header(ws, r, 2, "  Senior Miner AISC Breakdown (2025–2026 Estimates)", 5)
    r += 1

    hdrs = ["Company", "Weight", "AISC/oz", "Margin @ $4,600", "Margin %"]
    for i, h in enumerate(hdrs):
        write_cell(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER),
                   align=ctr(), border=thin())
    r += 1

    miners = [
        ("Newmont (NEM)",       "~18%", "$1,450", "$3,150", "68.5%"),
        ("Barrick (GOLD)",      "~12%", "$1,380", "$3,220", "70.0%"),
        ("Agnico Eagle (AEM)",  "~9%",  "$1,320", "$3,280", "71.3%"),
        ("Wheaton Precious (WPM)","~6%","$450",   "$4,150", "90.2%"),
        ("Franco-Nevada (FNV)", "~5%",  "$350",   "$4,250", "92.4%"),
        ("Other Holdings",      "~50%", "~$1,450","~$3,150","~68.5%"),
        ("GDX Weighted Avg",    "100%", "~$1,400","~$3,200","~69.6%"),
    ]

    for i, (name, wt, aisc, margin, pct) in enumerate(miners):
        is_total = (i == len(miners) - 1)
        bg = BG_HEADER if is_total else BG_CARD
        fn = body(GOLD_2, bold=True) if is_total else body(TEXT_PRI)
        write_cell(ws, r, 2, name,   font=fn,                             fill_=fill(bg), align=lft(), border=thin())
        write_cell(ws, r, 3, wt,     font=fn,                             fill_=fill(bg), align=ctr(), border=thin())
        write_cell(ws, r, 4, aisc,   font=fn,                             fill_=fill(bg), align=ctr(), border=thin())
        write_cell(ws, r, 5, margin, font=body(GREEN_POS, bold=is_total), fill_=fill(bg), align=ctr(), border=thin())
        write_cell(ws, r, 6, pct,    font=body(GREEN_POS, bold=is_total), fill_=fill(bg), align=ctr(), border=thin())
        r += 1

    r += 2
    section_header(ws, r, 2, "  Margin Sensitivity to Gold Price", 5)
    r += 1

    hdrs2 = ["Gold Price", "Avg AISC", "Net Margin/oz", "vs $4,600 Basis", "GDX Context"]
    for i, h in enumerate(hdrs2):
        write_cell(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER),
                   align=ctr(), border=thin())
    r += 1

    marg_rows = [
        ("$2,000", "$1,400", "$600",   "-81%", "Sub-optimal — many mines marginal or breakeven"),
        ("$3,000", "$1,400", "$1,600", "-50%", "Solid profitability; limited GDX re-rating"),
        ("$3,500", "$1,400", "$2,100", "-34%", "Bear analyst target range; GDX ~$68"),
        ("$4,000", "$1,400", "$2,600", "-19%", "Strong margins; partial GDX re-rating"),
        ("$4,600", "$1,400", "$3,200", " —",   "CURRENT ATH: extraordinary; GDX lagging gold"),
        ("$5,000", "$1,400", "$3,600", "+13%", "Bull case — full P/NAV re-rating; GDX ~$130+"),
        ("$5,500", "$1,400", "$4,100", "+28%", "Extreme bull; M&A wave likely; GDX ~$150+"),
    ]

    for gp, aisc, margin, vs_curr, note in marg_rows:
        is_curr = (gp == "$4,600")
        bg = BG_HEADER if is_curr else BG_CARD
        clr = GOLD_2 if is_curr else TEXT_PRI
        write_cell(ws, r, 2, gp,      font=body(clr, bold=is_curr), fill_=fill(bg), align=ctr(), border=thin())
        write_cell(ws, r, 3, aisc,    font=body(TEXT_SEC),           fill_=fill(bg), align=ctr(), border=thin())
        write_cell(ws, r, 4, margin,  font=body(GREEN_POS, bold=is_curr), fill_=fill(bg), align=ctr(), border=thin())
        write_cell(ws, r, 5, vs_curr, font=body(clr),                fill_=fill(bg), align=ctr(), border=thin())
        write_cell(ws, r, 6, note,    font=body(TEXT_SEC),           fill_=fill(bg), align=lft(), border=thin())
        r += 1

    for row_idx in range(1, r+3):
        ws.cell(row=row_idx, column=1).fill = fill(BG_DARK)
        ws.cell(row=row_idx, column=7).fill = fill(BG_DARK)

    return ws


def main():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    build_scenario_sheet(wb)
    build_cost_structure_sheet(wb)

    wb.save(FILENAME)
    print(f"Saved: {FILENAME}")


if __name__ == "__main__":
    main()
