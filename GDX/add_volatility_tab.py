#!/usr/bin/env python3
"""
GDX — add_volatility_tab.py
Adds / replaces "High Volatility Events" sheet.
Calibrated to $4,600/oz gold ATH — May 2026.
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


def add_volatility_sheet(wb):
    SHEET = "High Volatility Events"
    if SHEET in wb.sheetnames:
        del wb[SHEET]

    ws = wb.create_sheet(SHEET)
    ws.sheet_view.showGridLines = False

    widths = [2, 20, 12, 10, 12, 24, 2]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in range(1, 75):
        ws.row_dimensions[row].height = 18
    ws.row_dimensions[1].height = 8

    r = 2
    ws.merge_cells(f"B{r}:F{r}")
    c = ws.cell(row=r, column=2, value="GDX — High Volatility Events Calendar")
    c.font = Font(name="Times New Roman", color=GOLD_2, size=14, bold=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 1
    ws.merge_cells(f"B{r}:F{r}")
    c = ws.cell(row=r, column=2, value="Gold $4,600/oz ATH Context  ·  2026 Upcoming Events")
    c.font = Font(name="Times New Roman", color=TEXT_SEC, size=10, italic=True)
    c.fill = fill(BG_DARK)
    c.alignment = ctr()
    r += 2

    # ── Upcoming Events ────────────────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Scheduled High-Impact Events (H2 2026)")
    r += 1

    event_hdrs = ["Event", "Date", "Impact", "Direction Bias", "What to Watch"]
    for i, h in enumerate(event_hdrs):
        wc(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    VERY_HIGH = RED_NEG
    HIGH      = "E3A04E"
    MODERATE  = GOLD_1
    LOW       = TEXT_SEC

    events = [
        ("FOMC Meeting",          "Jun 17–18, 2026",  "Very High",  VERY_HIGH, "Bullish gold",
         "Rate cut = gold bullish; hold = neutral; hawkish = gold bearish (watch GDX inverse DXY)"),
        ("Newmont Q2 Earnings",   "Jul 23, 2026",     "High",       HIGH,      "GDX swing",
         "NEM is ~18% of GDX; miss on costs/output can drag entire ETF 3–5%"),
        ("US CPI Report",         "Jul 15, 2026",     "High",       HIGH,      "Inflation read",
         "Hot CPI = real rates fall = gold bullish; cool CPI = rate hike risk = gold bearish"),
        ("FOMC Meeting",          "Jul 29–30, 2026",  "Very High",  VERY_HIGH, "Bullish gold",
         "Back-to-back FOMC with Jun; if rate cut materializes, GDX could pop 5–8%"),
        ("Barrick Q2 Earnings",   "Aug 6, 2026",      "High",       HIGH,      "GDX swing",
         "ABX ~12% weight; AISC trend and production guidance key for sector sentiment"),
        ("Jackson Hole Symposium", "Aug 21–23, 2026", "Very High",  VERY_HIGH, "Fed policy",
         "Powell speech sets expectations; dovish = gold ATH follow-through; hawkish = correction risk"),
        ("US PCE Inflation",       "Aug 28, 2026",    "High",       HIGH,      "Inflation read",
         "Fed preferred inflation metric; sets tone into Sep FOMC and gold positioning"),
        ("FOMC Meeting",           "Sep 16–17, 2026", "Very High",  VERY_HIGH, "Bullish gold",
         "Potential 3rd consecutive hold or first cut; pivotal for gold trend continuation"),
        ("Agnico Eagle Q2 EPS",   "Oct 1, 2026",      "Moderate",   MODERATE,  "Miner health",
         "AEM ~9% weight; premium-quality miner; results set tone for Q3 reporting season"),
        ("US Presidential Policy", "Ongoing",         "High",       HIGH,      "Geopolitical",
         "Tariff/trade policy, DXY strength/weakness, fiscal deficit: all structural gold drivers"),
        ("Central Bank Gold Buys", "Quarterly",       "High",       HIGH,      "Bullish gold",
         "China, India, Turkey accumulation pace; de-dollarization thesis; tracks World Gold Council"),
        ("DXY Dollar Index",       "Ongoing",         "Moderate",   MODERATE,  "Inverse",
         "GDX strongly inverse DXY (-0.75 correlation); dollar weakness = GDX outperforms"),
        ("Gold ETF Flows (GLD)",   "Weekly",          "Moderate",   MODERATE,  "Momentum",
         "Institutional flow into GLD leads GDX by 1–2 days; watch for fund accumulation"),
    ]

    imp_colors = {
        "Very High": "3D1212",
        "High":      "2D1E0A",
        "Moderate":  "1E2010",
        "Low":       BG_CARD,
    }

    for event, date_, impact, imp_clr, bias, note in events:
        bg = imp_colors.get(impact, BG_CARD)
        wc(ws, r, 2, event,  font=body(TEXT_PRI, bold=True), fill_=fill(bg), align=lft(),  border=thin())
        wc(ws, r, 3, date_,  font=body(BLUE_ACC),            fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 4, impact, font=body(imp_clr,  bold=True), fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 5, bias,   font=body(imp_clr),             fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 6, note,   font=body(TEXT_SEC),            fill_=fill(bg), align=lft(),  border=thin())
        r += 1

    r += 1

    # ── Gold Price Risk Scenarios ──────────────────────────────────────────
    sec_hdr(ws, r, 2, "  Gold Price Risk Scenarios at $4,600 ATH")
    r += 1

    risk_hdrs = ["Catalyst", "Gold Impact", "GDX Impact", "Probability", "How to Trade"]
    for i, h in enumerate(risk_hdrs):
        wc(ws, r, i+2, h, font=hdr(GOLD_1, 10), fill_=fill(BG_HEADER), align=ctr(), border=thin())
    r += 1

    risk_rows = [
        ("Fed surprise rate hike",   "-5 to -10%", "-8 to -15%", "15%",
         "Reduce GDX to 0.3%; re-enter at $75–$80 support"),
        ("DXY breakout above 108",   "-4 to -8%",  "-7 to -12%", "20%",
         "Watch DXY daily; GDX inverse corr -0.75"),
        ("China demand slowdown",    "-3 to -7%",  "-5 to -12%", "25%",
         "Monitor WGC monthly flows; hold through unless gold breaks $4,000"),
        ("Miner cost blowout",       "Neutral",    "-5 to -10%", "30%",
         "Watch NEM/ABX AISC each quarter; sell if trend toward $1,600+"),
        ("Gold extends to $5,000+",  "+10 to +15%","+15 to +25%","25%",
         "Let winners run; trim only at GDX $132 (TRIM zone)"),
        ("Geopolitical risk-off",    "+5 to +10%", "+8 to +15%", "35%",
         "Gold safe haven = GDX follows; add on dips during event-driven spikes"),
    ]

    for cat, gold_imp, gdx_imp, prob, trade in risk_rows:
        is_bull = "extends" in cat or "Geopolitical" in cat
        bg = "0D2B1E" if is_bull else "1A1010" if "hike" in cat or "DXY" in cat else BG_CARD
        clr_g = GREEN_POS if is_bull else RED_NEG if "-" in gold_imp else TEXT_PRI
        clr_d = GREEN_POS if is_bull else RED_NEG if "-" in gdx_imp else TEXT_PRI
        wc(ws, r, 2, cat,      font=body(TEXT_PRI, bold=True), fill_=fill(bg), align=lft(),  border=thin())
        wc(ws, r, 3, gold_imp, font=body(clr_g),              fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 4, gdx_imp,  font=body(clr_d),              fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 5, prob,     font=body(GOLD_2),             fill_=fill(bg), align=ctr(), border=thin())
        wc(ws, r, 6, trade,    font=body(TEXT_SEC),           fill_=fill(bg), align=lft(),  border=thin())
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
    add_volatility_sheet(wb)
    wb.save(fname)
    print(f"Updated: {fname}")


if __name__ == "__main__":
    main()
