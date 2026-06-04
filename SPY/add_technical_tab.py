#!/usr/bin/env python3
"""
SPY add_technical_tab.py
Adds a "Key Levels" tab to the SPY DCF workbook.
Focus: weekly chart — support, resistance, MAs, zones, scenarios.
Current price: ~$588 (May 29, 2026)
52W range: ~$480–$613
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "SPY_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

try:
    import yfinance as yf
    spy_price = yf.Ticker("SPY").fast_info.last_price
    if not spy_price or spy_price <= 0:
        spy_price = 588.0
except Exception:
    spy_price = 588.0

TICKER         = "SPY"
CURRENT_PRICE  = round(spy_price, 2)
DATE           = "May 29, 2026"
WEEK_52_HIGH   = 613.0
WEEK_52_LOW    = 480.0
TREND          = "Recovery from April 2026 tariff selloff; consolidating $560-$600 range"
TREND_DETAIL   = (f"SPY recovered from the April 2026 tariff-driven selloff to ~$480 and is now trading "
                  f"at ~${CURRENT_PRICE}. The recovery has been sharp (+22% from lows) driven by "
                  f"partial tariff resolution, strong Q1 2026 earnings, and Fed pivot expectations. "
                  f"Weekly chart: consolidating in $560-$600 range. HOLD zone (risk-adjusted): $571-$637. "
                  f"Resistance at $600 (psychological), $613 (52W high), and $637 (TRIM line). "
                  f"Support at $571 (HOLD line), $545-550 (200-day MA area), and $468 (GOOD ENTRY line).")

# Weekly MAs (approximate)
MA_20W  = 570.0    # 20-week MA
MA_50W  = 545.0    # 50-week MA
MA_200W = 525.0    # 200-week MA

# Support levels
SUPPORTS = [
    (CURRENT_PRICE, "Current Price",                           "Consolidating in HOLD zone. FOMC and earnings as next catalysts."),
    (571.0, "HOLD line (model)",                               "Risk-adjusted HOLD line. Key support = strategist base S&P 6,100 scenario."),
    (570.0, "20-Week MA (est.)",                               "20W MA near HOLD line. Strong confluence support. Break below = test 545-550."),
    (550.0, "200-Day MA / 50W MA area (est.)",                 "200D MA / 50W MA convergence. Major institutional support level."),
    (545.0, "Prior trading range support",                     "Prior consolidation base in Q4 2025. Dense order flow zone."),
    (520.0, "Prior structural support",                        "Prior breakout level from late 2025 base. Strong technical support."),
    (500.0, "Psychological support / April 2026 bounce",       "Psychological round number. April 2026 bounce area (~$490-510)."),
    (468.0, "GOOD ENTRY line (model)",                         "Risk-adjusted GOOD ENTRY. S&P 5,000 scenario floor. Maximum conviction add zone."),
    (480.0, "52-Week Low",                                     "52W low (April 2026 tariff selloff bottom). Structural floor."),
    (351.0, "ELITE BUY line (model)",                          "S&P bear scenario -25% from current. Deep recession territory."),
]

# Resistance levels
RESISTANCES = [
    (590.0,  "Near-term ceiling",                              "Multiple recent closes near $590. Near-term ceiling. Break = path to $600."),
    (600.0,  "Psychological resistance",                       "Psychological $600 barrier. Round number + prior swing high area."),
    (613.0,  "52-Week High",                                   "52W high. Full bull thesis requires new ATH through $613."),
    (637.0,  "TRIM line (model)",                              "Risk-adjusted TRIM line. S&P 6,800 scenario. Trim 25% above here."),
    (648.0,  "Wall Street Bull Target",                        "Strategist bull S&P 6,800 → SPY $648. Full bull scenario ceiling."),
]

# Open price gaps (weekly chart)
GAPS = [
    {
        "name":      "April 2026 Tariff Selloff Gap Down",
        "date":      "Apr 2026",
        "direction": "DOWN",
        "from_":     550.0,
        "to_":       490.0,
        "size_pct":  10.9,
        "status":    "PARTIALLY FILLED (recovered to $588)",
        "note":      "SPY gapped down sharply on tariff escalation announcements in April 2026. "
                     "Recovery has partially filled the gap. Full fill of the gap body would require "
                     "SPY to close back above ~$550. Currently at ~$588 = full gap filled and through. "
                     "The April lows represent the key macro support floor for 2026.",
    },
    {
        "name":      "Q4 2025 Base Breakout Gap",
        "date":      "Q4 2025",
        "direction": "UP",
        "from_":     560.0,
        "to_":       575.0,
        "size_pct":  2.7,
        "status":    "FILLED",
        "note":      "Breakout from Q4 2025 base formation created upside gap zone $560-575. "
                     "This area is now support and was retested during the April 2026 selloff. "
                     "SPY held above this level on weekly close — bullish confirmation.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — Fed Cuts + Earnings Beat",
        "prob":  25,
        "color": "DCFCE7",
        "desc":  (f"SPY breaks above $600 (52W high), reclaims $613, targets TRIM zone $637-$648. "
                  f"Catalyst: Fed cuts at July/Sep FOMC + S&P 500 Q2 EPS >$65 (Q2 = beat). "
                  f"Timeline: Q3 2026. Target: $637-$648."),
        "target_val": 637,
        "inv_level":  571,
    },
    {
        "name":  "Base Case — Soft Landing Consolidation",
        "prob":  55,
        "color": "DBEAFE",
        "desc":  (f"SPY consolidates $560-$610 through summer. Fed cuts 2x in Sep + Dec. "
                  f"Earnings broadly in-line. Tariff partial resolution. "
                  f"Year-end: $581-$600 (HOLD zone). No new ATHs until Q4 2026."),
        "target_val": 590,
        "inv_level":  550,
    },
    {
        "name":  "Bear Case — Recession Fears / Earnings Miss",
        "prob":  20,
        "color": "FEF9C3",
        "desc":  (f"Q2 earnings miss consensus; recession probability rises >30%. "
                  f"SPY pulls back to GOOD ENTRY zone $468-$571. "
                  f"Support at 200-day MA ~$545, then $520, then GE line $468. "
                  f"Add aggressively at $468-$520 if thesis (soft landing) still intact."),
        "target_val": 520,
        "inv_level":  613,
    },
]

# -- Style helpers ------------------------------------------------------------
TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd(color="D1D5DB"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=7):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 20

def hdr(ws, r, values, bg="374151", fg="FFFFFF"):
    for col, v in enumerate(values, 1):
        c = ws.cell(row=r, column=col, value=v)
        c.font = Font(name=TNR, bold=True, size=10, color=fg)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 18

def row_data(ws, r, values, bg="FFFFFF", bold=False, aligns=None):
    valid = ("left","center","right","general","justify")
    for col, val in enumerate(values, 1):
        a_raw = aligns[col-1] if aligns and col-1 < len(aligns) else "center"
        a = a_raw if a_raw in valid else "center"
        c = ws.cell(row=r, column=col, value=val)
        c.font = Font(name=TNR, bold=bold, size=10)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal=a, vertical="center", wrap_text=True)
        c.border = _bd()
    ws.row_dimensions[r].height = 16

def blank(ws, r, cols=7):
    ws.row_dimensions[r].height = 8
    for col in range(1, cols+1):
        ws.cell(row=r, column=col).fill = _fill("F9FAFB")

def price_color(price, current, is_support=True):
    diff = abs(price - current) / current
    if diff < 0.05: return "FEF3C7"
    if is_support:  return "F0FDF4"
    return              "FFF1F2"

# -- Sheet builder ------------------------------------------------------------
def build_sheet(ws):
    col_widths = [32, 12, 12, 14, 12, 46, 10]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # Title
    t = ws.cell(row=r, column=1,
                value=f"{TICKER}  —  KEY TECHNICAL LEVELS  (Weekly Chart)  |  Tier 5 No-DCF  |  Broad Market ETF")
    t.font = Font(name=TNR, bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
                value=(f"{DATE}  |  Current Price: ${CURRENT_PRICE}  |  "
                       f"52W Range: ${WEEK_52_LOW:.0f}–${WEEK_52_HIGH:.0f}  |  "
                       f"HOLD zone: $571–$637  |  "
                       f"Trend: {TREND}"))
    s.font = Font(name=TNR, size=10, color="FFFFFF")
    s.fill = _fill("1F2937")
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 16; r += 1

    td = ws.cell(row=r, column=1, value=TREND_DETAIL)
    td.font = Font(name=TNR, italic=True, size=9, color="374151")
    td.fill = _fill("F8FAFC")
    td.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    td.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 48; r += 1

    blank(ws, r); r += 1

    # Section 1: Support Levels
    sec(ws, r, "SECTION 1 — KEY SUPPORT LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "MA Ref"],
        bg="166534", fg="FFFFFF"); r += 1

    for sup_price, sup_name, sup_note in SUPPORTS:
        dist = (sup_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"

        if sup_price >= CURRENT_PRICE * 0.97:
            strength = "SSSSS"
        elif sup_price >= CURRENT_PRICE * 0.90:
            strength = "SSSS-"
        elif sup_price >= CURRENT_PRICE * 0.80:
            strength = "SSS--"
        else:
            strength = "SS---"

        ma_ref = ""
        if abs(sup_price - MA_20W) < 10:   ma_ref = f"20W MA (~${MA_20W:.0f})"
        elif abs(sup_price - MA_50W) < 10:  ma_ref = f"50W MA (~${MA_50W:.0f})"
        elif abs(sup_price - MA_200W) < 10: ma_ref = f"200W MA (~${MA_200W:.0f})"

        bg = price_color(sup_price, CURRENT_PRICE, is_support=True)
        is_current = abs(sup_price - CURRENT_PRICE) < 3
        row_data(ws, r, [sup_name, f"${sup_price:.0f}", dist_str, strength, "Support", sup_note, ma_ref],
                 bg="FEF3C7" if is_current else bg, bold=is_current,
                 aligns=["left","center","center","center","center","left","center"])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    # Section 2: Resistance Levels
    sec(ws, r, "SECTION 2 — KEY RESISTANCE LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "Reference"],
        bg="7F1D1D", fg="FFFFFF"); r += 1

    for res_price, res_name, res_note in RESISTANCES:
        dist = (res_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"+{dist:.1%}" if dist >= 0 else f"{dist:.1%}"

        if res_price <= CURRENT_PRICE * 1.08:
            strength = "SSSSS"
        elif res_price <= CURRENT_PRICE * 1.15:
            strength = "SSSS-"
        elif res_price <= CURRENT_PRICE * 1.30:
            strength = "SSS--"
        else:
            strength = "SS---"

        bg = price_color(res_price, CURRENT_PRICE, is_support=False)
        row_data(ws, r, [res_name, f"${res_price:.0f}", dist_str, strength, "Resistance", res_note, ""],
                 bg=bg, bold=False,
                 aligns=["left","center","center","center","center","left","center"])
        ws.row_dimensions[r].height = 18; r += 1

    blank(ws, r); r += 1

    # Section 3: Gaps
    sec(ws, r, "SECTION 3 — PRICE GAPS  (Weekly Chart — macro-event gaps)"); r += 1
    hdr(ws, r, ["Gap Name", "Date", "Direction", "From ($)", "To ($)", "Notes", "Status"],
        bg="1E3A5F", fg="FFFFFF"); r += 1

    for gap in GAPS:
        is_open = "OPEN" in gap["status"] or "PARTIALLY" in gap["status"]
        bg = "FEF3C7" if is_open else "F0F9FF"
        dir_color = "7F1D1D" if gap["direction"] == "DOWN" else "166534"
        row_vals = [gap["name"], gap["date"], gap["direction"],
                    f"${gap['from_']:.0f}", f"${gap['to_']:.0f}", gap["note"], gap["status"]]
        for col, val in enumerate(row_vals, 1):
            is_dir = col == 3
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=is_dir or is_open, size=10,
                          color=dir_color if is_dir else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(
                horizontal="center" if col in (2,3,4,5,7) else "left",
                vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 36; r += 1

    gap_note = ws.cell(row=r, column=1,
        value=(f"KEY: April 2026 tariff gap ($490-$550) is the primary macro event gap. "
               f"SPY has recovered through the gap — bullish signal. "
               f"Watch for weekly close above $600 to confirm new ATH attempt. "
               f"HOLD zone ($571-$637) is the operative range for existing positions. "
               f"Add on pullbacks toward $545-$571 for better margin of safety."))
    gap_note.font = Font(name=TNR, italic=True, size=9, color="1F4E79")
    gap_note.fill = _fill("EFF6FF")
    gap_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    gap_note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 32; r += 1

    blank(ws, r); r += 1

    # Section 4: Moving Averages
    sec(ws, r, "SECTION 4 — WEEKLY MOVING AVERAGES  (Estimated)"); r += 1
    hdr(ws, r, ["MA Period", "Price ($)", "vs Current", "Slope", "Role", "Notes", "Signal"],
        bg="374151", fg="FFFFFF"); r += 1

    ma_data = [
        ("20-Week MA",  MA_20W,  "Rising", "Support",
         f"~${MA_20W:.0f} — below current; rising after April 2026 recovery. "
         f"Holding above 20W MA confirms uptrend recovery.", "Bullish"),
        ("50-Week MA",  MA_50W,  "Flattening", "Support",
         f"~${MA_50W:.0f} — well below current. "
         f"50W MA at ~$545 is the medium-term support floor. SPY above all major MAs = bullish.", "Bullish"),
        ("200-Week MA", MA_200W, "Rising", "Support",
         f"~${MA_200W:.0f} — long-term structural support. "
         f"SPY trading 12% above 200W MA = healthy bull market. "
         f"200W MA support = never sell SPY above this level.", "Bullish"),
    ]
    ma_signals = {"Bullish": "1A7A1A", "Bearish": "7A1A1A", "Neutral": "7A6A00"}

    for ma_name, ma_price, slope, role, note, signal in ma_data:
        dist = (ma_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        bg = "F0FDF4"  # All MAs below current = bullish (all green)
        for col, (val, align) in enumerate([
            (ma_name,              "left"),
            (f"~${ma_price:.0f}",  "center"),
            (dist_str,             "center"),
            (slope,                "center"),
            (role,                 "center"),
            (note,                 "left"),
            (signal,               "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 7), size=10,
                          color=ma_signals.get(signal, "000000") if col == 7 else "000000")
            c.fill = _fill(bg)
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 24; r += 1

    blank(ws, r); r += 1

    # Section 5: Scenarios
    sec(ws, r, "SECTION 5 — WEEKLY CHART SCENARIOS  (Technical + Macro combined)"); r += 1
    hdr(ws, r, ["Scenario", "Probability", "Target", "Invalidation", "Catalyst", "Description", ""],
        bg="374151", fg="FFFFFF"); r += 1

    for scen in SCENARIOS:
        for col, (val, align) in enumerate([
            (scen["name"],              "left"),
            (f"{scen['prob']}%",        "center"),
            (f"${scen['target_val']}",  "center"),
            (f"${scen['inv_level']}",   "center"),
            ("FOMC + Q2 earnings + tariff news", "left"),
            (scen["desc"],              "left"),
            ("",                        "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 1), size=10)
            c.fill = _fill(scen["color"])
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 44; r += 1

    blank(ws, r); r += 1

    # Section 6: Quick Reference Map
    sec(ws, r, "SECTION 6 — QUICK REFERENCE PRICE MAP  (weekly view, descending)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Proximity", "Type", "Action Zone", "", ""],
        bg="4B5563", fg="FFFFFF"); r += 1

    all_levels = (
        [(res_price, res_name, "RESISTANCE", "FFF1F2") for res_price, res_name, _ in RESISTANCES] +
        [(CURRENT_PRICE, "★ CURRENT PRICE", "CURRENT", "FEF3C7")] +
        [(sup_price, sup_name, "SUPPORT", "F0FDF4")
         for sup_price, sup_name, _ in SUPPORTS if sup_price < CURRENT_PRICE]
    )
    all_levels.sort(key=lambda x: x[0], reverse=True)

    for level_price, level_name, level_type, level_bg in all_levels:
        dist = (level_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        is_cur = level_type == "CURRENT"
        action = ""
        if level_type == "RESISTANCE":
            if level_price <= CURRENT_PRICE * 1.05:
                action = "Near-term resistance — watch for rejection vs breakout"
            elif level_price <= CURRENT_PRICE * 1.12:
                action = "Medium-term target — HOLD zone ceiling"
            else:
                action = "Bull target — TRIM zone; start reducing above $637"
        elif level_type == "SUPPORT":
            if level_price >= CURRENT_PRICE * 0.97:
                action = "Immediate support — hold line; watch for bounce"
            elif level_price >= CURRENT_PRICE * 0.88:
                action = "HOLD/GE zone — add on touch; strong buy at $468-$571"
            elif level_price >= CURRENT_PRICE * 0.75:
                action = "ELITE BUY zone — size up aggressively"
            else:
                action = "GENERATIONAL zone — max position; lifetime opportunity"
        else:
            action = "<- Current price  |  HOLD zone ($571–$637)"

        row_data(ws, r, [level_name, f"${level_price:.0f}", dist_str,
                         level_type, action, "", ""],
                 bg="FEF3C7" if is_cur else level_bg, bold=is_cur,
                 aligns=["left","center","center","center","left","",""])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    foot = ws.cell(row=r, column=1,
        value=(f"Technical levels as of {DATE}. All MAs estimated — verify with live chart. "
               f"SPY is the S&P 500 benchmark — all levels reflect macro scenario zones, not individual stock analysis. "
               f"Update after significant macro events (FOMC, CPI, NFP, earnings season). "
               f"TRIM ${637}  |  HOLD ${571}  |  GE ${468}  |  EB ${351}  |  GEN ${257}  |  STOP ${210}."))
    foot.font = Font(name=TNR, italic=True, size=8, color="6B7280")
    foot.fill = _fill("F9FAFB")
    foot.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 24


def main():
    if not os.path.exists(WORKBOOK):
        print(f"ERROR: {WORKBOOK} not found — run build_dcf.py first."); return

    wb = openpyxl.load_workbook(WORKBOOK)
    if SHEET_NAME in wb.sheetnames:
        del wb[SHEET_NAME]
    ws = wb.create_sheet(SHEET_NAME)
    build_sheet(ws)
    wb.save(WORKBOOK)
    print(f"Key Levels sheet -> {WORKBOOK}")
    print(f"\nKey levels summary (SPY):")
    print(f"  Current: ${CURRENT_PRICE}  (in HOLD zone $571-$637)")
    print(f"  Immediate resistance: $590 (near-term ceiling), $600 (psychological)")
    print(f"  52W high: ${WEEK_52_HIGH}  |  TRIM line: $637")
    print(f"  Immediate support: $571 (HOLD line / 20W MA)")
    print(f"  200-day MA: ~$545-550  |  GOOD ENTRY: $468")
    print(f"  52W low: ${WEEK_52_LOW}")
    print(f"  HARD STOP: $210 (2008-style crash)")


if __name__ == "__main__":
    main()
