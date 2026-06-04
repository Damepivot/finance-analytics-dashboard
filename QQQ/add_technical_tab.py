#!/usr/bin/env python3
"""
QQQ add_technical_tab.py
Adds a "Key Levels" tab to the QQQ DCF workbook.
Focus: weekly chart — support, resistance, MAs, zones, scenarios.
Current price: ~$488 (May 29, 2026)
52W range: ~$390–$522
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

WORKBOOK   = Path(__file__).parent / "QQQ_DCF_Model.xlsx"
SHEET_NAME = "Key Levels"

try:
    import yfinance as yf
    qqq_price = yf.Ticker("QQQ").fast_info.last_price
    if not qqq_price or qqq_price <= 0:
        qqq_price = 488.0
except Exception:
    qqq_price = 488.0

TICKER         = "QQQ"
CURRENT_PRICE  = round(qqq_price, 2)
DATE           = "May 29, 2026"
WEEK_52_HIGH   = 522.0
WEEK_52_LOW    = 390.0
TREND          = "Recovery from April 2026 tariff selloff; consolidating $460-$505 range"
TREND_DETAIL   = (f"QQQ recovered sharply from the April 2026 tariff selloff low of ~$390 and is now trading "
                  f"at ~${CURRENT_PRICE}. The recovery (+25% from lows) was led by mega-cap tech: NVDA, MSFT, "
                  f"META, AMZN outperforming on AI revenue strength. Weekly chart: consolidating in $460-$505 range. "
                  f"QQQ is 2x more rate-sensitive than SPY — FOMC decisions drive disproportionate moves. "
                  f"HOLD zone (risk-adjusted): $462-$509. Near-term resistance at $500 (psychological), $509 (TRIM line), "
                  f"$522 (52W high). Support at $462 (HOLD line), $450-$455 (prior breakout zone), and $379 (GOOD ENTRY).")

# Weekly MAs (approximate)
MA_20W  = 462.0    # 20-week MA
MA_50W  = 440.0    # 50-week MA
MA_200W = 420.0    # 200-week MA

# Support levels
SUPPORTS = [
    (CURRENT_PRICE, "Current Price",                             "Consolidating near $488. FOMC and Mag-7 earnings are next major catalysts."),
    (462.0, "HOLD line (model)",                                 "Risk-adjusted HOLD line. Key support = strategist base NDX 19,000 scenario. Confluence with 20W MA."),
    (462.0, "20-Week MA (est.)",                                 "20W MA near HOLD line. Strong support confluence. Break below = test $440-$450 zone."),
    (455.0, "Prior breakout zone",                               "Prior base breakout from Q4 2025. Dense order flow. Retested and held in April selloff."),
    (440.0, "50-Week MA area (est.)",                            "50W MA ~$440. Medium-term institutional support. Partial recovery here likely in bear case."),
    (420.0, "200-Week MA / Q3 2025 base (est.)",                 "Long-term structural MA. Also corresponds to mid-2025 consolidation zone."),
    (410.0, "Structural prior resistance turned support",        "2024 prior peak area — major structural level. Holds during deep corrections."),
    (390.0, "52-Week Low",                                       "52W low (April 2026 tariff selloff bottom). Structural floor for 2026."),
    (379.0, "GOOD ENTRY line (model)",                           "Risk-adjusted GOOD ENTRY. NDX ~15,700 scenario. Maximum conviction add zone for Nasdaq-100."),
    (285.0, "ELITE BUY line (model)",                            "NDX bear scenario -30%+ from current. Deep recession / tech bubble unwind territory."),
]

# Resistance levels
RESISTANCES = [
    (500.0,  "Psychological resistance",                         "Psychological $500 barrier. Multiple touches. High short interest around this level. Break = path to 52W high."),
    (509.0,  "TRIM line (model)",                                "Risk-adjusted TRIM line. NDX 21,100 scenario. Trim 25% above here."),
    (522.0,  "52-Week High",                                     "52W high. Full bull thesis for QQQ requires new ATH through $522."),
    (530.0,  "Wall Street Bull Target",                          "Strategist bull NDX 22,000 → QQQ $530. Full bull scenario ceiling (BofA target)."),
]

# Open price gaps (weekly chart)
GAPS = [
    {
        "name":      "April 2026 Tariff Selloff Gap Down",
        "date":      "Apr 2026",
        "direction": "DOWN",
        "from_":     450.0,
        "to_":       395.0,
        "size_pct":  12.2,
        "status":    "FILLED (recovered to $488)",
        "note":      "QQQ gapped down sharply on tariff escalation announcements in April 2026. "
                     "The AI/tech-heavy Nasdaq-100 was hit harder than SPY (-12% gap vs -11% for SPY). "
                     "Full recovery through the gap body confirms tech leadership in the rebound. "
                     "Watch for sustained close above $500 to confirm new uptrend leg.",
    },
    {
        "name":      "Q4 2025 Breakout Gap (Tech Leadership)",
        "date":      "Q4 2025",
        "direction": "UP",
        "from_":     455.0,
        "to_":       468.0,
        "size_pct":  2.9,
        "status":    "FILLED",
        "note":      "Breakout from Q4 2025 base formation driven by AI revenue beats (NVDA, MSFT, META). "
                     "Gap zone $455-$468 was retested during April 2026 selloff and held. "
                     "This zone is now strong technical support. Bullish pattern confirmation.",
    },
]

# Weekly scenarios
SCENARIOS = [
    {
        "name":  "Bull Case — Fed Cuts + Mag-7 Beat + NVDA Raise",
        "prob":  25,
        "color": "DCFCE7",
        "desc":  (f"QQQ breaks above $500 psychological resistance, reclaims $509 TRIM line, tests $522 (52W high). "
                  f"Catalyst: Fed cuts at Jul/Sep FOMC + Mag-7 Q2 beats (Jul 29-30 cluster) + NVDA raise (Aug 26). "
                  f"AI monetization evidence from Azure, AWS, Meta AI = P/E multiple expansion. "
                  f"Timeline: Q3 2026. Target: $509-$530. QQQ outperforms SPY by 3-5% in this scenario."),
        "target_val": 522,
        "inv_level":  462,
    },
    {
        "name":  "Base Case — Soft Landing, AI Monetization Intact",
        "prob":  50,
        "color": "DBEAFE",
        "desc":  (f"QQQ consolidates $460-$510 through summer. Fed cuts 2x in Sep + Dec. "
                  f"Mag-7 earnings broadly in-line (no beat, no miss). AI revenue growth continues but decelerates slightly. "
                  f"Year-end: $480-$500 (HOLD zone). QQQ tracks SPY. No new ATHs until Q4 2026. "
                  f"Antitrust (GOOGL, META) remains an overhang but no structural ruling."),
        "target_val": 490,
        "inv_level":  440,
    },
    {
        "name":  "Bear Case — AI Capex Slowdown / Earnings Miss",
        "prob":  25,
        "color": "FEF9C3",
        "desc":  (f"AI CapEx narrative breaks: NVDA guide-down OR Mag-7 miss on AI revenue. "
                  f"QQQ pulls back to GOOD ENTRY zone $379-$462. 2x rate-sensitive = amplified downside vs SPY. "
                  f"Support at 50W MA ~$440, then $420 (200W MA), then GE line $379. "
                  f"Add aggressively at $379-$440 if AI secular thesis (not just one quarter) still intact."),
        "target_val": 420,
        "inv_level":  509,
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
                value=f"{TICKER}  —  KEY TECHNICAL LEVELS  (Weekly Chart)  |  Tier 5 No-DCF  |  Nasdaq-100 ETF")
    t.font = Font(name=TNR, bold=True, size=14, color="FFFFFF")
    t.fill = _fill("111827")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 28; r += 1

    s = ws.cell(row=r, column=1,
                value=(f"{DATE}  |  Current Price: ${CURRENT_PRICE}  |  "
                       f"52W Range: ${WEEK_52_LOW:.0f}–${WEEK_52_HIGH:.0f}  |  "
                       f"HOLD zone: $462–$509  |  "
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
    ws.row_dimensions[r].height = 52; r += 1

    blank(ws, r); r += 1

    # Section 1: Support Levels
    sec(ws, r, "SECTION 1 — KEY SUPPORT LEVELS  (Weekly Chart)"); r += 1
    hdr(ws, r, ["Level", "Price ($)", "Distance", "Strength", "Type", "Notes", "MA Ref"],
        bg="166534", fg="FFFFFF"); r += 1

    seen_prices = set()
    for sup_price, sup_name, sup_note in SUPPORTS:
        # Skip duplicate price rows (20W MA duplicate)
        key = round(sup_price, 0)
        if key in seen_prices:
            continue
        seen_prices.add(key)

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
        if abs(sup_price - MA_20W) < 8:    ma_ref = f"20W MA (~${MA_20W:.0f})"
        elif abs(sup_price - MA_50W) < 8:   ma_ref = f"50W MA (~${MA_50W:.0f})"
        elif abs(sup_price - MA_200W) < 8:  ma_ref = f"200W MA (~${MA_200W:.0f})"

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
        value=(f"KEY: April 2026 tariff gap ($395-$450) is the primary macro event gap. "
               f"QQQ has recovered fully through the gap — bullish signal. "
               f"Watch for weekly close above $500 (psychological) to confirm next leg up. "
               f"HOLD zone ($462-$509) is the operative range for existing positions. "
               f"QQQ is more volatile than SPY — gaps are wider and fill faster. "
               f"Add on pullbacks toward $440-$462 for better margin of safety."))
    gap_note.font = Font(name=TNR, italic=True, size=9, color="1F4E79")
    gap_note.fill = _fill("EFF6FF")
    gap_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    gap_note.border = _bd()
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 36; r += 1

    blank(ws, r); r += 1

    # Section 4: Moving Averages
    sec(ws, r, "SECTION 4 — WEEKLY MOVING AVERAGES  (Estimated)"); r += 1
    hdr(ws, r, ["MA Period", "Price ($)", "vs Current", "Slope", "Role", "Notes", "Signal"],
        bg="374151", fg="FFFFFF"); r += 1

    ma_data = [
        ("20-Week MA",  MA_20W,  "Rising", "Support",
         f"~${MA_20W:.0f} — confluence with HOLD line ($462). Key dual support. "
         f"Rising after April 2026 recovery. QQQ holding above 20W MA = uptrend recovery confirmed.", "Bullish"),
        ("50-Week MA",  MA_50W,  "Flattening", "Support",
         f"~${MA_50W:.0f} — medium-term support floor. "
         f"50W MA represents fair value support for Nasdaq-100 in a soft-landing scenario. "
         f"Below 50W MA = bearish signal; buy aggressively at $440.", "Bullish"),
        ("200-Week MA", MA_200W, "Rising", "Support",
         f"~${MA_200W:.0f} — long-term structural support. "
         f"QQQ trading 16% above 200W MA = healthy bull market. "
         f"200W MA = absolute floor for secular Nasdaq bull thesis. Never sell below this.", "Bullish"),
    ]
    ma_signals = {"Bullish": "1A7A1A", "Bearish": "7A1A1A", "Neutral": "7A6A00"}

    for ma_name, ma_price, slope, role, note, signal in ma_data:
        dist = (ma_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        bg = "F0FDF4"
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
            ("FOMC + Mag-7 earnings + NVDA + antitrust", "left"),
            (scen["desc"],              "left"),
            ("",                        "center"),
        ], 1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = Font(name=TNR, bold=(col == 1), size=10)
            c.fill = _fill(scen["color"])
            c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
            c.border = _bd()
        ws.row_dimensions[r].height = 52; r += 1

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

    seen_in_map = set()
    for level_price, level_name, level_type, level_bg in all_levels:
        key = round(level_price, 0)
        if key in seen_in_map and level_type != "CURRENT":
            continue
        seen_in_map.add(key)

        dist = (level_price - CURRENT_PRICE) / CURRENT_PRICE
        dist_str = f"{dist:+.1%}"
        is_cur = level_type == "CURRENT"
        action = ""
        if level_type == "RESISTANCE":
            if level_price <= CURRENT_PRICE * 1.05:
                action = "Near-term resistance — watch for rejection vs breakout above $500"
            elif level_price <= CURRENT_PRICE * 1.12:
                action = "TRIM zone ceiling — TRIM 25% on touch; QQQ more volatile"
            else:
                action = "Bull target — full bull scenario; evaluate reducing further"
        elif level_type == "SUPPORT":
            if level_price >= CURRENT_PRICE * 0.97:
                action = "Immediate support — hold line; watch for bounce"
            elif level_price >= CURRENT_PRICE * 0.88:
                action = "HOLD/GE zone — add on touch; strong buy at $379-$462"
            elif level_price >= CURRENT_PRICE * 0.75:
                action = "ELITE BUY zone — size up aggressively; max allocation"
            else:
                action = "GENERATIONAL zone — max position; rare lifetime opportunity"
        else:
            action = "<- Current price  |  HOLD zone ($462–$509)"

        row_data(ws, r, [level_name, f"${level_price:.0f}", dist_str,
                         level_type, action, "", ""],
                 bg="FEF3C7" if is_cur else level_bg, bold=is_cur,
                 aligns=["left","center","center","center","left","",""])
        ws.row_dimensions[r].height = 16; r += 1

    blank(ws, r); r += 1

    foot = ws.cell(row=r, column=1,
        value=(f"Technical levels as of {DATE}. All MAs estimated — verify with live chart. "
               f"QQQ = Nasdaq-100 ETF — all levels reflect macro scenario zones. "
               f"QQQ is 2x rate-sensitive vs SPY; Mag-7 (NVDA, AAPL, MSFT, AMZN, GOOGL, META) = ~55% of QQQ. "
               f"Update after significant catalysts (FOMC, Mag-7 earnings, NVDA, antitrust rulings). "
               f"TRIM ${509}  |  HOLD ${462}  |  GE ${379}  |  EB ${285}  |  GEN ${208}  |  STOP ${170}."))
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
    print(f"\nKey levels summary (QQQ):")
    print(f"  Current: ${CURRENT_PRICE}  (in HOLD zone $462-$509)")
    print(f"  Immediate resistance: $500 (psychological), $509 (TRIM line)")
    print(f"  52W high: ${WEEK_52_HIGH}  |  TRIM line: $509")
    print(f"  Immediate support: $462 (HOLD line / 20W MA)")
    print(f"  50W MA: ~$440  |  GOOD ENTRY: $379")
    print(f"  52W low: ${WEEK_52_LOW}")
    print(f"  HARD STOP: $170 (severe tech drawdown)")


if __name__ == "__main__":
    main()
