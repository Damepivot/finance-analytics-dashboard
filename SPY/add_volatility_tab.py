#!/usr/bin/env python3
"""
SPY add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in SPY_DCF_Model_2026-05-29.xlsx.
Covers: FOMC decisions, economic data, earnings seasons, macro catalysts.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "SPY_DCF_Model.xlsx"
SHEET_NAME = "High Volatility Events"

TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=5):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 18

def hdr(ws, r, labels, cols=5):
    for j, txt in enumerate(labels, start=1):
        c = ws.cell(row=r, column=j, value=txt)
        c.font = Font(name=TNR, bold=True, size=10)
        c.fill = _fill("D9E1F2")
        c.alignment = Alignment(horizontal="center")
        c.border = _bd()

def row_data(ws, r, cols_vals, bg=None):
    for j, v in enumerate(cols_vals, start=1):
        c = ws.cell(row=r, column=j, value=v)
        c.font = Font(name=TNR, size=10)
        c.alignment = Alignment(horizontal="left" if j in (2,4,5) else "center",
                                 wrap_text=(j == 5))
        c.border = _bd()
        if bg:
            c.fill = _fill(bg)

# -- Event data ---------------------------------------------------------------
# (Date, Event, Type, Vol Level, Notes)
# FOMC=Fed/FOMC, ECON=Economic data, EARN=Earnings season, MACRO=Macro/geopolitical, TRADE=Tariff/trade

EVENTS = [
    ("Jun 18, 2026",     "FOMC Rate Decision (June)",                          "FOMC", "Very High",
     "Key question: Does the Fed begin cutting in June? Market pricing ~25% probability of June cut. "
     "More likely: FOMC holds, signals September start. Hawkish hold = SPY -1 to -3%. "
     "Dovish hold with strong guidance = SPY +1 to +2%. Cut = SPY +2 to +4% short-term."),
    ("Jun 27, 2026",     "PCE Inflation Data (May 2026)",                      "ECON", "High",
     "Federal Reserve's preferred inflation metric. Core PCE currently ~2.5-2.7%. "
     "Hot PCE (>3%): Fed hawkish pivot risk → SPY -1 to -2%. "
     "Cool PCE (<2.4%): September cut more likely → SPY +0.5 to +1.5%. "
     "Markets will front-run September FOMC based on this print."),
    ("Jul 2, 2026",      "June Jobs Report (Non-Farm Payrolls)",               "ECON", "High",
     "Jobs data most important monthly economic indicator. "
     "Strong jobs (+200K+): Fed less urgency to cut → neutral to slight SPY negative. "
     "Weak jobs (<100K): Recession fears + Fed cut urgency → SPY volatile (could go either way). "
     "Goldilocks: 100-180K = soft landing confirmed → SPY +1%."),
    ("Jul 2026",         "S&P 500 Q2 2026 Earnings Season Kick-off",           "EARN", "Very High",
     "Most important catalyst of H2 2026. Large-cap banks report first (JPM, BAC week of Jul 7). "
     "Mag-7 reports late July. S&P 500 Q2 EPS consensus: +8-9% YoY. "
     "Beat consensus (+2% above): SPY targets TRIM zone $637. "
     "Miss consensus (-3% below): SPY tests GOOD ENTRY $468-$571 range. "
     "Watch: gross margin trends, AI CapEx commentary, tariff impact disclosures."),
    ("Jul 29-30, 2026",  "Mag-7 Earnings: MSFT, META, GOOGL, AMZN earnings cluster", "EARN","Very High",
     "MSFT, META, Alphabet and Amazon report. Collectively ~28% of S&P 500. "
     "Single most important week for SPY direction H2 2026. "
     "Combined beat: SPY +2 to +5%. Combined miss: SPY -3 to -6%. "
     "Key metrics: AI revenue growth, cloud CapEx, advertising trends, AWS growth."),
    ("Jul 30, 2026",     "FOMC Rate Decision (July)",                          "FOMC", "Very High",
     "July FOMC follows July earnings peak. Market pricing 40-50% probability of first cut. "
     "Context will depend on June PCE, June Jobs, and Q2 earnings trend. "
     "First cut announcement: SPY +2 to +4% initial. 'Skip and wait' (no cut): SPY flat to -1%."),
    ("Aug 7, 2026",      "NVDA Q1 FY2027 Earnings (est.)",                    "EARN", "Very High",
     "NVIDIA reports quarterly results. ~6% weight in S&P 500. "
     "Data center AI demand commentary most critical. Any slowdown in AI CapEx: SPY -2 to -4%. "
     "Strong data center guide: SPY +1 to +2%. NVDA is the AI bellwether stock."),
    ("Aug 2026",         "Jackson Hole Fed Symposium",                         "FOMC", "High",
     "Annual Federal Reserve symposium — traditionally used to signal major policy pivots. "
     "Powell speech will indicate pace of rate cuts and Fed's economic outlook. "
     "Dovish tone at Jackson Hole (Aug 27-29): SPY +1 to +3%. Hawkish surprise: SPY -2 to -4%."),
    ("Sep 5, 2026",      "August Jobs Report",                                 "ECON", "High",
     "Final key data point before September FOMC. "
     "Market will be highly focused on recession probability assessment. "
     "Weak print confirms cut path; strong print raises uncertainty. Range: SPY ±1.5%."),
    ("Sep 17, 2026",     "FOMC Rate Decision (September)",                     "FOMC", "High",
     "Base case: FIRST FED RATE CUT of the cycle. 25bp cut widely expected. "
     "Market pricing ~65% probability as of May 2026. "
     "Cut + dovish signal: SPY targets $600-$620. Cut + cautious guidance: SPY +0.5 to +1%."),
    ("Oct 2026",         "S&P 500 Q3 2026 Earnings Season",                   "EARN", "High",
     "Q3 earnings will test whether AI productivity themes are showing up in margins. "
     "If S&P 500 EPS tracking > $265-270 full year: bull case gains credibility. "
     "Tariff impact disclosures will be critical for manufacturing/consumer names."),
    ("Oct/Nov 2026",     "US Midterm / Political Events",                      "MACRO","Moderate",
     "2026 US midterm elections (Nov 3, 2026). "
     "Historically: S&P 500 rallies ~7-10% in the 12 months post-midterms regardless of outcome. "
     "Pre-election uncertainty could compress multiples slightly in Oct. Post-election: relief rally typical."),
    ("Ongoing",          "Tariff / Trade War Developments",                    "TRADE","Very High",
     "US-China trade negotiations and tariff policy are the single biggest macro wildcard. "
     "Any tariff rollback announcement: immediate SPY +2 to +4% spike. "
     "Tariff escalation (25%+ on additional sectors): SPY -3 to -6%. "
     "Watch: US-EU trade tensions and Section 232 steel/aluminum status."),
    ("Ongoing",          "Treasury Yields / Bond Market (10Y UST)",           "ECON", "High",
     "10-Year Treasury yield is critical for S&P 500 P/E multiples. "
     "10Y above 5%: P/E compression risk → SPY tests HOLD zone $571. "
     "10Y below 4%: multiple expansion supports TRIM zone $637+. "
     "Current: ~4.42%. Direction more important than level."),
    ("Ongoing",          "USD Strength / Dollar Index (DXY)",                 "MACRO","Moderate",
     "Strong USD: headwind for multinational S&P 500 earnings (~40% revenue from overseas). "
     "Weak USD: tailwind. S&P 500 EPS sensitivity: ~$3-5 EPS impact per 5% DXY move. "
     "Watch: Fed divergence from ECB/BoJ as driver."),
    ("Ongoing",          "AI CapEx & Hyperscaler Spending",                   "MACRO","High",
     "Microsoft, Google, Amazon, Meta and NVIDIA AI CapEx spending drives S&P 500 tech sector margins. "
     "Any reduction in AI CapEx guidance: Mag-7 selloff → SPY -2 to -4%. "
     "Acceleration: SPY +1 to +2%. Currently: all Mag-7 guiding higher AI CapEx."),
]

TYPE_BG = {
    "FOMC":  "EDE9FE",   # purple — Fed decisions
    "ECON":  "FEF9C3",   # yellow — economic data
    "EARN":  "DCFCE7",   # green — earnings
    "MACRO": "DBEAFE",   # blue — macro/geopolitical
    "TRADE": "FEE2E2",   # red — tariff/trade risk
}
VOL_BOLD = {"Very High", "High"}

# -- Build / replace sheet ----------------------------------------------------
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]
ws = wb.create_sheet(SHEET_NAME)

ws.column_dimensions["A"].width = 20
ws.column_dimensions["B"].width = 46
ws.column_dimensions["C"].width = 8
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 64

ws["A1"].value = "SPDR S&P 500 ETF (SPY) — HIGH VOLATILITY MACRO EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("As of May 29, 2026  |  S&P 500 index ETF — events are MACRO-driven  |  "
                  "FOMC=Fed/Rates  ECON=Economic Data  EARN=Earnings Season  MACRO=Geopolitical  TRADE=Tariff/Trade")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

ws["A3"].value = ("PORTFOLIO ANCHOR: SPY reflects the entire US economy. "
                  "Unlike individual stocks, SPY volatility events create BUYING opportunities, not exit triggers. "
                  "FOMC decisions and earnings seasons drive 80% of SPY's annual volatility. "
                  "Max position 10-15%. Add on macro dips; trim only above TRIM zone $637.")
ws["A3"].font = font("1F4E79", bold=True, size=9)
ws["A3"].fill = _fill("EFF6FF")
ws["A3"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A3:E3")
ws.row_dimensions[3].height = 32

# Legend
sec(ws, 5, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("FOMC",  "EDE9FE", "Federal Reserve rate decisions — single biggest driver of S&P 500 multiples; ±1-5% typical range"),
    ("ECON",  "FEF9C3", "Economic data (PCE, Jobs, GDP) — Fed reaction function inputs; recalibrate rate cut expectations"),
    ("EARN",  "DCFCE7", "Earnings seasons — S&P 500 EPS growth determines fundamental value support"),
    ("MACRO", "DBEAFE", "Macro/geopolitical — USD, yield curve, political events; secondary volatility drivers"),
    ("TRADE", "FEE2E2", "Tariff/trade developments — current cycle's primary macro wildcard; ±3-6% shock potential"),
]
for i, (typ, color, desc) in enumerate(legends):
    r = 6 + i
    ws.cell(row=r, column=1, value=typ).font = Font(name=TNR, bold=True, size=10)
    ws.cell(row=r, column=1).fill = _fill(color)
    ws.cell(row=r, column=1).border = _bd()
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2, value=desc).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)

# Main event table
sec(ws, 12, "FULL EVENT CALENDAR  (chronological — near-term first)")
hdr(ws, 13, ["Date", "Event", "Type", "Vol. Impact", "Trading Notes"])

for i, (date, event, etype, vol, notes) in enumerate(EVENTS):
    r = 14 + i
    bg = TYPE_BG.get(etype, "FFFFFF")
    row_data(ws, r, [date, event, etype, vol, notes], bg=bg)
    if vol in VOL_BOLD:
        ws.cell(row=r, column=2).font = Font(name=TNR, size=10, bold=True)
    ws.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 44

# Quick summary
r_sum = 14 + len(EVENTS) + 2
sec(ws, r_sum, "TRADER'S QUICK SUMMARY — SPY MACRO CALENDAR")
summary = (
    "NEAR-TERM CATALYSTS (HIGH PRIORITY):\n"
    "  Jun 18: FOMC June decision — hold expected; guidance is the key (Sep cut signal?)\n"
    "  Jun 27: PCE data — cool number accelerates cut timeline\n"
    "  Jul 2: Jobs report — goldilocks 100-180K = soft landing confirmed\n"
    "  Jul 2026: Q2 Earnings Season — Mag-7 late July; most important week of H2 2026\n"
    "  Jul 30: FOMC July — 40-50% probability of first cut here\n\n"
    "OPERATIVE ZONES: TRIM $637  |  HOLD $571  |  CURRENT ~$588 (HOLD zone)  |  GE $468  |  EB $351  |  GEN $257\n"
    "BULL CATALYST: Fed cuts 3x + S&P 500 EPS >$280 → SPY tests TRIM zone $637-$648\n"
    "BEAR RISK: Recession confirmed + earnings miss → SPY tests GOOD ENTRY $468-$571\n"
    "STRATEGY: No new buys at current levels. Add on dips to GOOD ENTRY zone $468-$571.\n"
    "POSITION RULE: SPY is the ANCHOR (10-15%). Never trim below 5-7% core regardless of zone."
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+8, end_column=5)
ws.row_dimensions[r_sum+1].height = 160

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added -> {WORKBOOK}")
print(f"  {len(EVENTS)} events catalogued")
print(f"  Next key catalyst: FOMC Jun 18 (rate decision)")
print(f"  Highest near-term impact: Q2 Earnings Season (Jul 2026) + Mag-7 cluster (Jul 29-30)")
