#!/usr/bin/env python3
"""
QQQ add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in QQQ_DCF_Model_2026-05-29.xlsx.
Covers: Mag-7 earnings, FOMC, AI catalysts, antitrust, Apple WWDC events.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "QQQ_DCF_Model.xlsx"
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
# FOMC=Fed, EARN=Earnings, AI=AI/Tech catalyst, ANTI=Antitrust, AAPL=Apple events, ECON=Economic

EVENTS = [
    ("Jun 9-11, 2026",    "Apple WWDC 2026  (Worldwide Developers Conference)",    "AAPL", "High",
     "AAPL = ~12% of QQQ. WWDC is the primary product/software update event. "
     "Key watch: iOS 20 AI features, Apple Intelligence (on-device AI) expansion. "
     "Any major AI/hardware surprise (new product categories): AAPL +3-8% → QQQ +0.5-1%. "
     "Disappointment: AAPL -2-5% → QQQ -0.3-0.6%."),
    ("Jun 18, 2026",     "FOMC Rate Decision (June)",                              "FOMC", "Very High",
     "QQQ is ~2x more rate-sensitive than SPY. Every 25bp matters more for Nasdaq-100. "
     "Fed holds + signals September cut: QQQ +1-2%. "
     "Fed holds + delays cut signal: QQQ -2-3%. "
     "Surprise cut: QQQ +3-5% (tech P/E multiple expansion). "
     "Watch: Dot-plot revisions for 2026-2027 rate path."),
    ("Jun 24, 2026",     "Micron Technology Q3 FY2026 Earnings",                  "EARN", "High",
     "AVGO and MU are AI semiconductor bellwethers in QQQ. "
     "Micron: HBM/DRAM demand for AI GPUs — direct NVDA demand signal. "
     "Strong MU: data center AI infrastructure intact → QQQ +0.5-1%. "
     "Weak MU: AI CapEx concerns → NVDA risk → QQQ -1-2%."),
    ("Jul 29-30, 2026",  "Mag-7 Earnings Cluster: MSFT, META, GOOGL, AMZN",       "EARN", "Very High",
     "THE most important week for QQQ. MSFT (~9%), META (~5%), GOOGL (~4%), AMZN (~6%) = ~24% of QQQ. "
     "Combined beat: QQQ +3-6%. Combined miss: QQQ -4-8%. "
     "Key metrics: Azure AI revenue (MSFT), AI advertising uplift (META/GOOG), AWS AI growth (AMZN). "
     "Watch specifically: cloud AI revenue growth rate — any deceleration = QQQ risk."),
    ("Jul 30, 2026",     "FOMC Rate Decision (July)",                              "FOMC", "Very High",
     "First potential cut of cycle. Market pricing ~40-50% probability. "
     "If cut: QQQ +3-5% initial (long-duration tech = biggest beneficiary of rate cuts). "
     "Hold with dovish guidance: QQQ +1-2%. Hawkish hold: QQQ -2-3%. "
     "Rate cuts are the single biggest QQQ valuation catalyst."),
    ("Aug 26, 2026",     "NVIDIA Q2 FY2027 Earnings  (est.)",                     "EARN", "Very High",
     "NVDA = ~8-9% of QQQ. Single most important individual stock event for QQQ. "
     "Any guide-down in data center AI demand: QQQ -4-6% immediately. "
     "Beat + raise: QQQ +2-4%. NVDA earnings = AI CapEx proxy — entire tech sector reacts. "
     "Watch: H100/H200/Blackwell demand, sovereign AI orders, data center CapEx backlog."),
    ("Sep 17, 2026",     "FOMC Rate Decision (September)",                         "FOMC", "High",
     "Base case first cut (if not July). 25bp cut expected. "
     "QQQ disproportionate beneficiary — tech P/E multiples expand with lower discount rates. "
     "Cut: QQQ +2-4% sustained. Skip cut: QQQ -2-3% as markets re-price rate path."),
    ("Oct 2026",         "S&P 500 / Nasdaq-100 Q3 2026 Earnings Season",           "EARN", "High",
     "Q3 2026 earnings will test AI monetization evidence in margins. "
     "NDX Q3 consensus EPS growth: +10-12% YoY. Miss = AI bubble narrative builds. "
     "Watch: Tech gross margin expansion from AI (is productivity showing up?)."),
    ("Ongoing",          "Antitrust: Google Search DOJ Remedy Phase",              "ANTI", "High",
     "Google search antitrust case is in remedy phase (DOJ seeking structural relief). "
     "GOOGL = ~4% of QQQ. Structural breakup order: GOOGL -20-30% → QQQ -1-2%. "
     "Mild remedy (behavioral, not structural): GOOGL -5-10% → QQQ -0.3-0.5%. "
     "Watch: Judge ruling timeline; any DOJ appeal developments."),
    ("Ongoing",          "Antitrust: Meta FTC Case",                               "ANTI", "Moderate",
     "FTC seeking Instagram/WhatsApp divestiture from Meta. "
     "META = ~5% of QQQ. Divestiture order: META -15-25% → QQQ -0.7-1.3%. "
     "Dismissal or settlement: META +5-10% relief rally. "
     "Case progressing in 2026 — watch for trial date / settlement news."),
    ("Ongoing",          "AI Monetization Inflection — Hyperscaler Earnings",      "AI",   "Very High",
     "Every MSFT/GOOG/AMZN/META earnings quarter is an AI monetization scorecard. "
     "QQQ's premium valuation (26-28x P/E vs S&P 21x) requires AI revenue to justify. "
     "If AI revenue growth rate decelerates in 2026: multiple compression → QQQ -10-20%. "
     "If AI revenue accelerates + margins expand: QQQ bull case → $518-$530 target range."),
    ("Ongoing",          "NVDA Blackwell Architecture Demand / Competition",        "AI",   "High",
     "AMD MI300X, Google TPU, Amazon Trainium — NVDA AI chip competition watch. "
     "Any meaningful market share loss by NVDA: NVDA -10-20% → QQQ -1-2%. "
     "Demand constrained by power/cooling (not chip supply in 2026): QQQ neutral. "
     "New Blackwell orders / sovereign AI deals: NVDA +5-15% → QQQ +0.4-1.2%."),
    ("Ongoing",          "Apple Intelligence (AI) Feature Adoption",               "AAPL", "Moderate",
     "Apple Intelligence (on-device AI) launched iOS 18.1+. Driving upgrade cycle. "
     "AAPL iPhone unit upgrade cycle (AI-driven): AAPL +8-15% → QQQ +1-2%. "
     "China AI regulation blocks Apple Intelligence in China (30% of iPhone units): "
     "AAPL -10-15% risk → QQQ -1.2-1.8%."),
    ("Ongoing",          "EU AI Act Enforcement — Big Tech Compliance",             "ANTI", "Moderate",
     "EU AI Act enforcement begins 2025-2026. Big Tech AI systems need compliance. "
     "Compliance costs: MSFT/GOOG/META absorb; moderate drag on European margins. "
     "QQQ impact: -0.5-1% if fines/restrictions announced for specific AI products. "
     "Watch: EU enforcement actions targeting AI models, chatbots, and ad targeting."),
    ("Ongoing",          "AI Data Center Power Capacity (Energy Stocks vs Tech)",   "AI",   "Moderate",
     "AI data centers consuming massive electricity — constraining AI CapEx scale. "
     "Power shortage narrative: nuclear/energy stocks rally; tech slightly negative. "
     "Resolution (new power contracts): QQQ +0.5-1%. "
     "Escalation (AI CapEx curtailed due to power): QQQ -1-2%."),
]

TYPE_BG = {
    "FOMC":  "EDE9FE",   # purple — Fed
    "EARN":  "DCFCE7",   # green — earnings
    "AI":    "DBEAFE",   # blue — AI themes
    "ANTI":  "FEE2E2",   # red — antitrust risk
    "AAPL":  "FEF9C3",   # yellow — Apple events
    "ECON":  "F0F9FF",   # light — economic
}
VOL_BOLD = {"Very High", "High"}

wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]
ws = wb.create_sheet(SHEET_NAME)

ws.column_dimensions["A"].width = 20
ws.column_dimensions["B"].width = 46
ws.column_dimensions["C"].width = 6
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 64

ws["A1"].value = "INVESCO QQQ TRUST (QQQ) — HIGH VOLATILITY MACRO & TECH EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("As of May 29, 2026  |  Nasdaq-100 Tech ETF — events are TECH + MACRO driven  |  "
                  "FOMC=Fed/Rates  EARN=Earnings  AI=AI Theme  ANTI=Antitrust  AAPL=Apple Events  ECON=Economic")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

ws["A3"].value = ("TECH-HEAVY ETF: QQQ has ~2x rate sensitivity vs SPY. "
                  "Mag-7 earnings + FOMC decisions drive 80%+ of QQQ annual volatility. "
                  "AI monetization and antitrust outcomes are the primary long-term catalysts. "
                  "Max 10-15% combined SPY+QQQ. QQQ creates BUYING opportunities on rate scares / earnings misses.")
ws["A3"].font = font("1F4E79", bold=True, size=9)
ws["A3"].fill = _fill("EFF6FF")
ws["A3"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A3:E3")
ws.row_dimensions[3].height = 32

# Legend
sec(ws, 5, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("FOMC",  "EDE9FE", "Federal Reserve — 2x rate sensitivity for QQQ; single biggest P/E driver; ±2-5% typical range"),
    ("EARN",  "DCFCE7", "Earnings — Mag-7 = 55% of QQQ; Jul 29-30 cluster is the year's most critical week"),
    ("AI",    "DBEAFE", "AI theme — CapEx, monetization evidence, chip demand; QQQ's premium P/E depends on AI delivery"),
    ("ANTI",  "FEE2E2", "Antitrust risk — structural breakup most severe scenario; ongoing DOJ/FTC/EU cases"),
    ("AAPL",  "FEF9C3", "Apple events — AAPL ~12% of QQQ; WWDC software + iPhone upgrade cycle"),
    ("ECON",  "F0F9FF", "Economic data — secondary drivers; interpreted through Fed reaction function"),
]
for i, (typ, color, desc) in enumerate(legends):
    r = 6 + i
    ws.cell(row=r, column=1, value=typ).font = Font(name=TNR, bold=True, size=10)
    ws.cell(row=r, column=1).fill = _fill(color)
    ws.cell(row=r, column=1).border = _bd()
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2, value=desc).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)

sec(ws, 13, "FULL EVENT CALENDAR  (chronological — near-term first)")
hdr(ws, 14, ["Date", "Event", "Type", "Vol. Impact", "Trading Notes"])

for i, (date, event, etype, vol, notes) in enumerate(EVENTS):
    r = 15 + i
    bg = TYPE_BG.get(etype, "FFFFFF")
    row_data(ws, r, [date, event, etype, vol, notes], bg=bg)
    if vol in VOL_BOLD:
        ws.cell(row=r, column=2).font = Font(name=TNR, size=10, bold=True)
    ws.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 44

r_sum = 15 + len(EVENTS) + 2
sec(ws, r_sum, "TRADER'S QUICK SUMMARY — QQQ TECH CALENDAR")
summary = (
    "NEAR-TERM CATALYSTS (HIGH PRIORITY):\n"
    "  Jun 9-11: Apple WWDC — iOS/AI features (AAPL 12% of QQQ)\n"
    "  Jun 18: FOMC June decision — QQQ 2x rate-sensitive; any dovish signal = outperformance\n"
    "  Jun 24: Micron earnings — AI chip demand proxy; HBM/DRAM health\n"
    "  Jul 29-30: MSFT+META+GOOGL+AMZN earnings CLUSTER — most important week; ~24% of QQQ\n"
    "  Aug 26: NVDA Q2 FY2027 — HIGHEST PRIORITY; NVDA ~9% of QQQ; AI CapEx bellwether\n\n"
    "OPERATIVE ZONES: TRIM $509  |  HOLD $462  |  CURRENT ~$488 (HOLD zone)  |  GE $379  |  EB $285  |  GEN $208\n"
    "BULL CATALYST: Fed cuts + Mag-7 beat + NVDA raise → QQQ tests TRIM zone $509-$518\n"
    "BEAR RISK: AI CapEx slowdown + earnings miss + no Fed cut → QQQ tests GE $379-$462\n"
    "KEY DIFFERENTIATOR vs SPY: QQQ amplifies both directions; benefit more from rate cuts; hurt more by rate rises\n"
    "STRATEGY: No new buys at $488. Add on dips to GOOD ENTRY zone $379-$462. Combined SPY+QQQ max 15%."
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+9, end_column=5)
ws.row_dimensions[r_sum+1].height = 160

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added -> {WORKBOOK}")
print(f"  {len(EVENTS)} events catalogued")
print(f"  Next key catalyst: Apple WWDC Jun 9-11 / FOMC Jun 18")
print(f"  Highest near-term impact: Mag-7 cluster Jul 29-30 + NVDA Aug 26")
