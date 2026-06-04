#!/usr/bin/env python3
"""
OKLO add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in OKLO_DCF_Model_2026-05-28.xlsx.
Covers: NRC milestones, earnings, partnerships, DOE funding, industry catalysts.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "OKLO_DCF_Model.xlsx"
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
# Type: NRC=Regulatory/NRC, EARN=Earnings, PART=Partnership, MACRO=Macro/AI, DOE=DOE/Gov, IND=Industry

EVENTS = [
    # --- COMPLETED / PAST ---
    ("May 6, 2026",       "NRC PDC Topical Report Approved  ✅ COMPLETED",     "NRC",  "Very High",
     "MAJOR MILESTONE: NRC approved Aurora powerhouse Principal Design Criteria topical report. "
     "First time NRC has approved PDC for a compact fast reactor. Opens path to Combined License Application (COLA). "
     "Stock reaction: positive catalyst confirming regulatory track."),
    ("May 12, 2026",      "Q1 2026 Earnings  ✅ COMPLETED",                    "EARN", "High",
     "Net loss $33.1M (EPS -$0.18 to -$0.19). R&D $27M. G&A $24.2M. Cash $2.54B (raised $1.18B ATM). "
     "Revenue: $0. Cash runway: 6+ years. No guidance (pre-revenue). Highlights: NRC PDC approval, NVIDIA partnership. "
     "Pre-revenue earnings are milestone scorecards, not financial results."),
    ("Apr 23, 2026",      "NVIDIA Partnership — Fuel Validation at Los Alamos  ✅",  "PART","Very High",
     "NVIDIA partnered with OKLO to validate nuclear fuel at Los Alamos National Laboratory for AI data center 'factories.' "
     "Validates AI data center nuclear power demand thesis. Direct link: NVIDIA AI power needs -> OKLO Aurora reactors. "
     "Sam Altman / Jensen Huang AI energy nexus story. Major narrative catalyst."),
    # --- UPCOMING ---
    ("Jun 2026 (TBD)",    "NRC Part 50/52 COLA Application Update",             "NRC",  "Very High",
     "Expected Combined License Application (COLA) progress update or filing acknowledgment from NRC. "
     "COLA is the key next step after PDC approval. Timeline: NRC review typically 3-4 years after COLA filing. "
     "Any COLA filing confirmation = major bullish catalyst. Delay = negative."),
    ("Jun 24, 2026",      "Micron Q3 FY2026 Earnings — AI CapEx Proxy",        "MACRO","Moderate",
     "Micron results as proxy for AI infrastructure spending health (DRAM/HBM demand). "
     "Strong AI CapEx environment supports OKLO's AI data center nuclear narrative. "
     "Weak AI CapEx = NVDA data center order risk = OKLO narrative headwind."),
    ("Q3 2026 (Aug TBD)", "Q2 2026 Earnings",                                   "EARN", "High",
     "Next quarterly update. Key checks: (1) Cash burn rate vs Q1; (2) NRC COLA filing status; "
     "(3) Pipeline GW updates — new signed LOIs?; (4) NVIDIA/Project Pluto updates; "
     "(5) Any new federal/DOE funding. Pre-revenue earnings = milestone scorecard."),
    ("Q3 2026",           "NRC COLA Progress Update",                           "NRC",  "Very High",
     "Expected NRC Combined License Application progress update. If COLA formally filed, "
     "sets a 3-4 year review clock toward first plant approval. "
     "COLA filing is the single most important near-term regulatory catalyst after PDC approval."),
    ("Sep 2026 (TBD)",    "DOE Advanced Nuclear Program Funding Decisions",     "DOE",  "High",
     "Department of Energy expected decisions on advanced nuclear program funding allocations. "
     "OKLO has Project Pluto with Idaho National Laboratory (INL). "
     "Any DOE grant/loan award = cash infusion + credibility catalyst. "
     "Biden/Trump policy continuity for nuclear = watch for any DOE budget changes."),
    ("Q4 2026",           "Idaho Falls Site License Decision — Target",         "NRC",  "Very High",
     "OKLO's Idaho Falls site is the target location for first commercial plant. "
     "Site license decision from NRC expected Q4 2026 per company timeline targets. "
     "Approval = path to construction permit. Denial = multi-year setback. Binary outcome."),
    ("Q1 2027",           "Aurora Powerhouse Design Certification Milestone",   "NRC",  "Very High",
     "Target Aurora powerhouse design certification milestone from NRC. "
     "Design certification is separate from combined license — both required. "
     "First company to certify a compact fast reactor design = massive regulatory moat."),
    ("2027 (TBD)",        "Project Pluto — INL Progress Update",               "PART", "High",
     "Idaho National Laboratory partnership (Project Pluto) progress update expected 2027. "
     "INL is operating advanced test reactors — OKLO fuel testing collaboration. "
     "Any successful fuel test milestone at INL = validation of Aurora fuel technology."),
    ("2027-2028",         "First Commercial Plant Construction Start",          "NRC",  "Very High",
     "If NRC licensing on track, construction of first Idaho Falls Aurora powerhouse could begin 2027-2028. "
     "This is the most significant value-creation milestone — moves OKLO from paper to steel. "
     "Any construction start announcement = massive institutional re-rating event."),
    ("Ongoing",           "NVIDIA Mega-Deal Expansion Risk",                   "PART", "Very High",
     "April 2026 fuel validation was stage 1. Watch for NVIDIA actually ordering Aurora capacity "
     "(1-3 GW for AI data center factories). Any formal NVIDIA power purchase agreement = "
     "single biggest near-term stock catalyst. Could double the stock on announcement."),
    ("Ongoing",           "AI Data Center Power Demand Context",               "MACRO","High",
     "Every MSFT/GOOG/AMZN/NVDA CapEx announcement that cites power constraints validates OKLO's thesis. "
     "AI data centers need dispatchable 24/7 carbon-free power — exactly OKLO's Aurora product. "
     "Watch: hyperscaler earnings for 'power capacity constraints' language."),
    ("Ongoing",           "Competitor Milestones — NuScale, TerraPower, X-energy", "IND","Moderate",
     "NuScale: lost Carbon Free Power Project but pursuing new customers. "
     "TerraPower (Gates): Natrium reactor in Wyoming underway. "
     "X-energy: Dow Chemical partnership. "
     "OKLO differentiation: smaller (15 MWe vs 77 MWe NuScale), faster deployment, AI-focused. "
     "Competitor success validates SMR market; competitor regulatory failure creates NRC backlog risk."),
    ("Ongoing",           "Nuclear Policy & Federal Support",                  "DOE",  "High",
     "Trump administration pro-nuclear stance: nuclear energy included in emergency energy actions. "
     "Bipartisan support for advanced nuclear. Any Nuclear Energy Innovation and Modernization Act "
     "(NEIMA) updates or NRC fee structure changes affect OKLO's licensing economics. "
     "Positive policy = cost/time reduction for NRC process."),
    ("Ongoing",           "ATM Equity Offering Dilution Risk",                 "EARN", "Moderate",
     "OKLO raised $1.18B via ATM (at-the-market) equity offering in 2025-2026. "
     "Pre-revenue companies rely on equity financing — watch for additional ATM issuances. "
     "Each new offering = dilution. At $67.82, new shares are expensive for OKLO but dilutive for existing holders. "
     "Monitor share count quarterly."),
    ("Ongoing",           "Sam Altman / OpenAI Energy Narrative",             "MACRO","High",
     "Chairman Sam Altman is CEO of OpenAI and a nuclear energy advocate. "
     "Any OpenAI announcement linking AI compute needs to OKLO nuclear supply = massive narrative catalyst. "
     "Also watch: if Altman sells OKLO stock or board changes = negative signal. "
     "His involvement is both a credibility and key-person risk."),
]

TYPE_BG = {
    "NRC":   "FEE2E2",   # red-ish — regulatory binary
    "EARN":  "EDE9FE",   # purple
    "PART":  "DCFCE7",   # green — partnerships
    "MACRO": "F0FDF4",   # light green
    "DOE":   "FEF9C3",   # yellow — government
    "IND":   "DBEAFE",   # blue — industry
}
VOL_BOLD = {"Very High", "High"}

# -- Build / replace sheet ----------------------------------------------------
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]
ws = wb.create_sheet(SHEET_NAME)

ws.column_dimensions["A"].width = 20
ws.column_dimensions["B"].width = 44
ws.column_dimensions["C"].width = 8
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 62

ws["A1"].value = "OKLO INC. (OKLO) — HIGH VOLATILITY EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("As of May 28, 2026  |  Pre-Revenue SMR Company — events are MILESTONE-based, not earnings-based  |  "
                  "NRC=Regulatory  EARN=Earnings/Financials  PART=Partnership  MACRO=AI/Macro  DOE=Government  IND=Industry")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

ws["A3"].value = ("TIER 5 SPECULATIVE: OKLO events are regulatory milestones. NRC decisions are binary — "
                  "approve/deny. A single NRC denial can cut the stock 50%+. A COLA filing or NVIDIA mega-deal can double it. "
                  "This is an option-like payoff structure — position size accordingly (max 1-2% portfolio).")
ws["A3"].font = font("7F1D1D", bold=True, size=9)
ws["A3"].fill = _fill("FEE2E2")
ws["A3"].alignment = Alignment(horizontal="left", wrap_text=True)
ws.merge_cells("A3:E3")
ws.row_dimensions[3].height = 32

# Legend
sec(ws, 5, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("NRC",   "FEE2E2", "NRC regulatory milestones — binary outcomes; most important events; +-20-50% potential"),
    ("EARN",  "EDE9FE", "Quarterly earnings — pre-revenue; milestone scorecard; burn rate check"),
    ("PART",  "DCFCE7", "Partnerships — NVIDIA, INL, Project Pluto; pipeline/commercial validation"),
    ("MACRO", "F0FDF4", "Macro/AI — data center power demand, hyperscaler CapEx, energy policy context"),
    ("DOE",   "FEF9C3", "DOE/Government funding — grants, loans, policy; non-dilutive cash potential"),
    ("IND",   "DBEAFE", "Industry — competitor milestones, SMR sector developments"),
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
sec(ws, 13, "FULL EVENT CALENDAR  (chronological — completed first, then upcoming)")
hdr(ws, 14, ["Date", "Event", "Type", "Vol. Impact", "Trading Notes"])

for i, (date, event, etype, vol, notes) in enumerate(EVENTS):
    r = 15 + i
    bg = TYPE_BG.get(etype, "FFFFFF")
    row_data(ws, r, [date, event, etype, vol, notes], bg=bg)
    if vol in VOL_BOLD:
        ws.cell(row=r, column=2).font = Font(name=TNR, size=10, bold=True)
    ws.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 40

# Quick summary
r_sum = 15 + len(EVENTS) + 2
sec(ws, r_sum, "TRADER'S QUICK SUMMARY — OKLO TIER 5 SPECULATIVE")
summary = (
    "MOST RECENT EVENTS: NRC PDC Approved ✅ (May 6, 2026) + Q1 Earnings ✅ (May 12) + NVIDIA Partnership ✅ (Apr 23)\n"
    "NEXT HIGH-IMPACT: NRC COLA Application filing (expected Q3 2026) + Q4 2026 Idaho Falls site license decision\n"
    "HIGHEST-PROBABILITY NEAR-TERM CATALYST: NVIDIA expanding from fuel validation to actual power purchase agreement\n"
    "BINARY RISK #1: NRC COLA denial or major delay -> 30-50% downside immediate. Thesis broken.\n"
    "BINARY RISK #2: Site license denial for Idaho Falls -> delays first plant 2-3 years -> deep bear case\n"
    "BULL CATALYST: NVIDIA/hyperscaler signs 1-3 GW OKLO power purchase agreement -> could 2-3x the stock\n"
    "SAFETY CUSHION: $2.54B cash = ~6.6 yr runway — survivable even in worst-case regulatory delay scenario\n"
    "POSITION RULE: NEVER exceed 1-2% portfolio total regardless of catalyst or conviction"
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+6, end_column=5)
ws.row_dimensions[r_sum+1].height = 130

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added -> {WORKBOOK}")
print(f"  {len(EVENTS)} events catalogued")
print(f"  Next key catalyst: NRC COLA filing (Q3 2026)")
print(f"  Highest impact: NVIDIA power purchase agreement (ongoing watch)")
