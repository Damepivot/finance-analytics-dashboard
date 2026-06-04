#!/usr/bin/env python3
"""
META add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in META_DCF_Model_2026-05-28.xlsx.
Covers: earnings, product launches, AI/CapEx announcements, regulatory events.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "META_DCF_Model.xlsx"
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
# Type: EARN=Earnings, PROD=Product/AI, REG=Regulatory, MACRO=Macro, COMP=Competitive

EVENTS = [
    # --- PAST ---
    ("Jan 29, 2026",     "Q4 FY2025 Earnings",                            "EARN", "Very High",
     "Scotiabank issued Sector Perform $622 target (street low). Full-year 2026 CapEx initially guided $115-135B."),
    ("Apr 8, 2026",      "Meta Superintelligence Labs (MSL) — first model", "PROD","High",
     "Muse Spark released: first closed-source model from MSL. Signals shift from open-source Llama to proprietary frontier AI. Alexandr Wang (Scale AI) part of $14.3B commitment."),
    ("Apr 29, 2026",     "Q1 FY2026 Earnings  ✅ COMPLETED",               "EARN","Very High",
     "Beat: Revenue $56.31B (+33% YoY) vs $55.52B est. EPS $7.31 adj. Operating margin 41%. FCF $12.4B. Reality Labs ($4.03B) loss. CapEx guidance RAISED to $125-145B. Stock fell ~7% AH on CapEx news. Q2 guided $58-61B."),
    ("Nov 18, 2025",     "FTC v. Meta — Judge rules in Meta's favor",      "REG", "Very High",
     "Judge Boasberg ruled FTC failed to prove Meta monopoly. No Instagram/WhatsApp divestiture required. FTC filed appeal Jan 2026. Overhang reduced but not eliminated."),
    # --- UPCOMING ---
    ("Jun 2026 (est.)",  "Meta Connect Developer Conference",              "PROD","High",
     "Typically held summer/fall. Smart glasses (Ray-Ban Meta) roadmap update. Quest 4 / AR glasses preview. Any new Reality Labs hardware moves both the product narrative and the ongoing ~$4B/quarter loss story."),
    ("Jul 29, 2026",     "Q2 FY2026 Earnings  ★ NEXT",                    "EARN","Very High",
     "Guided $58-61B revenue. Street EPS est ~$7.17. Key checks: (1) ad impression growth rate vs Q1's +19%; (2) CapEx trajectory — on track for $125-145B? (3) Reality Labs loss stable vs. expanding?; (4) Threads monetization any mention."),
    ("Sep 2026 (est.)",  "Meta Connect 2026 — Annual Flagship Event",      "PROD","High",
     "Meta's biggest hardware/AR event of the year. Historically September. Ray-Ban smart glasses gen 3 expected. Any AR glasses with display = major product catalyst. Orion AR headset timeline."),
    ("Oct 2026 (est.)",  "Q3 FY2026 Earnings",                            "EARN","Very High",
     "Advertising setup for Q4 holiday season. CapEx ROI narrative: is spend generating incremental EBIT? Threads monetization potential announcement. Reality Labs trajectory."),
    ("Nov 2026 (TBD)",   "Llama Model Release (Llama 5 / next-gen MSL)",  "PROD","High",
     "Meta AI product roadmap: next Llama model release or MSL frontier model update. Any closed-source product beating GPT-4o = significant AI credibility catalyst. Licensing/API revenue potential."),
    ("Jan 2027 (est.)",  "Q4 FY2026 Earnings",                            "EARN","Very High",
     "Holiday ad season results. Full-year 2026 CapEx actual vs $125-145B guide. 2027 CapEx guidance — whether spend is plateauing is the MOST important data point for the stock."),
    ("TBD 2026-2027",    "FTC Appeal — US Circuit Court",                 "REG", "Very High",
     "FTC appealing November 2025 ruling. If appeals court overturns -> Instagram/WhatsApp divestiture back on table. Low probability but catastrophic impact (~40% of Meta's value is Instagram). Monitor for hearing dates."),
    ("Ongoing",          "EU Digital Markets Act (DMA) Compliance",       "REG", "High",
     "EU requiring Meta to open up interoperability, limit data use, allow ad-free subscriptions. Non-compliance = 10% of global revenue fine. Any formal DMA enforcement action moves the stock."),
    ("Ongoing",          "Apple ATT + Privacy Headwinds",                 "MACRO","Moderate",
     "Largely absorbed via AI-powered targeting. But any new privacy initiative from Apple or Google that limits tracking creates ad revenue headwind. Watch for WWDC and Chrome Privacy Sandbox updates."),
    ("Ongoing",          "Hyperscaler AI CapEx Context",                  "MACRO","High",
     "Meta's $125-145B CapEx raise was the key selloff trigger. When MSFT/GOOG/AMZN also raise CapEx, it validates demand but also implies Meta is in an arms race. Watch competitors for CapEx commentary in their own earnings."),
    ("Ongoing",          "TikTok US Ban / Competitive Dynamics",          "COMP", "High",
     "TikTok ban in US creates Instagram Reels and WhatsApp short-video opportunity. Any reversal of ban = competition resurgent. Any extension = Meta advertising market share gains. US-China policy binary outcome."),
    ("Ongoing",          "Threads vs X (formerly Twitter) Growth",        "COMP", "Moderate",
     "Threads hit 400M MAUs, surpassed X in daily mobile users. Not yet monetized. Any Q earnings mention of Threads monetization timeline = significant positive catalyst for advertising revenue expansion."),
    ("Ongoing",          "WhatsApp / Instagram Monetization Milestones",  "PROD", "High",
     "WhatsApp Business messaging growing. Click-to-WhatsApp ads driving conversion. Instagram shopping. Any quarter where these meaningfully accelerate = upside to Street Average ad revenue estimates."),
    ("Ongoing",          "AI CapEx ROI Timeline Pressure",                "MACRO","Very High",
     "Biggest ongoing risk. Zuckerberg's 'that's a very technical question' ROI response caused the AH selloff. Every quarter, analysts will probe: what is the $125-145B generating in incremental revenue? Without evidence by Q3 2027, multiple compression risk."),
    ("Q4 2026",          "Holiday Advertising Season Peak",               "MACRO","High",
     "Meta's Q4 is seasonally strongest for ad revenue. Strong consumer spending = Q4 beat. Weak macro = downside to FY guidance. Black Friday / Cyber Monday ad impressions as proxy."),
    ("Ongoing",          "Congressional / Senate Social Media Hearings",  "REG", "Moderate",
     "Ongoing US regulatory scrutiny of social media. Children's online safety, algorithmic amplification, data privacy. Any legislation with teeth could affect content moderation costs or algorithmic design constraints."),
]

TYPE_BG = {
    "EARN":  "FEE2E2",
    "PROD":  "EDE9FE",
    "REG":   "FEF9C3",
    "MACRO": "F0FDF4",
    "COMP":  "DBEAFE",
}
VOL_BOLD = {"Very High", "High"}

# -- Build / replace sheet ----------------------------------------------------
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]
ws = wb.create_sheet(SHEET_NAME)

ws.column_dimensions["A"].width = 18
ws.column_dimensions["B"].width = 40
ws.column_dimensions["C"].width = 10
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 58

ws["A1"].value = "META PLATFORMS, INC. (META) — HIGH VOLATILITY EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("As of May 28, 2026  |  Events that historically cause >=3% intraday moves in META  |  "
                  "EARN=Earnings  PROD=Product/AI  REG=Regulatory  MACRO=Macro  COMP=Competitive")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

# Legend
sec(ws, 4, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("EARN",  "FEE2E2", "Quarterly earnings reports — typically +-5-15% move day-of"),
    ("PROD",  "EDE9FE", "Product launches, AI model releases, Meta Connect — direct product narrative"),
    ("REG",   "FEF9C3", "Regulatory events — FTC, EU DMA, Congressional hearings"),
    ("MACRO", "F0FDF4", "Macro/competitive events — CapEx arms race, Apple ATT, advertising cycle"),
    ("COMP",  "DBEAFE", "Competitive dynamics — TikTok, Threads vs X, Google"),
]
for i, (typ, color, desc) in enumerate(legends):
    r = 5 + i
    ws.cell(row=r, column=1, value=typ).font = Font(name=TNR, bold=True, size=10)
    ws.cell(row=r, column=1).fill = _fill(color)
    ws.cell(row=r, column=1).border = _bd()
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2, value=desc).font = font("595959", italic=True, size=9)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)

# Main event table
sec(ws, 11, "FULL EVENT CALENDAR  (chronological)")
hdr(ws, 12, ["Date", "Event", "Type", "Vol. Impact", "Trading Notes"])

for i, (date, event, etype, vol, notes) in enumerate(EVENTS):
    r = 13 + i
    bg = TYPE_BG.get(etype, "FFFFFF")
    row_data(ws, r, [date, event, etype, vol, notes], bg=bg)
    if vol in VOL_BOLD:
        ws.cell(row=r, column=2).font = Font(name=TNR, size=10, bold=True)
    ws.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 35

# Quick summary
r_sum = 13 + len(EVENTS) + 2
sec(ws, r_sum, "TRADER'S QUICK SUMMARY")
summary = (
    "NEXT MAJOR EVENT: Q2 FY2026 Earnings -> July 29, 2026  |  Guide: $58-61B revenue  |  Analyst EPS est ~$7.17\n"
    "HIGHEST-IMPACT RECURRING: Earnings (Q2 Jul 29 / Q3 Oct / Q4 Jan 2027) + Meta Connect (Sep) + Llama/MSL model releases\n"
    "WILDCARD RISK #1: AI CapEx ROI timeline — no ROI evidence by Q3 2027 = multiple compression (-20-30% scenario)\n"
    "WILDCARD RISK #2: FTC appeal — circuit court overturning Nov 2025 ruling = Instagram/WhatsApp divestiture risk (low prob, catastrophic)\n"
    "DEMAND SIGNAL: Hyperscaler CapEx announcements (MSFT/GOOG/AMZN) validate AI infrastructure demand thesis\n"
    "BULLISH CATALYST: Threads monetization announcement (400M MAUs, $0 monetization today) + CapEx spending plateau in 2027"
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+5, end_column=5)
ws.row_dimensions[r_sum+1].height = 110

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added -> {WORKBOOK}")
