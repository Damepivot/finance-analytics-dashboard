#!/usr/bin/env python3
"""
NOW add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in NOW_DCF_Model_2026-05-23.xlsx.
Covers: earnings, AI/product milestones, federal budget events, competitive catalysts.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "NOW_DCF_Model.xlsx"
SHEET_NAME = "High Volatility Events"

TNR = "Times New Roman"

def font(color="000000", bold=False, size=10, italic=False):
    return Font(name=TNR, size=size, bold=bold, color=color, italic=italic)

def _fill(h):
    return PatternFill("solid", fgColor=h)

def _bd():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def sec(ws, r, text, cols=7):
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(name=TNR, bold=True, size=11, color="FFFFFF")
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cols)
    ws.row_dimensions[r].height = 18

def hdr(ws, r, labels):
    for j, txt in enumerate(labels, start=1):
        c = ws.cell(row=r, column=j, value=txt)
        c.font = Font(name=TNR, bold=True, size=10)
        c.fill = _fill("D9E1F2")
        c.alignment = Alignment(horizontal="center")
        c.border = _bd()

def row_data(ws, r, cols_vals, bg=None):
    for j, vv in enumerate(cols_vals, start=1):
        c = ws.cell(row=r, column=j, value=vv)
        c.font = Font(name=TNR, size=10)
        c.alignment = Alignment(horizontal="left" if j in (2, 5) else "center",
                                 wrap_text=(j == 5))
        c.border = _bd()
        if bg:
            c.fill = _fill(bg)

# ── Events ───────────────────────────────────────────────────────────────────
# (Date, Event, Category, Volatility, Description)
CATEGORIES = {"EARN": "Earnings", "PROD": "Product/AI", "MACRO": "Macro/Regulatory",
              "CONF": "Conference/Analyst", "COMP": "Competitive"}

EVENTS = [
    # ── PAST ──
    ("May 6, 2026",       "ServiceNow Analyst Day",
     "CONF",  "High",
     "Bernstein raised PT to $236 post-event. Management presented expanded AI roadmap. "
     "Now Assist ACV target raised $1B→$1.5B. Stock had muted reaction (post-earnings selloff had priced in uncertainty)."),

    ("Apr 23, 2026",      "Q1 FY2026 Earnings  (Reported)",
     "EARN",  "Very High",
     "Beat revenue +0.5%, raised FY2026 subscription guide by $205M, Now Assist tracking $1.5B. "
     "BUT Q2 guide ~$65M below street + DOGE macro. Stock -17%. "
     "Gap-down from ~$123 to ~$101; open gap overhead."),

    # ── UPCOMING ──
    ("Jun 2026",          "US Federal Budget / DOGE Clarity",
     "MACRO", "High",
     "Congressional budget decisions on federal IT spending. Key for resolving whether DOGE-related "
     "contract delays are timing (recoverable) or structural cancellations. ~15% of NOW revenues are federal. "
     "Watch: budget reconciliation bill, FY2027 IT appropriations, DOGE efficiency mandates."),

    ("Jul 22–24, 2026",   "Q2 FY2026 Earnings  (Expected)",
     "EARN",  "Very High",
     "Most important near-term catalyst. Market will assess: (1) Did DOGE delays resolve? "
     "(2) Is cRPO growth reaccelerating? (3) Is Now Assist ACV on track to $1.5B by year-end? "
     "Beat + guide raise = stock likely reclaims $115-123 gap fill zone. Miss = retest $85-90 support."),

    ("Aug 2026",          "Microsoft Ignite / Copilot Updates",
     "COMP",  "Moderate",
     "Microsoft enterprise AI announcements. Watch for ITSM/workflow Copilot Studio features "
     "that could encroach on NOW's core ITSM market. Primary competitive risk long-term. "
     "Note: deep workflow automation is difficult to replicate — NOW lock-in is deep."),

    ("Sep 2026",          "Gartner IT Service Management Magic Quadrant",
     "COMP",  "Low",
     "Annual Gartner ITSM Magic Quadrant release. ServiceNow has consistently led the Visionaries/Leaders "
     "quadrant. Any leadership shift would be a significant thesis warning."),

    ("Oct 2026",          "Q3 FY2026 Earnings  (Expected)",
     "EARN",  "High",
     "Second look at H2 2026 acceleration thesis. By Q3, Now Assist ACV trajectory should be clear "
     "($1.5B target = ~$375M per quarter). AI monetization inflection confirmation here = major re-rating catalyst."),

    ("Nov 2026",          "Microsoft Ignite Annual Conference",
     "COMP",  "Moderate",
     "Annual MSFT developer/enterprise conference. Copilot Studio, Azure integrations, "
     "Power Platform updates. Monitor for workflow automation overlap with ServiceNow."),

    ("Jan 2027",          "Q4 FY2026 / Full Year 2026 Earnings  (Expected)",
     "EARN",  "Very High",
     "Full year validation of the AI monetization story. If Now Assist hits $1.5B+ ACV, "
     "that would represent a step-change in AI contribution to revenue. Analyst estimates will need to "
     "be revised significantly upward. Could be the catalyst for rerating back toward 52W highs."),

    ("Ongoing",           "DOGE Federal IT Contract Monitoring",
     "MACRO", "High",
     "Ongoing: Monitor DOD, DHS, GSA contract renewals with ServiceNow. "
     "Key agencies: VA (large customer), USCIS, Air Force digital transformation. "
     "Any contract cancellations >$100M aggregate = material thesis risk (2% of annual revenue)."),

    ("Ongoing",           "US-China Trade / Tariff Policy",
     "MACRO", "Moderate",
     "Indirect risk: tariff uncertainty dampens IT capex budgets globally. "
     "NOW is primarily US-based revenue (~70%) with growing international. "
     "Risk is IT budget freeze, not direct tariff impact on software. Monitor enterprise IT spending surveys."),
]

# ── Build / replace sheet ─────────────────────────────────────────────────────
wb = openpyxl.load_workbook(WORKBOOK)
if SHEET_NAME in wb.sheetnames:
    del wb[SHEET_NAME]

idx = len(wb.sheetnames)
ws = wb.create_sheet(SHEET_NAME, idx)

ws.column_dimensions["A"].width = 20
ws.column_dimensions["B"].width = 38
ws.column_dimensions["C"].width = 12
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 55
ws.column_dimensions["F"].width = 8
ws.column_dimensions["G"].width = 8

# Title
ws["A1"].value = "SERVICENOW, INC. (NOW) — HIGH VOLATILITY EVENTS"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:G1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("Date: May 23, 2026  |  Key: EARN=Earnings  PROD=Product/AI  MACRO=Macro/Policy  "
                  "CONF=Conference  COMP=Competitive  |  Focus: earnings + DOGE + AI monetization inflection")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:G2")
ws["A2"].alignment = Alignment(horizontal="center")

sec(ws, 4, "CATALYSTS & HIGH VOLATILITY EVENTS", 7)
hdr(ws, 5, ["Date", "Event", "Category", "Volatility", "Description / Thesis Impact", "", ""])
ws.merge_cells(start_row=5, start_column=6, end_row=5, end_column=7)

vol_colors = {
    "Very High": "FCA5A5",
    "High":      "FCD34D",
    "Moderate":  "FDE68A",
    "Low":       "D1FAE5",
}

for i, (date, event, cat, vol, desc) in enumerate(EVENTS):
    r = 6 + i
    bg = vol_colors.get(vol, "FFFFFF")
    is_past = any(x in date for x in ["Apr", "May 6"])
    row_bg = "E5E7EB" if is_past else bg
    row_data(ws, r, [date, event, CATEGORIES.get(cat, cat), vol, desc, "", ""], bg=row_bg)
    if is_past:
        ws.cell(row=r, column=2).font = font("6B7280", italic=True, size=10)
    else:
        ws.cell(row=r, column=2).font = font("000000", bold=True, size=10)
    ws.row_dimensions[r].height = 48

# ── Summary Note ─────────────────────────────────────────────────────────────
r_note = 6 + len(EVENTS) + 2
ws.cell(row=r_note, column=1,
        value=("Investment Calendar Summary: The most important near-term catalyst is Q2 FY2026 earnings (Jul 22-24, 2026). "
               "This will answer the three critical questions: (1) Did DOGE timing delays resolve and is federal revenue recovering? "
               "(2) Is cRPO growing ≥20%? (3) Is Now Assist ACV on track to $1.5B by year-end? "
               "A beat+raise on all three = technical recovery to $120-135. A miss = retest of $85-90 support zone. "
               "The 18-month thesis clock starts now: by Q3 FY2027, Now Assist should represent a visible acceleration "
               "in reported subscription revenue or the AI monetization thesis needs re-evaluation.")
       ).font = font("595959", italic=True, size=9)
ws.merge_cells(start_row=r_note, start_column=1, end_row=r_note+1, end_column=7)

wb.save(WORKBOOK)
print(f"High Volatility Events tab added → {WORKBOOK}")
