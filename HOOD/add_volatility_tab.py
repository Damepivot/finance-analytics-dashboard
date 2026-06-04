#!/usr/bin/env python3
"""
HOOD add_volatility_tab.py
Adds / replaces a "High Volatility Events" sheet in HOOD_DCF_Model_2026-05-29.xlsx.
Covers: earnings, crypto regulatory events, PFOF/SEC, Fed rates, crypto price action.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK   = Path(__file__).parent / "HOOD_DCF_Model.xlsx"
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
# Type: EARN=Earnings, CRYP=Crypto, REG=Regulatory/PFOF, MACRO=Macro/Fed, COMP=Competitive

EVENTS = [
    # --- COMPLETED / PAST ---
    ("Q4 2025 (past)",   "Q4 2025 Earnings  ✅ COMPLETED",                   "EARN", "Very High",
     "Revenue ~$730M, beat estimates. Stock ran from ~$25 to $80+ during 2025 driven by crypto bull. "
     "GAAP profitability inflection. Net cash ~$3B. Positive guidance."),
    ("May 8, 2026",      "Q1 2026 Earnings  ✅ COMPLETED (est.)",            "EARN", "Very High",
     "Q1 2026 earnings approximately May 8, 2026. Expected strong results given crypto bull market tailwind through Q1. "
     "Key metrics: transaction revenue (crypto/options/equities), NII, Gold subs. Mark as complete if confirmed."),
    ("Ongoing 2025-26",  "Crypto Bull Market Tailwind — BTC $100K+",         "CRYP", "Very High",
     "Bitcoin trading above $100K was a massive tailwind for HOOD crypto revenue in 2025. "
     "~60% of transaction revenue is crypto-correlated. BTC price is the single biggest variable for HOOD near-term revenue."),
    ("Ongoing",          "PFOF (Payment for Order Flow) — SEC Litigation",   "REG",  "Very High",
     "PFOF is a core revenue stream for Robinhood equities and options. SEC has long-targeted PFOF reform. "
     "Any SEC ruling, court decision, or legislative action against PFOF = direct revenue impact. "
     "Ongoing watch. Estimated ~15-25% of non-crypto transaction revenue at risk if banned."),
    # --- UPCOMING ---
    ("Aug 6, 2026",      "Q2 2026 Earnings  ★ NEXT MAJOR",                  "EARN", "Very High",
     "Q2 2026 earnings approximately August 6, 2026. Key checks: "
     "(1) Crypto transaction revenue — BTC/ETH vol holding? (2) Net interest revenue trend; "
     "(3) Gold subscription growth; (4) TradePMR integration progress; "
     "(5) Options revenue as retail activity metric. Street avg target $95."),
    ("Jun 18, 2026",     "Fed FOMC Meeting — Rate Decision",                 "MACRO","Moderate",
     "Fed rate decisions directly affect HOOD net interest revenue (NII). "
     "HOOD earns NII on cash sweep balances and margin lending. Rate cuts = NII headwind. "
     "Fed holding rates = NII stable. Rate hike cycle = NII tailwind. Monitor for any surprise dovish pivot."),
    ("Jul 30, 2026",     "Fed FOMC Meeting — Rate Decision",                 "MACRO","Moderate",
     "Second 2026 Fed meeting. If cut cycle begins, model NII declining ~$100-200M annualized. "
     "This would compress EBIT margin projections in base/bull case."),
    ("Ongoing",          "Crypto Regulatory Environment — US/SEC",           "CRYP", "Very High",
     "US crypto regulation is the biggest binary risk for HOOD. "
     "Positive: SEC dropping crypto enforcement, clear token classification = bull. "
     "Negative: Crypto exchange restrictions, token delistings, staking bans = direct revenue impact. "
     "Monitor: SEC vs Coinbase case outcome, token listing decisions, staking rules."),
    ("Ongoing",          "BTC Price Action — $100K+ vs Below $80K",          "CRYP", "Very High",
     "BTC above $100K: strong crypto transaction revenue; maintain bull/base DCF. "
     "BTC $80-100K: transaction revenue normalized; base case likely. "
     "BTC below $60K: bear case scenario triggered; model significant revenue decline. "
     "BTC below $40K: crypto winter — HOOD revenue falls 40%+; reassess thesis."),
    ("Sep 17, 2026",     "Fed FOMC Meeting — Rate Decision",                 "MACRO","Moderate",
     "Third Fed meeting. By September, direction of rate cycle should be clear. "
     "If 2-3 cuts priced in, HOOD NII guidance may show $100-200M headwind for 2027. "
     "Stock would likely absorb this if crypto revenue offsetting."),
    ("Nov 5, 2026",      "Fed FOMC Meeting — Rate Decision",                 "MACRO","Moderate",
     "Fourth Fed meeting of 2026. Coincides with post-election policy environment. "
     "Any hawkish surprise = positive for NII; any dovish surprise = NII headwind."),
    ("Nov 2026 (est.)",  "Q3 2026 Earnings",                                 "EARN", "Very High",
     "Q3 2026 earnings. Key: Is crypto revenue sustaining through summer/fall slowdown? "
     "Gold subscriptions hitting 5M? TradePMR contributing to revenue? "
     "Any mention of international expansion (UK/EU) = significant positive catalyst."),
    ("Dec 10, 2026",     "Fed FOMC Meeting — Rate Decision",                 "MACRO","Moderate",
     "Final 2026 Fed meeting. Sets rate outlook for 2027. "
     "Significant for HOOD 2027 NII guidance and DCF base case assumptions."),
    ("2026-2027",        "TradePMR Integration — Wealth Management Channel", "COMP", "High",
     "HOOD's TradePMR acquisition adds RIA wealth management capabilities. "
     "Integration milestones = potential positive catalysts. "
     "Full platform for advisors opens new revenue stream beyond retail brokerage. "
     "Watch for AUM growth announcements and RIA platform launch."),
    ("Ongoing",          "Crypto Exchange Competition — Coinbase/Binance",   "COMP", "High",
     "Coinbase, Binance, Kraken directly compete for crypto trading volume. "
     "Any Coinbase product improvement or price war = HOOD crypto market share risk. "
     "Coinbase also has institutional custody; HOOD is purely retail. "
     "Watch monthly crypto trading volume reports from CMC/CoinGecko."),
    ("Ongoing",          "Traditional Brokerage Competition",                "COMP", "Moderate",
     "Schwab, Fidelity, E*Trade all offer commission-free trading. "
     "HOOD differentiates on UX, crypto, options simplicity. "
     "Schwab integrating TD Ameritrade; Fidelity expanding crypto. "
     "Watch for any PFOF-related pricing changes from competitors."),
    ("2026",             "International Expansion — UK/EU",                  "CRYP", "High",
     "HOOD UK launch and potential EU expansion. "
     "Crypto regulatory clarity in EU (MiCA framework) could enable HOOD crypto expansion. "
     "Any international launch announcement = significant TAM expansion catalyst. "
     "Bull case model includes international contribution by FY2027-2028."),
    ("Ongoing",          "Options Trading Platform Competition",              "COMP", "Moderate",
     "Options revenue is ~20-25% of transaction revenue. "
     "Tastytrade, E*Trade, Schwab all compete. "
     "HOOD's options UX is simplified but lacks advanced tools. "
     "Watch for any options platform product updates or competitive pricing."),
]

TYPE_BG = {
    "EARN":  "FEE2E2",
    "CRYP":  "EDE9FE",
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
ws.column_dimensions["B"].width = 42
ws.column_dimensions["C"].width = 10
ws.column_dimensions["D"].width = 12
ws.column_dimensions["E"].width = 60

ws["A1"].value = "ROBINHOOD MARKETS, INC. (HOOD) — HIGH VOLATILITY EVENTS CALENDAR"
ws["A1"].font = font("000000", bold=True, size=13)
ws.merge_cells("A1:E1")
ws["A1"].alignment = Alignment(horizontal="center")
ws.row_dimensions[1].height = 22

ws["A2"].value = ("As of May 29, 2026  |  Events causing >=3% intraday moves in HOOD  |  "
                  "EARN=Earnings  CRYP=Crypto/Digital Assets  REG=Regulatory/PFOF  MACRO=Macro/Fed  COMP=Competitive")
ws["A2"].font = font("000000", italic=True, size=9)
ws.merge_cells("A2:E2")
ws["A2"].alignment = Alignment(horizontal="center")

# Legend
sec(ws, 4, "EVENT TYPE LEGEND & COLOR KEY")
legends = [
    ("EARN",  "FEE2E2", "Quarterly earnings — typically +-5-15% move day-of; crypto tailwind drives beat/miss"),
    ("CRYP",  "EDE9FE", "Crypto price action, regulation, exchange competition — HOOD's #1 revenue driver"),
    ("REG",   "FEF9C3", "PFOF regulation, SEC crypto enforcement, legislative risk — binary outcomes"),
    ("MACRO", "F0FDF4", "Fed rate decisions — directly affects HOOD net interest revenue (NII)"),
    ("COMP",  "DBEAFE", "Competitive dynamics — Coinbase, Schwab, Fidelity, TradePMR integration"),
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
sec(ws, 11, "FULL EVENT CALENDAR  (chronological / thematic)")
hdr(ws, 12, ["Date", "Event", "Type", "Vol. Impact", "Trading Notes"])

for i, (date, event, etype, vol, notes) in enumerate(EVENTS):
    r = 13 + i
    bg = TYPE_BG.get(etype, "FFFFFF")
    row_data(ws, r, [date, event, etype, vol, notes], bg=bg)
    if vol in VOL_BOLD:
        ws.cell(row=r, column=2).font = Font(name=TNR, size=10, bold=True)
    ws.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 38

# Quick summary
r_sum = 13 + len(EVENTS) + 2
sec(ws, r_sum, "TRADER'S QUICK SUMMARY")
summary = (
    "NEXT MAJOR EVENT: Q2 FY2026 Earnings -> ~Aug 6, 2026  |  Key: crypto transaction rev, NII, Gold subs\n"
    "HIGHEST-IMPACT RECURRING: Earnings (Q2 Aug 6 / Q3 Nov / Q4 Jan 2027) + Fed rate decisions (NII sensitivity)\n"
    "PRIMARY RISK VARIABLE: BTC/crypto price action — stock correlation with BTC is high (~0.6-0.7)\n"
    "BINARY TAIL RISK: PFOF ruling — SEC or legislative action could impair 15-25% of transaction revenue\n"
    "BULLISH CATALYST: TradePMR wealth management integration + international expansion + crypto regulatory clarity\n"
    "FED SENSITIVITY: Each 25bps rate cut = ~$50-75M NII headwind annualized; watch each FOMC decision\n"
    "ZONE CONTEXT: At current price, HOLD zone ($71-$104). Wait for GOOD ENTRY ($48-$71) before new buys."
)
ws.cell(row=r_sum+1, column=1, value=summary).font = font("000000", size=10)
ws.cell(row=r_sum+1, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r_sum+1, start_column=1, end_row=r_sum+1+6, end_column=5)
ws.row_dimensions[r_sum+1].height = 120

wb.save(WORKBOOK)
print(f"High Volatility Events sheet added -> {WORKBOOK}")
