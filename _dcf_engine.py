"""
Shared DCF engine — one implementation, per-ticker input files.

WHY THIS EXISTS
───────────────
The per-ticker build_dcf.py files (TSM, GOOGL, AU, FXI...) run ~800 lines each
and were hand-copied from one another. Five more tickers needed building on
2026-08-22 (AAPL, JD, MU, TCEHY, ZETA); copying 800 lines five more times would
make every future convention change a nine-file edit. Each ticker now supplies
an Inputs block and calls build_all(), so the model logic lives in one place.

CONVENTIONS CARRIED FROM CLAUDE.md — do not silently change these
────────────────────────────────────────────────────────────────
 * 7-year explicit projection, keeping terminal value near ~65% of EV
 * Terminal period discounted at 6.5 years (mid-year convention)
 * Bear / Base / Bull blocks with an IF-driven consolidation row
 * Three 5x5 sensitivity tables: WACC x g, RevGrowth x EBIT margin, Beta x RFR
 * Every projected cell is a LIVE EXCEL FORMULA, never a Python-computed number
 * Forward-looking beta in the 0.9-1.4 band, NOT 5-year historical beta.
   Historical beta is inflated by run-ups and manufactures false overvaluation.
 * Three-layer zones: raw inputs -> tier blend -> risk multipliers
       zone_discount = (LT-1)/4 x 35%      applies to zone boundaries
       size_mult     = 1 - (ST-1)/4 x 0.65 applies to position size

WHAT IS DIFFERENT FROM THE HAND-BUILT TEMPLATES
───────────────────────────────────────────────
 * Reporting currency is explicit. JD and TCEHY report in CNY; the FX rate is
   an input cell so the bridge to USD/ADS is auditable, the way TSM handles NT$.
 * `other_assets` bridge line. Tencent carries a ~CNY 750B listed-investee
   portfolio that sits outside cash and that a FCF-driven DCF cannot see. It is
   an explicit, haircut input rather than something quietly folded into cash.
 * Sensitivity tables 1 and 3 are EXACT — they re-discount the actual FCF row
   at the shifted WACC rather than reusing the base-case PV. The hand-built
   versions held the explicit PV fixed, which understates the swing.
   Table 2 is a constant-rate approximation and says so on the sheet.

VERIFICATION IS NOT OPTIONAL
────────────────────────────
openpyxl writes formulas but never evaluates them, and there is no LibreOffice
on this machine, so an .xlsx straight out of this file contains zero computed
numbers. verify() replays the identical arithmetic in Python; every ticker's
build script prints it. Re-run after ANY assumption change.
"""
from dataclasses import dataclass, field
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TNR = "Times New Roman"
GREEN, YELLOW, RED, BLUE, GREY = "C6EFCE", "FFEB9C", "FFC7CE", "BDD7EE", "F2F2F2"
YEARS = ["FY+1", "FY+2", "FY+3", "FY+4", "FY+5", "FY+6", "FY+7"]
COLS = ["B", "C", "D", "E", "F", "G", "H"]
TIER_NAMES = {1: "Platform / Ecosystem", 2: "Pick & Shovel / High-Growth Infra",
              3: "Standard Growth", 4: "Mature / Defensive", 5: "Speculative / Negative DCF",
              6: "Deep Cyclical / Commodity"}

# TIER 6 IS AN EXTENSION ADDED 2026-08-22, NOT IN THE ORIGINAL CLAUDE.md TABLE.
# The five original tiers order businesses by how much ECOSYSTEM OPTIONALITY a DCF
# misses, so analyst weight rises as DCF reliability falls. A deep cyclical breaks
# that axis: the DCF is not unreliable, it is the only method that can normalise
# peak earnings, while the street is structurally the LEAST reliable input because
# analysts extrapolate the current point in the cycle. So the weighting inverts.
#     Tier 6  Deep Cyclical / Commodity   W_A/W_D = 40/60
# Use only where earnings swing with a commodity or capacity cycle (memory, energy,
# shipping, mining). It must be paired with a DCF whose TERMINAL margin is mid-cycle,
# never the current margin — that is the entire point of the tier.


# ── styling helpers ─────────────────────────────────────────────────────────
def _f(c="000000", b=False, s=10, i=False):
    return Font(name=TNR, size=s, bold=b, color=c, italic=i)


def _fill(h): return PatternFill("solid", fgColor=h)
def _bd():
    s = Side(style="thin"); return Border(left=s, right=s, top=s, bottom=s)


def title(ws, rng, text):
    a = rng.split(":")[0]; ws[a] = text
    ws[a].font = _f(b=True, s=13); ws[a].alignment = Alignment(horizontal="center")
    ws.merge_cells(rng); ws.row_dimensions[ws[a].row].height = 20


def sec(ws, rng, text):
    a = rng.split(":")[0]; ws[a] = text
    ws[a].font = _f("FFFFFF", True, 11); ws[a].fill = _fill("1F4E79")
    ws[a].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(rng); ws.row_dimensions[ws[a].row].height = 18


def hdr(cell, text=""):
    cell.value = text; cell.font = _f(b=True); cell.fill = _fill("D9E1F2")
    cell.alignment = Alignment(horizontal="center", wrap_text=True); cell.border = _bd()
    return cell


def cw(ws, ref, val, b=False, fmt=None, bg=None, al="left", col="000000", it=False, wrap=False):
    c = ws[ref]; c.value = val; c.font = _f(col, b, i=it)
    c.alignment = Alignment(horizontal=al, vertical="center", wrap_text=wrap)
    if fmt: c.number_format = fmt
    if bg: c.fill = _fill(bg)
    c.border = _bd(); return c


def note(ws, rng, text):
    a = rng.split(":")[0]; ws[a] = text
    ws[a].font = _f("595959", s=9, i=True); ws.merge_cells(rng)
    ws[a].alignment = Alignment(wrap_text=True, vertical="top")


def sheet(wb, name, widths):
    if name in wb.sheetnames: del wb[name]
    ws = wb.create_sheet(name)
    for c, w in widths.items(): ws.column_dimensions[c].width = w
    return ws


def load_hist(ticker, period="max"):
    """Daily OHLC for the Key Levels and Volatility tabs."""
    import yfinance as yf
    return yf.Ticker(ticker).history(period=period, interval="1d", auto_adjust=True)


# ── inputs ──────────────────────────────────────────────────────────────────
@dataclass
class Scenario:
    name: str
    rev_growth: list          # 7 yearly growth rates
    ebit_margin: list         # 7 yearly EBIT margins
    term_growth: float
    prob: float
    rationale: str = ""
    capex: list = None        # optional 7-year capex-%-of-revenue schedule
    da: list = None           # optional 7-year D&A-%-of-revenue schedule
    # WHY D&A CAN ALSO BE A SCHEDULE:
    # A single flat D&A % is fine when the asset base grows with revenue. It is WRONG
    # for a company in the middle of a step-change in capex, because depreciation is a
    # lagging function of PRIOR capex, not of current revenue. Alphabet is the case
    # that forced this: trailing D&A is 5.7% of revenue while capex is ~40%, so a flat
    # D&A assumption either overstates near-term FCF (if set high) or leaves the
    # terminal year reinvesting far more than it depreciates forever (if set low).
    # Roll the asset base forward by vintage and pass the resulting path here.
    # Default None keeps every existing ticker on the flat inp.da_pct.
    # WHY THIS IS PER-SCENARIO AND PER-YEAR:
    # A single flat capex % is fine for a stable compounder and WRONG for a cyclical.
    # Applying Micron's 25-28% peak-cycle capex rate to a year in which revenue has
    # halved produces NEGATIVE terminal free cash flow and therefore a negative
    # terminal value — the model's first MU run did exactly that. In reality a
    # cyclical slashes capex in a downturn. More importantly, in the TERMINAL year
    # capex must converge on D&A: steady state means reinvesting depreciation plus
    # growth, by definition. Schedules here should fade to roughly da_pct by FY+7.


@dataclass
class Inputs:
    ticker: str
    company: str
    folder: str
    asof: str
    currency: str = "USD"     # reporting currency of the financials
    fx_to_usd: float = 1.0    # 1 unit reporting ccy -> USD
    price: float = 0.0        # USD per share / ADS
    shares: float = 0.0       # billions, matching the unit `price` refers to
    rev_base: float = 0.0     # base-year revenue, reporting ccy, billions
    da_pct: float = 0.0
    capex_pct: float = 0.0
    nwc_pct: float = 0.0
    tax: float = 0.21
    cash: float = 0.0
    debt: float = 0.0
    other_assets: float = 0.0     # post-haircut non-operating assets, reporting ccy B
    other_assets_note: str = ""
    beta: float = 1.1             # FORWARD-looking
    beta_hist: float = 0.0        # what the historical beta was, for disclosure
    rfr: float = 0.042
    erp: float = 0.055
    cost_debt: float = 0.045
    scenarios: list = field(default_factory=list)
    analyst_low: float = 0.0
    analyst_mean: float = 0.0
    analyst_high: float = 0.0
    analyst_n: int = 0
    analyst_rec: str = ""
    tier: int = 3
    w_analyst: float = 0.75
    tier_note: str = ""
    st_risk: int = 3
    lt_risk: int = 3
    st_note: str = ""
    lt_note: str = ""
    full_position_pct: float = 4.0
    headline: str = ""
    hist: object = None           # yfinance daily OHLC, for Key Levels / Volatility
    events: list = field(default_factory=list)   # (date, event, impact, note)
    read: str = ""


# ── pure-Python replication of the workbook arithmetic ──────────────────────
def verify(inp: Inputs) -> dict:
    """Replay every formula the workbook contains. This is the ONLY source of
    computed numbers — openpyxl writes formulas but cannot evaluate them."""
    mcap = inp.price / inp.fx_to_usd * inp.shares          # reporting ccy, B
    net_debt = inp.debt - inp.cash
    coe = inp.rfr + inp.beta * inp.erp
    cod_at = inp.cost_debt * (1 - inp.tax)
    cap = mcap + inp.debt
    wacc = coe * (mcap / cap) + cod_at * (inp.debt / cap)

    out = {"mcap": mcap, "net_debt": net_debt, "coe": coe, "wacc": wacc,
           "ev_mkt": mcap + net_debt, "cases": {}}

    for sc in inp.scenarios:
        cx = sc.capex or [inp.capex_pct] * 7
        da = sc.da or [inp.da_pct] * 7
        rev, fcfs, revs = inp.rev_base, [], []
        for g, m, k, dk in zip(sc.rev_growth, sc.ebit_margin, cx, da):
            rev *= (1 + g)
            ebit = rev * m
            nopat = ebit * (1 - inp.tax)
            fcf = nopat + rev * dk - rev * k - rev * inp.nwc_pct
            revs.append(rev); fcfs.append(fcf)
        pv_exp = sum(f / (1 + wacc) ** (i + 0.5) for i, f in enumerate(fcfs))
        tv = fcfs[-1] * (1 + sc.term_growth) / (wacc - sc.term_growth)
        pv_tv = tv / (1 + wacc) ** 6.5
        ev = pv_exp + pv_tv
        eq = ev - net_debt + inp.other_assets
        fv = eq * inp.fx_to_usd / inp.shares
        out["cases"][sc.name] = {
            "fcf": fcfs, "rev": revs, "pv_exp": pv_exp, "tv": tv, "pv_tv": pv_tv,
            "ev": ev, "equity": eq, "fv": fv, "tv_share": pv_tv / ev,
            "upside": fv / inp.price - 1, "prob": sc.prob}

    base = out["cases"]["Base"]["fv"]
    out["fv_prob"] = sum(c["fv"] * c["prob"] for c in out["cases"].values())
    out["fair_std"] = inp.w_analyst * inp.analyst_mean + (1 - inp.w_analyst) * base
    out["zone_discount"] = (inp.lt_risk - 1) / 4 * 0.35
    out["size_mult"] = 1 - (inp.st_risk - 1) / 4 * 0.65
    out["fair_adj"] = out["fair_std"] * (1 - out["zone_discount"])
    fa = out["fair_adj"]
    out["zones"] = {"TRIM": inp.analyst_high * (1 - out["zone_discount"]),
                    "HOLD": fa, "GOOD ENTRY": fa * 0.90,
                    "ELITE BUY": fa * 0.75, "GENERATIONAL": fa * 0.60}
    out["max_pos"] = inp.full_position_pct * out["size_mult"]
    return out


# ── DCF sheet ───────────────────────────────────────────────────────────────
def _dcf_sheet(wb, inp, V):
    cur, unit = inp.currency, f"{inp.currency}B"
    ws = sheet(wb, "DCF", {"A": 36, **{c: 13 for c in "BCDEFGHIJ"}})
    title(ws, "A1:J1", f"{inp.company} ({inp.ticker}) — DCF VALUATION MODEL")
    cw(ws, "A2", f"{inp.asof}  |  spot ${inp.price:,.2f}  |  reporting currency {cur}"
       + (f"  |  FX {inp.fx_to_usd} USD per {cur}" if cur != "USD" else "")
       + "  |  all projections are live formulas", it=True, al="center")
    ws.merge_cells("A2:J2")
    cw(ws, "A3", inp.headline, it=True, al="center", wrap=True); ws.merge_cells("A3:J3")
    ws.row_dimensions[3].height = 30

    sec(ws, "A5:J5", f"MARKET DATA & KEY INPUTS   ({unit} unless noted)")
    rows = [("Share/ADS price (USD)", inp.price, "$#,##0.00", "Yellow = input, blue = formula"),
            ("Shares outstanding (B)", inp.shares, "#,##0.000", "ADS-equivalent count; market-cap identity checked"),
            (f"FX — USD per {cur}", inp.fx_to_usd, "0.0000", "Spot. Whole model runs in reporting currency."),
            (f"Market cap ({unit})", None, "#,##0", "= USD price / FX x shares"),
            (f"Total debt ({unit})", inp.debt, "#,##0", ""),
            (f"Cash & equivalents ({unit})", inp.cash, "#,##0", ""),
            (f"Net debt ({unit})", None, "#,##0", "= debt - cash. Negative means net cash."),
            (f"Other assets ({unit})", inp.other_assets, "#,##0", inp.other_assets_note or "None"),
            (f"Enterprise value, market ({unit})", None, "#,##0", "= market cap + net debt"),
            ("Tax rate", inp.tax, "0.0%", "Effective, forward-looking"),
            ("D&A as % of revenue", inp.da_pct, "0.0%", ""),
            ("Capex as % of revenue", inp.capex_pct, "0.0%",
             "DEFAULT ONLY. Each scenario below carries its own 7-year capex schedule and those "
             "override this. Terminal-year capex should converge on D&A — steady state means "
             "reinvesting depreciation plus growth."),
            ("Change in NWC as % of revenue", inp.nwc_pct, "0.0%", ""),
            (f"Base-year revenue ({unit})", inp.rev_base, "#,##0", "TTM")]
    R, r = {}, 6
    for lbl, v, fmt, cmt in rows:
        cw(ws, f"A{r}", lbl, b=True)
        R[lbl.split(" (")[0].split(" —")[0]] = r
        if v is None:
            f = {"Market cap": "=B6/B8*B7", "Net debt": "=B10-B11"}.get(
                lbl.split(" (")[0], "=B9+B12")
            cw(ws, f"B{r}", f, al="right", fmt=fmt, bg=BLUE)
        else:
            cw(ws, f"B{r}", v, al="right", fmt=fmt, bg=YELLOW)
        cw(ws, f"C{r}", cmt, it=True, wrap=True); ws.merge_cells(f"C{r}:J{r}")
        r += 1
    RB, FXR, SH, ND, TAXR = (R["Base-year revenue"], R["FX"], R["Shares outstanding"],
                             R["Net debt"], R["Tax rate"])
    OA = R["Other assets"]

    r += 1
    srow = {}
    for sc in inp.scenarios:
        sec(ws, f"A{r}:H{r}", f"{sc.name.upper()} CASE   —   probability {sc.prob:.0%},  terminal growth {sc.term_growth:.2%}")
        cw(ws, f"A{r+1}", "Year", b=True, bg="D9E1F2")
        for i, y in enumerate(YEARS): hdr(ws.cell(row=r + 1, column=2 + i), y)
        cw(ws, f"A{r+2}", "Revenue growth", b=True)
        cw(ws, f"A{r+3}", "EBIT margin", b=True)
        cw(ws, f"A{r+4}", "Capex % of revenue", b=True)
        cw(ws, f"A{r+5}", "D&A % of revenue", b=True)
        cxs = sc.capex or [inp.capex_pct] * 7
        das = sc.da or [inp.da_pct] * 7
        for i, c in enumerate(COLS):
            cw(ws, f"{c}{r+2}", sc.rev_growth[i], al="right", fmt="0.0%", bg=YELLOW)
            cw(ws, f"{c}{r+3}", sc.ebit_margin[i], al="right", fmt="0.0%", bg=YELLOW)
            cw(ws, f"{c}{r+4}", cxs[i], al="right", fmt="0.0%", bg=YELLOW)
            cw(ws, f"{c}{r+5}", das[i], al="right", fmt="0.0%", bg=YELLOW)
        note(ws, f"A{r+6}:J{r+6}", sc.rationale)
        ws.row_dimensions[r + 6].height = 26
        srow[sc.name] = r + 2
        r += 8

    names = [s.name for s in inp.scenarios]
    sec(ws, f"A{r}:H{r}", "SELECTED CASE")
    cw(ws, f"A{r+1}", "Active scenario  (type Bear / Base / Bull)", b=True)
    cw(ws, f"B{r+1}", "Base", al="center", bg=YELLOW, b=True)
    SEL = r + 1
    cw(ws, f"A{r+2}", "Year", b=True, bg="D9E1F2")
    for i, y in enumerate(YEARS): hdr(ws.cell(row=r + 2, column=2 + i), y)
    cw(ws, f"A{r+3}", "Revenue growth (selected)", b=True)
    cw(ws, f"A{r+4}", "EBIT margin (selected)", b=True)
    cw(ws, f"A{r+5}", "Capex % of revenue (selected)", b=True)
    cw(ws, f"A{r+6}", "D&A % of revenue (selected)", b=True)
    for i, c in enumerate(COLS):
        for off, nm in ((3, 0), (4, 1), (5, 2), (6, 3)):
            f = (f'=IF($B${SEL}="{names[0]}",{c}{srow[names[0]]+nm},'
                 f'IF($B${SEL}="{names[1]}",{c}{srow[names[1]]+nm},{c}{srow[names[2]]+nm}))')
            cw(ws, f"{c}{r+off}", f, al="right", fmt="0.0%", bg=BLUE)
    tg = (f'=IF($B${SEL}="{names[0]}",{inp.scenarios[0].term_growth},'
          f'IF($B${SEL}="{names[1]}",{inp.scenarios[1].term_growth},{inp.scenarios[2].term_growth}))')
    cw(ws, f"A{r+7}", "Terminal growth (selected)", b=True)
    cw(ws, f"B{r+7}", tg, al="right", fmt="0.00%", bg=BLUE)
    cw(ws, f"A{r+8}", "WACC (from WACC tab)", b=True)
    cw(ws, f"B{r+8}", "=WACC!B18", al="right", fmt="0.00%", bg=BLUE)
    GROW, MARG, CAPX, DAR, TG, W = r + 3, r + 4, r + 5, r + 6, r + 7, r + 8
    r += 10

    sec(ws, f"A{r}:H{r}", f"FREE CASH FLOW BUILD  ({unit})")
    cw(ws, f"A{r+1}", "", bg="D9E1F2")
    for i, y in enumerate(YEARS): hdr(ws.cell(row=r + 1, column=2 + i), y)
    b = r + 2
    lines = [("Revenue", lambda c, i: (f"=$B${RB}*(1+{c}{GROW})" if i == 0
                                       else f"={COLS[i-1]}{b}*(1+{c}{GROW})")),
             ("EBIT", lambda c, i: f"={c}{b}*{c}{MARG}"),
             ("Less: tax", lambda c, i: f"=-{c}{b+1}*$B${TAXR}"),
             ("NOPAT", lambda c, i: f"={c}{b+1}+{c}{b+2}"),
             ("Plus: D&A", lambda c, i: f"={c}{b}*{c}{DAR}"),
             ("Less: capex", lambda c, i: f"=-{c}{b}*{c}{CAPX}"),
             ("Less: change in NWC", lambda c, i: f"=-{c}{b}*$B${R['Change in NWC as % of revenue']}"),
             ("FREE CASH FLOW", lambda c, i: f"={c}{b+3}+{c}{b+4}+{c}{b+5}+{c}{b+6}")]
    for j, (lbl, fn) in enumerate(lines):
        rr = b + j
        cw(ws, f"A{rr}", lbl, b=lbl in ("FREE CASH FLOW", "NOPAT", "Revenue"))
        for i, c in enumerate(COLS):
            cw(ws, f"{c}{rr}", fn(c, i), al="right", fmt="#,##0",
               bg=GREEN if lbl == "FREE CASH FLOW" else None,
               b=lbl == "FREE CASH FLOW")
    FCF = b + 7
    r = b + 9

    sec(ws, f"A{r}:H{r}", f"DISCOUNTING  ({unit})")
    cw(ws, f"A{r+1}", "", bg="D9E1F2")
    for i, y in enumerate(YEARS): hdr(ws.cell(row=r + 1, column=2 + i), y)
    cw(ws, f"A{r+2}", "Discount factor (mid-year)", b=True)
    cw(ws, f"A{r+3}", "PV of FCF", b=True)
    for i, c in enumerate(COLS):
        cw(ws, f"{c}{r+2}", f"=1/(1+$B${W})^({i}+0.5)", al="right", fmt="0.0000")
        cw(ws, f"{c}{r+3}", f"={c}{FCF}*{c}{r+2}", al="right", fmt="#,##0")
    PVR = r + 3
    r += 5

    sec(ws, f"A{r}:H{r}", "VALUATION BRIDGE")
    items = [("Sum of PV of explicit FCF", f"=SUM(B{PVR}:H{PVR})", "#,##0"),
             ("Terminal FCF (year 8)", f"=H{FCF}*(1+$B${TG})", "#,##0"),
             ("Terminal value (Gordon)", f"=B{r+2}/($B${W}-$B${TG})", "#,##0"),
             ("PV of terminal value", f"=B{r+3}/(1+$B${W})^6.5", "#,##0"),
             ("ENTERPRISE VALUE", f"=B{r+1}+B{r+4}", "#,##0"),
             ("Less: net debt", f"=-$B${ND}", "#,##0"),
             ("Plus: other assets", f"=$B${OA}", "#,##0"),
             (f"Equity value ({unit})", f"=B{r+5}+B{r+6}+B{r+7}", "#,##0"),
             ("Equity value (USD B)", f"=B{r+8}*$B${FXR}", "#,##0"),
             ("FAIR VALUE PER SHARE (USD)", f"=B{r+9}/$B${SH}", "$#,##0.00"),
             ("Current price (USD)", f"=$B${R['Share/ADS price']}", "$#,##0.00"),
             ("UPSIDE / (DOWNSIDE)", f"=B{r+10}/B{r+11}-1", "+0.0%;(0.0%);-")]
    for j, (lbl, f, fmt) in enumerate(items):
        rr = r + 1 + j
        key = lbl.isupper()
        cw(ws, f"A{rr}", lbl, b=key)
        cw(ws, f"B{rr}", f, al="right", b=key, fmt=fmt,
           bg=GREEN if lbl.startswith(("FAIR VALUE", "UPSIDE")) else (BLUE if key else None))
    TVPV, EVROW = r + 4, r + 5
    r += 14
    cw(ws, f"A{r}", "Terminal value as % of EV", b=True)
    cw(ws, f"B{r}", f"=B{TVPV}/B{EVROW}", al="right", fmt="0.0%", bg=YELLOW)
    cw(ws, f"C{r}", "Above ~70% and the model is mostly a guess about the far future. "
       "The 7-year explicit window exists to hold this near 65%.", it=True, wrap=True)
    ws.merge_cells(f"C{r}:J{r}")
    r += 3

    # ---- Sensitivity 1: WACC x terminal growth (EXACT) --------------------
    def fv_at(wacc_expr, tg_expr):
        """Exact fair value: re-discount the real FCF row at a shifted WACC."""
        terms = "+".join(f"{c}{FCF}/(1+{wacc_expr})^{i + 0.5}" for i, c in enumerate(COLS))
        tvp = f"H{FCF}*(1+{tg_expr})/(({wacc_expr})-({tg_expr}))/(1+{wacc_expr})^6.5"
        return f"=(({terms})+{tvp}-$B${ND}+$B${OA})*$B${FXR}/$B${SH}"

    sec(ws, f"A{r}:F{r}", "SENSITIVITY 1 — WACC  x  TERMINAL GROWTH      (fair value, USD/share)")
    waccs, tgs = [-0.02, -0.01, 0, 0.01, 0.02], [-0.01, -0.005, 0, 0.005, 0.01]
    hdr(ws.cell(row=r + 1, column=1), "WACC \\ g")
    for i, t in enumerate(tgs):
        c = hdr(ws.cell(row=r + 1, column=2 + i))
        c.value = f"=$B${TG}+{t}"; c.number_format = "0.00%"
    for j, wv in enumerate(waccs):
        rr = r + 2 + j
        cw(ws, f"A{rr}", f"=$B${W}+{wv}", al="right", fmt="0.00%", b=True, bg="D9E1F2")
        for i, t in enumerate(tgs):
            cw(ws, f"{COLS[i]}{rr}", fv_at(f"$B${W}+{wv}", f"$B${TG}+{t}"),
               al="right", fmt="$#,##0.00", bg=GREY if (wv == 0 and t == 0) else None)
    note(ws, f"A{r+7}:J{r+8}",
         "EXACT — each cell re-discounts the actual FCF row at the shifted WACC rather than reusing "
         "the base-case PV, so it captures the full swing. Grey cell reproduces the base case.")
    r += 10

    # ---- Sensitivity 2: revenue growth x EBIT margin (constant-rate) ------
    sec(ws, f"A{r}:F{r}", "SENSITIVITY 2 — REVENUE GROWTH  x  EBIT MARGIN      (fair value, USD/share)")
    base_sc = [s for s in inp.scenarios if s.name == "Base"][0]
    g0 = sum(base_sc.rev_growth) / 7
    m0 = sum(base_sc.ebit_margin) / 7
    avg_capex = f"{sum(base_sc.capex or [inp.capex_pct] * 7) / 7:.6f}"
    avg_da = f"{sum(base_sc.da or [inp.da_pct] * 7) / 7:.6f}"
    cw(ws, f"A{r+1}", "Anchor: average growth", b=True); cw(ws, f"B{r+1}", g0, fmt="0.0%", al="right", bg=YELLOW)
    cw(ws, f"C{r+1}", "Anchor: average EBIT margin", b=True); cw(ws, f"D{r+1}", m0, fmt="0.0%", al="right", bg=YELLOW)
    GA, MA = r + 1, r + 1
    r += 2
    gs, ms = [-0.03, -0.015, 0, 0.015, 0.03], [-0.04, -0.02, 0, 0.02, 0.04]
    hdr(ws.cell(row=r, column=1), "growth \\ margin")
    for i, mv in enumerate(ms):
        c = hdr(ws.cell(row=r, column=2 + i)); c.value = f"=$D${MA}+{mv}"; c.number_format = "0.0%"
    for j, gv in enumerate(gs):
        rr = r + 1 + j
        cw(ws, f"A{rr}", f"=$B${GA}+{gv}", al="right", fmt="0.0%", b=True, bg="D9E1F2")
        for i, mv in enumerate(ms):
            g = f"($B${GA}+{gv})"; m = f"($D${MA}+{mv})"
            K = (f"({m}*(1-$B${TAXR})+{avg_da}-{avg_capex}"
                 f"-$B${R['Change in NWC as % of revenue']})")
            terms = "+".join(f"(1+{g})^{t}/(1+$B${W})^{t - 0.5}" for t in range(1, 8))
            tvp = f"(1+{g})^7*(1+$B${TG})/($B${W}-$B${TG})/(1+$B${W})^6.5"
            cw(ws, f"{COLS[i]}{rr}",
               f"=($B${RB}*{K}*(({terms})+{tvp})-$B${ND}+$B${OA})*$B${FXR}/$B${SH}",
               al="right", fmt="$#,##0.00", bg=GREY if (gv == 0 and mv == 0) else None)
    note(ws, f"A{r+6}:J{r+8}",
         "APPROXIMATION — unlike tables 1 and 3 this one holds growth and margin CONSTANT across all "
         "seven years, anchored on the base case averages shown above. The grey centre cell will "
         "therefore not exactly equal the headline fair value whenever the base case ramps or fades "
         "its assumptions. Read this table for the SHAPE of the sensitivity, not the level.")
    r += 10

    # ---- Sensitivity 3: beta x risk-free rate (EXACT) ---------------------
    sec(ws, f"A{r}:F{r}", "SENSITIVITY 3 — BETA  x  RISK-FREE RATE      (fair value, USD/share)")
    betas, rfrs = [-0.2, -0.1, 0, 0.1, 0.2], [-0.01, -0.005, 0, 0.005, 0.01]
    hdr(ws.cell(row=r + 1, column=1), "beta \\ rf")
    for i, rv in enumerate(rfrs):
        c = hdr(ws.cell(row=r + 1, column=2 + i)); c.value = f"=WACC!$B$4+{rv}"; c.number_format = "0.00%"
    for j, bv in enumerate(betas):
        rr = r + 2 + j
        cw(ws, f"A{rr}", f"=WACC!$B$6+{bv}", al="right", fmt="0.00", b=True, bg="D9E1F2")
        for i, rv in enumerate(rfrs):
            wexpr = (f"((WACC!$B$4+{rv})+(WACC!$B$6+{bv})*WACC!$B$5)*(WACC!$B$15/WACC!$B$17)"
                     f"+WACC!$B$12*(WACC!$B$16/WACC!$B$17)")
            cw(ws, f"{COLS[i]}{rr}", fv_at(wexpr, f"$B${TG}"),
               al="right", fmt="$#,##0.00", bg=GREY if (bv == 0 and rv == 0) else None)
    note(ws, f"A{r+8}:J{r+10}",
         f"EXACT. Beta here is FORWARD-LOOKING, not historical. {inp.ticker}'s trailing 5-year beta is "
         f"{inp.beta_hist:.2f}; this model uses {inp.beta:.2f}. Per CLAUDE.md, historical beta is "
         "inflated by past run-ups and manufactures false overvaluation, so it is held inside the "
         "0.9-1.4 band. This table shows exactly what that choice is worth.")
    return R, W


# ── WACC sheet ──────────────────────────────────────────────────────────────
def _wacc_sheet(wb, inp, V, R):
    unit = f"{inp.currency}B"
    ws = sheet(wb, "WACC", {"A": 34, "B": 15, "C": 68})
    title(ws, "A1:C1", f"{inp.ticker} — COST OF CAPITAL")
    cw(ws, "A2", f"{inp.asof}  |  computed WACC {V['wacc']:.2%}", it=True, al="center")
    ws.merge_cells("A2:C2")
    sec(ws, "A3:C3", "COST OF EQUITY  (CAPM)")
    rows = [(4, "Risk-free rate", inp.rfr, "0.00%", "10-year Treasury"),
            (5, "Equity risk premium", inp.erp, "0.00%",
             "4.8% mature-market ERP. This is deliberately NOT the 5.5% textbook figure — the "
             "implied US ERP has run 4.0-4.6% in recent years, and using 5.5% quietly depresses "
             "every DCF in the book by ~10% and makes the whole watchlist look overvalued. For "
             "China ADRs a country risk premium is ADDED here rather than fudged into beta, "
             "because country risk is not co-movement risk and beta cannot represent it."),
            (6, "Beta — FORWARD-LOOKING", inp.beta, "0.00",
             f"NOT the {inp.beta_hist:.2f} trailing 5-year beta. Historical beta is inflated by "
             f"run-ups and manufactures false overvaluation; CLAUDE.md pins this to the 0.9-1.4 band. "
             f"Sensitivity 3 on the DCF tab prices this choice."),
            (7, "Cost of equity", "=B4+B6*B5", "0.00%", "rf + beta x ERP")]
    for rr, l, v, fmt, n in rows:
        cw(ws, f"A{rr}", l, b=True)
        cw(ws, f"B{rr}", v, al="right", fmt=fmt, bg=BLUE if isinstance(v, str) else YELLOW,
           b=isinstance(v, str))
        cw(ws, f"C{rr}", n, wrap=True, it=True)
    ws.row_dimensions[6].height = 58
    sec(ws, "A9:C9", "COST OF DEBT")
    for rr, l, v, fmt, n in [(10, "Pre-tax cost of debt", inp.cost_debt, "0.00%", "Blended marginal borrowing rate"),
                             (11, "Tax rate", inp.tax, "0.0%", "Effective, forward-looking"),
                             (12, "After-tax cost of debt", "=B10*(1-B11)", "0.00%", "")]:
        cw(ws, f"A{rr}", l, b=True)
        cw(ws, f"B{rr}", v, al="right", fmt=fmt, bg=BLUE if isinstance(v, str) else YELLOW)
        cw(ws, f"C{rr}", n, wrap=True, it=True)
    sec(ws, "A14:C14", f"CAPITAL STRUCTURE  ({unit}, market values)")
    for rr, l, v, fmt in [(15, "Market cap (equity)", f"=DCF!B{R['Market cap']}", "#,##0"),
                          (16, "Total debt", f"=DCF!B{R['Total debt']}", "#,##0"),
                          (17, "Total capital", "=B15+B16", "#,##0"),
                          (18, "WACC", "=B7*(B15/B17)+B12*(B16/B17)", "0.00%")]:
        key = l == "WACC"
        cw(ws, f"A{rr}", l, b=key)
        cw(ws, f"B{rr}", v, al="right", fmt=fmt, b=key, bg=GREEN if key else BLUE)
    cw(ws, "C18", f"Feeds the DCF tab. Python check: {V['wacc']:.4%}", it=True, wrap=True)
    note(ws, "A20:C23",
         "Weights are market-value based, so WACC moves with the share price — re-open this tab after "
         "a large move. Sensitivity 3 on the DCF tab varies beta and the risk-free rate together, "
         "which is the honest way to see how much of the valuation is a discount-rate artefact "
         "rather than a cash-flow view.")
    return ws


# ── Analyst Targets sheet ───────────────────────────────────────────────────
def _analyst_sheet(wb, inp, V):
    ws = sheet(wb, "Analyst Targets", {"A": 32, "B": 15, "C": 13, "D": 13, "E": 13, "F": 58})
    title(ws, "A1:F1", f"{inp.ticker} — ANALYST TARGETS & BLEND SENSITIVITY")
    cw(ws, "A2", f"{inp.asof}  |  spot ${inp.price:,.2f}  |  {inp.analyst_n} covering analysts  "
       f"|  consensus {inp.analyst_rec.replace('_', ' ').upper()}", it=True, al="center")
    ws.merge_cells("A2:F2")

    sec(ws, "A4:F4", "STREET TARGETS")
    for i, h in enumerate(["Target", "Price", "vs Spot", "", "", "Note"]):
        hdr(ws.cell(row=5, column=1 + i), h)
    for j, (l, v, n) in enumerate([
            ("Low", inp.analyst_low, "Most bearish covering analyst"),
            ("Mean (consensus)", inp.analyst_mean, "The analyst side of the blend"),
            ("High", inp.analyst_high, "TRIM anchor before risk adjustment")]):
        rr = 6 + j; key = "Mean" in l
        cw(ws, f"A{rr}", l, b=key)
        cw(ws, f"B{rr}", round(v, 2), fmt="$#,##0.00", al="right", b=key, bg=BLUE if key else None)
        cw(ws, f"C{rr}", f"=B{rr}/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"D{rr}", ""); cw(ws, f"E{rr}", ""); cw(ws, f"F{rr}", n, wrap=True)

    sec(ws, "A10:F10", "DCF OUTPUT  (from the DCF tab, verified in Python)")
    for i, h in enumerate(["Case", "Fair value", "vs Spot", "Prob.", "TV % of EV", "Rationale"]):
        hdr(ws.cell(row=11, column=1 + i), h)
    r = 12
    for sc in inp.scenarios:
        c = V["cases"][sc.name]; key = sc.name == "Base"
        cw(ws, f"A{r}", sc.name, b=key)
        cw(ws, f"B{r}", round(c["fv"], 2), fmt="$#,##0.00", al="right", b=key,
           bg=BLUE if key else None)
        cw(ws, f"C{r}", f"=B{r}/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"D{r}", sc.prob, fmt="0%", al="center")
        cw(ws, f"E{r}", round(c["tv_share"], 4), fmt="0.0%", al="center",
           bg=RED if c["tv_share"] > 0.70 else None)
        cw(ws, f"F{r}", sc.rationale, wrap=True); ws.row_dimensions[r].height = 40
        r += 1
    cw(ws, f"A{r}", "Probability-weighted", b=True)
    cw(ws, f"B{r}", round(V["fv_prob"], 2), fmt="$#,##0.00", al="right", b=True, bg=YELLOW)
    cw(ws, f"C{r}", f"=B{r}/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right", b=True)
    for c in "DE": cw(ws, f"{c}{r}", "")
    cw(ws, f"F{r}", "Shown for context only. The blend below uses the BASE case, per convention — "
       "the probability weights are a judgment layer on top of judgment.", wrap=True)
    r += 2

    sec(ws, f"A{r}:F{r}", "BLEND SENSITIVITY — fair value at every analyst/DCF ratio")
    for i, h in enumerate(["Blend (Analyst / DCF)", "Fair value", "vs Spot", "Risk-adj", "vs Spot", "Note"]):
        hdr(ws.cell(row=r + 1, column=1 + i), h)
    base = V["cases"]["Base"]["fv"]; zd = V["zone_discount"]
    rr = r + 2
    for wa in [1.00, 0.85, 0.80, 0.75, 0.60, 0.50, 0.25, 0.00]:
        fs = wa * inp.analyst_mean + (1 - wa) * base
        key = abs(wa - inp.w_analyst) < 1e-9
        cw(ws, f"A{rr}", f"{wa*100:.0f} / {(1-wa)*100:.0f}", b=key, al="center",
           bg=GREEN if key else None)
        cw(ws, f"B{rr}", round(fs, 2), fmt="$#,##0.00", al="right", b=key)
        cw(ws, f"C{rr}", f"=B{rr}/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"D{rr}", round(fs * (1 - zd), 2), fmt="$#,##0.00", al="right", b=key)
        cw(ws, f"E{rr}", f"=D{rr}/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"F{rr}", "<-- THIS MODEL" if key else
           ("Pure DCF" if wa == 0 else ("Pure street" if wa == 1 else "")), wrap=True)
        rr += 1
    note(ws, f"A{rr+1}:F{rr+4}",
         f"The blend ratio is the single biggest swing factor in the whole model — this table exists "
         f"so that choice is visible rather than buried. Spread between pure street "
         f"(${inp.analyst_mean:,.2f}) and pure DCF (${base:,.2f}) is "
         f"{abs(inp.analyst_mean - base) / max(inp.price, 1e-9):.0%} of spot. "
         + ("A wide spread means the two methods disagree fundamentally; treat the blended number as "
            "a midpoint of an argument, not a measurement."
            if abs(inp.analyst_mean - base) / max(inp.price, 1e-9) > 0.35 else
            "The two methods broadly agree, which is the case where the blended number is most trustworthy."))
    return ws


# ── Buying Entries sheet ────────────────────────────────────────────────────
def _entries_sheet(wb, inp, V):
    ws = sheet(wb, "Buying Entries", {"A": 32, "B": 16, "C": 13, "D": 13, "E": 16, "F": 56})
    zd, sm, fa, fs = V["zone_discount"], V["size_mult"], V["fair_adj"], V["fair_std"]
    base = V["cases"]["Base"]["fv"]
    title(ws, "A1:F1", f"{inp.company} ({inp.ticker}) — BUYING ENTRY PLAN")
    cw(ws, "A2", f"{inp.asof}  |  spot ${inp.price:,.2f}  |  Tier {inp.tier} — {TIER_NAMES[inp.tier]}  "
       f"|  {inp.w_analyst*100:.0f}% Analyst / {(1-inp.w_analyst)*100:.0f}% DCF  |  risk-adjusted",
       it=True, al="center")
    ws.merge_cells("A2:F2")

    sec(ws, "A4:F4", "LAYER 1 — RAW VALUATION INPUTS")
    for i, h in enumerate(["Input", "Value", "vs Spot", "Source", "Weight", "Note"]):
        hdr(ws.cell(row=5, column=1 + i), h)
    L1 = [("Analyst Low", inp.analyst_low, f"{inp.analyst_n}-analyst poll", "—", "Most bearish covering analyst"),
          ("Analyst Mean", inp.analyst_mean, f"{inp.analyst_n}-analyst poll", f"{inp.w_analyst*100:.0f}%", "Analyst side of the blend"),
          ("Analyst High", inp.analyst_high, f"{inp.analyst_n}-analyst poll", "—", "TRIM anchor"),
          ("DCF Bear", V["cases"]["Bear"]["fv"], "DCF tab, case 1", "—", inp.scenarios[0].rationale[:90]),
          ("DCF Base", base, "DCF tab, case 2", f"{(1-inp.w_analyst)*100:.0f}%", "DCF side of the blend"),
          ("DCF Bull", V["cases"]["Bull"]["fv"], "DCF tab, case 3", "—", inp.scenarios[2].rationale[:90])]
    r = 6
    for lbl, val, src, w, cmt in L1:
        key = w != "—"
        cw(ws, f"A{r}", lbl, b=key)
        cw(ws, f"B{r}", round(val, 2), fmt="$#,##0.00", al="right", b=key, bg=BLUE if key else None)
        cw(ws, f"C{r}", f"=B{r}/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"D{r}", src, al="center"); cw(ws, f"E{r}", w, al="center", b=key)
        cw(ws, f"F{r}", cmt, wrap=True); r += 1

    sec(ws, "A13:F13", "LAYER 2 — TIER BLEND")
    for i, h in enumerate(["Item", "Value", "", "", "", "Reasoning"]):
        hdr(ws.cell(row=14, column=1 + i), h)
    cw(ws, "A15", "Tier assigned", b=True)
    cw(ws, "B15", f"Tier {inp.tier} — {TIER_NAMES[inp.tier]}", al="center", b=True, bg=BLUE)
    for c in "CDE": cw(ws, f"{c}15", "")
    cw(ws, "F15", inp.tier_note, wrap=True); ws.row_dimensions[15].height = 92
    cw(ws, "A16", "Blend ratio", b=True)
    cw(ws, "B16", f"{inp.w_analyst*100:.0f}% Analyst / {(1-inp.w_analyst)*100:.0f}% DCF", al="center")
    for c in "CDEF": cw(ws, f"{c}16", "")
    cw(ws, "A17", "STANDARD FAIR VALUE", b=True)
    cw(ws, "B17", round(fs, 2), fmt="$#,##0.00", al="right", b=True, bg=GREEN)
    cw(ws, "C17", f"=B17/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right", b=True)
    for c in "DE": cw(ws, f"{c}17", "")
    cw(ws, "F17", f"= {inp.w_analyst:.2f} x ${inp.analyst_mean:,.2f} + "
       f"{1-inp.w_analyst:.2f} x ${base:,.2f}", wrap=True)

    sec(ws, "A19:F19", "LAYER 3 — RISK ADJUSTMENT")
    for i, h in enumerate(["Risk dimension", "Score (1-5)", "Multiplier", "Effect", "", "Drivers"]):
        hdr(ws.cell(row=20, column=1 + i), h)
    for rr, l, score, mult, eff, drv in [
            (21, "Short-Term Risk", inp.st_risk, f"{sm:.4f}", "Position size", inp.st_note),
            (22, "Long-Term Risk", inp.lt_risk, f"{zd:.1%}", "Zone discount", inp.lt_note)]:
        cw(ws, f"A{rr}", l, b=True)
        cw(ws, f"B{rr}", score, al="center", b=True,
           bg=GREEN if score <= 2 else (YELLOW if score == 3 else RED))
        cw(ws, f"C{rr}", mult, al="right"); cw(ws, f"D{rr}", eff, al="center")
        cw(ws, f"E{rr}", ""); cw(ws, f"F{rr}", drv, wrap=True)
        ws.row_dimensions[rr].height = 78
    cw(ws, "A24", "RISK-ADJUSTED FAIR VALUE (HOLD)", b=True)
    cw(ws, "B24", round(fa, 2), fmt="$#,##0.00", al="right", b=True, bg=BLUE)
    cw(ws, "C24", f"=B24/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right", b=True)
    for c in "DE": cw(ws, f"{c}24", "")
    cw(ws, "F24", f"= ${fs:,.2f} x (1 - {zd:.1%})", wrap=True)

    sec(ws, "A26:F26", "OPERATIVE ZONE LADDER  (risk-adjusted)")
    for i, h in enumerate(["Zone", "Price", "vs Spot", "Distance", "Action", "Read"]):
        hdr(ws.cell(row=27, column=1 + i), h)
    Z = V["zones"]
    ladder = [("TRIM", Z["TRIM"], RED, "Sell into strength", "Analyst high, risk-adjusted."),
              ("HOLD / FAIR VALUE", Z["HOLD"], YELLOW, "Do nothing", "Blended fair value after the risk discount."),
              ("GOOD ENTRY", Z["GOOD ENTRY"], GREEN, "Start scaling in", "10% below fair. First tranche only."),
              ("ELITE BUY", Z["ELITE BUY"], GREEN, "Core position", "25% below fair."),
              ("GENERATIONAL", Z["GENERATIONAL"], GREEN, "Back up the truck", "40% below fair. Needs a genuine shock.")]
    r = 28
    for lbl, px, colour, act, rd in ladder:
        cw(ws, f"A{r}", lbl, b=True)
        cw(ws, f"B{r}", round(px, 2), fmt="$#,##0.00", al="right", b=True, bg=colour)
        cw(ws, f"C{r}", f"=B{r}/{inp.price}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"D{r}", f"=B{r}-{inp.price}", fmt="$+#,##0.00;($#,##0.00)", al="right")
        cw(ws, f"E{r}", act, al="center"); cw(ws, f"F{r}", rd, wrap=True); r += 1

    sec(ws, "A34:F34", "POSITION SIZING")
    for i, h in enumerate(["Item", "Value", "", "", "", "Note"]):
        hdr(ws.cell(row=35, column=1 + i), h)
    for j, (l, v, n) in enumerate([
            ("Standard full position", f"{inp.full_position_pct:.1f}%", f"House convention for a Tier {inp.tier} name"),
            (f"Size multiplier (ST risk {inp.st_risk})", f"{sm:.4f}", f"= 1 - ({inp.st_risk}-1)/4 x 0.65"),
            ("ADJUSTED MAX POSITION", f"{V['max_pos']:.2f}%", "Cap here even at ELITE BUY prices"),
            ("Suggested first tranche", f"{V['max_pos']/3:.2f}%", "One third, only at GOOD ENTRY or below")]):
        rr = 36 + j; key = l.isupper()
        cw(ws, f"A{rr}", l, b=key)
        cw(ws, f"B{rr}", v, al="right", b=key, bg=BLUE if key else None)
        for c in "CDE": cw(ws, f"{c}{rr}", "")
        cw(ws, f"F{rr}", n, wrap=True)

    sec(ws, "A41:F41", "CURRENT READ")
    note(ws, "A42:F49", inp.read)
    return ws


# ── Key Levels sheet (weekly technicals, computed from real price history) ──
def _levels_sheet(wb, inp, V):
    import numpy as np, pandas as pd
    h = inp.hist
    ws = sheet(wb, "Key Levels", {"A": 30, "B": 14, "C": 13, "D": 13, "E": 14, "F": 54})
    title(ws, "A1:F1", f"{inp.ticker} — KEY LEVELS  (weekly chart)")
    if h is None or len(h) < 60:
        cw(ws, "A3", "No price history supplied — Key Levels not built.", it=True)
        return ws, {}

    close = h["Close"].dropna()
    px = float(close.iloc[-1])
    wk = close.resample("W").last().dropna()
    yr = close.iloc[-252:] if len(close) >= 252 else close
    hi52, lo52 = float(yr.max()), float(yr.min())
    mas = {f"{n}W MA": float(wk.rolling(n).mean().iloc[-1]) for n in (10, 20, 50)
           if len(wk) >= n}
    mas.update({f"{n}D MA": float(close.rolling(n).mean().iloc[-1]) for n in (50, 200)
                if len(close) >= n})

    # swing pivots on the weekly series: a bar higher/lower than 3 bars each side
    w = wk.iloc[-160:] if len(wk) > 160 else wk
    piv_hi = [float(w.iloc[i]) for i in range(3, len(w) - 3)
              if w.iloc[i] == w.iloc[i - 3:i + 4].max()]
    piv_lo = [float(w.iloc[i]) for i in range(3, len(w) - 3)
              if w.iloc[i] == w.iloc[i - 3:i + 4].min()]

    def cluster(vals, tol=0.025):
        """Collapse pivots within tol of each other — repeated touches are one level."""
        out = []
        for v in sorted(vals):
            if out and abs(v - out[-1][0] / out[-1][1]) / v < tol:
                out[-1][0] += v; out[-1][1] += 1
            else:
                out.append([v, 1])
        return sorted(((s / n, n) for s, n in out), key=lambda x: -x[1])

    sup = [(p, n) for p, n in cluster(piv_lo + [lo52]) if p < px * 0.995]
    res = [(p, n) for p, n in cluster(piv_hi + [hi52]) if p > px * 1.005]
    sup = sorted(sup, key=lambda x: -x[0])[:5]
    res = sorted(res, key=lambda x: x[0])[:5]

    sec(ws, "A3:F3", "PRICE OVERVIEW & TREND")
    trend = ("UPTREND" if all(px > v for k, v in mas.items() if "MA" in k)
             else "DOWNTREND" if all(px < v for k, v in mas.items() if "MA" in k)
             else "MIXED / RANGE")
    ov = [("Spot", px, "$#,##0.00", ""),
          ("52-week high", hi52, "$#,##0.00", f"{px/hi52-1:+.1%} from spot"),
          ("52-week low", lo52, "$#,##0.00", f"{px/lo52-1:+.1%} from spot"),
          ("Position in 52w range", (px - lo52) / (hi52 - lo52), "0.0%",
           "0% = at the low, 100% = at the high"),
          ("Trend read", trend, None, "Based on spot vs every MA below")]
    r = 4
    for l, v, fmt, n in ov:
        cw(ws, f"A{r}", l, b=True)
        cw(ws, f"B{r}", round(v, 4) if isinstance(v, float) else v, fmt=fmt, al="right", b=True,
           bg=BLUE if l == "Trend read" else None)
        cw(ws, f"C{r}", n, it=True); ws.merge_cells(f"C{r}:F{r}")
        r += 1

    r += 1
    sec(ws, f"A{r}:F{r}", "MOVING AVERAGES")
    for i, hh in enumerate(["MA", "Level", "vs Spot", "Distance", "Side", "Read"]):
        hdr(ws.cell(row=r + 1, column=1 + i), hh)
    r += 2
    for k, v in sorted(mas.items(), key=lambda x: -x[1]):
        above = px > v
        cw(ws, f"A{r}", k, b=True)
        cw(ws, f"B{r}", round(v, 2), fmt="$#,##0.00", al="right")
        cw(ws, f"C{r}", f"=B{r}/{px}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"D{r}", f"=B{r}-{px}", fmt="$+#,##0.00;($#,##0.00)", al="right")
        cw(ws, f"E{r}", "support" if above else "resistance", al="center",
           bg=GREEN if above else RED)
        cw(ws, f"F{r}", "Price is above — this MA acts as support." if above
           else "Price is below — this MA is overhead resistance.", wrap=True)
        r += 1

    r += 1
    sec(ws, f"A{r}:F{r}", "SUPPORT LEVELS  (weekly swing pivots, clustered)")
    for i, hh in enumerate(["Level", "Price", "vs Spot", "Touches", "Strength", "Read"]):
        hdr(ws.cell(row=r + 1, column=1 + i), hh)
    r += 2
    for j, (p, n) in enumerate(sup):
        cw(ws, f"A{r}", f"S{j+1}", b=True)
        cw(ws, f"B{r}", round(p, 2), fmt="$#,##0.00", al="right", b=True, bg=GREEN)
        cw(ws, f"C{r}", f"=B{r}/{px}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"D{r}", n, al="center")
        cw(ws, f"E{r}", "major" if n >= 3 else ("moderate" if n == 2 else "minor"), al="center")
        cw(ws, f"F{r}", f"{n} weekly pivot{'s' if n > 1 else ''} clustered here. "
           + ("Repeated touches make this a real shelf." if n >= 3 else
              "Single touch — treat as a soft level."), wrap=True)
        r += 1
    if not sup:
        cw(ws, f"A{r}", "None below spot in the sampled window", it=True); r += 1

    r += 1
    sec(ws, f"A{r}:F{r}", "RESISTANCE LEVELS  (weekly swing pivots, clustered)")
    for i, hh in enumerate(["Level", "Price", "vs Spot", "Touches", "Strength", "Read"]):
        hdr(ws.cell(row=r + 1, column=1 + i), hh)
    r += 2
    for j, (p, n) in enumerate(res):
        cw(ws, f"A{r}", f"R{j+1}", b=True)
        cw(ws, f"B{r}", round(p, 2), fmt="$#,##0.00", al="right", b=True, bg=RED)
        cw(ws, f"C{r}", f"=B{r}/{px}-1", fmt="+0.0%;(0.0%);-", al="right")
        cw(ws, f"D{r}", n, al="center")
        cw(ws, f"E{r}", "major" if n >= 3 else ("moderate" if n == 2 else "minor"), al="center")
        cw(ws, f"F{r}", f"{n} weekly pivot{'s' if n > 1 else ''} clustered here.", wrap=True)
        r += 1
    if not res:
        cw(ws, f"A{r}", "None above spot — price is at or near the high of the window", it=True); r += 1

    r += 1
    sec(ws, f"A{r}:F{r}", "ZONE LADDER vs TECHNICAL STRUCTURE  (where valuation and the chart agree)")
    for i, hh in enumerate(["Zone", "Zone price", "Nearest level", "Gap", "Confluence", "Read"]):
        hdr(ws.cell(row=r + 1, column=1 + i), hh)
    r += 2
    all_lv = [(p, f"S — {n} touches") for p, n in sup] + \
             [(v, k) for k, v in mas.items()] + [(lo52, "52w low")]
    for zn in ("HOLD", "GOOD ENTRY", "ELITE BUY"):
        if zn not in V.get("zones", {}):
            continue                      # ETF ladders use their own labels
        zp = V["zones"][zn]
        near, nm = min(all_lv, key=lambda x: abs(x[0] - zp))
        gap = abs(near - zp) / zp
        conf = "STRONG" if gap < 0.02 else ("some" if gap < 0.05 else "none")
        cw(ws, f"A{r}", zn, b=True)
        cw(ws, f"B{r}", round(zp, 2), fmt="$#,##0.00", al="right", b=True)
        cw(ws, f"C{r}", f"${near:,.2f}  ({nm})", al="right")
        cw(ws, f"D{r}", gap, fmt="0.0%", al="right")
        cw(ws, f"E{r}", conf, al="center",
           bg=GREEN if conf == "STRONG" else (YELLOW if conf == "some" else None))
        cw(ws, f"F{r}", ("Valuation and the chart point at the same price. This is the entry worth "
                         "waiting for." if conf == "STRONG" else
                         "Loose overlap — the level is nearby but not the same trade." if conf == "some"
                         else "No technical support at this valuation level; a fill here means the "
                              "chart has broken down, so re-check the thesis before buying."), wrap=True)
        r += 1
    note(ws, f"A{r+1}:F{r+3}",
         "Pivots are computed from the weekly close series (a bar that is the extreme of its 3-bar "
         "neighbourhood), then clustered within 2.5% because repeated touches of the same shelf are "
         "one level, not several. Touch count is the strength signal — a single pivot is noise.")
    return ws, {"px": px, "hi52": hi52, "lo52": lo52, "mas": mas, "sup": sup, "res": res}


# ── Volatility & Events sheet ───────────────────────────────────────────────
def _vol_sheet(wb, inp, V):
    import numpy as np
    ws = sheet(wb, "Volatility & Events", {"A": 30, "B": 14, "C": 13, "D": 13, "E": 16, "F": 56})
    title(ws, "A1:F1", f"{inp.ticker} — VOLATILITY REGIME & CATALYST CALENDAR")
    h = inp.hist
    if h is not None and len(h) > 300:
        s = h["Close"].dropna()
        r_ = np.log(s / s.shift(1))
        vol = (r_.rolling(20).std() * np.sqrt(252) * 100).dropna()
        now = float(vol.iloc[-1]); pct = float((vol < now).mean() * 100)
        band = ("STAND DOWN" if pct >= 95 else "BUY BAND" if pct >= 90
                else "WARMING" if pct >= 70 else "TOO CALM")
        dd = float(s.iloc[-1] / s.cummax().iloc[-1] - 1) * 100
        above200 = bool(s.iloc[-1] > s.rolling(200).mean().iloc[-1])
        sec(ws, "A3:F3", "VOLATILITY REGIME  (20-day realised, percentile of this ticker's own history)")
        rows = [("20d realised vol", now, "0.0\"%\"", ""),
                ("Percentile of own history", pct, "0\"th\"", f"{len(s)/252:.1f} years of data"),
                ("Band", band, None, ""),
                ("1-year realised vol", float(r_.iloc[-252:].std() * np.sqrt(252) * 100), "0.0\"%\"", ""),
                ("Drawdown from high", dd, "0.0\"%\"", "-5% to -10% is the measured sweet spot"),
                ("Above 200d MA", "YES" if above200 else "NO", None, "The regime gate")]
        rr = 4
        for l, v, fmt, n in rows:
            cw(ws, f"A{rr}", l, b=True)
            cw(ws, f"B{rr}", round(v, 2) if isinstance(v, float) else v, fmt=fmt, al="right", b=True,
               bg=(GREEN if band == "BUY BAND" else RED if band == "STAND DOWN" else YELLOW)
               if l == "Band" else None)
            cw(ws, f"C{rr}", n, it=True); ws.merge_cells(f"C{rr}:F{rr}")
            rr += 1
        note(ws, f"A{rr+1}:F{rr+5}",
             "⚠ SCOPE WARNING — the vol-band model (p90-95 buy, p95+ stand down) was validated on "
             "INDICES AND DIVERSIFIED ETFs ONLY. A 30-name single-stock test over 343,767 rows found "
             "NO cliff: win rate was flat near 62% across every band and p95+ actually returned +6.3%. "
             "Return and risk rose together, which is beta, not an edge. On a single stock this tab is "
             "CONTEXT FOR OPTION PRICING — high percentile means premium is expensive, so prefer "
             "selling it; low percentile means it is cheap, so prefer buying it. It is NOT an entry "
             "signal here. The entry signal for a single name is the Buying Entries ladder.")
        rr += 7
    else:
        rr = 4
    sec(ws, f"A{rr}:F{rr}", "CATALYST CALENDAR")
    for i, hh in enumerate(["Date", "Event", "Impact", "Vol effect", "Position action", "Note"]):
        hdr(ws.cell(row=rr + 1, column=1 + i), hh)
    rr += 2
    for d, ev, imp, vfx, act, n in inp.events:
        cw(ws, f"A{rr}", d, al="center", b=True)
        cw(ws, f"B{rr}", ev, b=True)
        cw(ws, f"C{rr}", imp, al="center",
           bg=RED if imp == "HIGH" else (YELLOW if imp == "MED" else GREEN))
        cw(ws, f"D{rr}", vfx, al="center"); cw(ws, f"E{rr}", act, al="center")
        cw(ws, f"F{rr}", n, wrap=True); ws.row_dimensions[rr].height = 30
        rr += 1
    note(ws, f"A{rr+1}:F{rr+3}",
         "Dated events go stale fast — this tab was written on " + inp.asof +
         ". Anything in the past is a record, not a warning. Re-check earnings dates against the "
         "company IR page before sizing around them.")
    return ws


# ── orchestration ───────────────────────────────────────────────────────────
def build_all(inp: Inputs) -> tuple:
    V = verify(inp)
    d = Path(inp.folder); d.mkdir(exist_ok=True)
    out = d / f"{inp.ticker}_DCF_Model_{inp.asof}.xlsx"
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    R, W = _dcf_sheet(wb, inp, V)
    _wacc_sheet(wb, inp, V, R)
    _analyst_sheet(wb, inp, V)
    _entries_sheet(wb, inp, V)
    _levels_sheet(wb, inp, V)
    _vol_sheet(wb, inp, V)
    wb.save(out)
    return out, V


def report(inp: Inputs, V: dict) -> str:
    """Printed verification — the workbook itself contains no computed values."""
    L = [f"{'='*74}", f"{inp.ticker}  —  {inp.company}   ({inp.asof})", f"{'='*74}",
         f"  spot ${inp.price:>10,.2f}   currency {inp.currency}   FX {inp.fx_to_usd}",
         f"  WACC {V['wacc']:.2%}  (CoE {V['coe']:.2%}, beta {inp.beta} fwd vs {inp.beta_hist:.2f} hist)",
         f"  net debt {V['net_debt']:>10,.0f} {inp.currency}B" +
         ("   << NET CASH" if V["net_debt"] < 0 else ""), ""]
    for n, c in V["cases"].items():
        flag = "  ⚠ TV>70% of EV" if c["tv_share"] > 0.70 else ""
        L.append(f"  {n:<5} FV ${c['fv']:>9,.2f}   {c['upside']:>+7.1%}   "
                 f"TV {c['tv_share']:>5.1%} of EV{flag}")
    L += ["",
          f"  prob-weighted FV      ${V['fv_prob']:>9,.2f}",
          f"  analyst mean          ${inp.analyst_mean:>9,.2f}   ({inp.analyst_n} analysts, {inp.analyst_rec})",
          f"  blend {inp.w_analyst*100:.0f}/{(1-inp.w_analyst)*100:.0f}  std FV   ${V['fair_std']:>9,.2f}",
          f"  risk-adj (LT {inp.lt_risk}, -{V['zone_discount']:.1%})  ${V['fair_adj']:>9,.2f}   "
          f"{V['fair_adj']/inp.price-1:+.1%} vs spot", ""]
    for k, v in V["zones"].items():
        L.append(f"    {k:<14} ${v:>9,.2f}   {v/inp.price-1:>+7.1%}")
    L.append(f"\n  max position {V['max_pos']:.2f}%  (ST risk {inp.st_risk}, mult {V['size_mult']:.3f})")
    return "\n".join(L)
