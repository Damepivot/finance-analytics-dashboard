"""
CFTC Commitment of Traders (COT) — Disaggregated Futures Report.

Fetches weekly positioning for ES (S&P 500 E-mini) and NQ (Nasdaq-100 E-mini).
Managed Money net = hedge fund directional positioning = smart money sentiment.

Data source: CFTC public reporting API (free, no API key required)
https://publicreporting.cftc.gov/
"""

import requests
from datetime import date

CFTC_API = "https://publicreporting.cftc.gov/api/explore/dataset/{dataset}/records"

_DATASETS = [
    f"com_disagg_txt_{date.today().year}",
    f"com_disagg_txt_{date.today().year - 1}",
]

_FIELDS = (
    "market_and_exchange_names,"
    "report_date_as_yyyy_mm_dd,"
    "m_money_positions_long_all,"
    "m_money_positions_short_all,"
    "asset_mgr_positions_long,"
    "asset_mgr_positions_short,"
    "tot_rept_positions_long_all,"
    "tot_rept_positions_short_all"
)

_CONTRACTS = {
    "ES": "E-MINI S&P 500 - CHICAGO MERCANTILE EXCHANGE",
    "NQ": "E-MINI NASDAQ-100 - CHICAGO MERCANTILE EXCHANGE",
}


def _fetch_contract(contract_name: str, weeks: int = 4) -> list[dict]:
    """Fetch last N weeks of COT for one contract across available year datasets."""
    rows = []
    for dataset in _DATASETS:
        try:
            params = {
                "select":   _FIELDS,
                "where":    f'market_and_exchange_names="{contract_name}"',
                "order_by": "report_date_as_yyyy_mm_dd desc",
                "limit":    weeks,
            }
            r = requests.get(CFTC_API.format(dataset=dataset), params=params, timeout=10)
            if r.status_code == 200:
                data = r.json()
                results = data.get("results", [])
                rows.extend(results)
                if len(rows) >= weeks:
                    break
        except Exception:
            continue
    return rows[:weeks]


def _parse_row(row: dict) -> dict:
    mm_long  = int(row.get("m_money_positions_long_all")  or 0)
    mm_short = int(row.get("m_money_positions_short_all") or 0)
    am_long  = int(row.get("asset_mgr_positions_long")    or 0)
    am_short = int(row.get("asset_mgr_positions_short")   or 0)
    mm_net   = mm_long - mm_short
    am_net   = am_long - am_short
    return {
        "date":    row.get("report_date_as_yyyy_mm_dd", ""),
        "mm_long":  mm_long,
        "mm_short": mm_short,
        "mm_net":   mm_net,
        "am_long":  am_long,
        "am_short": am_short,
        "am_net":   am_net,
    }


def fetch_cot() -> dict:
    """
    Fetch latest COT snapshot for ES and NQ.
    Returns dict with current + previous week net positioning and trend.
    """
    result = {}
    for symbol, contract_name in _CONTRACTS.items():
        rows = _fetch_contract(contract_name, weeks=2)
        if not rows:
            result[symbol] = {"error": "COT data unavailable"}
            continue

        current  = _parse_row(rows[0])
        previous = _parse_row(rows[1]) if len(rows) > 1 else None
        mm_change = (current["mm_net"] - previous["mm_net"]) if previous else 0
        am_change = (current["am_net"] - previous["am_net"]) if previous else 0

        trend = ("increasing_longs" if mm_change > 5000 else
                 "reducing_longs"   if mm_change < -5000 else
                 "increasing_shorts" if mm_change < -2500 else
                 "stable")

        # Score: managed money net position relative to its range → macro tailwind
        mm_net = current["mm_net"]
        score  = (3 if mm_net > 100_000 else
                  2 if mm_net > 40_000  else
                  1 if mm_net > 0       else
                  0 if mm_net > -20_000 else -1)

        note = (f"MM net {'+' if mm_net>=0 else ''}{mm_net:,} contracts "
                f"({'▲' if mm_change>0 else '▼'}{abs(mm_change):,} vs prev week) | "
                f"AM net {'+' if current['am_net']>=0 else ''}{current['am_net']:,}")

        result[symbol] = {
            **current,
            "prev_mm_net": previous["mm_net"] if previous else None,
            "mm_change":   mm_change,
            "am_change":   am_change,
            "trend":       trend,
            "score":       score,
            "note":        note,
        }

    # Macro COT score: ES + NQ combined
    es_score = result.get("ES", {}).get("score", 0)
    nq_score = result.get("NQ", {}).get("score", 0)
    macro_cot_score = max(0, round((es_score * 0.6 + nq_score * 0.4), 1))

    return {
        "contracts":        result,
        "macro_cot_score":  macro_cot_score,
        "computed_at":      str(date.today()),
    }
