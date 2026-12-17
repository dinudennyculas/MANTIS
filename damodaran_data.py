"""
damodaran_data.py  (internal module name kept for import compatibility)
=================
Engineered by Dinu Denny Culas  |  MANTIS Intrinsic Valuation Terminal

India valuation reference tables used by the MANTIS glass-box DCF engine.  Every constant and every lookup result carries an explicit
``source_tag`` string so that downstream modules (``dcf_engine.py``,
``excel_builder.py``, ``app.py``) can display data lineage next to each input.

Public API
----------
INDIA_MACRO_DEFAULTS                 dict[str, float | str]
SYNTHETIC_RATING_TABLE_LARGE_CAP     list[dict]   (min_icr, max_icr, rating, default_spread)
SYNTHETIC_RATING_TABLE_SMALL_CAP     list[dict]
INDIA_SECTOR_BETAS                   dict[str, dict]   (v2.1: 21 granular Indian sub-sectors; each row also
                                                        carries benchmark DSO / DIO / DPO days)
SUB_SECTOR_PARENT                    dict[str, str]    (v2.1: sub-sector -> parent sector for multiples fallback)
compute_icr(ebit, interest_expense)  -> float
get_synthetic_credit_spread(icr, market_cap_inr_cr) -> dict
get_sector_benchmarks(sector_name)   -> dict
resolve_sector_label(sector, industry) -> str          (v2.1: industry-first canonical resolution)
SECTOR_TRADING_MULTIPLES             dict[str, dict]   (EV/EBITDA, P/E, P/B median bands)
get_sector_multiples(sector)         -> dict
validate_sector_tables()             -> bool           (v2.1: beta / multiples / parent-map consistency)
MANTIS_VERSION                       str
MACRO_DATA_AS_OF                     datetime.date     (v3.0)
macro_data_age_days(as_of=None)      -> int            (v3.0)
DEFAULT_INDIA_10Y_GSEC               float
sync_live_macro_and_damodaran(timeout_s=8.0) -> dict   (, opt-in network)
fetch_damodaran_sector_betas(timeout_s=8.0)  -> dict | None   (, opt-in network)

Conventions
-----------
* All rates / spreads / margins are DECIMALS (0.0722 == 7.22 %).
* All monetary inputs are INR Crores.
* ICR bucket bounds are half-open: ``min_icr <= icr < max_icr``.

changes
------------
* Macro snapshot re-pinned to 14 Dec 2026 (India 10Y G-Sec 7.22 %, clean INR risk-free 5.20 %).  Damodaran
  ERP / CRP / default spread, sector betas and trading multiples are unchanged.
* Opt-in live fetchers for the FRED / OECD India 10Y yield and the NYU Stern country-risk and beta pages.
  Importing this module never touches the network, and the fetchers never mutate the pinned tables.

v3.0 changes
------------
* ``MANTIS_VERSION``, ``MACRO_DATA_AS_OF`` and ``macro_data_age_days(as_of=None)`` - the macro table is now
  date-stamped so the engine can warn when the risk-free / ERP snapshot is stale.  All granular sub-sector
  betas and trading multiples are unchanged.

v2.1 changes
------------
* Granular Indian sub-sector table (Tobacco, Healthcare Services, Auto Ancillaries, Building Materials,
  Consumer Discretionary added next to the 16 v2 sectors); ``FMCG`` unlevered beta 0.78 -> 0.70 and the new
  ``Tobacco`` row at 0.67 put the staples complex inside the 0.65-0.70 Damodaran-aligned band.
* patch: ``FMCG`` and ``Tobacco`` are both pinned at 0.68 (Damodaran-aligned staples complex) and the keyword
  map now resolves Screener's granular strings ("Fast Moving Consumer Goods", "Diversified FMCG", "Cigarettes &
  Tobacco Products", "Consumer Non-Durables", "Household & Personal Products", ...) so Indian FMCG / Tobacco /
  Consumer Staples names no longer fall through to the generic ``Diversified`` 0.85 beta.
* Every sector row now carries ``dso_days`` / ``dio_days`` / ``dpo_days`` benchmarks (used by ``ingest`` when a
  balance-sheet row such as Accounts Payable is not disclosed, and by the engine's bottom-up IB mode).
* ``get_sector_multiples`` resolves sub-sector -> own band -> parent band -> ``Diversified`` (never raises).

Data note
---------
Macro defaults are the project-configured 14-December-2026 snapshot.  Rating-table
spreads and sector benchmarks follow the structure of Damodaran's published
synthetic-rating and industry datasets; refresh the numbers from his latest
files (pages.stern.nyu.edu/~adamodar) before publishing a valuation.
"""

from __future__ import annotations

import csv
import difflib
import io
import math
import re
from datetime import date, datetime, timezone
from html.parser import HTMLParser

# --------------------------------------------------------------------------- #
# Version + macro date stamp
# --------------------------------------------------------------------------- #
MANTIS_VERSION: str = "4.0"
MACRO_DATA_AS_OF: date = date(2026, 12, 14)
DEFAULT_INDIA_10Y_GSEC: float = 0.0722


def macro_data_age_days(as_of: date | None = None) -> int:
    """Whole days elapsed between ``MACRO_DATA_AS_OF`` and ``as_of`` (default: today).

    Never negative-clamped on purpose: a negative value means the caller passed a date before the stamp,
    which downstream freshness checks treat as "fresh".
    """
    ref = as_of if as_of is not None else date.today()
    if isinstance(ref, datetime):  # datetime is a date subclass; normalise to a plain date
        ref = ref.date()
    return int((ref - MACRO_DATA_AS_OF).days)


# --------------------------------------------------------------------------- #
# Source tags
# --------------------------------------------------------------------------- #
SOURCE_TAG_MACRO: str = "[MANTIS REF: MACRO TABLE DEC 2026]"
SOURCE_TAG_RATING: str = "[MANTIS REF: SYNTHETIC RATING TABLE]"
SOURCE_TAG_MULTIPLES: str = "[MANTIS REF: INDIA SECTOR TRADING MULTIPLES]"

# --------------------------------------------------------------------------- #
# 1. India macro defaults
# --------------------------------------------------------------------------- #
INDIA_MACRO_DEFAULTS: dict[str, float | str] = {
    # Indian 10-year G-Sec yield (INR, nominal, includes sovereign default risk)
    "india_10y_gsec_yield": DEFAULT_INDIA_10Y_GSEC,
    # Baa3 sovereign default spread for India
    "india_sovereign_default_spread": 0.0202,
    # Clean INR risk-free rate = 10Y G-Sec yield - sovereign default spread
    "clean_inr_risk_free_rate": 0.0520,
    # Mature-market (US) implied equity risk premium
    "mature_market_erp": 0.0417,
    # India CRP = default spread x relative equity-to-bond volatility
    "india_country_risk_premium": 0.0253,
    # Total ERP applied to Indian equities = mature ERP + India CRP
    "total_india_erp": 0.0670,
    # Domestic corporate tax rate u/s 115BAA (22 % + 10 % surcharge + 4 % cess)
    "marginal_corporate_tax_rate": 0.2517,
    "source_tag": SOURCE_TAG_MACRO,
}


def validate_macro_defaults(tolerance: float = 1e-9) -> bool:
    """Return True if the macro defaults are internally consistent.

    Checks:  clean_rf == gsec - default_spread   and   total_erp == mature + CRP.
    """
    m = INDIA_MACRO_DEFAULTS
    rf_ok = abs(
        float(m["india_10y_gsec_yield"]) - float(m["india_sovereign_default_spread"])
        - float(m["clean_inr_risk_free_rate"])
    ) <= tolerance
    erp_ok = abs(
        float(m["mature_market_erp"]) + float(m["india_country_risk_premium"])
        - float(m["total_india_erp"])
    ) <= tolerance
    return rf_ok and erp_ok


# --------------------------------------------------------------------------- #
# 2. Synthetic rating tables (interest coverage ratio -> rating -> spread)
# --------------------------------------------------------------------------- #
_INF: float = float("inf")

# Each row: {"min_icr", "max_icr", "rating", "default_spread"}; bounds half-open.
# Large / developed-style firms (market cap >= INR 40,000 Cr, ~USD 5B).
SYNTHETIC_RATING_TABLE_LARGE_CAP: list[dict] = [
    {"min_icr": 8.50,  "max_icr": _INF,  "rating": "AAA", "default_spread": 0.0059},
    {"min_icr": 6.50,  "max_icr": 8.50,  "rating": "AA",  "default_spread": 0.0070},
    {"min_icr": 5.50,  "max_icr": 6.50,  "rating": "A+",  "default_spread": 0.0089},
    {"min_icr": 4.25,  "max_icr": 5.50,  "rating": "A",   "default_spread": 0.0107},
    {"min_icr": 3.00,  "max_icr": 4.25,  "rating": "A-",  "default_spread": 0.0121},
    {"min_icr": 2.50,  "max_icr": 3.00,  "rating": "BBB", "default_spread": 0.0162},
    {"min_icr": 2.25,  "max_icr": 2.50,  "rating": "BB+", "default_spread": 0.0218},
    {"min_icr": 2.00,  "max_icr": 2.25,  "rating": "BB",  "default_spread": 0.0276},
    {"min_icr": 1.75,  "max_icr": 2.00,  "rating": "B+",  "default_spread": 0.0368},
    {"min_icr": 1.50,  "max_icr": 1.75,  "rating": "B",   "default_spread": 0.0492},
    {"min_icr": 1.25,  "max_icr": 1.50,  "rating": "B-",  "default_spread": 0.0636},
    {"min_icr": 0.80,  "max_icr": 1.25,  "rating": "CCC", "default_spread": 0.0832},
    {"min_icr": 0.65,  "max_icr": 0.80,  "rating": "CC",  "default_spread": 0.1060},
    {"min_icr": 0.20,  "max_icr": 0.65,  "rating": "C",   "default_spread": 0.1450},
    {"min_icr": -_INF, "max_icr": 0.20,  "rating": "D",   "default_spread": 0.1900},
]

# Smaller / riskier firms (market cap < INR 40,000 Cr) need higher coverage
# for the same rating.
SYNTHETIC_RATING_TABLE_SMALL_CAP: list[dict] = [
    {"min_icr": 12.50, "max_icr": _INF,  "rating": "AAA", "default_spread": 0.0059},
    {"min_icr": 9.50,  "max_icr": 12.50, "rating": "AA",  "default_spread": 0.0070},
    {"min_icr": 7.50,  "max_icr": 9.50,  "rating": "A+",  "default_spread": 0.0089},
    {"min_icr": 6.00,  "max_icr": 7.50,  "rating": "A",   "default_spread": 0.0107},
    {"min_icr": 4.50,  "max_icr": 6.00,  "rating": "A-",  "default_spread": 0.0121},
    {"min_icr": 3.50,  "max_icr": 4.50,  "rating": "BBB", "default_spread": 0.0162},
    {"min_icr": 3.00,  "max_icr": 3.50,  "rating": "BB+", "default_spread": 0.0218},
    {"min_icr": 2.50,  "max_icr": 3.00,  "rating": "BB",  "default_spread": 0.0276},
    {"min_icr": 2.00,  "max_icr": 2.50,  "rating": "B+",  "default_spread": 0.0368},
    {"min_icr": 1.50,  "max_icr": 2.00,  "rating": "B",   "default_spread": 0.0492},
    {"min_icr": 1.25,  "max_icr": 1.50,  "rating": "B-",  "default_spread": 0.0636},
    {"min_icr": 0.80,  "max_icr": 1.25,  "rating": "CCC", "default_spread": 0.0832},
    {"min_icr": 0.50,  "max_icr": 0.80,  "rating": "CC",  "default_spread": 0.1060},
    {"min_icr": 0.25,  "max_icr": 0.50,  "rating": "C",   "default_spread": 0.1450},
    {"min_icr": -_INF, "max_icr": 0.25,  "rating": "D",   "default_spread": 0.1900},
]

# Market-cap threshold (INR Crore) separating the Large Cap table (~USD 5B).
LARGE_CAP_THRESHOLD_INR_CR: float = 40_000.0

# ICR used when the caller passes NaN / None (unknown coverage).  3.0 is a
# neutral, mid-grade assumption; ``icr_used`` in the result reports it.
NAN_FALLBACK_ICR: float = 3.0

# Finite clamp so +/-inf fall inside the first / last bucket.
_ICR_LOOKUP_CLAMP: float = 1e6


def compute_icr(ebit: float, interest_expense: float) -> float:
    """Compute the interest coverage ratio EBIT / interest expense.

    Args:
        ebit: Operating income in INR Cr (may be negative or zero).
        interest_expense: Interest expense in INR Cr, stored as a positive
            magnitude (the absolute value is used defensively).

    Returns:
        ``float('inf')`` when interest expense is zero (no debt service ->
        AAA), ``float('nan')`` when either input is NaN/None, otherwise
        ``ebit / abs(interest_expense)`` (negative if EBIT is negative).
    """
    if ebit is None or interest_expense is None:
        return float("nan")
    ebit_f, interest_f = float(ebit), abs(float(interest_expense))
    if math.isnan(ebit_f) or math.isnan(interest_f):
        return float("nan")
    if interest_f == 0.0:
        return _INF
    return ebit_f / interest_f


def get_synthetic_credit_spread(icr: float, market_cap_inr_cr: float) -> dict:
    """Map an interest coverage ratio to a synthetic rating and default spread.

    Uses the Large Cap table when ``market_cap_inr_cr >= 40,000`` (~USD 5B),
    otherwise the Small/Mid Cap table.  Pure function, no side effects.

    Edge cases:
        * ``icr`` negative / zero (negative or zero EBIT) -> falls in the "D" bucket.
        * ``icr == +inf`` (zero interest expense)         -> "AAA".
        * ``icr == -inf``                                  -> "D".
        * ``icr`` NaN / None                               -> ``NAN_FALLBACK_ICR`` (3.0).
        * ``market_cap_inr_cr`` NaN / None                 -> Small/Mid Cap table.

    Args:
        icr: Interest coverage ratio (see :func:`compute_icr`).
        market_cap_inr_cr: Market capitalisation in INR Crores.

    Returns:
        ``{"rating": str, "default_spread": float (decimal), "tier": str,
        "icr_used": float, "source_tag": "[MANTIS REF: SYNTHETIC RATING TABLE]"}``
    """
    cap_ok = market_cap_inr_cr is not None and not math.isnan(float(market_cap_inr_cr))
    is_large = cap_ok and float(market_cap_inr_cr) >= LARGE_CAP_THRESHOLD_INR_CR
    table = SYNTHETIC_RATING_TABLE_LARGE_CAP if is_large else SYNTHETIC_RATING_TABLE_SMALL_CAP
    tier = "Large Cap" if is_large else "Small/Mid Cap"

    if icr is None or math.isnan(float(icr)):
        icr_used = NAN_FALLBACK_ICR
    else:
        icr_used = float(icr)

    lookup = max(min(icr_used, _ICR_LOOKUP_CLAMP), -_ICR_LOOKUP_CLAMP)
    chosen = table[-1]  # safe default: lowest bucket ("D")
    for row in table:
        if row["min_icr"] <= lookup < row["max_icr"]:
            chosen = row
            break

    return {
        "rating": str(chosen["rating"]),
        "default_spread": float(chosen["default_spread"]),
        "tier": tier,
        "icr_used": icr_used,
        "source_tag": SOURCE_TAG_RATING,
    }


# --------------------------------------------------------------------------- #
# 3. India sector benchmarks
# --------------------------------------------------------------------------- #
def _sector(beta: float, s2c: float, margin: float, dso: float, dio: float, dpo: float) -> dict:
    """Build one sector benchmark row (all values decimals / ratios / days)."""
    return {
        "unlevered_beta": beta,
        "avg_sales_to_capital": s2c,
        "target_operating_margin": margin,
        "dso_days": float(dso),
        "dio_days": float(dio),
        "dpo_days": float(dpo),
        "source_tag": SOURCE_TAG_MACRO,
    }


# unlevered_beta          : business-risk beta (ex-leverage, cash-corrected)
# avg_sales_to_capital    : Revenue / Invested Capital (reinvestment efficiency)
# target_operating_margin : long-run pre-tax operating (EBIT) margin
# dso / dio / dpo         : indicative working-capital days (receivables on revenue, inventory and payables on
#                           cost of goods sold); a clean benchmark used only when the company's own rows are
#                           not disclosed.
# Banking/NBFC: capital-intensity and margin are indicative only; financial
# firms should be valued with an equity-based model rather than FCFF (days are zero: not meaningful).
INDIA_SECTOR_BETAS: dict[str, dict] = {
    #                              beta  s2c   margin  DSO  DIO  DPO
    "IT Services":            _sector(0.95, 3.60, 0.24,   75,   0,  15),
    "FMCG":                   _sector(0.68, 2.40, 0.22,   15,  55,  45),
    "Tobacco":                _sector(0.68, 2.00, 0.33,   12,  85,  30),
    "Pharmaceuticals":        _sector(0.90, 1.40, 0.22,   80, 115,  65),
    "Healthcare Services":    _sector(0.78, 0.90, 0.17,   45,  15,  55),
    "Banking/NBFC":           _sector(0.55, 0.45, 0.30,    0,   0,   0),
    "Automobiles":            _sector(0.88, 2.00, 0.11,   25,  35,  60),
    "Auto Ancillaries":       _sector(0.93, 1.60, 0.10,   55,  50,  65),
    "Oil & Gas":              _sector(0.80, 2.20, 0.12,   25,  40,  45),
    "Metals & Mining":        _sector(0.98, 1.10, 0.17,   30,  70,  45),
    "Capital Goods":          _sector(0.95, 1.60, 0.13,   95,  70,  80),
    "Infrastructure":         _sector(0.82, 0.70, 0.15,   90,  25, 100),
    "Retail":                 _sector(0.88, 2.60, 0.08,    5,  70,  45),
    "Consumer Discretionary": _sector(0.92, 2.20, 0.10,   25,  75,  45),
    "Telecom":                _sector(0.72, 0.50, 0.28,   40,   5,  90),
    "Chemicals":              _sector(0.90, 1.20, 0.18,   65,  75,  60),
    "Power/Utilities":        _sector(0.45, 0.35, 0.25,   70,  25,  60),
    "Cement":                 _sector(0.82, 0.90, 0.18,   20,  40,  60),
    "Building Materials":     _sector(0.86, 1.30, 0.14,   60,  70,  55),
    "Real Estate":            _sector(0.72, 0.50, 0.25,   30, 300,  90),
    "Diversified":            _sector(0.85, 1.50, 0.15,   50,  55,  55),
}

# Sub-sector -> parent sector.  Used (a) to document the hierarchy and (b) as the fallback band when a
# sub-sector has no explicit row in ``SECTOR_TRADING_MULTIPLES`` (never raises; ends at "Diversified").
SUB_SECTOR_PARENT: dict[str, str] = {
    "Tobacco": "FMCG",
    "Healthcare Services": "Pharmaceuticals",
    "Auto Ancillaries": "Automobiles",
    "Building Materials": "Cement",
    "Consumer Discretionary": "Retail",
}

DEFAULT_SECTOR: str = "Diversified"

# Ordered (specific -> generic) keyword map.  Keywords match at word starts, so
# "oil" matches "Oil & Gas" but not "Boilers".  Includes Yahoo Finance sector /
# industry vocabulary.  Sub-sectors are listed BEFORE their parent so the granular row wins.
_SECTOR_KEYWORDS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("IT Services",     ("it services", "it consulting", "software", "information technology",
                         "technology", "internet")),
    ("Banking/NBFC",    ("bank", "nbfc", "financial", "insurance", "lending", "finance",
                         "credit", "asset management", "capital markets")),
    ("Tobacco",         ("tobacco", "cigarette", "cigar", "bidi", "smokeless", "nicotine")),
    ("Healthcare Services", ("hospital", "diagnostic", "medical care", "healthcare services",
                         "health care services", "healthcare facilit", "health care facilit",
                         "healthcare provider", "care provider", "care facilit")),
    ("Pharmaceuticals", ("pharma", "drug", "biotech", "healthcare", "health care")),
    ("FMCG",            ("fmcg", "fast moving", "fast-moving", "consumer defensive", "consumer staple",
                         "consumer goods", "consumer non-durable", "consumer non durable",
                         "consumer non cyclical", "consumer non-cyclical", "non-durable", "staples",
                         "packaged", "food", "beverage", "household", "personal care",
                         "personal product", "edible oil", "dairy", "confection", "snack", "biscuit",
                         "sugar", "coffee", "tea & coffee", "tea and coffee", "plantation", "agricultural product",
                         "brewer", "distiller", "alcohol", "spirits", "liquor", "grocery", "home care")),
    ("Auto Ancillaries", ("auto parts", "auto component", "auto ancillar", "tyre", "tire")),
    ("Automobiles",     ("auto", "vehicle", "two wheeler")),
    ("Power/Utilities", ("power", "utilit", "electric", "renewable", "solar")),
    ("Oil & Gas",       ("oil", "gas", "petroleum", "refin", "energy")),
    ("Chemicals",       ("chemical", "fertili", "agrochem", "specialty chem", "paint")),
    ("Building Materials", ("building material", "building product", "construction material",
                         "ceramic", "plywood", "laminate")),
    ("Cement",          ("cement",)),
    ("Metals & Mining", ("metal", "steel", "mining", "aluminium", "aluminum", "copper", "zinc",
                         "basic materials", "coal")),
    ("Real Estate",     ("real estate", "realty", "property", "reit")),
    ("Telecom",         ("telecom", "communication")),
    ("Infrastructure",  ("infra", "construction", "road", "port", "logistic", "airport",
                         "engineering & construction")),
    ("Capital Goods",   ("capital goods", "industrial", "engineering", "machinery", "defence",
                         "defense", "electrical equipment")),
    ("Consumer Discretionary", ("consumer discretionary", "consumer durable", "apparel", "restaurant",
                         "hotel", "leisure", "lodging", "footwear", "luxury")),
    ("Retail",          ("retail", "consumer cyclical", "e-commerce", "ecommerce")),
)


def get_sector_benchmarks(sector_name: str) -> dict:
    """Return unlevered beta, sales-to-capital and target margin for a sector.

    Resolution order (all case-insensitive):
        1. Exact match on an ``INDIA_SECTOR_BETAS`` key.
        2. Keyword match (handles Yahoo / Screener labels such as
           "Consumer Defensive", "Software - Infrastructure", "Auto Parts" -> Auto Ancillaries,
           "Tobacco", "Medical Care Facilities" -> Healthcare Services).
        3. ``difflib`` fuzzy match (cutoff 0.75).
        4. Fallback to ``"Diversified"``.

    Args:
        sector_name: Any sector / industry label.

    Returns:
        A new dict (safe to mutate) with keys ``unlevered_beta``,
        ``avg_sales_to_capital``, ``target_operating_margin``, ``dso_days``, ``dio_days``,
        ``dpo_days``, ``source_tag``, ``sector`` (the canonical key that was matched) and
        ``parent_sector`` (the parent of a sub-sector, else the sector itself).
    """
    canonical = _resolve_sector_name(sector_name)
    result = dict(INDIA_SECTOR_BETAS[canonical])
    result["sector"] = canonical
    result["parent_sector"] = SUB_SECTOR_PARENT.get(canonical, canonical)
    return result


def resolve_sector_label(sector: str, industry: str = "") -> str:
    """Canonical sector key, preferring the (more granular) industry label when it resolves.

    ``industry`` wins whenever it resolves to something other than the generic ``"Diversified"``
    fallback (e.g. Yahoo sector "Consumer Defensive" + industry "Tobacco" -> ``"Tobacco"``);
    otherwise the ``sector`` label is resolved.  Never raises.
    """
    if isinstance(industry, str) and industry.strip():
        resolved = _resolve_sector_name(industry)
        if resolved != DEFAULT_SECTOR:
            return resolved
    return _resolve_sector_name(sector)


def _resolve_sector_name(sector_name: str) -> str:
    """Resolve a free-text sector label to a key of ``INDIA_SECTOR_BETAS``."""
    if not isinstance(sector_name, str) or not sector_name.strip():
        return DEFAULT_SECTOR
    text = re.sub(r"\s+", " ", sector_name.strip().lower())

    by_lower = {name.lower(): name for name in INDIA_SECTOR_BETAS}
    if text in by_lower:
        return by_lower[text]

    for canonical, keywords in _SECTOR_KEYWORDS:
        for keyword in keywords:
            if re.search(r"\b" + re.escape(keyword), text):
                return canonical

    close = difflib.get_close_matches(text, list(by_lower), n=1, cutoff=0.75)
    if close:
        return by_lower[close[0]]
    return DEFAULT_SECTOR


# --------------------------------------------------------------------------- #
# 4. Indian sector trading-multiple benchmark bands (peer relative-valuation sanity check)
# --------------------------------------------------------------------------- #
def _multiples(ev_ebitda: tuple[float, float] | None, pe: tuple[float, float],
               pb: tuple[float, float]) -> dict:
    """Build one sector trading-multiple row.

    ``ev_ebitda=None`` marks sectors where EV/EBITDA is not a meaningful metric
    (banks / NBFCs: debt is raw material, so EBITDA and EV are undefined).  The
    band is then ``(nan, nan)`` and ``ev_ebitda_applicable`` is ``False``.
    """
    applicable = ev_ebitda is not None
    band = (float(ev_ebitda[0]), float(ev_ebitda[1])) if applicable else (_NAN, _NAN)
    return {
        "ev_ebitda_range": band,
        "pe_range": (float(pe[0]), float(pe[1])),
        "pb_range": (float(pb[0]), float(pb[1])),
        "ev_ebitda_applicable": applicable,
        "source_tag": SOURCE_TAG_MULTIPLES,
    }


_NAN: float = float("nan")

# Indicative median bands (low, high) for listed Indian large / mid caps.  They are
# deliberately wide: the check flags only valuations that fall OUTSIDE a sector's
# normal trading envelope.  Refresh from a current screen (NSE sector indices,
# Screener / Bloomberg medians) before publishing.
#   ev_ebitda_range : trailing EV / EBITDA
#   pe_range        : trailing price / earnings
#   pb_range        : price / book value (the primary lens for Banking/NBFC)
SECTOR_TRADING_MULTIPLES: dict[str, dict] = {
    "IT Services":     _multiples((16.0, 24.0), (22.0, 32.0), (6.0, 11.0)),
    "FMCG":            _multiples((24.0, 40.0), (30.0, 55.0), (7.0, 16.0)),
    "Pharmaceuticals": _multiples((14.0, 22.0), (24.0, 36.0), (3.5, 7.0)),
    "Banking/NBFC":    _multiples(None,         (10.0, 20.0), (1.5, 3.5)),
    "Automobiles":     _multiples((10.0, 17.0), (18.0, 30.0), (3.0, 7.0)),
    "Oil & Gas":       _multiples((5.0, 9.0),   (8.0, 15.0),  (1.0, 2.2)),
    "Metals & Mining": _multiples((5.0, 8.5),   (8.0, 15.0),  (1.0, 2.5)),
    "Capital Goods":   _multiples((18.0, 30.0), (30.0, 50.0), (4.5, 9.0)),
    "Infrastructure":  _multiples((9.0, 14.0),  (14.0, 24.0), (1.8, 3.5)),
    "Retail":          _multiples((18.0, 32.0), (45.0, 85.0), (7.0, 15.0)),
    "Telecom":         _multiples((8.5, 12.5),  (20.0, 50.0), (3.0, 9.0)),
    "Chemicals":       _multiples((13.0, 22.0), (24.0, 40.0), (3.0, 6.0)),
    "Power/Utilities": _multiples((7.0, 12.0),  (12.0, 22.0), (1.5, 3.2)),
    "Cement":          _multiples((11.0, 17.0), (22.0, 38.0), (2.5, 4.5)),
    "Real Estate":     _multiples((15.0, 28.0), (20.0, 40.0), (2.5, 6.0)),
    "Diversified":     _multiples((10.0, 16.0), (16.0, 28.0), (2.0, 4.5)),
    # --- v2.1 granular sub-sectors (explicit bands; SUB_SECTOR_PARENT is the fallback) ------------------
    "Tobacco":                _multiples((14.0, 22.0), (20.0, 32.0), (5.0, 10.0)),
    "Healthcare Services":    _multiples((16.0, 28.0), (35.0, 65.0), (4.0, 9.0)),
    "Auto Ancillaries":       _multiples((10.0, 18.0), (20.0, 38.0), (2.5, 6.0)),
    "Building Materials":     _multiples((12.0, 20.0), (24.0, 42.0), (3.0, 7.0)),
    "Consumer Discretionary": _multiples((16.0, 30.0), (35.0, 70.0), (5.0, 12.0)),
}


def get_sector_multiples(sector: str) -> dict:
    """Return the trading-multiple benchmark bands for a sector (never raises).

    The sector label is resolved exactly like :func:`get_sector_benchmarks`
    (exact key -> keyword -> fuzzy -> ``"Diversified"``), so any Yahoo / Screener
    label or ``None`` falls back safely.

    Args:
        sector: Any sector / industry label (may be ``None`` or empty).

    Returns:
        A new dict (safe to mutate) with ``ev_ebitda_range``, ``pe_range`` and
        ``pb_range`` (each ``(low, high)``), ``ev_ebitda_applicable`` (``False``
        for Banking/NBFC, whose EV/EBITDA band is ``(nan, nan)``),
        ``source_tag`` and ``sector`` (the canonical key that was matched).
    """
    canonical = _resolve_sector_name(sector)
    if canonical in SECTOR_TRADING_MULTIPLES:
        used = canonical
    elif SUB_SECTOR_PARENT.get(canonical) in SECTOR_TRADING_MULTIPLES:
        used = SUB_SECTOR_PARENT[canonical]
    else:
        used = DEFAULT_SECTOR
    result = dict(SECTOR_TRADING_MULTIPLES[used])
    result["sector"] = canonical if canonical in SECTOR_TRADING_MULTIPLES else used
    return result


def validate_sector_tables() -> bool:
    """True when the sector tables are internally consistent.

    Checks: every sector has a trading-multiple band; every ``SUB_SECTOR_PARENT`` key / value is a real
    sector; the three days benchmarks are non-negative and the beta is positive; the keyword map only
    names real sectors.
    """
    names = set(INDIA_SECTOR_BETAS)
    if names != set(SECTOR_TRADING_MULTIPLES):
        return False
    if any(k not in names or v not in names for k, v in SUB_SECTOR_PARENT.items()):
        return False
    if any(canonical not in names for canonical, _ in _SECTOR_KEYWORDS):
        return False
    for row in INDIA_SECTOR_BETAS.values():
        if row["unlevered_beta"] <= 0 or min(row["dso_days"], row["dio_days"], row["dpo_days"]) < 0:
            return False
    return True


# --------------------------------------------------------------------------- #
# 5. Opt-in live sync (nothing here runs on import)
# --------------------------------------------------------------------------- #
FRED_INDIA_10Y_URL: str = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=INDIRLTLT01STM"
DAMODARAN_CTRYPREM_XLSX_URL: str = "https://pages.stern.nyu.edu/~adamodar/pc/datasets/ctryprem.xlsx"
DAMODARAN_CTRYPREM_HTML_URL: str = (
    "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html"
)
DAMODARAN_BETAS_URL: str = "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/Betas.html"

PINNED_SOURCE_LABEL: str = f"pinned_{MACRO_DATA_AS_OF.isoformat()}"
DEFAULT_HTTP_TIMEOUT_S: float = 8.0

# Inclusive (low, high) sanity bounds; anything outside is treated as a broken upstream layout.
_GSEC_BOUNDS: tuple[float, float] = (0.04, 0.12)
_MATURE_ERP_BOUNDS: tuple[float, float] = (0.03, 0.08)
_INDIA_CRP_BOUNDS: tuple[float, float] = (0.005, 0.06)
_INDIA_SPREAD_BOUNDS: tuple[float, float] = (0.005, 0.05)
_BETA_BOUNDS: tuple[float, float] = (0.1, 3.0)
# The published beta page lists about 95 industries; far fewer means a partial or changed page.
_MIN_BETA_INDUSTRIES: int = 50


def _http_get(url: str, timeout_s: float):
    """GET ``url`` with a finite positive timeout; raises on any transport or HTTP error.

    ``requests`` is imported here so that the offline module has no hard dependency on it.  The timeout
    applies to the connect step and to each socket read, per request.
    """
    import requests

    timeout = float(timeout_s)
    if not math.isfinite(timeout) or timeout <= 0:
        timeout = DEFAULT_HTTP_TIMEOUT_S
    response = requests.get(
        url, timeout=timeout, headers={"User-Agent": f"MANTIS/{MANTIS_VERSION} (valuation terminal)"}
    )
    response.raise_for_status()
    return response


def _within(value: float | None, bounds: tuple[float, float]) -> bool:
    return value is not None and bounds[0] <= value <= bounds[1]


def _clean_text(value: object) -> str:
    """Collapse all whitespace (Excel-exported HTML wraps text inside cells)."""
    return "" if value is None else " ".join(str(value).split())


def _to_float(value: object) -> float | None:
    """Parse a finite float from a cell value; ``None`` for blanks, ``.``, ``NA`` or text."""
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(_clean_text(value).replace(",", ""))
    except ValueError:
        return None
    return number if math.isfinite(number) else None


def _to_decimal(value: object) -> float | None:
    """Normalise a rate to a decimal: ``"2.85%"``, ``2.85`` and ``0.0285`` all give 0.0285."""
    text = _clean_text(value)
    is_percent = text.endswith("%")
    number = _to_float(text.rstrip("%").strip())
    if number is None:
        return None
    if is_percent or number > 1.0:
        number /= 100.0
    return number


class _TableRowParser(HTMLParser):
    """Collect every ``<tr>`` in a document as a list of cell strings (standard library only)."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.rows: list[list[str]] = []
        self._row: list[str] | None = None
        self._cell: list[str] | None = None

    def _end_cell(self) -> None:
        if self._cell is not None and self._row is not None:
            self._row.append(_clean_text("".join(self._cell)))
        self._cell = None

    def _end_row(self) -> None:
        self._end_cell()
        if self._row:
            self.rows.append(self._row)
        self._row = None

    def handle_starttag(self, tag: str, attrs: list) -> None:
        if tag == "tr":
            self._end_row()
            self._row = []
        elif tag in ("td", "th"):
            self._end_cell()
            if self._row is None:
                self._row = []
            self._cell = []
        elif tag == "br" and self._cell is not None:
            self._cell.append(" ")

    def handle_endtag(self, tag: str) -> None:
        if tag in ("td", "th"):
            self._end_cell()
        elif tag in ("tr", "table"):
            self._end_row()

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell.append(data)

    def close(self) -> None:
        super().close()
        self._end_row()


def _html_rows(html: str) -> list[list[str]]:
    parser = _TableRowParser()
    parser.feed(html)
    parser.close()
    return parser.rows


def _premium_columns(row: list) -> dict[str, int] | None:
    """Locate the ERP, CRP and default-spread columns if ``row`` is the country table header.

    The leftmost match wins and CDS-based columns are skipped, so the rating-based figures are used.
    """
    columns: dict[str, int] = {}
    for index, cell in enumerate(row):
        label = _clean_text(cell).lower()
        if not label or len(label) > 80 or "cds" in label:
            continue
        if "country risk premium" in label:
            columns.setdefault("crp", index)
        elif "default spread" in label:
            columns.setdefault("spread", index)
        elif "equity risk premium" in label:
            columns.setdefault("mature_erp" if "mature" in label else "total_erp", index)
    has_erp = "total_erp" in columns or "mature_erp" in columns
    return columns if has_erp and "crp" in columns and "spread" in columns else None


def _extract_india_premiums(rows: list) -> dict[str, float] | None:
    """Return validated ``mature_erp`` / ``india_crp`` / ``india_default_spread`` from table rows.

    Damodaran's "Equity Risk Premium" column on the India row is the TOTAL India ERP, so the mature
    market ERP is derived as total ERP minus India CRP (unless an explicit "mature" column exists).
    All three values must pass their bounds together; sources are never mixed.
    """
    columns: dict[str, int] | None = None
    for row in rows:
        header = _premium_columns(row)
        if header is not None:
            columns = header
            continue
        if columns is None or not any(_clean_text(c).lower() == "india" for c in row[:3]):
            continue
        values = {key: _to_decimal(row[i]) if i < len(row) else None for key, i in columns.items()}
        crp, spread = values.get("crp"), values.get("spread")
        mature = values.get("mature_erp")
        if mature is None and crp is not None and values.get("total_erp") is not None:
            mature = round(values["total_erp"] - crp, 6)
        if (_within(mature, _MATURE_ERP_BOUNDS) and _within(crp, _INDIA_CRP_BOUNDS)
                and _within(spread, _INDIA_SPREAD_BOUNDS)):
            return {"mature_erp": mature, "india_crp": crp, "india_default_spread": spread}
    return None


def _fetch_india_gsec(timeout_s: float) -> tuple[float, str] | None:
    """Latest valid ``(yield, observation_date)`` from the FRED / OECD monthly series, else ``None``."""
    try:
        text = _http_get(FRED_INDIA_10Y_URL, timeout_s).text
        latest: tuple[date, str] | None = None
        for row in csv.reader(text.splitlines()):
            if len(row) < 2 or _to_float(row[1]) is None:
                continue
            try:
                observed = date.fromisoformat(row[0].strip())
            except ValueError:
                continue
            if latest is None or observed > latest[0]:
                latest = (observed, row[1])
        if latest is None:
            return None
        value = _to_decimal(latest[1])
        # An out-of-bounds latest print is rejected outright rather than replaced by an older one.
        return (value, latest[0].isoformat()) if _within(value, _GSEC_BOUNDS) else None
    except Exception:  # noqa: BLE001 - any network or parse failure means "use the pinned value"
        return None


def _fetch_premiums_xlsx(timeout_s: float) -> dict[str, float] | None:
    """Parse the Damodaran country-risk workbook entirely in memory; ``None`` on any failure."""
    try:
        from openpyxl import load_workbook

        content = _http_get(DAMODARAN_CTRYPREM_XLSX_URL, timeout_s).content
        buffer = io.BytesIO(content)
        workbook = None
        try:
            workbook = load_workbook(buffer, data_only=True)
            for sheet in workbook.worksheets:
                found = _extract_india_premiums(list(sheet.iter_rows(values_only=True)))
                if found is not None:
                    return found
            return None
        finally:
            if workbook is not None:
                workbook.close()
            buffer.close()
    except Exception:  # noqa: BLE001
        return None


def _fetch_premiums_html(timeout_s: float) -> dict[str, float] | None:
    """HTML fallback for the Damodaran country-risk table; ``None`` on any failure."""
    try:
        return _extract_india_premiums(_html_rows(_http_get(DAMODARAN_CTRYPREM_HTML_URL, timeout_s).text))
    except Exception:  # noqa: BLE001
        return None


def sync_live_macro_and_damodaran(timeout_s: float = DEFAULT_HTTP_TIMEOUT_S) -> dict:
    """Fetch the India 10Y yield and Damodaran India risk premiums (opt-in; never raises on failure).

    Args:
        timeout_s: Per-request timeout in seconds.  Up to three requests run in sequence.

    Returns:
        ``{"india_10y_gsec", "gsec_obs_date", "mature_erp", "india_crp", "india_default_spread",
        "sources": {"gsec", "damodaran_crp"}, "synced_at", "live_ok"}``.  Rates are decimals.
        ``live_ok`` is ``True`` only when BOTH the yield and the Damodaran figures are live; check
        ``sources`` for partial success.  On fallback the source (and ``gsec_obs_date`` for the yield)
        is ``PINNED_SOURCE_LABEL``.

    Note:
        The FRED series is a monthly average published with a lag, so a live ``gsec_obs_date`` can be
        older than ``MACRO_DATA_AS_OF``.  ``INDIA_MACRO_DEFAULTS`` is never modified.
    """
    gsec = _fetch_india_gsec(timeout_s)
    gsec_value, gsec_date = gsec if gsec is not None else (DEFAULT_INDIA_10Y_GSEC, PINNED_SOURCE_LABEL)
    gsec_source = "fred_INDIRLTLT01STM" if gsec is not None else PINNED_SOURCE_LABEL

    premiums = _fetch_premiums_xlsx(timeout_s)
    premium_source = "damodaran_ctryprem_xlsx"
    if premiums is None:
        premiums = _fetch_premiums_html(timeout_s)
        premium_source = "damodaran_ctryprem_html"
    premiums_live = premiums is not None
    if premiums is None:
        premium_source = PINNED_SOURCE_LABEL
        premiums = {
            "mature_erp": float(INDIA_MACRO_DEFAULTS["mature_market_erp"]),
            "india_crp": float(INDIA_MACRO_DEFAULTS["india_country_risk_premium"]),
            "india_default_spread": float(INDIA_MACRO_DEFAULTS["india_sovereign_default_spread"]),
        }

    return {
        "india_10y_gsec": gsec_value,
        "gsec_obs_date": gsec_date,
        "mature_erp": premiums["mature_erp"],
        "india_crp": premiums["india_crp"],
        "india_default_spread": premiums["india_default_spread"],
        "sources": {"gsec": gsec_source, "damodaran_crp": premium_source},
        "synced_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "live_ok": gsec is not None and premiums_live,
    }


def fetch_damodaran_sector_betas(timeout_s: float = DEFAULT_HTTP_TIMEOUT_S) -> dict[str, float] | None:
    """Fetch Damodaran's industry unlevered betas from the HTML page (opt-in; never raises on failure).

    These are US industry betas under Damodaran's own industry names, which differ from the keys of
    ``INDIA_SECTOR_BETAS``; they are returned for reference and are not merged into the pinned table.
    The cash-corrected column is preferred (matching the pinned table's definition), with the plain
    "Unlevered beta" column as the fallback.  "Total Market" aggregate rows are excluded.

    Args:
        timeout_s: Request timeout in seconds.

    Returns:
        ``{industry_name: unlevered_beta}`` with every beta inside 0.1 to 3.0, or ``None`` when offline,
        on error, or when fewer than 50 industries parse.
    """
    try:
        name_col: int | None = None
        beta_col: int | None = None
        betas: dict[str, float] = {}
        for row in _html_rows(_http_get(DAMODARAN_BETAS_URL, timeout_s).text):
            labels = [cell.lower() for cell in row]
            if "industry name" in labels:
                corrected = [i for i, x in enumerate(labels) if "unlevered beta" in x and "cash" in x]
                plain = [i for i, x in enumerate(labels) if x == "unlevered beta"]
                if corrected or plain:
                    name_col, beta_col = labels.index("industry name"), (corrected or plain)[0]
                continue
            if name_col is None or beta_col is None or len(row) <= max(name_col, beta_col):
                continue
            name, beta = row[name_col], _to_float(row[beta_col])
            if name and not name.lower().startswith("total market") and _within(beta, _BETA_BOUNDS):
                betas[name] = beta
        return betas if len(betas) >= _MIN_BETA_INDUSTRIES else None
    except Exception:  # noqa: BLE001
        return None


__all__ = [
    "MANTIS_VERSION",
    "MACRO_DATA_AS_OF",
    "macro_data_age_days",
    "DEFAULT_INDIA_10Y_GSEC",
    "sync_live_macro_and_damodaran",
    "fetch_damodaran_sector_betas",
    "INDIA_MACRO_DEFAULTS",
    "SYNTHETIC_RATING_TABLE_LARGE_CAP",
    "SYNTHETIC_RATING_TABLE_SMALL_CAP",
    "INDIA_SECTOR_BETAS",
    "SUB_SECTOR_PARENT",
    "SECTOR_TRADING_MULTIPLES",
    "LARGE_CAP_THRESHOLD_INR_CR",
    "SOURCE_TAG_MACRO",
    "SOURCE_TAG_RATING",
    "SOURCE_TAG_MULTIPLES",
    "validate_macro_defaults",
    "compute_icr",
    "get_synthetic_credit_spread",
    "get_sector_benchmarks",
    "get_sector_multiples",
    "resolve_sector_label",
    "validate_sector_tables",
    "DEFAULT_SECTOR",
]
