"""
sector_router.py
================
MANTIS, engineered by Dinu Denny Culas.

Deterministic router that maps any NSE / BSE ``CompanyFinancials`` (see ``ingest.py``)
to exactly one institutional valuation framework, with an audit trail.

Priority order (first match wins):
    1. financial_services
    2. high_growth_pre_profit
    3. conglomerate
    4. cyclical
    5. core_corporate

Routing uses only sector / industry labels and reported numbers. It never looks at
company names or tickers, makes no network calls and does not mutate its input.

Definitions used by the triggers:
    FCF          EBIT x (1 - t) + D&A - CapEx - change in NWC (the ``ingest.py`` FCFF
                 definition). No tax credit is taken on negative EBIT.
    Implied EV   Market cap + debt + leases + minority interest - cash. Investments are
                 not deducted because they are the quantity being measured. Market cap
                 is used when implied EV is not positive.
    Margin std   Sample standard deviation (ddof=1) of EBIT / revenue over the latest
                 10 fiscal years that have positive revenue.
"""

from __future__ import annotations

import math
import re
from dataclasses import asdict, dataclass
from typing import TYPE_CHECKING, Any

import numpy as np

if TYPE_CHECKING:
    from ingest import CompanyFinancials

__all__ = ["ROUTE_IDS", "SectorRoute", "route_company", "route_summary_dict"]

ROUTE_IDS: tuple[str, ...] = (
    "core_corporate",
    "financial_services",
    "conglomerate",
    "cyclical",
    "high_growth_pre_profit",
)

# Thresholds (all comparisons are strict "greater than" unless a name says MIN)
NON_OP_INVESTMENT_THRESHOLD: float = 0.10
MIN_SEGMENTS: int = 3
HOLDCO_DISCOUNT: float = 0.20
MARGIN_STD_THRESHOLD: float = 0.06
MARGIN_MIN_YEARS: int = 5
MARGIN_LOOKBACK_YEARS: int = 10
HIGH_REVENUE_GROWTH: float = 0.20
STATUTORY_TAX_RATE: float = 0.2517
MAX_EFFECTIVE_TAX_RATE: float = 0.35

_FINANCIAL_PATTERNS: tuple[str, ...] = (
    r"\bbank(?:s|ing)?\b",
    r"\bnbfcs?\b",
    r"\bnon[- ]banking financ",
    r"\bfinance\b",
    r"\bfinancial services\b",
    r"\bhfcs?\b",
    r"\bmicro[- ]?finance\b",
    r"\binsur(?:ance|er|ers)\b",
    r"\b(?:stock[- ]?)?brok(?:ing|erage|er|ers)\b",
    r"\blend(?:ing|er|ers)\b",
    r"\bcredit services\b",
    r"\bcapital markets\b",
    r"\bgold loans?\b",
)

_CYCLICAL_PATTERNS: tuple[str, ...] = (
    r"\bmetals?\b",
    r"\bsteel\b",
    r"\balumini?um\b",
    r"\bcopper\b",
    r"\bzinc\b",
    r"\bmining\b",
    r"\bcoal\b",
    r"\bcement\b",
    r"\bbuilding materials\b",  # Yahoo Finance industry label for cement makers
    r"\boil (?:and )?gas\b",
    r"\bpetroleum\b",
    r"\brefin(?:ing|er|ers|ery|eries)\b",
    r"\bsugar\b",
    r"chemicals?\b",             # also petrochemicals and agrochemicals
    r"\bshipping\b",
)

# Whole-label matches only, so "Diversified Metals" is not read as a conglomerate
_DIVERSIFIED_LABELS: frozenset[str] = frozenset(
    {"diversified", "diversified holdings", "diversified operations", "diversified companies"}
)


@dataclass(frozen=True)
class SectorRoute:
    """The valuation framework selected for one company."""

    route_id: str
    display_name: str
    engine_mode: str
    primary_model: str
    secondary_cross_check: str
    dcf_confidence: str
    sotp_recommended: bool
    holdco_discount_default: float
    disabled_metrics: tuple[str, ...]
    focus_metrics: tuple[str, ...]
    rationale: str
    routing_signals: dict[str, Any]


_PROFILES: dict[str, dict[str, Any]] = {
    "financial_services": {
        "display_name": "Financial Services",
        "engine_mode": "excess_return",
        "primary_model": "Excess Return (Residual Income) on Book Equity",
        "secondary_cross_check": "Justified P/B from sustainable ROE and Cost of Equity",
        "dcf_confidence": "MEDIUM",
        "sotp_recommended": False,
        "holdco_discount_default": 0.0,
        "disabled_metrics": ("EV/EBITDA", "FCFF", "Net Working Capital", "Sales-to-Capital"),
        "focus_metrics": ("P/B vs ROE", "NIM %", "GNPA %", "NNPA %", "CAR %"),
    },
    "high_growth_pre_profit": {
        "display_name": "High Growth / Pre-Profit",
        "engine_mode": "ev_sales_plus_fcff",
        "primary_model": "EV/Sales Relative Valuation",
        "secondary_cross_check": "Margin-convergence FCFF DCF",
        "dcf_confidence": "LOW",
        "sotp_recommended": False,
        "holdco_discount_default": 0.0,
        "disabled_metrics": (),
        "focus_metrics": ("EV/Sales", "Rule of 40", "Cash Runway (Months)"),
    },
    "conglomerate": {
        "display_name": "Conglomerate / Holding Structure",
        "engine_mode": "sotp_plus_fcff",
        "primary_model": "Sum-of-the-Parts (SOTP)",
        "secondary_cross_check": "Consolidated FCFF DCF",
        "dcf_confidence": "MEDIUM",
        "sotp_recommended": True,
        "holdco_discount_default": HOLDCO_DISCOUNT,
        "disabled_metrics": (),
        "focus_metrics": ("SOTP NAV per Share", "Holdco Discount %", "Non-Op Investments / EV",
                          "Consolidated ROCE"),
    },
    "cyclical": {
        "display_name": "Cyclical / Commodity",
        "engine_mode": "normalized_fcff",
        "primary_model": "Mid-Cycle Normalized FCFF DCF",
        "secondary_cross_check": "EV/Invested Capital vs Mid-Cycle ROIC",
        "dcf_confidence": "MEDIUM",
        "sotp_recommended": False,
        "holdco_discount_default": 0.0,
        "disabled_metrics": (),
        "focus_metrics": ("EV/Invested Capital", "Mid-Cycle EBIT Margin"),
    },
    "core_corporate": {
        "display_name": "Core Corporate",
        "engine_mode": "fcff",
        "primary_model": "FCFF DCF (WACC)",
        "secondary_cross_check": "Peer EV/EBITDA and P/E",
        "dcf_confidence": "HIGH",
        "sotp_recommended": False,
        "holdco_discount_default": 0.0,
        "disabled_metrics": (),
        "focus_metrics": ("EV/EBITDA", "P/E", "ROCE", "FCFF Yield"),
    },
}


def _normalise(label: Any) -> str:
    """Lower-case a label, spell out '&' and collapse whitespace."""
    text = str(label or "").lower().replace("&", " and ")
    return re.sub(r"\s+", " ", text).strip()


def _first_match(labels: tuple[str, ...], patterns: tuple[str, ...]) -> str | None:
    """Return the text of the first pattern hit across the labels, else None."""
    for label in labels:
        for pattern in patterns:
            hit = re.search(pattern, label)
            if hit:
                return hit.group(0)
    return None


def _rounded(value: float | None, digits: int = 2) -> float | None:
    """Round a finite number; anything else becomes None."""
    if value is None or not math.isfinite(value):
        return None
    return round(float(value), digits)


def _latest_fcf(company: CompanyFinancials) -> float:
    """Latest-year unlevered free cash flow in INR Cr."""
    last = company.historical_df.iloc[-1]
    ebit, ebt = float(last["ebit"]), float(last["ebt"])
    tax_rate = 0.0
    if ebit > 0.0:
        tax_rate = STATUTORY_TAX_RATE
        if ebt > 0.0:
            tax_rate = float(np.clip(float(last["tax_expense"]) / ebt, 0.0, MAX_EFFECTIVE_TAX_RATE))
    return (ebit * (1.0 - tax_rate) + float(last["depreciation"])
            - float(last["capex"]) - float(last["change_in_nwc"]))


def _segment_count(company: CompanyFinancials) -> int | None:
    """Distinct segment hints, if the object carries any (optional attribute)."""
    for name in ("segments", "segment_hints"):
        segments = getattr(company, name, None)
        if segments and not isinstance(segments, str):
            return len({str(item).strip().lower() for item in segments if str(item).strip()})
    return None


def _build_signals(company: CompanyFinancials) -> dict[str, Any]:
    """Compute every quantitative trigger once, so each route carries the same audit keys."""
    df = company.historical_df
    revenue = df["revenue"].to_numpy(dtype=float)
    ebit = df["ebit"].to_numpy(dtype=float)

    valid = revenue > 0.0
    margins = (ebit[valid] / revenue[valid])[-MARGIN_LOOKBACK_YEARS:]
    margin_std = float(np.std(margins, ddof=1)) if margins.size >= 2 else None

    latest_revenue, latest_ebit = float(revenue[-1]), float(ebit[-1])
    prior_ebit = float(ebit[-2]) if ebit.size >= 2 else None
    growth = None
    if revenue.size >= 2 and revenue[-2] > 0.0:
        growth = latest_revenue / float(revenue[-2]) - 1.0

    bridge = company.valuation_balance_sheet()
    investments = float(bridge["investments_cr"])
    market_cap = float(company.market_cap_cr)
    implied_ev = (market_cap + float(bridge["total_debt_cr"]) + float(bridge["lease_liabilities_cr"])
                  + float(bridge["minority_interest_cr"]) - float(bridge["cash_cr"]))
    base = implied_ev if implied_ev > 0.0 else market_cap
    inv_ratio = investments / base if base > 0.0 else None

    return {
        "sector_tag": str(company.sector or ""),
        "industry_tag": str(company.industry or ""),
        "archetype": str(company.archetype),
        "has_banking_layout": bool(company.has_banking_layout),
        "latest_fiscal_year": str(df.index[-1]),
        "latest_ebit_cr": _rounded(latest_ebit),
        "prior_ebit_cr": _rounded(prior_ebit),
        "latest_fcf_cr": _rounded(_latest_fcf(company)),
        "latest_ebit_margin_pct": _rounded(100.0 * latest_ebit / latest_revenue
                                           if latest_revenue > 0.0 else None),
        "revenue_growth_pct": _rounded(None if growth is None else 100.0 * growth),
        "negative_ebit_years": [str(year) for year, value in zip(df.index, ebit) if value < 0.0],
        "ebit_margin_std_bps": _rounded(None if margin_std is None else 10_000.0 * margin_std, 1),
        "ebit_margin_years": int(margins.size),
        "investments_cr": _rounded(investments),
        "implied_ev_cr": _rounded(implied_ev),
        "non_op_inv_to_ev_pct": _rounded(None if inv_ratio is None else 100.0 * inv_ratio),
        "balance_sheet_anchor": str(bridge["anchor"]),
        "segment_count": _segment_count(company),
    }


def _financial_triggers(signals: dict[str, Any], labels: tuple[str, ...]) -> list[str]:
    triggers: list[str] = []
    if signals["has_banking_layout"]:
        triggers.append("a bank / NBFC statement layout")
    keyword = _first_match(labels, _FINANCIAL_PATTERNS)
    if keyword:
        triggers.append(f"the sector / industry keyword '{keyword}'")
    if signals["archetype"] == "financial_services":
        triggers.append("the ingestion archetype 'financial_services'")
    return triggers


def _pre_profit_triggers(signals: dict[str, Any]) -> list[str]:
    ebit, prior, fcf = signals["latest_ebit_cr"], signals["prior_ebit_cr"], signals["latest_fcf_cr"]
    margin, growth = signals["latest_ebit_margin_pct"], signals["revenue_growth_pct"]
    triggers: list[str] = []
    if ebit is not None and prior is not None and ebit < 0.0 and prior < 0.0:
        triggers.append(f"EBIT was negative in both of the latest two years ({prior:,.0f} and {ebit:,.0f} Cr)")
    if ebit is not None and fcf is not None and ebit <= 0.0 and fcf < 0.0:
        triggers.append(f"latest EBIT ({ebit:,.0f} Cr) is not positive and FCF ({fcf:,.0f} Cr) is negative")
    # Specified as its own rule; a negative margin means it always coincides with the rule above
    if (fcf is not None and growth is not None and margin is not None
            and fcf < 0.0 and growth > 100.0 * HIGH_REVENUE_GROWTH and margin < 0.0):
        triggers.append(f"revenue grew {growth:.1f}% with a {margin:.1f}% operating margin and negative FCF")
    return triggers


def _conglomerate_triggers(signals: dict[str, Any], labels: tuple[str, ...]) -> list[str]:
    triggers: list[str] = []
    if any(label in _DIVERSIFIED_LABELS or re.search(r"\bconglomerates?\b", label) for label in labels):
        triggers.append("the sector / industry is classified as Diversified or Conglomerate")
    ratio = signals["non_op_inv_to_ev_pct"]
    if ratio is not None and ratio > 100.0 * NON_OP_INVESTMENT_THRESHOLD:
        triggers.append(f"non-operating investments of {signals['investments_cr']:,.0f} Cr equal {ratio:.1f}% "
                        f"of enterprise value (threshold {NON_OP_INVESTMENT_THRESHOLD:.0%})")
    count = signals["segment_count"]
    if count is not None and count >= MIN_SEGMENTS:
        triggers.append(f"{count} business segments are reported")
    return triggers


def _cyclical_triggers(signals: dict[str, Any], labels: tuple[str, ...]) -> list[str]:
    triggers: list[str] = []
    keyword = _first_match(labels, _CYCLICAL_PATTERNS)
    if keyword:
        triggers.append(f"the sector / industry keyword '{keyword}' marks a commodity cycle")
    std, years = signals["ebit_margin_std_bps"], signals["ebit_margin_years"]
    if std is not None and years >= MARGIN_MIN_YEARS and std > 10_000.0 * MARGIN_STD_THRESHOLD:
        triggers.append(f"EBIT margin standard deviation is {std:,.0f} bps over {years} years "
                        f"(threshold {10_000.0 * MARGIN_STD_THRESHOLD:,.0f} bps)")
    return triggers


def _rationale(route_id: str, triggers: list[str], signals: dict[str, Any]) -> str:
    if route_id == "core_corporate":
        std = signals["ebit_margin_std_bps"]
        stability = (f"EBIT margin standard deviation is {std:,.0f} bps over {signals['ebit_margin_years']} years"
                     if std is not None else "margin history is too short to measure volatility")
        return (f"No financial, pre-profit, conglomerate or cyclical trigger fired; {stability}. "
                "A standard FCFF DCF is the appropriate primary model.")
    consequence = {
        "financial_services": "Debt is operating raw material here, so equity is valued directly on excess returns.",
        "high_growth_pre_profit": "Current earnings cannot anchor a DCF, so revenue multiples lead with low "
                                  "DCF confidence.",
        "conglomerate": "Distinct assets are valued separately, less a holding company discount.",
        "cyclical": "Margins are normalized across the cycle to avoid capitalizing a peak or trough year.",
    }[route_id]
    return f"Routing triggers: {'; '.join(triggers)}. {consequence}"


def route_company(company: CompanyFinancials) -> SectorRoute:
    """Route a company to exactly one valuation framework (first matching priority wins)."""
    signals = _build_signals(company)
    labels = (_normalise(company.sector), _normalise(company.industry))

    checks = (
        ("financial_services", lambda: _financial_triggers(signals, labels)),
        ("high_growth_pre_profit", lambda: _pre_profit_triggers(signals)),
        ("conglomerate", lambda: _conglomerate_triggers(signals, labels)),
        ("cyclical", lambda: _cyclical_triggers(signals, labels)),
    )
    route_id, priority, triggers = "core_corporate", len(checks) + 1, []
    for position, (candidate, check) in enumerate(checks, start=1):
        found = check()
        if found:
            route_id, priority, triggers = candidate, position, found
            break

    signals["priority"] = priority
    signals["triggers"] = list(triggers) or ["default route"]
    return SectorRoute(
        route_id=route_id,
        rationale=_rationale(route_id, triggers, signals),
        routing_signals=signals,
        **_PROFILES[route_id],
    )


def route_summary_dict(route: SectorRoute) -> dict[str, Any]:
    """JSON-serializable copy of a route (tuples become lists) for ``TruthObject``."""
    summary = asdict(route)
    summary["disabled_metrics"] = list(route.disabled_metrics)
    summary["focus_metrics"] = list(route.focus_metrics)
    return summary
