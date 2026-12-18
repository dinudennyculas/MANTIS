"""
truth_object.py
===============
MANTIS (forensic patch), engineered by Dinu Denny Culas.

The single immutable, hashed, read-only data contract between the valuation engine
and every consumer (IB Mode, Research Mode, Excel, PDF tear sheet, research PDF and
the AI gatekeeper).  Pure and offline: no network, no file access, no clock reads.

Two fingerprints are carried:
    truth_hash      "TRUTH-XXXXXXXXXX".  Covers valuation, bridge, share bridge,
                    assumptions, route and the valuation date.  This is the printed ID.
    content_digest  Covers every section (also forensics, SOTP, governance and so on),
                    so verification catches a change anywhere in the object.

Unit conventions:
    *_cr    INR Crores
    *_pct   percent points (12.5 means 12.5%), except inside assumptions lineage
    *_bps   basis points
    rates without a suffix (wacc, terminal_roic, margins, growth) are decimals
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import math
import re
from dataclasses import dataclass, fields
from typing import TYPE_CHECKING, Any

import numpy as np

from sector_router import SectorRoute, route_company, route_summary_dict

if TYPE_CHECKING:
    from dcf_engine import DCFAssumptions, DCFResult
    from ingest import CompanyFinancials

__all__ = [
    "MANTIS_VERSION",
    "TruthObject",
    "build_truth_object",
    "compute_forensics",
    "compute_triangulation",
    "build_judgment_matrix",
    "serialize_truth_snapshot",
    "diff_truth_objects",
    "verify_report_accuracy",
    "BADGE_VERIFIED",
    "BADGE_VERIFIED_DETERMINISTIC",
    "BADGE_FAILED",
    "HOLDCO_NOT_APPLIED_LABEL",
    "canonical_verification_badge",
    "applied_holdco_discount",
    "build_ic_methodology_notes",
    "resort_judgment_matrix",
]

MANTIS_VERSION: str = "MANTIS"        # brand only: no numeric release tag anywhere

CASH_CONVERSION_FLOOR: float = 0.70
RECEIVABLES_SPREAD_LIMIT: float = 0.05
DIVIDEND_COVERAGE_LIMIT_PCT: float = 90.0
TRIANGULATION_GAP_LIMIT_PCT: float = 20.0
TV_SHARE_HIGH_PCT: float = 75.0
# Review prompts chosen for MANTIS; they are screening heuristics, not regulatory limits
CONTINGENT_REVIEW_PCT: float = 20.0
RPT_REVIEW_PCT: float = 10.0
FORENSIC_WINDOW_YEARS: int = 5
FORENSIC_MIN_YEARS: int = 3
RECEIVABLES_CAGR_YEARS: int = 3
IDENTITY_TOL_CR: float = 1.0
PRICE_TOL_ABS: float = 0.01
PRICE_TOL_REL: float = 1e-6

BADGE_VERIFIED: str = "100% MATH VERIFIED (DETERMINISTIC)"
#: the AI layer is removed, so a run with no AI claims is certified as arithmetic-only DETERMINISTIC.  This is the
# single canonical badge read by Excel, the tear-sheet PDF, the research PDF, the PNG card and the UI.
BADGE_VERIFIED_DETERMINISTIC: str = "100% MATH VERIFIED (DETERMINISTIC)"
BADGE_FAILED: str = "VERIFICATION FAILED"
HOLDCO_NOT_APPLIED_LABEL: str = "0.00% (Not applied \u2014 SOTP not built)"

ALLOCATION_KEYS: tuple[str, ...] = ("CapEx", "Dividends/Buybacks", "Debt Paydown", "Cash Built")

_HASHED_SECTIONS: tuple[str, ...] = (
    "valuation_date", "valuation", "bridge", "share_bridge", "assumptions_snapshot", "route",
)

_PRIORITY_RANK: dict[str, int] = {"HIGH": 0, "MEDIUM": 1, "LOW": 2}

_EXPECTED_MODELS: dict[str, tuple[str, ...]] = {
    "core_corporate": ("fcff",),
    "financial_services": ("excess_return",),
    "conglomerate": ("fcff", "normalized_fcff"),
    "cyclical": ("normalized_fcff",),
    "high_growth_pre_profit": ("convergence_fcff",),
}

_ASSUMPTION_KEYS: tuple[str, ...] = (
    "forecast_years", "initial_rev_growth", "terminal_growth", "target_ebit_margin",
    "margin_convergence_year", "sales_to_capital_ratio", "terminal_roic", "terminal_roe",
    "terminal_roe_spread", "initial_roe", "initial_payout_ratio", "initial_tax_rate",
    "marginal_tax_rate", "beta_override", "use_bottom_up_beta", "bottom_up_unlevered_beta",
    "india_10y_gsec", "sovereign_default_spread", "mature_market_erp", "india_crp",
    "mid_year_convention", "terminal_method", "exit_ev_ebitda_multiple", "model_override",
    "use_ttm_anchor", "use_stub_period", "use_nol_carryforward", "nol_opening_balance_cr",
    "operating_mode", "dso_days", "dio_days", "dpo_days", "maint_capex_pct_rev",
    "growth_capex_pct_inc_rev", "employee_option_value_cr", "esop_options_cr", "esop_strike_price",
    "non_operating_investments_cr", "non_op_investments_haircut_pct", "preferred_stock_cr",
    "unfunded_pension_cr", "minority_interest_override_cr", "auto_estimate_nci",
    "nci_valuation_basis", "accrete_fy_end_value", "actual_interim_dividends_cr",
    "use_cash_adjusted_beta", "esg_exclusion_premium_bps", "fade_s2c_to_terminal",
    "warrants_convertibles_override_cr", "ttm_shock_auto_triggered", "ttm_shock_bps",
    "macro_as_of", "macro_source",
)

# Drivers checked for drift between the caller's assumptions and the ones the engine used
_MISMATCH_KEYS: tuple[str, ...] = (
    "initial_rev_growth", "terminal_growth", "target_ebit_margin", "sales_to_capital_ratio",
    "india_10y_gsec", "beta_override", "forecast_years",
)


# --------------------------------------------------------------------------- #
# Text de-duplication and priority sorting
# --------------------------------------------------------------------------- #
_PAREN_RX = re.compile(r"\([^)]*\)")
_NON_WORD_RX = re.compile(r"[^a-z0-9<>=]+")


def _reason_key(text: Any) -> str:
    """Normalised identity of an anomaly reason: parenthetical amounts, case, punctuation and spacing are ignored,
    so ``"CapEx <= 0 (0 Cr) while revenue > 0"`` and ``"CapEx <= 0 while revenue > 0"`` are the same reason."""
    t = _PAREN_RX.sub(" ", str(text).replace("\u2264", "<=").replace("\u2265", ">=")).lower()
    return _NON_WORD_RX.sub(" ", t).strip()


def _dedupe_reasons(items: Any) -> list[str]:
    """Order-preserving de-duplication of reason strings; of near-duplicates the most informative (longest) wins."""
    best: dict[str, str] = {}
    order: list[str] = []
    for item in items or []:
        text = str(item).strip()
        if not text:
            continue
        key = _reason_key(text)
        if key not in best:
            best[key] = text
            order.append(key)
        elif len(text) > len(best[key]):
            best[key] = text
    return [best[key] for key in order]


def _dedupe_flags(flags: list[str]) -> list[str]:
    """Drop repeated forensic flags (case / whitespace-insensitive), keeping the first occurrence."""
    seen: set[str] = set()
    out: list[str] = []
    for flag in flags:
        key = " ".join(str(flag).lower().split())
        if key and key not in seen:
            seen.add(key)
            out.append(flag)
    return out


def resort_judgment_matrix(rows: list[dict]) -> list[dict]:
    """Stable re-sort by chance_to_change (HIGH, MEDIUM, LOW).  Call it after ANY priority override so a LOW row
    can never sit above a MEDIUM row; equal priorities keep their existing relative order."""
    return sorted(rows, key=lambda row: _PRIORITY_RANK.get(str(row.get("chance_to_change")), len(_PRIORITY_RANK)))


# --------------------------------------------------------------------------- #
# Read-only containers and canonicalisation
# --------------------------------------------------------------------------- #
def _read_only(*_args: Any, **_kwargs: Any) -> None:
    raise TypeError("TruthObject data is read-only; call to_dict() for an editable copy.")


class _FrozenDict(dict):
    """A dict that rejects mutation and still works with json, pandas, pickle and deepcopy."""

    __setitem__ = __delitem__ = __ior__ = _read_only
    clear = pop = popitem = setdefault = update = _read_only

    def __reduce__(self) -> tuple:
        return (_FrozenDict, (dict(self),))


class _FrozenList(list):
    """A list that rejects mutation and still works with json, pandas, pickle and deepcopy."""

    __setitem__ = __delitem__ = __iadd__ = __imul__ = _read_only
    append = extend = insert = remove = pop = clear = sort = reverse = _read_only

    def __reduce__(self) -> tuple:
        return (_FrozenList, (list(self),))


def _freeze(value: Any) -> Any:
    if isinstance(value, dict):
        return _FrozenDict({k: _freeze(v) for k, v in value.items()})
    if isinstance(value, (list, tuple)):
        return _FrozenList(_freeze(v) for v in value)
    return value


def _thaw(value: Any) -> Any:
    if isinstance(value, dict):
        return {k: _thaw(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_thaw(v) for v in value]
    return value


def _clean(value: Any) -> Any:
    """Convert to strict JSON types: non-finite numbers become None, floats keep 12 significant digits."""
    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, np.bool_):
        return bool(value)
    if isinstance(value, (int, np.integer)):
        return int(value)
    if isinstance(value, (float, np.floating)):
        number = float(value)
        if not math.isfinite(number):
            return None
        return 0.0 if number == 0.0 else float(format(number, ".12g"))
    if isinstance(value, str):
        if value.startswith("0.00% (Not applied \u2014"):      # canonical HoldCo label keeps its em dash
            return str(value)
        return str(value).replace("\u2014", "-")
    if isinstance(value, (dt.date, dt.datetime)):
        return value.isoformat()
    if isinstance(value, dict):
        return {str(k): _clean(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_clean(v) for v in value]
    if isinstance(value, (set, frozenset)):
        return sorted((_clean(v) for v in value), key=repr)
    if isinstance(value, np.ndarray):
        return [_clean(v) for v in value.tolist()]
    if type(value).__name__ in ("NAType", "NaTType"):
        return None
    # An unknown object could stringify with a memory address and break determinism
    raise TypeError(f"Cannot place a {type(value).__name__} on a TruthObject.")


def _canonical(payload: Any) -> str:
    return json.dumps(payload, sort_keys=True, separators=(",", ":"), ensure_ascii=True, allow_nan=False)


def _num(value: Any) -> float | None:
    """A finite float, or None."""
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _div(numerator: Any, denominator: Any) -> float | None:
    top, bottom = _num(numerator), _num(denominator)
    if top is None or bottom is None or bottom <= 0.0:
        return None
    return top / bottom


def _hash_of(sections: dict[str, Any]) -> str:
    payload = {name: sections[name] for name in _HASHED_SECTIONS}
    digest = hashlib.sha256(_canonical(payload).encode("utf-8")).hexdigest()
    return f"TRUTH-{digest[:10].upper()}"


def _digest_of(sections: dict[str, Any]) -> str:
    return hashlib.sha256(_canonical(sections).encode("utf-8")).hexdigest()[:16].upper()


# --------------------------------------------------------------------------- #
# The contract
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class TruthObject:
    """Read-only, hashed snapshot of one valuation run.  Build with :func:`build_truth_object`."""

    truth_hash: str
    content_digest: str
    mantis_version: str
    valuation_date: str
    company_meta: dict
    route: dict
    valuation: dict
    bridge: dict
    share_bridge: dict
    archetype_metrics: dict
    sotp: dict | None
    forensics: dict
    triangulation: dict
    judgment_matrix: list[dict]
    governance: dict
    assumptions_snapshot: dict
    ar_citations_available: list[str]
    # -- (defaulted so older call sites keep working) -------------------------------------------------- #
    verification_badge: str = BADGE_VERIFIED_DETERMINISTIC     # the ONE canonical badge string for every consumer
    holdco_discount: dict = None                                # bound to what the bridge / SOTP actually applied
    ic_methodology_notes: list = None                           # concise structured investment-committee notes

    def __post_init__(self) -> None:
        if self.holdco_discount is None:
            object.__setattr__(self, "holdco_discount", _holdco_not_applied())
        if self.ic_methodology_notes is None:
            object.__setattr__(self, "ic_methodology_notes", [])
        for item in fields(self):
            object.__setattr__(self, item.name, _freeze(getattr(self, item.name)))

    def __hash__(self) -> int:
        return hash((self.truth_hash, self.content_digest))

    def to_dict(self) -> dict:
        """A detached, editable, JSON-ready copy of every section."""
        return {item.name: _thaw(getattr(self, item.name)) for item in fields(self)}

    def valid_metric_keys(self) -> set[str]:
        """Every dot path in :meth:`to_dict`, including parent nodes and list positions."""
        keys: set[str] = set()

        def walk(node: Any, prefix: str) -> None:
            if isinstance(node, dict):
                items = node.items()
            elif isinstance(node, list):
                items = enumerate(node)
            else:
                return
            for key, child in items:
                path = f"{prefix}.{key}" if prefix else str(key)
                keys.add(path)
                walk(child, path)

        walk(self.to_dict(), "")
        return keys

    def extract_numeric_pool(self) -> set[float]:
        """Numbers a report may legitimately quote.

        Every number is included raw.  Ratio-sized values (magnitude up to 10) are also included
        multiplied by 100, and ``*_pct`` / ``*_bps`` values divided by 100.  Money and price figures
        are deliberately not multiplied, which would let unrelated numbers pass validation.
        """
        pool: set[float] = set()

        def add(number: float) -> None:
            pool.add(float(format(number, ".12g")))

        def walk(node: Any, scaled_parent: bool) -> None:
            if isinstance(node, dict):
                for key, child in node.items():
                    name = str(key)
                    walk(child, scaled_parent or name.endswith(("_pct", "_bps"))
                         or name == "capital_allocation_scorecard")
            elif isinstance(node, list):
                for child in node:
                    walk(child, scaled_parent)
            else:
                number = None if isinstance(node, str) else _num(node)
                if number is None:
                    return
                add(number)
                if abs(number) <= 10.0:
                    add(number * 100.0)
                if scaled_parent:
                    add(number / 100.0)

        walk(self.to_dict(), False)
        return pool

    def chart_bridge_data(self) -> dict:
        """Six-key input for ``ui_theme.build_ev_to_equity_waterfall``.

        Reconciles exactly: EV + cash_and_non_op - debt - leases - minority_interest = equity_value.
        ``debt`` includes preferred stock, unfunded pension and employee options; ``cash_and_non_op``
        includes the net roll-forward to the valuation date.  On the Excess Return route enterprise
        value is undefined, so only ``equity_value`` is non-zero and the chart should be hidden.
        """
        br = self.bridge
        equity = br["equity_value_cr"] or 0.0
        keys = ("enterprise_value", "cash_and_non_op", "debt", "leases", "minority_interest")
        if br["operating_ev_cr"] is None:
            return {**dict.fromkeys(keys, 0.0), "equity_value": equity}
        roll_forward = equity - (br["equity_value_pre_roll_forward_cr"] or 0.0)
        return {
            "enterprise_value": br["operating_ev_cr"],
            "cash_and_non_op": br["cash_cr"] + br["non_op_investments_cr"] + roll_forward,
            "debt": (br["debt_ex_leases_cr"] + br["preferred_stock_cr"] + br["unfunded_pension_cr"]
                     + br["employee_options_cr"]),
            "leases": br["lease_liabilities_cr"],
            "minority_interest": br["minority_interest_cr"],
            "equity_value": equity,
        }


# --------------------------------------------------------------------------- #
#: canonical badge, applied HoldCo discount, IC methodology notes
# --------------------------------------------------------------------------- #
def _holdco_not_applied() -> dict:
    return {"applied": False, "discount": 0.0, "discount_pct": 0.0, "label": HOLDCO_NOT_APPLIED_LABEL,
            "source": "not_applied", "basis": "No SOTP was built, so no holding-company haircut entered the bridge."}


def applied_holdco_discount(sotp_result: dict | None) -> dict:
    """The holding-company discount that was ACTUALLY applied in the SOTP, never a route default.

    ``discount`` is a decimal (0.20 = 20%); with no SOTP, or an SOTP with no listed associates (a nil haircut base),
    it is exactly ``0.0`` and the label reads ``"0.00% (Not applied - SOTP not built)"``.  For an SOTP with listed
    associates the value-weighted effective discount ``1 - sum(value) / sum(value before discount)`` is reported, and
    ``per_associate`` lists each stake's own discount.
    """
    if not isinstance(sotp_result, dict):
        return _holdco_not_applied()
    rows = [row for row in (sotp_result.get("associates") or []) if isinstance(row, dict)]
    gross = sum(_num(row.get("stake_value_before_discount_cr")) or 0.0 for row in rows)
    net = sum(_num(row.get("value_cr")) or 0.0 for row in rows)
    default = _num(sotp_result.get("holdco_discount_default"))
    if rows and gross > 0.0:
        effective = min(max(1.0 - net / gross, 0.0), 1.0)
        return {
            "applied": True, "discount": effective, "discount_pct": 100.0 * effective,
            "label": f"{100.0 * effective:.2f}% (Applied in SOTP, value-weighted across {len(rows)} listed stake(s))",
            "source": "sotp_associates",
            "per_associate": [{"name": str(row.get("name", "")), "discount": _num(row.get("holdco_discount"))}
                              for row in rows],
            "basis": "1 - sum(stake value after discount) / sum(stake value before discount).",
        }
    if default is not None and default > 0.0:
        return {"applied": False, "discount": 0.0, "discount_pct": 0.0,
                "label": "0.00% (Not applied \u2014 SOTP has no listed associate stakes)",
                "source": "sotp_no_associates",
                "basis": f"A {100.0 * default:.2f}% default was supplied but there is no listed stake to haircut."}
    return {"applied": False, "discount": 0.0, "discount_pct": 0.0,
            "label": "0.00% (Not applied \u2014 SOTP has no listed associate stakes)", "source": "sotp_no_associates",
            "basis": "The SOTP was built without listed associate stakes, so no holding-company haircut applies."}


def canonical_verification_badge(report: dict | None = None, truth_obj: "TruthObject | None" = None) -> str:
    """The single canonical badge string for Excel, the tear-sheet PDF, the research PDF, the PNG card and the UI.

    Read ``verify_report_accuracy(...)["verification_badge"]`` when a report exists, else the object's own field.
    Every exporter must call this (or read those fields) instead of hard-coding a badge string.
    """
    if isinstance(report, dict):
        return str(report.get("verification_badge") or report.get("badge") or BADGE_FAILED)
    if truth_obj is not None:
        return str(truth_obj.verification_badge)
    return BADGE_VERIFIED_DETERMINISTIC


def build_ic_methodology_notes(result: "DCFResult", route: SectorRoute | None = None, *,
                               sotp_result: dict | None = None) -> list[dict]:
    """Concise structured investment-committee methodology notes (deterministic; numbers come from ``result``)."""
    a, br = result.assumptions, result.equity_bridge
    lender = result.model_type == "excess_return" or (route is not None and getattr(route, "route_id", "") == "financial_services")
    esg_bps = _num(getattr(a, "esg_exclusion_premium_bps", 0.0)) or 0.0
    notes: list[dict] = []

    if lender:
        roe_t = _num((result.terminal_value_breakdown or {}).get("terminal_roe"))
        if roe_t is None:
            roe_t = _num((result.terminal_value_breakdown or {}).get("terminal_roic_used"))
        roe_text = "n/a" if roe_t is None else f"{100.0 * roe_t:.1f}%"
        ke_val = _num((result.wacc_breakdown or {}).get("cost_of_equity"))
        ke_text = "n/a" if ke_val is None else f"{100.0 * ke_val:.2f}%"
        g_val = _num(getattr(a, "terminal_growth", None))
        g_text = "n/a" if g_val is None else f"{100.0 * g_val:.2f}%"
        notes.append({
            "id": "excess_return_residual_income",
            "topic": "Excess Return (residual income) equity valuation",
            "status": "ACTIVE",
            "note": (f"Equity is valued directly as BV0 + PV(explicit excess returns) + PV(terminal excess return) "
                     f"at Ke ({ke_text}) and terminal ROE ({roe_text}) fading to terminal growth ({g_text}); "
                     "sales-to-capital fade, EV/EBITDA and corporate WACC are not used for lenders."),
        })
        notes.append({
            "id": "esg_ke_surcharge",
            "topic": "ESG / exclusion cost-of-equity surcharge",
            "esg_surcharge_bps": esg_bps,
            "note": (f"Cost-of-equity ESG surcharge is {esg_bps:.0f} bps; regulatory and credit-cycle tail risk "
                     "is captured in scenario and Monte Carlo assumptions rather than stacked inside Ke."
                     if abs(esg_bps) < 1e-9 else
                     f"An ESG exclusion premium of {esg_bps:.0f} bps is added to cost of equity (Ke); verify "
                     "scenario and Monte Carlo shocks do not duplicate the same risk."),
        })
        est_nci = max(
            float(getattr(result.company, "estimated_minority_interest_cr", 0.0) or 0.0),
            float(result.company.historical_df["minority_interest"].iloc[-1])
            if hasattr(result.company, "historical_df") and "minority_interest" in result.company.historical_df.columns else 0.0,
        )
        notes.append({
            "id": "bank_subsidiary_sotp_note",
            "topic": "Subsidiary book carrying value & SOTP check",
            "estimated_nci_cr": est_nci,
            "note": ("Consolidated book equity carries listed subsidiaries at historical book cost; where material "
                     f"subsidiaries or NCI exist (est. INR {est_nci:,.0f} Cr), pair with a Bank + Subsidiaries SOTP."),
        })
        return notes

    terminal = _num((result.terminal_value_breakdown or {}).get("terminal_roic_used"))
    cap_pct = 25.0
    non_op = _num(br.get("plus_non_operating_investments")) or 0.0
    haircut = _num(getattr(a, "non_op_investments_haircut_pct", 0.0)) or 0.0
    fade = bool(getattr(a, "fade_s2c_to_terminal", False))
    terminal_text = "n/a" if terminal is None else f"{100.0 * terminal:.1f}%"
    notes.append({
        "id": "s2c_fade_reinvestment_bridge",
        "topic": "Sales-to-capital fade",
        "status": "ON" if fade else "OFF",
        "note": ("The sales-to-capital ratio fades from its near-term level to the terminal ratio implied by "
                 f"g / ROIC, which is a reinvestment bridge: Reinvestment rate = g / ROIC, so ROIC converges "
                 f"smoothly to the {cap_pct:.0f}% terminal cap (used: {terminal_text}) instead of jumping at the "
                 "terminal year. It is arithmetic, not a view on competitive advantage."
                 if fade else
                 "The sales-to-capital fade is off; Year-N reinvestment uses the constant ratio and the terminal "
                 f"ROIC ({terminal_text}) is applied directly, capped at {cap_pct:.0f}%."),
    })
    notes.append({
        "id": "esg_wacc_surcharge_zero",
        "topic": "ESG / sin-stock WACC surcharge",
        "esg_surcharge_bps": esg_bps,
        "note": (f"ESG WACC surcharge is {esg_bps:.0f} bps. Regulatory and sin-stock tail risk (taxation, "
                 "advertising or sale restrictions) is priced explicitly in the Bear / Shock scenario and the Monte "
                 "Carlo jump component, so a permanent discount-rate premium on top would double-count it."
                 if abs(esg_bps) < 1e-9 else
                 f"An ESG exclusion premium of {esg_bps:.0f} bps is added to WACC; confirm the Bear / Shock "
                 "scenario and the Monte Carlo jump do not also price the same tail risk."),
    })
    notes.append({
        "id": "non_op_investments_haircut_reminder",
        "topic": "Non-operating investments haircut",
        "non_op_investments_cr": non_op,
        "haircut_pct": 100.0 * haircut,
        "note": ("Book investments can include listed associates and strategic stakes that are valued at market in "
                 "a SOTP; remove them from this line (or haircut them) before adding it to the bridge so they are "
                 f"not counted twice. Current haircut: {100.0 * haircut:.1f}% on INR {non_op:,.0f} Cr."),
    })
    return notes


# --------------------------------------------------------------------------- #
# Forensics
# --------------------------------------------------------------------------- #
def _history_column(company: CompanyFinancials, column: str) -> dict[str, float]:
    df = company.historical_df
    if column not in df.columns:
        return {}
    return {str(year): number for year, value in zip(df.index, df[column])
            if (number := _num(value)) is not None}


def _reported(company: CompanyFinancials, name: str) -> dict[str, float]:
    raw = getattr(company, name, None) or {}
    return {str(year): number for year, value in raw.items() if (number := _num(value)) is not None}


def _conversion(cfo: dict[str, float], base: dict[str, float],
                window: list[str]) -> tuple[float | None, list[str]]:
    """Cumulative CFO over cumulative base across matched years (needs at least three)."""
    matched = [year for year in window if year in cfo and year in base]
    if len(matched) < FORENSIC_MIN_YEARS:
        return None, matched
    return _div(sum(cfo[y] for y in matched), sum(base[y] for y in matched)), matched


def _percentages(amounts: list[float], base: float) -> list[float]:
    """Two-decimal shares of ``base``; rounding residue goes to the largest bucket."""
    shares = [round(100.0 * amount / base, 2) for amount in amounts]
    largest = shares.index(max(shares))
    shares[largest] = round(100.0 - sum(s for i, s in enumerate(shares) if i != largest), 2)
    return shares


def _forensic_excluded_years(company: CompanyFinancials) -> dict[str, list[str]]:
    """Years the engine's ``anomalous_year`` exclusion removes from cleaned statistics, with their reasons.

    Same rule as ``dcf_engine._anomalous_set``: ingest-detected anomalies (demerger gains, one-offs) plus capex <= 0
    rows while revenue > 0 (corrupted / unobservable CapEx).  Kept local so this module stays free of an engine import.
    """
    reasons: dict[str, list[str]] = {}
    for year, items in (getattr(company, "anomaly_reasons", {}) or {}).items():
        reasons.setdefault(str(year), []).extend(str(i) for i in items)
    for year in getattr(company, "anomalous_history_years", []) or []:
        reasons.setdefault(str(year), [])
    for year in getattr(company, "capex_anomaly_years", []) or []:
        reasons.setdefault(str(year), []).append("CapEx <= 0 while revenue > 0")
    df = company.historical_df
    try:
        for year in df.index[(df["revenue"] > 0.0) & (df["capex"] <= 0.0)]:
            reasons.setdefault(str(year), []).append("CapEx <= 0 while revenue > 0")
    except (KeyError, TypeError):
        pass
    # near-duplicates (ingest "(0 Cr)" variants vs the generic engine wording) collapse to ONE reason per year
    return {year: sorted(_dedupe_reasons(items)) for year, items in reasons.items()}


def _capital_allocation(company: CompanyFinancials, window: list[str]) -> dict[str, Any]:
    cfo = _reported(company, "cfo_series")
    capex = {**_history_column(company, "capex"), **_reported(company, "capex_series")}
    dividends = {**_history_column(company, "dividends_paid"), **_reported(company, "dividends_paid_series")}
    debt_flow = _reported(company, "debt_flow_series")
    years = [year for year in window if year in cfo]
    cfo_total = sum(cfo[y] for y in years)
    capex_total = sum(abs(capex.get(y, 0.0)) for y in years)
    dividend_total = sum(abs(dividends.get(y, 0.0)) for y in years)
    net_borrowing = sum(debt_flow.get(y, 0.0) for y in years)
    paydown = max(-net_borrowing, 0.0)
    uses = capex_total + dividend_total + paydown

    scorecard = dict.fromkeys(ALLOCATION_KEYS, 0.0)
    basis = "unavailable"
    if years and cfo_total > 0.0:
        cash_built = max(cfo_total - uses, 0.0)
        basis = "share_of_cfo" if uses <= cfo_total else "share_of_total_uses"
        shares = _percentages([capex_total, dividend_total, paydown, cash_built], max(cfo_total, uses))
        scorecard = dict(zip(ALLOCATION_KEYS, shares))
    return {
        "capital_allocation_scorecard": scorecard,
        "capital_allocation_basis": basis,
        "capital_allocation_years": years,
        "capital_allocation_amounts_cr": {
            "cfo": cfo_total, "capex": capex_total, "dividends": dividend_total,
            "debt_paydown": paydown, "net_new_borrowing": max(net_borrowing, 0.0),
            "funding_gap": max(uses - cfo_total, 0.0) if years else 0.0,
        },
        "debt_flow_reported": any(y in debt_flow for y in years),
    }


def compute_forensics(company: CompanyFinancials, result: DCFResult,
                      route: SectorRoute | None = None, *,
                      contingent_liabilities_cr: float | None = None,
                      rpt_value_cr: float | None = None) -> dict:
    """Deterministic cash-flow forensics and earnings quality tests.

    For lenders, operating cash flow is dominated by loan-book movement, so the ratios are still
    reported but the cash conversion and receivables flags are not raised.
    """
    lender = (result.model_type == "excess_return"
              or (route is not None and route.route_id == "financial_services"))
    years = [str(year) for year in company.historical_years]
    full_window = years[-FORENSIC_WINDOW_YEARS:]
    cfo = _reported(company, "cfo_series")
    revenue = _history_column(company, "revenue")
    receivables = _reported(company, "receivables_series")

    #: the 5Y CFO / PAT, CFO / EBITDA and capital-allocation windows skip anomalous years (FY25 demerger gains,
    # corrupted CapEx = 0 rows) exactly like the engine's cleaned medians; with too few clean years the full window
    # is kept and the fallback is reported.
    excluded_reasons = _forensic_excluded_years(company)
    dropped = [y for y in full_window if y in excluded_reasons]
    clean_window = [y for y in full_window if y not in excluded_reasons]
    exclusion_applied = bool(dropped) and len(clean_window) >= FORENSIC_MIN_YEARS
    window = clean_window if exclusion_applied else full_window

    to_ebitda, ebitda_years = _conversion(cfo, _history_column(company, "ebitda"), window)
    to_pat, pat_years = _conversion(cfo, _history_column(company, "net_income"), window)
    to_pat_unadjusted, _ = _conversion(cfo, _history_column(company, "net_income"), full_window)
    low_conversion = not lender and to_pat is not None and to_pat < CASH_CONVERSION_FLOOR

    spread = None
    if len(years) > RECEIVABLES_CAGR_YEARS:
        start, end = years[-1 - RECEIVABLES_CAGR_YEARS], years[-1]
        points = (receivables.get(start), receivables.get(end), revenue.get(start), revenue.get(end))
        if all(p is not None and p > 0.0 for p in points):
            power = 1.0 / RECEIVABLES_CAGR_YEARS
            spread = ((points[1] / points[0]) ** power) - ((points[3] / points[2]) ** power)
    receivables_flag = not lender and spread is not None and spread > RECEIVABLES_SPREAD_LIMIT

    dividend_pct = _num(result.dividend_to_y1_fcff_pct)
    dividend_flag = bool(result.dividend_coverage_flag) or (
        dividend_pct is not None and dividend_pct > DIVIDEND_COVERAGE_LIMIT_PCT)

    vbs = result.valuation_balance_sheet or company.valuation_balance_sheet()
    latest_revenue = revenue.get(years[-1]) if years else None
    contingent_ratio = _div(contingent_liabilities_cr, vbs.get("equity_cr"))
    rpt_ratio = _div(rpt_value_cr, latest_revenue)
    contingent_pct = None if contingent_ratio is None else 100.0 * contingent_ratio
    rpt_pct = None if rpt_ratio is None else 100.0 * rpt_ratio
    allocation = _capital_allocation(company, window)

    flags: list[str] = []
    if low_conversion:
        flags.append(f"Low cash conversion: cumulative CFO is {to_pat:.2f}x PAT "
                     f"(floor {CASH_CONVERSION_FLOOR:.2f}x).")
    elif not lender and to_pat is None and len(pat_years) >= FORENSIC_MIN_YEARS:
        flags.append("Cumulative PAT is not positive, so CFO / PAT cannot be assessed.")
    if receivables_flag:
        flags.append(f"Receivables CAGR exceeds revenue CAGR by {spread * 1e4:,.0f} bps over "
                     f"{RECEIVABLES_CAGR_YEARS} years.")
    if dividend_flag:
        level = "with Year-1 FCFF not positive" if dividend_pct is None else f"at {dividend_pct:.1f}% of Year-1 FCFF"
        flags.append(f"Dividend coverage is stretched, {level}.")
    funding_gap = allocation["capital_allocation_amounts_cr"]["funding_gap"]
    funding_gap_note: dict[str, Any] | None = None
    if not lender and funding_gap > 0.0:
        flags.append(f"Capital uses exceeded operating cash flow by {funding_gap:,.0f} Cr over the window.")
        funding_gap_note = {
            "code": "USES_EXCEED_CFO", "severity": "REVIEW", "funding_gap_cr": funding_gap,
            "window_years": list(allocation["capital_allocation_years"]),
            "anomalous_years_excluded": dropped if exclusion_applied else [],
            "possible_distortions": [
                "Non-cash demerger / restructuring gains lift PAT (and the dividend payout base) without adding CFO.",
                "Treasury interest income on surplus investments is classified in cash flow from investing (CFI), "
                "so it funds capital uses but never appears in CFO.",
            ],
            "message": (f"Uses exceed CFO by {funding_gap:,.0f} Cr: check for non-cash demerger gains in PAT and for "
                        "treasury interest income booked in CFI before reading this as a funding shortfall."),
        }
        flags.append(funding_gap_note["message"])
    if exclusion_applied:
        flags.append("Anomalous years excluded from the 5Y forensic window: "
                     + "; ".join(f"{y} ({', '.join(excluded_reasons[y]) or 'flagged by ingest'})" for y in dropped) + ".")
    elif dropped:
        flags.append(f"Anomalous years {dropped} could not be excluded: fewer than {FORENSIC_MIN_YEARS} clean "
                     "years remain, so the full window is shown.")
    if contingent_pct is not None and contingent_pct > CONTINGENT_REVIEW_PCT:
        flags.append(f"Contingent liabilities are {contingent_pct:.1f}% of net worth.")
    if rpt_pct is not None and rpt_pct > RPT_REVIEW_PCT:
        flags.append(f"Related-party transactions are {rpt_pct:.1f}% of revenue.")

    return {
        "applicable": not lender,
        "applicability_note": ("Lender: cash-flow flags are suppressed because loan-book movement drives CFO."
                               if lender else ""),
        "cfo_to_ebitda_5y": to_ebitda,
        "cfo_to_ebitda_years": ebitda_years,
        "cfo_to_pat_5y": to_pat,
        "cfo_to_pat_years": pat_years,
        "cfo_to_pat_5y_unadjusted": to_pat_unadjusted,
        "forensic_anomalous_years_excluded": dropped if exclusion_applied else [],
        "forensic_anomaly_reasons": {y: sorted(_dedupe_reasons(excluded_reasons[y])) for y in dropped},
        "forensic_exclusion_applied": bool(exclusion_applied),
        "funding_gap_note": funding_gap_note,
        "low_cash_conversion_flag": bool(low_conversion),
        "receivables_vs_rev_growth_spread_3y": spread,
        "receivables_red_flag": bool(receivables_flag),
        **allocation,
        "dividend_to_y1_fcff_pct": dividend_pct,
        "dividend_coverage_flag": dividend_flag,
        "contingent_liabilities_cr": _num(contingent_liabilities_cr),
        "contingent_to_networth_pct": contingent_pct,
        "rpt_value_cr": _num(rpt_value_cr),
        "rpt_to_rev_pct": rpt_pct,
        "flags": _dedupe_flags(flags),
    }


# --------------------------------------------------------------------------- #
# Triangulation
# --------------------------------------------------------------------------- #
def _peer_band_of(result: DCFResult) -> dict | None:
    """The engine's peer-comps football-field band ``{low, high, point, basis}`` when it is finite, else ``None``."""
    band = (getattr(result, "football_field_ranges", None) or {}).get("peer_comps_band")
    if not isinstance(band, dict):
        return None
    low, high, point = _num(band.get("low")), _num(band.get("high")), _num(band.get("point"))
    if low is None or high is None:
        return None
    if low > high:
        low, high = high, low
    return {"low": low, "high": high, "point": point, "basis": str(band.get("basis") or "peer multiples")}


def compute_triangulation(result: DCFResult, sotp_result: dict | None = None,
                          peer_median_price: float | None = None) -> dict:
    """Compare the DCF price with SOTP and peer benchmarks; gaps are relative to the benchmark.

    The engine's ``peer_comps_band`` (EV/EBITDA or P/E band) is always reported under ``peer_comps_band``.  When it is
    the only benchmark, the DCF is tested against the band itself (the gap is the distance to the nearest edge, 0 inside
    the band), so the message never claims that no peer benchmark exists while a band does.
    """
    dcf = _num(result.equity_bridge["intrinsic_price"])
    candidates = (("SOTP value per share", None if sotp_result is None
                   else sotp_result.get("sotp_value_per_share")),
                  ("Peer median price", peer_median_price))
    comparisons: list[dict] = []
    for name, raw in candidates:
        price = _num(raw)
        if price is None or dcf is None:
            continue
        gap = None if price <= 0.0 else 100.0 * abs(dcf - price) / price
        comparisons.append({
            "benchmark_name": name, "benchmark_price": price, "gap_pct": gap,
            "signed_gap_pct": None if gap is None else 100.0 * (dcf - price) / price,
            "breached": gap is None or gap > TRIANGULATION_GAP_LIMIT_PCT,
        })

    band = _peer_band_of(result)
    band_info: dict[str, Any] | None = None
    if band is not None and dcf is not None:
        position = "below" if dcf < band["low"] else "above" if dcf > band["high"] else "within"
        edge = band["low"] if position == "below" else band["high"] if position == "above" else None
        edge_gap = 0.0 if edge is None else (None if edge <= 0.0 else 100.0 * abs(dcf - edge) / edge)
        band_info = {**band, "dcf_position": position, "gap_to_band_pct": edge_gap}

    out: dict[str, Any] = {
        "available": bool(comparisons) or band_info is not None, "triggered": False, "max_gap_pct": None,
        "benchmark_name": None, "benchmark_price": None, "dcf_price": dcf,
        "message": "No SOTP or peer benchmark supplied.", "comparisons": comparisons,
        "peer_comps_band": band_info if band_info is not None else band,
    }
    if not comparisons:
        if band_info is None:
            if band is not None:       # band exists but the DCF price is not finite
                out["message"] = (f"Peer comps band INR {band['low']:,.2f} to INR {band['high']:,.2f} "
                                  f"({band['basis']}) is available; the DCF price is not finite.")
            return out
        gap = band_info["gap_to_band_pct"]
        breached = gap is None or gap > TRIANGULATION_GAP_LIMIT_PCT
        out.update({"triggered": breached, "max_gap_pct": gap, "benchmark_name": "Peer comps band",
                    "benchmark_price": band_info["point"]})
        span = f"INR {band['low']:,.2f} to INR {band['high']:,.2f} ({band['basis']})"
        val_lbl = "Excess Return" if result.model_type == "excess_return" else "DCF"
        if band_info["dcf_position"] == "within":
            out["message"] = f"{val_lbl} (INR {dcf:,.2f}) sits inside the peer comps band {span}."
        elif breached:
            out["message"] = (f"{val_lbl} (INR {dcf:,.2f}) is {gap:.1f}% {band_info['dcf_position']} the peer comps band "
                              f"{span}. Offsetting assumptions may be hiding behind the headline price; test the "
                              "drivers one at a time.")
        else:
            out["message"] = (f"{val_lbl} (INR {dcf:,.2f}) is {gap:.1f}% {band_info['dcf_position']} the peer comps band "
                              f"{span}, inside the {TRIANGULATION_GAP_LIMIT_PCT:.0f}% review limit.")
        return out
    # A non-positive benchmark has no percentage gap and always ranks as the widest divergence
    worst = max(comparisons, key=lambda c: math.inf if c["gap_pct"] is None else c["gap_pct"])
    out.update({"triggered": worst["breached"], "max_gap_pct": worst["gap_pct"],
                "benchmark_name": worst["benchmark_name"], "benchmark_price": worst["benchmark_price"]})
    val_lbl = "Excess Return" if result.model_type == "excess_return" else "DCF"
    if not worst["breached"]:
        out["message"] = (f"{val_lbl} is within {TRIANGULATION_GAP_LIMIT_PCT:.0f}% of every supplied benchmark "
                          f"(widest gap {worst['gap_pct']:.1f}%).")
    elif worst["gap_pct"] is None:
        out["message"] = (f"{worst['benchmark_name']} is not positive (INR {worst['benchmark_price']:,.2f}) "
                          f"while {val_lbl} shows INR {dcf:,.2f}. Reconcile before relying on either figure.")
    else:
        side = "above" if dcf > worst["benchmark_price"] else "below"
        out["message"] = (f"{val_lbl} (INR {dcf:,.2f}) is {worst['gap_pct']:.1f}% {side} the "
                          f"{worst['benchmark_name']} (INR {worst['benchmark_price']:,.2f}). Offsetting "
                          "assumptions may be hiding behind the headline price; test the drivers one at a time.")
    if band_info is not None:
        out["message"] += (f" Peer comps band INR {band['low']:,.2f} to INR {band['high']:,.2f} ({band['basis']}): "
                           f"{val_lbl} is {band_info['dcf_position']} it.")
    return out


# --------------------------------------------------------------------------- #
# Human judgment priority matrix
# --------------------------------------------------------------------------- #
def build_judgment_matrix(company: CompanyFinancials, result: DCFResult, route: SectorRoute,
                          *, sotp_result: dict | None = None) -> list[dict]:
    """Drivers that need analyst judgment, stably sorted HIGH then MEDIUM then LOW (after all priority overrides)."""
    a, br = result.assumptions, result.equity_bridge
    lender = result.model_type == "excess_return"
    rows: list[dict] = []

    def add(item: str, var_id: str, value: str, chance: str, why: str, insight: str) -> None:
        rows.append({"item": item, "var_id": var_id, "current_value": value, "chance_to_change": chance,
                     "why_it_may_change": why, "user_insight_needed": insight})

    def pct(value: Any) -> str:
        number = _num(value)
        return "not available" if number is None else f"{100.0 * number:.2f}%"

    ev = _num(br.get("enterprise_value"))
    tv_share = None
    if not lender and ev is not None and ev > 0.0:
        tv_share = 100.0 * float(br["pv_terminal_value"]) / ev
    heavy_tv = tv_share is not None and tv_share > TV_SHARE_HIGH_PCT
    shock = bool(a.ttm_shock_auto_triggered)

    terminal = result.terminal_value_breakdown.get("terminal_roic_used")
    if lender:
        add("Terminal ROE", "terminal_roic", pct(terminal), "MEDIUM",
            "Competition, regulation and credit costs move sustainable returns on book equity.",
            "Judge the through-cycle ROE this lender can defend.")
        add("Cost of equity", "wacc", pct(result.wacc_breakdown.get("cost_of_equity")), "MEDIUM",
            "Beta, the G-Sec yield and the equity risk premium all move with markets.",
            "Confirm the beta reflects the current loan-book risk.")
    else:
        latest = _num(result.latest_actual_growth)
        growth_gap = latest is not None and abs(a.initial_rev_growth - latest) > 0.05
        add("Year-1 revenue growth", "initial_rev_growth", pct(a.initial_rev_growth),
            "HIGH" if growth_gap else "MEDIUM",
            (f"The input differs from the latest actual growth of {pct(latest)} by more than 5 points."
             if growth_gap else "Demand, pricing and capacity can change the next year's run-rate."),
            "Check order book, management guidance and recent quarterly trends.")
        cyclical = route.route_id == "cyclical"
        add("Target EBIT margin", "target_ebit_margin", pct(a.target_ebit_margin),
            "HIGH" if shock or cyclical else "MEDIUM",
            (f"TTM margin moved {a.ttm_shock_bps:+,.0f} bps against the latest fiscal year." if shock
             else "Commodity cycles move margins materially." if cyclical
             else "Input costs and competition can shift steady-state margins."),
            "Decide which margin level is structural and which is temporary.")
        if bool(getattr(company, "ttm_available", False)):
            add("TTM anchor", "use_ttm_anchor", "On" if a.use_ttm_anchor else "Off",
                "HIGH" if shock else "LOW",
                ("A margin shift above 200 bps switched the anchor on automatically." if shock
                 else "No automatic regime-shift trigger is active."),
                "Decide whether the trailing twelve months represent the new normal.")
        add("Sales-to-capital", "sales_to_capital", f"{a.sales_to_capital_ratio:.2f}x", "MEDIUM",
            "Capex intensity and working capital needs can depart from history.",
            "Compare with the announced capex plan and capacity utilisation.")
        add("Terminal ROIC", "terminal_roic", pct(terminal), "HIGH" if heavy_tv else "MEDIUM",
            (f"Terminal value is {tv_share:.1f}% of EV, so this input carries the valuation." if heavy_tv
             else "The durability of excess returns is a competitive-advantage judgment."),
            "Assess how long the moat can protect returns above the cost of capital.")
        add("Discount rate (WACC)", "wacc", pct(result.wacc_breakdown.get("wacc")), "MEDIUM",
            "Beta, the G-Sec yield, the risk premium and leverage all move over time.",
            "Confirm the beta and target capital structure are representative.")

        nci = _num(br.get("less_minority_interest")) or 0.0
        if nci > 0.0:
            book_equity = _num(result.valuation_balance_sheet.get("equity_cr")) or 0.0
            add("Minority interest value", "nci_market_value", f"INR {nci:,.0f} Cr",
                "HIGH" if book_equity > 0.0 and nci > 0.10 * book_equity else "LOW",
                "Book minority interest can sit far from the market value of the subsidiaries.",
                "Identify listed subsidiaries and value the outside stake at market.")
        non_op = _num(br.get("plus_non_operating_investments")) or 0.0
        if non_op > 0.0:
            material = ev is not None and ev > 0.0 and non_op > 0.10 * ev
            add("Non-operating investments", "non_op_investments", f"INR {non_op:,.0f} Cr",
                "HIGH" if material else "LOW",
                "Liquidity, tax leakage and strategic lock-in affect realisable value.",
                "Separate surplus treasury from strategic holdings and set a haircut.")

    # Pro-rata interim dividends deducted over an interim balance-sheet window are an estimate, not a fact
    interim_div = _num(br.get("interim_dividends_deducted")) or 0.0
    if (interim_div > 0.0 and getattr(result, "roll_forward_basis", "") == "interim_bs_date"
            and getattr(a, "actual_interim_dividends_cr", None) is None):
        equity_now = _num(br.get("equity_value")) or 0.0
        window = (f"{getattr(result, 'roll_forward_anchor_date', None) or 'balance-sheet date'} to "
                  f"{getattr(result, 'valuation_date_used', None) or 'valuation date'}")
        add("Interim dividends (pro-rata)", "actual_interim_dividends_cr", f"INR {interim_div:,.0f} Cr",
            "MEDIUM" if equity_now > 0.0 and interim_div > 0.01 * equity_now else "LOW",
            f"Pro-rata annual dividends over {window} are deducted; if no ex-dividend date fell in that window the "
            "true deduction is nil.",
            "Check ex-dividend dates; set actual_interim_dividends_cr to the amount paid (0.0 if none).")

    conglomerate = route.route_id == "conglomerate"
    if conglomerate or sotp_result is not None or route.sotp_recommended:
        sotp_price = None if sotp_result is None else _num(sotp_result.get("sotp_value_per_share"))
        add("Sum-of-the-parts", "sotp", "Not built" if sotp_price is None else f"INR {sotp_price:,.2f}",
            "HIGH" if conglomerate else "MEDIUM",
            "Segment multiples and listed stake prices drive the sum of the parts.",
            "Choose segment peers and confirm each stake percentage.")
        holdco = applied_holdco_discount(sotp_result)
        holdco_level = "HIGH" if conglomerate else "MEDIUM"
        if not holdco["applied"]:      # nothing was haircut: the Sum-of-the-parts row above carries the action
            holdco_level = "LOW"
        add("Holding company discount", "holdco_discount", holdco["label"],
            holdco_level,
            "Markets widen or narrow the discount with capital allocation and simplification news.",
            "Set a discount that reflects governance, tax leakage and monetisation plans.")

    runway = _num(result.cash_runway_months)
    if route.route_id == "high_growth_pre_profit" or runway is not None:
        add("Cash runway", "cash_runway", "Not burning cash" if runway is None else f"{runway:.1f} months",
            "HIGH" if route.route_id == "high_growth_pre_profit" else "MEDIUM",
            "Burn rate and access to fresh capital decide dilution and survival.",
            "Check funding plans, committed lines and the path to positive cash flow.")

    return resort_judgment_matrix(rows)        # stable, after every override above


# --------------------------------------------------------------------------- #
# Section builders
# --------------------------------------------------------------------------- #
def _screener_url(company: CompanyFinancials) -> str:
    if company.data_source == "MANTIS Sample" or not str(company.ticker).strip():
        return ""
    from ingest import screener_consolidated_url  # imported lazily to keep this module light

    try:
        return screener_consolidated_url(company.ticker)
    except ValueError:
        return ""


def _wacc_price_curve(result: DCFResult) -> list[list[float]]:
    """Base-growth column of the engine's WACC (or Ke) grid as ``[rate, price]`` pairs."""
    grid = result.sensitivity_wacc_vs_g
    if grid is None or grid.empty:
        return []
    column = grid.iloc[:, grid.shape[1] // 2]
    return [[float(rate), float(price)] for rate, price in column.items()
            if _num(rate) is not None and _num(price) is not None]


def _valuation_section(result: DCFResult) -> dict[str, Any]:
    br, wb, tv = result.equity_bridge, result.wacc_breakdown, result.terminal_value_breakdown
    lender = result.model_type == "excess_return"
    ev = None if lender else _num(br["enterprise_value"])
    pv_tv = None if lender else _num(br["pv_terminal_value"])
    tv_ratio = _div(pv_tv, ev)
    upside = _num(br.get("upside_pct"))
    return {
        "model_type": result.model_type,
        "intrinsic_price": br["intrinsic_price"],
        "accreted_12m_price": result.forward_target_price_12m,
        "prob_weighted_price": result.probability_weighted_price,
        "upside_to_market_pct": None if upside is None else 100.0 * upside,
        "enterprise_value_cr": ev,
        "equity_value_cr": br["equity_value"],
        "pv_fcff_cr": None if lender else br["pv_explicit_fcff"],
        "pv_tv_cr": pv_tv,
        "tv_share_pct": None if tv_ratio is None else 100.0 * tv_ratio,
        "wacc": wb["wacc"],
        "cost_of_equity": wb["cost_of_equity"],
        "terminal_roic": tv.get("terminal_roic_used"),
        "dcf_confidence": result.dcf_confidence,
        "reverse_dcf_implied_growth": (result.reverse_dcf or {}).get("implied_rev_growth"),
        "reverse_dcf_implied_terminal_roe": (result.reverse_dcf or {}).get("implied_terminal_roe"),
        "football_field_ranges": result.football_field_ranges,
        "ttm_shock_auto_triggered": bool(result.ttm_shock_auto_triggered),
        "ttm_shock_bps": result.ttm_shock_bps,
        #: Excel-sync inputs: true YoY TTM revenue growth (decimal, never an annualised partial period) and TTM interest
        "ttm_rev_growth_yoy": _num(getattr(result, "ttm_rev_growth_yoy", None)),
        "ttm_interest_cr": _num(getattr(result, "ttm_interest_cr", None)),
        "macro_as_of": result.macro_as_of,
        "macro_source": result.macro_source,
        "roll_forward_anchor_date": result.roll_forward_anchor_date,
        "roll_forward_basis": result.roll_forward_basis,
        "wacc_price_curve": _wacc_price_curve(result),
    }


def _bridge_section(result: DCFResult) -> dict[str, Any]:
    br = result.equity_bridge
    lender = result.model_type == "excess_return"
    ev = None if lender else br["enterprise_value"]
    debt, leases = br["less_total_debt"], br["less_lease_liabilities"]
    return {
        "bridge_type": br.get("bridge_type"),
        "enterprise_value_cr": ev,
        "operating_ev_cr": ev,
        "cash_cr": br["plus_cash"],
        "non_op_investments_cr": br["plus_non_operating_investments"],
        "debt_ex_leases_cr": debt,
        "lease_liabilities_cr": leases,
        "debt_incl_leases_cr": debt + leases,
        "minority_interest_cr": br["less_minority_interest"],
        "minority_interest_source": br.get("minority_interest_source"),
        "preferred_stock_cr": br["less_preferred_stock"],
        "unfunded_pension_cr": br["less_unfunded_pension"],
        "employee_options_cr": br["less_options"],
        "equity_value_pre_roll_forward_cr": br["equity_value_fy_end"],
        "accretion_factor": br["accretion_factor"],
        "accretion_years": br["accretion_years"],
        "interim_dividends_deducted_cr": br["interim_dividends_deducted"],
        "equity_value_cr": br["equity_value"],
        "current_price": br["current_price"],
        "valuation_anchor": br.get("valuation_anchor"),
        "balance_sheet_date": br.get("balance_sheet_date"),
        "book_value_equity_cr": br.get("book_value_equity"),
        "pv_excess_returns_cr": br.get("pv_excess_returns"),
        "pv_terminal_excess_return_cr": br.get("pv_terminal_excess_return"),
        "balance_sheet": result.valuation_balance_sheet,
    }


def _assumptions_section(used: DCFAssumptions, supplied: DCFAssumptions,
                         result: DCFResult) -> dict[str, Any]:
    out: dict[str, Any] = {key: getattr(used, key) for key in _ASSUMPTION_KEYS}
    wb = result.wacc_breakdown
    for key in ("levered_beta", "beta_source", "pretax_cost_of_debt", "weight_debt", "weight_equity"):
        out[key] = wb.get(key)
    out["lineage"] = dict(used.assumption_lineage)
    mismatches: list[str] = []
    for key in _MISMATCH_KEYS:
        before, after = _num(getattr(supplied, key)), _num(getattr(used, key))
        if before is not None and after is not None and abs(before - after) > 1e-9:
            mismatches.append(key)
    out["caller_mismatches"] = mismatches
    return out


def _governance_section(result: DCFResult) -> dict[str, Any]:
    checks = [{"check_name": c["check_name"], "status": c["status"], "detail": c["detail"]}
              for c in result.audit_checks]
    counts = {status: sum(1 for c in checks if c["status"] == status) for status in ("PASS", "WARN", "FAIL")}
    return {
        "status": "FAIL" if counts["FAIL"] else "WARN" if counts["WARN"] else "PASS",
        "passed": counts["PASS"], "warned": counts["WARN"], "failed": counts["FAIL"],
        "total": len(checks), "checks": checks,
    }


def _citation_ids(ar_extract: dict | None) -> list[str]:
    index = (ar_extract or {}).get("page_index") or []
    if isinstance(index, dict):
        entries: list[Any] = [value if isinstance(value, dict) and "page_id" in value else key
                              for key, value in index.items()]
    else:
        entries = list(index)
    ids: set[str] = set()
    for entry in entries:
        page_id = entry.get("page_id") if isinstance(entry, dict) else entry
        if page_id is not None and str(page_id).strip():
            ids.add(str(page_id).strip())
    return sorted(ids)


# --------------------------------------------------------------------------- #
# Builder
# --------------------------------------------------------------------------- #
def build_truth_object(company: CompanyFinancials, assumptions: DCFAssumptions, result: DCFResult,
                       route: SectorRoute | None = None, *, sotp_result: dict | None = None,
                       ar_extract: dict | None = None, peer_median_price: float | None = None,
                       contingent_liabilities_cr: float | None = None,
                       rpt_value_cr: float | None = None) -> TruthObject:
    """Assemble the hashed contract from one engine run.

    Numbers always come from ``result`` (including ``result.assumptions``, what the engine actually
    used).  Drivers that differ in ``assumptions`` are listed in ``caller_mismatches``.

    Raises:
        ValueError: ``result`` belongs to a different company, or has no pinned valuation date.
    """
    if result.company.ticker != company.ticker:
        raise ValueError(f"Stale result: it values {result.company.ticker}, not {company.ticker}.")
    if not result.valuation_date_used:
        raise ValueError("result.valuation_date_used is empty; build it with run_dcf_valuation().")
    if route is None:
        route = route_company(company)

    sections: dict[str, Any] = _clean({
        "mantis_version": MANTIS_VERSION,
        "valuation_date": result.valuation_date_used,
        "company_meta": {
            "ticker": company.ticker, "name": company.company_name, "sector": company.sector,
            "current_price": company.current_price, "market_cap_cr": company.market_cap_cr,
            "screener_url": _screener_url(company), "data_source": company.data_source,
        },
        "route": route_summary_dict(route),
        "valuation": _valuation_section(result),
        "bridge": _bridge_section(result),
        "share_bridge": dict(result.share_bridge),
        "archetype_metrics": {
            **result.archetype_metrics,
            "ev_to_sales": result.ev_to_sales, "rule_of_40_pct": result.rule_of_40_pct,
            "cash_runway_months": result.cash_runway_months,
            "ev_to_invested_capital": result.ev_to_invested_capital,
        },
        "sotp": sotp_result,
        "forensics": compute_forensics(company, result, route,
                                       contingent_liabilities_cr=contingent_liabilities_cr,
                                       rpt_value_cr=rpt_value_cr),
        "triangulation": compute_triangulation(result, sotp_result, peer_median_price),
        "judgment_matrix": resort_judgment_matrix(
            build_judgment_matrix(company, result, route, sotp_result=sotp_result)),
        "governance": _governance_section(result),
        "assumptions_snapshot": _assumptions_section(result.assumptions, assumptions, result),
        "ar_citations_available": _citation_ids(ar_extract),
        "verification_badge": BADGE_VERIFIED_DETERMINISTIC,
        "holdco_discount": applied_holdco_discount(sotp_result),
        "ic_methodology_notes": build_ic_methodology_notes(result, route, sotp_result=sotp_result),
    })
    return TruthObject(truth_hash=_hash_of(sections), content_digest=_digest_of(sections), **sections)


# --------------------------------------------------------------------------- #
# Snapshot and model diff
# --------------------------------------------------------------------------- #
def serialize_truth_snapshot(truth_obj: TruthObject) -> str:
    """Compact canonical JSON of the whole object."""
    return _canonical(truth_obj.to_dict())


def _price_on_curve(curve: list[list[float]], rate: float) -> tuple[float, bool]:
    """Linear interpolation on the curve; ``(price, extrapolated)``."""
    points = sorted(curve)
    upper = next((i for i in range(1, len(points)) if rate <= points[i][0]), len(points) - 1)
    (x0, y0), (x1, y1) = points[upper - 1], points[upper]
    price = y0 + (y1 - y0) * (rate - x0) / (x1 - x0)
    return price, not points[0][0] - 1e-9 <= rate <= points[-1][0] + 1e-9


def diff_truth_objects(prior_snapshot: str | dict, current: TruthObject) -> dict:
    """Price movement between two runs, split into discount-rate and operating effects.

    ``wacc_delta`` moves the rate along the PRIOR run's engine grid; ``operating_delta`` is the rest,
    so ``previous_value + operating_delta + wacc_delta == current_value``.

    Raises:
        ValueError: the snapshot is for another ticker or lacks a finite price.
    """
    prior = json.loads(prior_snapshot) if isinstance(prior_snapshot, str) else prior_snapshot
    now = current.to_dict()
    if prior["company_meta"]["ticker"] != now["company_meta"]["ticker"]:
        raise ValueError("Snapshots belong to different companies.")
    old_v, new_v = prior["valuation"], now["valuation"]
    old_a, new_a = prior["assumptions_snapshot"], now["assumptions_snapshot"]
    previous, latest = _num(old_v["intrinsic_price"]), _num(new_v["intrinsic_price"])
    if previous is None or latest is None:
        raise ValueError("Both snapshots need a finite intrinsic price.")

    def change(old: Any, new: Any, scale: float = 1.0) -> float:
        a, b = _num(old), _num(new)
        return 0.0 if a is None or b is None else (b - a) * scale

    delta = latest - previous
    wacc_bps = change(old_v["wacc"], new_v["wacc"], 1e4)
    curve = old_v.get("wacc_price_curve") or []
    wacc_delta, method = 0.0, "no_wacc_change"
    if old_v["model_type"] != new_v["model_type"]:
        method = "unavailable_model_changed"
    elif abs(wacc_bps) > 1e-6:
        if len(curve) >= 2:
            new_price, far_new = _price_on_curve(curve, new_v["wacc"])
            old_price, far_old = _price_on_curve(curve, old_v["wacc"])
            wacc_delta = new_price - old_price
            method = "extrapolated_prior_grid" if far_new or far_old else "prior_sensitivity_grid"
        else:
            method = "unavailable_no_grid"

    out: dict[str, Any] = {
        "previous_value": previous,
        "current_value": latest,
        "operating_delta": delta - wacc_delta,
        "wacc_delta": wacc_delta,
        "delta_price": delta,
        "delta_price_pct": 100.0 * delta / abs(previous) if previous != 0.0 else 0.0,
        "delta_wacc_bps": wacc_bps,
        "delta_y1_growth_bps": change(old_a["initial_rev_growth"], new_a["initial_rev_growth"], 1e4),
        "delta_target_margin_bps": change(old_a["target_ebit_margin"], new_a["target_ebit_margin"], 1e4),
        "delta_terminal_roic_bps": change(old_v["terminal_roic"], new_v["terminal_roic"], 1e4),
        "delta_ev_cr": change(old_v["enterprise_value_cr"], new_v["enterprise_value_cr"]),
        "prior_hash": prior["truth_hash"],
        "current_hash": current.truth_hash,
        "attribution_method": method,
    }

    summary: list[str] = []
    if prior["truth_hash"] == current.truth_hash:
        summary.append("No change in valuation inputs or outputs.")
    else:
        if old_v["model_type"] != new_v["model_type"]:
            summary.append(f"Valuation model changed from {old_v['model_type']} to {new_v['model_type']}.")
        if prior["route"]["route_id"] != now["route"]["route_id"]:
            summary.append(f"Sector route changed from {prior['route']['route_id']} to {now['route']['route_id']}.")
        if prior["valuation_date"] != now["valuation_date"]:
            summary.append(f"Valuation date moved from {prior['valuation_date']} to {now['valuation_date']}.")
        if abs(delta) > 1e-9:
            summary.append(f"Intrinsic price moved INR {delta:+,.2f} ({out['delta_price_pct']:+.2f}%).")
        for key, label in (("delta_wacc_bps", "WACC"), ("delta_y1_growth_bps", "Year-1 growth"),
                           ("delta_target_margin_bps", "Target EBIT margin"),
                           ("delta_terminal_roic_bps", "Terminal ROIC")):
            if abs(out[key]) >= 0.5:
                summary.append(f"{label} changed {out[key]:+,.0f} bps.")
        if abs(out["delta_ev_cr"]) >= 1.0:
            summary.append(f"Enterprise value changed INR {out['delta_ev_cr']:+,.0f} Cr.")
        if not summary:
            summary.append("Secondary inputs changed; headline drivers and price are unchanged.")
    out["changes_summary"] = summary
    return out


# --------------------------------------------------------------------------- #
# Pre-export accuracy gate
# --------------------------------------------------------------------------- #
def verify_report_accuracy(truth_obj: TruthObject, validated_claims: list[dict] | None = None,
                           rejected_claims: list[dict] | None = None) -> dict:
    """Check hashes, accounting identities and claim completeness before any export.

    Claim checks confirm that each claim carries a claim, an evidence reference and reasoning, and that every
    evidence reference resolves to an AR page id or a truth-object metric path (deterministic, Zero-AI).  The result
    carries ``claims_checked`` and a ``verification_note`` that states exactly what was verified.
    """
    errors: list[str] = []
    warnings: list[str] = []
    checks_run = 0

    def check(passed: bool, message: str) -> None:
        nonlocal checks_run
        checks_run += 1
        if not passed:
            errors.append(message)

    data = truth_obj.to_dict()
    sections = {k: v for k, v in data.items() if k not in ("truth_hash", "content_digest")}
    check(_hash_of(sections) == truth_obj.truth_hash, "truth_hash does not match the recomputed hash.")
    check(_digest_of(sections) == truth_obj.content_digest, "content_digest does not match the object contents.")

    val, br, sb = data["valuation"], data["bridge"], data["share_bridge"]
    price, equity = _num(val["intrinsic_price"]), _num(br["equity_value_cr"])
    shares = _num(sb.get("fully_diluted_shares_cr"))
    check(price is not None, "Intrinsic price is not a finite number.")
    check(shares is not None and shares > 0.0, "Fully diluted share count is not positive.")

    lender = val["model_type"] == "excess_return"
    if lender:
        parts = [_num(br[k]) for k in ("book_value_equity_cr", "pv_excess_returns_cr",
                                       "pv_terminal_excess_return_cr", "employee_options_cr")]
        base = None if None in parts else parts[0] + parts[1] + parts[2] - parts[3]
    else:
        ev, pv_fcff, pv_tv = (_num(br["operating_ev_cr"]), _num(val["pv_fcff_cr"]), _num(val["pv_tv_cr"]))
        check(None not in (ev, pv_fcff, pv_tv) and abs(pv_fcff + pv_tv - ev) <= IDENTITY_TOL_CR,
              "PV of FCFF plus PV of terminal value does not equal operating EV.")
        base = None if ev is None else (
            ev - br["debt_incl_leases_cr"] - br["minority_interest_cr"] + br["cash_cr"]
            - br["employee_options_cr"] + br["non_op_investments_cr"]
            - br["preferred_stock_cr"] - br["unfunded_pension_cr"])
    if base is not None and br["accretion_years"] and br["accretion_years"] > 0.0:
        base = base * br["accretion_factor"] - br["interim_dividends_deducted_cr"]
    check(base is not None and equity is not None and abs(base - equity) <= IDENTITY_TOL_CR,
          "The bridge items do not add up to equity value.")

    tied = (price is not None and equity is not None and shares is not None and shares > 0.0
            and abs(equity / shares - price) <= max(PRICE_TOL_ABS, PRICE_TOL_REL * abs(price)))
    check(tied, "Equity value divided by fully diluted shares does not equal the intrinsic price.")
    parts_sum = sum(_num(sb.get(k)) or 0.0 for k in
                    ("basic_shares_cr", "esop_tsm_net_shares_cr", "warrants_convertibles_cr"))
    check(shares is not None and abs(parts_sum - shares) <= 1e-6 * max(1.0, shares),
          "Basic, ESOP and warrant shares do not add up to the fully diluted count.")

    ai_claims_exist = bool(validated_claims)
    claims_checked = len(validated_claims) if validated_claims else 0
    claims_resolved = 0
    if claims_checked == 0:
        warnings.append("No AI claims exist (MANTIS is fully deterministic): the badge certifies arithmetic "
                        "and hashes only, not citations.")        # only printed when no claims table exists
    if validated_claims is not None and validated_claims:
        known_refs = set(data["ar_citations_available"]) | truth_obj.valid_metric_keys()
        rejected_text = {str(c.get("claim", "")).strip() for c in rejected_claims or [] if isinstance(c, dict)}
        for position, claim in enumerate(validated_claims, start=1):
            item = claim if isinstance(claim, dict) else {}
            missing = [k for k in ("claim", "evidence_ref", "reasoning")
                       if not (item.get(k) and str(item[k]).strip())]
            check(not missing, f"Claim {position} is missing: {', '.join(missing)}.")
            if missing:
                continue
            check(str(item["claim"]).strip() not in rejected_text,
                  f"Claim {position} appears in both the validated and rejected lists.")
            refs = item["evidence_ref"]
            refs = refs if isinstance(refs, (list, tuple)) else [refs]
            unknown = [str(r) for r in refs if str(r).strip() not in known_refs]
            if unknown:
                warnings.append(f"Claim {position} cites unresolved evidence: {', '.join(unknown)}.")
            else:
                claims_resolved += 1
    if rejected_claims:
        warnings.append(f"{len(rejected_claims)} claim(s) were rejected and must stay out of the report.")

    governance = data["governance"]
    if governance["failed"]:
        warnings.append(f"{governance['failed']} governance check(s) FAIL; the badge does not certify judgment.")
    route_id = data["route"]["route_id"]
    if val["model_type"] not in _EXPECTED_MODELS.get(route_id, (val["model_type"],)):
        warnings.append(f"Sector route '{route_id}' and engine model '{val['model_type']}' disagree.")
    mismatches = data["assumptions_snapshot"]["caller_mismatches"]
    if mismatches:
        warnings.append(f"Supplied assumptions differ from those the engine used: {', '.join(mismatches)}.")

    verified = not errors
    if claims_checked > 0:
        verification_note = (
            f"Verified (Zero-AI): arithmetic identities, the cross-artifact truth hash and {claims_checked} "
            f"deterministic page-cited extract(s) were checked; {claims_resolved} of {claims_checked} resolve every "
            "evidence reference to an Annual Report page id or a truth-object metric.")
    else:
        verification_note = ("Verified (Zero-AI): arithmetic identities and the cross-artifact truth hash were checked; "
                             "no page-cited extracts were supplied.")
    if not verified:
        badge = BADGE_FAILED
    elif ai_claims_exist:
        badge = BADGE_VERIFIED
    else:
        badge = BADGE_VERIFIED_DETERMINISTIC
    return {
        "verified": verified,
        "badge": badge,
        "verification_badge": badge,          # canonical field read by Excel, PDFs, PNG card and UI
        "truth_hash": truth_obj.truth_hash,
        "checks_run": checks_run,
        "claims_checked": claims_checked,
        "verification_note": verification_note,
        "errors": errors,
        "warnings": warnings,
    }
