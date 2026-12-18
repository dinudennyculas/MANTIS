"""
excel_builder.py
================
Engineered by Dinu Denny Culas

Institutional-grade, 100 % live-formula Excel workbook generator for the
MANTIS valuation engine (``dcf_engine.DCFResult`` -> ``.xlsx`` bytes).

(MANTIS, Goldman Sachs MD forensic-audit fixes)
---------------------------------------------------------
* Ind AS 116 alignment: valuation-date borrowings (ex-leases) and lease liabilities come from
  ``result.valuation_balance_sheet`` on Historical Data, WACC and the DCF bridge, so
  ``total_debt + lease_liabilities == total_borrowings_incl_leases`` and leases are never counted twice.
* Interim balance-sheet roll-forward: anchor date, basis (``fy_end`` / ``interim_bs_date``), roll-forward years and the TTM
  regime-shift trigger are wired into Assumptions & Drivers and the DCF accretion factor.
* ``_format_lineage_tag`` makes AI lineage tagging idempotent (no ``(was: [AI OVERRIDE ...])`` chains).
* Executive Dashboard football field and reverse DCF are live formulas on Sensitivity & Scenarios / DCF.
* Sensitivity helper blocks are outline-grouped and collapsed (summary tables stay visible; everything stays live).
* ``excel_sotp.write_sotp_sheet`` is wired in and cross-linked on the Dashboard; ``truth_hash`` and the verification badge are
  stamped on the Dashboard and the AI Audit & Override Log; governance renders every engine check dynamically.

Two workbook families, selected automatically from ``result.model_type``:

* ``"fcff"`` / ``"normalized_fcff"`` / ``"convergence_fcff"``  -> the 7-tab FCFF + WACC
  workbook.
* ``"excess_return"`` (Banks / NBFCs / Insurance)             -> the 7-tab Excess Return
  (Residual Income) workbook: Book Equity roll-forward, equity charge at the CAPM cost of
  equity, no WACC, no enterprise value, no debt deduction.

v2 (Investment-Bank Grade) coverage, mirrored formula-for-formula from ``dcf_engine`` so the
Python-to-Excel tie-out stays below 1e-9 (``TIE_TOL``):

* Stub-period discounting: a valuation-date input drives a live stub fraction; Year 1 carries the stub
  share of its cash flow and every period follows stub/2 (mid-year) or stub (year-end), + t - 1 (.5).
* Treasury Stock Method ESOP dilution on both families; the closed form is
  ``price = (equity + N x K) / (basic + N)`` whenever ``equity / basic > K``.
* Institutional EV-to-equity bridge (non-operating investments, preferred stock, unfunded pension)
  and the optional IB bottom-up reinvestment mode (DSO / DIO / DPO, maintenance vs growth capex)
  on the FCFF workbook; stub + TSM on the Excess Return workbook.
* Intrinsic Value in 12M (time-value accreted) on the Executive Dashboard of both families.
* "Reverse DCF & Monte Carlo" block on Sensitivity & Scenarios (static engine snapshot beside live
  comparison formulas, plus a native distribution chart).

MANTIS coverage, synced 1-to-1 with the backend (tie-out < 1e-9 on every workbook):

* Sales-to-capital fade (Years 6-10 linear) solved jointly with the faded terminal ROIC by an unrolled
  ``S2C_FADE_MAX_ITER``-pass fixed point (first converged pass used, exactly like ``project_explicit_fcff``); the same solver sits in
  every grid / scenario / tornado engine block.
* Cash-adjusted operating beta, low-precision 50/50 beta blend, ESG exclusion premium on Ke, non-operating-investment haircut,
  book vs market-value NCI, ACTUAL interim dividends and the optional TTM anchor.
* Ke flexes with WACC inside the accretion factor on every sensitivity grid (no frozen Ke); Grid 3 (WACC vs terminal ROIC),
  the terminal-ROIC strip, four scenarios + probability-weighted value and a seven-driver tornado.
* Dual invested capital (total vs operating) reconciled to ``company.historical_capital_frame()``; cleaned history flags.
* Staleness guard: ``STALE SNAPSHOT`` when ANY key driver or the base price differs from its export-time snapshot.
* All ``result.audit_checks`` (up to 23 FCFF / 13 Excess Return) exported 1-to-1; "Workbook vs PDF in sync" checks pass counts AND
  the exported price / EV / WACC values.
* Analyst Review column filled on every Assumptions row from ``signoff_status``; dropdown validation on every toggle; formula
  cells locked (blue input cells unlocked, sheet protected with an EMPTY password).
* Optional 8th tab ``AI Audit & Override Log`` + amber ``[AI OVERRIDE - USER APPROVED]`` cell tagging
  (``build_dcf_excel(result, ai_audit_log=...)``).
* Executive Dashboard: version stamp, valuation / macro as-of dates, conditional valuation footnote, primary terminal-method
  statement, implied equity IRR, expanded reverse DCF, DDM cross-check, SOTP, tornado and a native valuation football field;
  ``SHORT_DISCLAIMER`` at the foot of the Dashboard, Assumptions and Governance tabs.

Public API
----------
``build_dcf_excel(result, output=None, ai_audit_log=None) -> bytes``
    * ``ai_audit_log`` (optional dict) adds the 8th AI audit tab and tags the AI-overridden cells.
    * ``output`` is a ``str`` / ``os.PathLike`` -> the workbook is written to
      disk AND the raw bytes are returned.
    * ``output`` is ``None`` or ``io.BytesIO`` -> the workbook is built in
      memory (a ``BytesIO`` receives the bytes and is rewound to 0); the raw
      ``.xlsx`` bytes are returned, ready for ``st.download_button``.

FCFF workbook (7 tabs, every calculated cell is a live Excel formula)
--------------------------------------------------------------------
1. Executive Dashboard        KPI cards, scenario table, 4 native charts
2. Assumptions & Drivers      single source of truth for every blue input
3. Historical Data            statements + live historical ratios
4. WACC & Cost of Capital     CAPM, synthetic-rating INDEX/MATCH, WACC
5. DCF & 10Y Projections      FCFF forecast, dual terminal value, EV bridge
6. Sensitivity & Scenarios    live engine-block grids (1-3), strip, 4 scenarios, tornado
7. Model Governance & Audit   PASS / WARN / FAIL valuation governance

Excess Return workbook (7 tabs, every calculated cell is a live Excel formula)
-----------------------------------------------------------------------------
1. Executive Dashboard             KPI cards, Bear/Base/Bull, 4 native charts
2. Assumptions & Drivers           blue inputs: Rf, ERP, beta, ROE fade, payout, g, horizon
3. Historical Data                 financials + live Book Equity / ROE / payout
4. Cost of Equity                  clean Rf, total India ERP, beta selection, CAPM Ke
5. Excess Return & Projections     Book Value roll-forward, equity charge, PV of excess returns,
                                   terminal excess return, intrinsic price per share
6. Sensitivity & Scenarios         live 5x5 grids (Ke x g, terminal ROE x initial ROE) + scenarios
7. Model Governance & Audit        live IF() governance checks + Layer-2 pre-flight guardrail log

Colour code: blue = hard-coded input, black = same-sheet formula,
green = cross-sheet link.

Cached values
-------------
``xlsxwriter`` does not calculate formulas, and LibreOffice / previewers do
not recalculate on load.  A compact, dependency-free formula evaluator
(``_Evaluator``) therefore computes the result of every formula at build time
so the file displays correct numbers in Excel, LibreOffice, Google Sheets and
file previewers alike.  Excel still performs a full recalculation on open.

v2.1 sync (this file is formula-for-formula identical to ``dcf_engine`` v2.1, tie-out < 1e-9)
------------------------------------------------------------------------------------------
* Faded terminal ROIC ``MIN(cap, MAX(WACC, w x WACC + (1 - w) x ROIC_N))`` (analyst value > 0 overrides it).
* Explicit NOL carry-forward schedule rows on the DCF tab; tax = taxable EBIT x rate on every FCFF route.
* Unfloored working-capital release in the IB bottom-up mode; actual historical DSO / DIO / DPO.
* FY-end accretion ``(1 + Ke)^(1 - stub)`` less pro-rata interim dividends on annual-only balance sheets
  (both workbook families); ``minority_interest_override_cr`` and non-operating investments in the capital base.
* Grid 1 (WACC x g) re-fades the Year 2-N growth path for every g column (the engine's column-g linkage);
  Grid 2 and the scenarios run through the same live engine blocks, so every grid cell ties exactly.
* Five new governance checks (FCFF workbooks) as live formulas: Historical CapEx Integrity, Non-Op Investments
  Omission, Minority Interest Omission, Dual Terminal Value Divergence, Fallback Beta Alert.
* ``Notes / Rationale`` carries the exact ``quantitative_rationale`` + ``analyst_action`` of
  ``result.assumption_audit_notes``; the ``Analyst Review`` column highlights HIGH (amber, REVIEW REQUIRED),
  MEDIUM (slate) and LOW (grey); the full Analyst Judgment Queue is listed at the foot of the sheet.
"""

from __future__ import annotations

import datetime as _dt
import io
import math
import os
import re
import sys
from typing import Any

import numpy as np
import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from damodaran_data import (
    LARGE_CAP_THRESHOLD_INR_CR,
    MACRO_DATA_AS_OF,
    MANTIS_VERSION as _DATA_MANTIS_VERSION,
    macro_data_age_days,
    SOURCE_TAG_RATING,
    SYNTHETIC_RATING_TABLE_LARGE_CAP,
    SYNTHETIC_RATING_TABLE_SMALL_CAP,
    get_sector_benchmarks,
    get_sector_multiples,
)
from dcf_engine import (
    BETA_BLEND_WEIGHT,
    BETA_LOW_R2,
    BETA_LOW_SE,
    CASH_ADJ_BETA_THRESHOLD,
    CASH_ADJ_MIN_DENOMINATOR,
    DEFAULT_SCENARIO_PROBABILITIES,
    DDM_PAYOUT_FLAG,
    DUAL_TV_DIVERGENCE_THRESHOLD,
    ER_SCENARIO_SHOCKS,
    FOOTBALL_FIELD_KEYS,
    GOV_BETA_R2,
    GOV_BETA_SE,
    GOV_GROWTH_TOLERANCE,
    GOV_MACRO_STALE_DAYS,
    GOV_MARGIN_TOLERANCE,
    GOV_S2C_TOLERANCE,
    GOV_TERMINAL_CLIFF,
    LOW_DEBT_WEIGHT,
    LOW_DEBT_WEIGHT_NOTE,
    MC_PCT_ABOVE_LABEL,
    MIN_STUB_FRACTION,
    MINORITY_OMISSION_THRESHOLD,
    NCI_ADEQUACY_FRACTION,
    OTHER_INCOME_OMISSION_THRESHOLD,
    S2C_FADE_MAX_ITER,
    S2C_FADE_TOL,
    S2C_TARGET_BOUNDS,
    SCENARIO_NAMES,
    SCENARIO_SHOCKS,
    SIGNOFF_BY_REVIEW,
    TAG_AI_OVERRIDE,
    TERMINAL_ROIC_GRID,
    TERMINAL_ROIC_GRID_LABELS,
    TORNADO_BETA,
    TORNADO_G,
    TORNADO_GROWTH,
    TORNADO_HAIRCUT,
    TORNADO_MARGIN,
    TORNADO_ROIC,
    TORNADO_WACC_BPS,
    DEBT_JUMP_MIN_DELTA_CR,
    DEBT_JUMP_MULTIPLE,
    SENSITIVITY_G_STEPS,
    SENSITIVITY_GROWTH_STEPS,
    SENSITIVITY_MARGIN_STEPS,
    SENSITIVITY_ROE_STEPS,
    SENSITIVITY_WACC_STEPS,
    SOTP_NON_OP_PCT_OF_EV_THRESHOLD,
    TAG_ENGINE,
    TAG_HISTORICAL,
    TAG_MACRO,
    TAG_NCI_MARKET,
    TAG_SECTOR,
    TAG_USER,
    TERMINAL_ROIC_CAP,
    TERMINAL_ROIC_FADE_WEIGHT,
    DCFResult,
    _resolve_bottom_up_inputs,
    _bottom_up_unlevered,
    _is_conglomerate,
    _sector_label,
    _sector_median_pe,
    compute_accretion_params,
    compute_cleaned_history_stats,
    compute_latest_actual_growth,
    nci_leakage_metrics,
)
from ingest import REQUIRED_COLUMNS, TAG_ESTIMATED_NCI

MANTIS_VERSION: str = ""      # kept for import compatibility only; no version tag is printed

# --------------------------------------------------------------------------- #
# Sheet names, palette, number formats
# --------------------------------------------------------------------------- #
S_DASH = "Executive Dashboard"
S_ASM = "Assumptions & Drivers"
S_HIS = "Historical Data"
S_WAC = "WACC & Cost of Capital"
S_DCF = "DCF & 10Y Projections"
S_SEN = "Sensitivity & Scenarios"
S_AUD = "Model Governance & Audit"
S_AIL = "AI Audit & Override Log"
SHEET_ORDER: tuple[str, ...] = (S_DASH, S_ASM, S_HIS, S_WAC, S_DCF, S_SEN, S_AUD)
# Order in which formulas are evaluated (dependencies first -> shallow recursion).
EVAL_ORDER: tuple[str, ...] = (S_ASM, S_HIS, S_WAC, S_DCF, S_SEN, S_AUD, S_DASH)

# Excess Return (Residual Income) workbook: tabs 4 and 5 differ, the rest keep their names.
S_COE = "Cost of Equity"
S_ERP = "Excess Return & Projections"
ER_SHEET_ORDER: tuple[str, ...] = (S_DASH, S_ASM, S_HIS, S_COE, S_ERP, S_SEN, S_AUD)
ER_EVAL_ORDER: tuple[str, ...] = (S_ASM, S_HIS, S_COE, S_ERP, S_SEN, S_AUD, S_DASH)

SHORT_DISCLAIMER: str = (
    f"MANTIS - Engineered independently by Dinu Denny Culas. Strictly for educational & analytical "
    "simulation; NOT SEBI-registered investment advice or a buy/sell recommendation. For Indian equities, Screener.in data "
    "is more accurate than Yahoo Finance; verify all figures against audited filings. Provided \"as-is\" with zero liability.")
AI_DISCLAIMER_SUFFIX: str = " AI-Augmented Mode active - probabilistic LLM overrides applied; verify cited sources."
AI_WARNING_BANNER: str = ("NON-DETERMINISTIC AI LAYER - VERIFY CITATIONS BEFORE IC USE.  AI proposals are probabilistic: "
                          "re-running the review can return different values.  Every figure below was re-valued by the "
                          "deterministic MANTIS engine; the AI only proposed the inputs.")


def _disclaimer(ai_active: bool = False) -> str:
    """Verbatim short disclaimer; the AI suffix is appended when AI overrides are active."""
    return SHORT_DISCLAIMER + (AI_DISCLAIMER_SUFFIX if ai_active else "")

MODEL_LABELS: dict[str, str] = {
    "fcff": "FCFF / WACC (CORPORATE)",
    "normalized_fcff": "NORMALIZED FCFF / WACC (CYCLICAL)",
    "convergence_fcff": "CONVERGENCE FCFF / WACC (HIGH-GROWTH / LOSS-MAKING)",
    "excess_return": "EXCESS RETURN (FINANCIAL SERVICES)",
}

OBSIDIAN = "#0B0B0C"
OBSIDIAN_2 = "#141416"
OFFWHITE = "#F5F5F7"
NOTHING_RED = "#D71921"
BLUE = "#0000FF"
INPUT_BG = "#F0F4FA"
GREEN = "#008000"
BLACK = "#000000"
MUTED = "#8E8E93"
CARD_BG = "#F2F2F4"
GRID_LINE = "#D9D9DE"
AMBER_BG = "#FFF4E5"          # Analyst Review: HIGH row fill
AMBER_TX = "#B45309"          # Analyst Review: HIGH bold text
SLATE_BG = "#EEF1F5"          # Analyst Review: MEDIUM
SLATE_TX = "#475569"
GREY_TX = "#9CA3AF"           # Analyst Review: LOW

NF: dict[str, str] = {
    "cr": '#,##0.0;(#,##0.0);"-"',
    "price": '"₹"#,##0.00',
    "pct": "0.0%",
    "pct2": "0.00%",
    "mult": '0.0"x"',
    "x2": '0.00"x"',
    "num2": "#,##0.00",
    "num3": "0.000",
    "int": "0",
    "num1": "#,##0.0",
    "icr": '[>=1000000]"∞ (no interest)";0.00"x"',
    "icr_edge": '[<=-1000000]"-∞";[>=1000000]"∞";0.00',
    "beta_ov": '0.000;-0.000;"not set (0)"',
    "roic_in": '0.00%;-0.00%;"= WACC (0)"',
    "period": "0.0",
    "df": "0.0000",
    "date": "dd-mmm-yyyy",
    "num4": "0.0000",
    "x_days": '0.0" d"',
}

# --------------------------------------------------------------------------- #
# helpers: lineage tags, safe lookups, valuation balance sheet, calibration
# --------------------------------------------------------------------------- #
_AI_TAG_PREFIX = "[AI OVERRIDE"
TTM_SHOCK_TRIGGER_BPS: float = 200.0          # regime-shift trigger quoted by the truth-object judgment matrix
SOTP_SHEET_NAME = "SOTP Valuation"
V4_NEW_CHECK_NAMES: tuple[str, ...] = ("Share Count Bridge Integrity", "Valuation Balance Sheet Anchor",
                                       "TTM Regime Shift Anchor", "Dividend Coverage vs Year-1 FCFF")


def _format_lineage_tag(lineage: Any, tag: str = "") -> str:
    """Idempotent AI lineage wrapper.

    ``tag`` defaults to ``TAG_AI_OVERRIDE``.  If ``lineage`` already starts with an ``[AI OVERRIDE`` tag (possibly with one or
    more ``(was: ...)`` wrappers from an earlier pass) the ORIGINAL lineage is recovered first, so the result is always
    ``<tag>  (was: <original>)`` exactly once and re-wrapping the output returns the same string.
    """
    tag = str(tag or TAG_AI_OVERRIDE)
    text = str(lineage if lineage is not None else "").strip()
    guard = 0
    while text.startswith(_AI_TAG_PREFIX) and guard < 16:
        guard += 1
        close = text.find("]")
        rest = text[close + 1:].strip() if close >= 0 else ""
        if rest.startswith("(was:") and rest.endswith(")"):
            text = rest[len("(was:"):-1].strip()
        else:
            text = rest
    return f"{tag}  (was: {text})" if text else tag


def _format_label_tag(label: Any, tag: str = "") -> str:
    """Append the AI tag to a row label once (never twice)."""
    tag = str(tag or TAG_AI_OVERRIDE)
    text = str(label if label is not None else "")
    return text if _AI_TAG_PREFIX in text else f"{text}   {tag}"


def _lget(obj: Any, key: str, default: Any = None) -> Any:
    """Safe dict / attribute / ``model_dump`` lookup (never raises)."""
    if obj is None:
        return default
    try:
        if isinstance(obj, dict):
            return obj.get(key, default)
        val = getattr(obj, key, None)
        if val is not None:
            return val
        if hasattr(obj, "model_dump"):
            return obj.model_dump().get(key, default)
    except Exception:  # noqa: BLE001 - lookups must never break an export
        return default
    return default


SOTP_CHECK_NAME = "Conglomerate SOTP Recommended"


def _route_id(res: Any, truth_obj: Any = None) -> str:
    """Sector-router id from the TruthObject, falling back to the result / company."""
    for holder in (truth_obj, res):
        rid = _lget(_lget(holder, "route"), "route_id") or _lget(holder, "route_id")
        if rid:
            return str(rid)
    return str(_lget(_lget(res, "company"), "route_id") or "")


def ensure_sotp_check(checks: list, res: Any, truth_obj: Any = None) -> list:
    """Check #28: a ``conglomerate`` route always carries the SOTP check (shared by the workbook and the PDF).

    The TruthObject's own entry wins; otherwise the status follows the workbook rule
    (non-operating investments / EV above the threshold).
    """
    out = list(checks)
    if _route_id(res, truth_obj) != "conglomerate" or any(_lget(c, "check_name") == SOTP_CHECK_NAME for c in out):
        return out
    known = _lget(_lget(truth_obj, "governance"), "checks") or []
    entry = next((c for c in known if _lget(c, "check_name") == SOTP_CHECK_NAME), None)
    if entry is not None:
        status, detail = str(_lget(entry, "status", "WARN")), str(_lget(entry, "detail", ""))
    else:
        ev = _opt_float((res.equity_bridge or {}).get("enterprise_value")) or 0.0
        noa = _opt_float(res.assumptions.non_operating_investments_cr) or 0.0
        share = noa / ev if ev > 0 else 0.0
        status = "WARN" if ev > 0 and share > float(SOTP_NON_OP_PCT_OF_EV_THRESHOLD) else "PASS"
        detail = f"Conglomerate route: non-operating investments are {share:.1%} of EV."
    out.append({"check_name": SOTP_CHECK_NAME, "status": status, "detail": detail})
    return out


def _snapshot_status(res: Any, checks: list[dict]) -> str:
    """Overall engine status, never better than any exported check."""
    rank = {"PASS": 0, "WARN": 1, "FAIL": 2}
    return max([str(res.audit_status)] + [str(c["status"]) for c in checks], key=lambda x: rank.get(x, 1))


def _gov_checks(res: Any, truth_obj: Any = None) -> list[dict]:
    """Every governance check of the run, in engine order (``governance_checks`` first, else ``audit_checks``)."""
    raw = getattr(res, "governance_checks", None)
    if isinstance(raw, dict):
        raw = raw.get("checks")
    if not raw:
        raw = getattr(res, "audit_checks", None)
    out: list[dict] = []
    for c in raw or []:
        c = dict(c) if isinstance(c, dict) else {"check_name": str(_lget(c, "check_name", "")),
                                                 "status": str(_lget(c, "status", "")), "detail": str(_lget(c, "detail", ""))}
        c.setdefault("check_name", "")
        c.setdefault("status", "WARN")
        c.setdefault("detail", "")
        out.append(c)
    return ensure_sotp_check(out, res, truth_obj)


def _vbs(res: Any) -> dict | None:
    """``result.valuation_balance_sheet`` when it carries usable debt and lease fields, else ``None``."""
    vbs = getattr(res, "valuation_balance_sheet", None)
    if not isinstance(vbs, dict):
        return None
    try:
        float(vbs["total_debt_cr"])
        float(vbs["lease_liabilities_cr"])
    except (KeyError, TypeError, ValueError):
        return None
    return vbs


def _opt_float(x: Any) -> float | None:
    try:
        v = float(x)
    except (TypeError, ValueError):
        return None
    return v if math.isfinite(v) else None


def _iso_day(raw: Any) -> _dt.date | None:
    if raw is None:
        return None
    if isinstance(raw, _dt.datetime):
        return raw.date()
    if isinstance(raw, _dt.date):
        return raw
    try:
        return _dt.date.fromisoformat(str(raw).strip()[:10])
    except ValueError:
        return None


def _py_stub_cal(day: _dt.date) -> float:
    """Python twin of the Assumptions ``stub_cal`` formula (share of the Indian fiscal year left after ``day``)."""
    fy_end = _dt.date(day.year + 1, 3, 31) if day > _dt.date(day.year, 3, 31) else _dt.date(day.year, 3, 31)
    return min(max((fy_end - day).days / 365.0, float(MIN_STUB_FRACTION)), 1.0)


def _roll_forward_plan(res: DCFResult) -> dict[str, Any]:
    """Resolve the roll-forward inputs and calibrate the live day-count against ``result.roll_forward_years``.

    ``mode`` is ``"live"`` when a day-count convention (365 or 365.25) reproduces the engine to 1e-9, ``"fy_stub"`` for a
    FY-end anchor (1 - calendar stub, as in v3), else ``"snapshot"`` (the engine value is carried as a static input).
    """
    basis = str(getattr(res, "roll_forward_basis", None) or "fy_end")
    anchor = _iso_day(getattr(res, "roll_forward_anchor_date", None))
    vday = _iso_day(getattr(res, "valuation_date_used", None)) or _valuation_day(res)
    years = _opt_float(getattr(res, "roll_forward_years", None))
    active = getattr(res, "roll_forward_active", None)
    plan: dict[str, Any] = {"basis": basis, "anchor": anchor, "years": years, "active": active, "den": 365.0,
                            "mode": "fy_stub", "note": ""}
    if basis == "interim_bs_date":
        plan["mode"] = "snapshot"
        if anchor is not None:
            days = (vday - anchor).days
            for den in (365.0, 365.25):
                if years is None or abs(max(days, 0) / den - years) <= 1e-9 * max(1.0, abs(years)):
                    plan["den"], plan["mode"] = den, "live"
                    break
        if plan["mode"] == "snapshot":
            plan["note"] = "engine day-count convention not reproducible from dates; roll-forward years carried as an engine snapshot"
    elif years is not None and abs((1.0 - _py_stub_cal(vday)) - years) > 1e-9 * max(1.0, abs(years)) and active:
        plan["note"] = "FY-end roll-forward years differ from 1 - calendar stub; check the engine anchor"
    return plan


def _sheet_ref_parts(ref: str) -> tuple[str, int, int]:
    """``'Sheet'!B7`` -> ``(sheet, row0, col0)``."""
    m = _REF_RE.match(ref)
    assert m is not None, ref
    return (m.group(1) or m.group(2)), int(m.group(4)) - 1, _col_index(m.group(3))


def _interp_formulas(x_rng: str, y_rng: str, n: int, price: str, k_cell: str, n_cell: str) -> tuple[str, str]:
    """Excel formulas (count of grid prices below the target, interpolated x) for a live reverse-DCF solve."""
    n_f = f"=SUMPRODUCT(({y_rng}<{price})*1)"
    xk, xk1 = f"INDEX({x_rng},{k_cell})", f"INDEX({x_rng},{k_cell}+1)"
    yk, yk1 = f"INDEX({y_rng},{k_cell})", f"INDEX({y_rng},{k_cell}+1)"
    x_f = (f'=IFERROR(IF(AND({n_cell}>=1,{n_cell}<={n - 1}),{xk}+({price}-{yk})/({yk1}-{yk})*({xk1}-{xk}),"n/a"),"n/a")')
    return n_f, x_f



TIE_TOL: float = 1e-9          # Python <-> Excel tie-out tolerance (relative, floored at 1.0 absolute scale)
_EXCEL_EPOCH = _dt.date(1899, 12, 30)

ATTRIBUTION = f"MANTIS  |  Institutional Intrinsic Valuation Terminal  |  ENGINEERED BY DINU DENNY CULAS"
FOOTER_TEXT = f"&LMANTIS  ·  ENGINEERED BY DINU DENNY CULAS&CInstitutional Intrinsic Valuation Terminal&RPage &P of &N"


def _a(r: int, c: int, row_abs: bool = True, col_abs: bool | None = None) -> str:
    """0-indexed (row, col) -> A1 address (fully absolute by default)."""
    return xl_rowcol_to_cell(r, c, row_abs=row_abs, col_abs=row_abs if col_abs is None else col_abs)


def _ref(sheet: str, r: int, c: int) -> str:
    """Absolute, sheet-qualified single-cell reference."""
    return f"'{sheet}'!{_a(r, c)}"


def _rng(sheet: str, r1: int, c1: int, r2: int, c2: int) -> str:
    """Absolute, sheet-qualified range reference."""
    return f"'{sheet}'!{_a(r1, c1)}:{_a(r2, c2)}"


def _lrng(r1: int, c1: int, r2: int, c2: int) -> str:
    """Absolute same-sheet range reference."""
    return f"{_a(r1, c1)}:{_a(r2, c2)}"


def _noemdash(x: Any) -> Any:
    """Cell text never carries an em dash (imported engine tags are normalised on write)."""
    return x.replace("\u2014", "-") if isinstance(x, str) else x


def _fnum(x: Any) -> float:
    """Convert numpy / python numbers to a plain float (NaN/inf -> 0.0)."""
    v = float(x)
    return v if math.isfinite(v) else 0.0


def _xl_serial(day: _dt.date) -> float:
    """Python date -> Excel 1900-system serial number."""
    return float((day - _EXCEL_EPOCH).days)


def _valuation_day(res: DCFResult) -> _dt.date:
    """Valuation date the engine used (assumption value, else today)."""
    raw = res.assumptions.valuation_date
    if raw is None:
        return _dt.date.today()
    return _dt.date.fromisoformat(str(raw).strip()[:10])


def _tsm_px(pre: str, basic: str, n_opt: str, strike: str, warr: str | None = None) -> str:
    """Excel expression: Treasury-Stock-Method diluted price from the pre-dilution price ``pre``.

    The engine's diluted count is (basic + N) x equity / (equity + N x K) when the pre-dilution
    price exceeds the strike K, so price = equity / count = (equity + N K) / (basic + N).  With
    ``pre = equity / basic`` that equals ``pre - N (pre - K) / (basic + N)``; the MAX(0, .) keeps
    out-of-the-money options (and N = 0) at the undiluted price.

: ``warr`` (warrants and convertibles, Cr shares) is added to the diluted count AFTER the Treasury Stock Method, exactly
    like ``result.share_bridge``; with ``warr`` omitted (or zero) the expression is the v3 closed form.
    """
    if warr is None:
        return f"(({pre})-MAX(0,{n_opt}*(({pre})-{strike})/({basic}+{n_opt})))"
    eq = f"(({pre})*{basic})"
    cnt = (f"(IF(AND({n_opt}>0,({pre})>{strike}),({basic}+{n_opt})*{eq}/({eq}+{n_opt}*{strike}),{basic})+{warr})")
    return f"IF({cnt}>0,{eq}/{cnt},0)"


def _stub_timing(t: str, use: str, stub: str, mid: str, v1_year_end: bool = False) -> str:
    """Excel expression: discount timing (years from the valuation date) of forecast year ``t``.

    mid-year :  Year 1 -> stub / 2          Year t >= 2 -> stub + t - 1.5
    year-end :  Year 1 -> stub              Year t >= 2 -> stub + t - 1
    ``stub`` already equals 1.0 when stubbing is off, which collapses the grid to t - 0.5 / t.
    With ``v1_year_end`` (Excess Return model) switching the stub off reverts to the v1
    year-end timing ``t`` regardless of the mid-year switch (exactly as the engine does).
    """
    core = (f"IF({t}=1,IF({mid}=1,{stub}/2,{stub}),IF({mid}=1,{stub}+{t}-1.5,{stub}+{t}-1))")
    return f"IF({use}=1,{core},{t})" if v1_year_end else core


def _reinv_expr(ASM: dict[str, str], rev: str, prev: str, s2c: str, da: str) -> str:
    """Excel expression: reinvestment of one forecast year (sales-to-capital OR IB bottom-up mode).

    sales-to-capital :  MAX(0, dRev) / S2C
    bottom-up        :  capex - D&A + dNWC   with  capex = maint% x Rev + growth% x MAX(dRev, 0),
                        D&A = D&A% x Rev,  dNWC = [DSO x dRev + (DIO - DPO) x dCOGS] / 365,
                        dCOGS = dRev x (1 - gross margin)
                        (v2.1: dNWC is UNFLOORED, so a revenue contraction releases working-capital cash)
    """
    d = f"MAX({rev}-{prev},0)"
    gm = ASM.get("gross_margin", "0")
    return (f"IF({ASM['use_bottom_up_ib']}=1,"
            f"({ASM['maint_capex_pct_rev']}*{rev}+{ASM['growth_capex_pct_inc_rev']}*{d})-{da}*{rev}"
            f"+({ASM['dso_days']}+({ASM['dio_days']}-{ASM['dpo_days']})*(1-{gm}))/365*({rev}-{prev}),"
            f"MAX(0,{rev}-{prev})/{s2c})")


# --------------------------------------------------------------------------- #
# Mini formula evaluator (supplies cached values for every formula cell)
# --------------------------------------------------------------------------- #
class FormulaError(Exception):
    """Raised when a formula cannot be evaluated (maps to an Excel error)."""


_TOKEN_RE = re.compile(
    r"""\s*(?:
    (?P<num>\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)
   |(?P<str>"(?:[^"]|"")*")
   |(?P<ref>(?:'[^']+'!|[A-Za-z_]\w*!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)
   |(?P<func>[A-Za-z_][A-Za-z0-9_.]*)\(
   |(?P<bool>TRUE|FALSE)
   |(?P<op><=|>=|<>|[-+*/^&=<>(),])
    )""",
    re.X,
)
_REF_RE = re.compile(
    r"^(?:(?:'([^']+)'|([A-Za-z_]\w*))!)?\$?([A-Za-z]{1,3})\$?(\d+)"
    r"(?::\$?([A-Za-z]{1,3})\$?(\d+))?$"
)


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def _tokenize(formula: str) -> list[tuple[str, Any]]:
    text = formula.strip()
    text = text[1:] if text.startswith("=") else text
    pos, out = 0, []
    while pos < len(text):
        m = _TOKEN_RE.match(text, pos)
        if not m or m.end() == pos:
            raise FormulaError(f"unparsable token at {pos}: {text[pos:pos + 25]!r}")
        pos = m.end()
        kind = m.lastgroup
        out.append((kind, m.group(kind)))
    return out


class _Parser:
    """Recursive-descent parser for the Excel formula subset used here."""

    def __init__(self, tokens: list[tuple[str, Any]], sheet: str) -> None:
        self.t, self.i, self.sheet = tokens, 0, sheet

    def _peek(self) -> tuple[str, Any] | None:
        return self.t[self.i] if self.i < len(self.t) else None

    def _is_op(self, *ops: str) -> bool:
        p = self._peek()
        return p is not None and p[0] == "op" and p[1] in ops

    def parse(self):
        node = self._comparison()
        if self.i != len(self.t):
            raise FormulaError(f"trailing tokens: {self.t[self.i:]}")
        return node

    def _comparison(self):
        left = self._concat()
        while self._is_op("=", "<>", "<", ">", "<=", ">="):
            op = self.t[self.i][1]
            self.i += 1
            left = ("bin", op, left, self._concat())
        return left

    def _concat(self):
        left = self._additive()
        while self._is_op("&"):
            self.i += 1
            left = ("bin", "&", left, self._additive())
        return left

    def _additive(self):
        left = self._term()
        while self._is_op("+", "-"):
            op = self.t[self.i][1]
            self.i += 1
            left = ("bin", op, left, self._term())
        return left

    def _term(self):
        left = self._power()
        while self._is_op("*", "/"):
            op = self.t[self.i][1]
            self.i += 1
            left = ("bin", op, left, self._power())
        return left

    def _power(self):
        left = self._unary()
        while self._is_op("^"):
            self.i += 1
            left = ("bin", "^", left, self._unary())
        return left

    def _unary(self):
        if self._is_op("-", "+"):
            op = self.t[self.i][1]
            self.i += 1
            node = self._unary()
            return ("un", op, node)
        return self._primary()

    def _primary(self):
        p = self._peek()
        if p is None:
            raise FormulaError("unexpected end of formula")
        kind, text = p
        self.i += 1
        if kind == "num":
            return ("num", float(text))
        if kind == "str":
            return ("str", text[1:-1].replace('""', '"'))
        if kind == "bool":
            return ("num", 1.0 if text == "TRUE" else 0.0)
        if kind == "ref":
            m = _REF_RE.match(text)
            if not m:
                raise FormulaError(f"bad reference {text!r}")
            sheet = m.group(1) or m.group(2) or self.sheet
            c1, r1 = _col_index(m.group(3)), int(m.group(4)) - 1
            if m.group(5):
                return ("ref", sheet, r1, c1, int(m.group(6)) - 1, _col_index(m.group(5)))
            return ("ref", sheet, r1, c1, r1, c1)
        if kind == "func":
            args = []
            if self._is_op(")"):
                self.i += 1
                return ("call", text.upper(), args)
            while True:
                args.append(self._comparison())
                if self._is_op(","):
                    self.i += 1
                    continue
                if self._is_op(")"):
                    self.i += 1
                    break
                raise FormulaError("expected , or ) in function call")
            return ("call", text.upper(), args)
        if kind == "op" and text == "(":
            node = self._comparison()
            if not self._is_op(")"):
                raise FormulaError("missing )")
            self.i += 1
            return node
        raise FormulaError(f"unexpected token {p}")


def _num(v: Any) -> float:
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float, np.floating, np.integer)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v)
        except ValueError:
            raise FormulaError("#VALUE!") from None
    raise FormulaError("#VALUE!")


def _bc(a: Any, b: Any, f) -> Any:
    """Broadcast a binary scalar function over scalars / 2-D lists."""
    la, lb = isinstance(a, list), isinstance(b, list)
    if la and lb:
        if len(a) != len(b) or len(a[0]) != len(b[0]):
            raise FormulaError("#VALUE! (array shape mismatch)")
        return [[f(x, y) for x, y in zip(ra, rb)] for ra, rb in zip(a, b)]
    if la:
        return [[f(x, b) for x in ra] for ra in a]
    if lb:
        return [[f(a, y) for y in rb] for rb in b]
    return f(a, b)


def _map(a: Any, f) -> Any:
    return [[f(x) for x in row] for row in a] if isinstance(a, list) else f(a)


def _flat(v: Any) -> list[Any]:
    if isinstance(v, list):
        return [x for row in v for x in row]
    return [v]


def _arith(op: str, x: Any, y: Any) -> float:
    a, b = _num(x), _num(y)
    try:
        if op == "+":
            return a + b
        if op == "-":
            return a - b
        if op == "*":
            return a * b
        if op == "/":
            return a / b
        res = a ** b
    except ZeroDivisionError:
        raise FormulaError("#DIV/0!") from None
    except OverflowError:
        raise FormulaError("#NUM!") from None
    if isinstance(res, complex):
        raise FormulaError("#NUM!")
    return res


def _compare(op: str, x: Any, y: Any) -> bool:
    x = 0.0 if x is None and not isinstance(y, str) else ("" if x is None else x)
    y = 0.0 if y is None and not isinstance(x, str) else ("" if y is None else y)
    xs, ys = isinstance(x, str), isinstance(y, str)
    if xs != ys:  # Excel orders numbers before text
        order = {"=": False, "<>": True, "<": ys, "<=": ys, ">": xs, ">=": xs}
        return order[op]
    if xs:
        x, y = x.lower(), y.lower()
    else:
        x, y = float(x), float(y)
    return {"=": x == y, "<>": x != y, "<": x < y, "<=": x <= y, ">": x > y, ">=": x >= y}[op]


def _truthy(v: Any) -> bool:
    if isinstance(v, list):
        v = v[0][0]
    if v is None:
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    raise FormulaError("#VALUE!")


def _text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:.15g}"
    return str(v)


def _excel_text(x: float, fmt: str) -> str:
    """Minimal Excel ``TEXT``: ``0``, ``0.00``, ``#,##0``, ``#,##0.0`` and the ``%`` variants."""
    pct = fmt.endswith("%")
    core = fmt[:-1] if pct else fmt
    value = x * 100.0 if pct else x
    dp = len(core.split(".")[1]) if "." in core else 0
    out = f"{value:,.{dp}f}" if "," in core else f"{value:.{dp}f}"
    return out + ("%" if pct else "")


class _Evaluator:
    """Lazy, memoised evaluator over the workbook's cell store."""

    def __init__(self, store: dict[tuple[str, int, int], tuple[str, Any]]) -> None:
        self.store = store
        self.cache: dict[tuple[str, int, int], Any] = {}
        self.busy: set[tuple[str, int, int]] = set()
        self.asts: dict[tuple[str, int, int], Any] = {}

    def value(self, sheet: str, r: int, c: int) -> Any:
        key = (sheet, r, c)
        if key in self.cache:
            return self.cache[key]
        entry = self.store.get(key)
        if entry is None:
            return None
        if entry[0] == "v":
            return entry[1]
        if key in self.busy:
            raise FormulaError(f"circular reference at {sheet}!{_a(r, c)}")
        self.busy.add(key)
        try:
            ast = _Parser(_tokenize(entry[1]), sheet).parse()
            res = self._ev(ast, sheet)
        finally:
            self.busy.discard(key)
        if isinstance(res, list):
            res = res[0][0]
        if isinstance(res, float) and not math.isfinite(res):
            raise FormulaError("#NUM!")
        self.cache[key] = res
        return res

    # -- node evaluation ----------------------------------------------------- #
    def _ev(self, node, sheet: str) -> Any:
        kind = node[0]
        if kind == "num" or kind == "str":
            return node[1]
        if kind == "ref":
            _, sh, r1, c1, r2, c2 = node
            if r1 == r2 and c1 == c2:
                return self.value(sh, r1, c1)
            return [[self.value(sh, r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]
        if kind == "un":
            v = self._ev(node[2], sheet)
            return _map(v, lambda x: -_num(x)) if node[1] == "-" else _map(v, _num)
        if kind == "bin":
            op = node[1]
            a, b = self._ev(node[2], sheet), self._ev(node[3], sheet)
            if op == "&":
                return _bc(a, b, lambda x, y: _text(x) + _text(y))
            if op in ("+", "-", "*", "/", "^"):
                return _bc(a, b, lambda x, y: _arith(op, x, y))
            return _bc(a, b, lambda x, y: _compare(op, x, y))
        if kind == "call":
            return self._call(node[1], node[2], sheet)
        raise FormulaError(f"bad node {kind}")

    def _numbers(self, args: list, sheet: str) -> list[float]:
        """Numeric items for SUM/MAX/MIN: ranges skip text, scalars coerce."""
        out: list[float] = []
        for arg in args:
            v = self._ev(arg, sheet)
            if isinstance(v, list):
                out += [float(x) for x in _flat(v) if isinstance(x, (int, float)) and not isinstance(x, bool)]
            elif v is not None:
                out.append(_num(v))
        return out

    def _call(self, name: str, args: list, sheet: str) -> Any:
        ev = lambda n: self._ev(n, sheet)  # noqa: E731
        if name == "IF":
            cond = _truthy(ev(args[0]))
            if cond:
                return ev(args[1])
            return ev(args[2]) if len(args) > 2 else 0.0
        if name == "IFERROR":
            try:
                v = ev(args[0])
                _flat(v)
                return v
            except (FormulaError, ZeroDivisionError):
                return ev(args[1])
        if name == "AND":
            return all(_truthy(ev(a)) for a in args)
        if name == "OR":
            return any(_truthy(ev(a)) for a in args)
        if name == "NOT":
            return not _truthy(ev(args[0]))
        if name == "ISNUMBER":
            v = ev(args[0])
            return isinstance(v, (int, float)) and not isinstance(v, bool)
        if name == "ABS":
            return _map(ev(args[0]), lambda x: abs(_num(x)))
        if name == "MAX":
            nums = self._numbers(args, sheet)
            return max(nums) if nums else 0.0
        if name == "MIN":
            nums = self._numbers(args, sheet)
            return min(nums) if nums else 0.0
        if name == "SUM":
            return float(sum(self._numbers(args, sheet)))
        if name == "AVERAGE":
            nums = self._numbers(args, sheet)
            if not nums:
                raise FormulaError("#DIV/0!")
            return sum(nums) / len(nums)
        if name == "ROUND":
            digits = int(_num(ev(args[1])))
            return round(_num(ev(args[0])), digits)
        if name == "INT":
            return _map(ev(args[0]), lambda x: float(math.floor(_num(x))))
        if name == "COUNT":
            return float(sum(len([x for x in _flat(ev(a)) if isinstance(x, (int, float)) and not isinstance(x, bool)])
                             for a in args))
        if name == "MEDIAN":
            nums = sorted(self._numbers(args, sheet))
            if not nums:
                raise FormulaError("#NUM!")
            mid = len(nums) // 2
            return float(nums[mid]) if len(nums) % 2 else 0.5 * (nums[mid - 1] + nums[mid])
        if name == "TEXT":
            return _excel_text(_num(ev(args[0])), _text(ev(args[1])))
        if name == "SUMIF":
            rng, crit = _flat(ev(args[0])), ev(args[1])
            tot = _flat(ev(args[2])) if len(args) > 2 else rng
            return float(sum(float(v) for it, v in zip(rng, tot)
                             if it is not None and _compare("=", it, crit) and isinstance(v, (int, float))))
        if name == "UPPER":
            return _text(ev(args[0])).upper()
        if name == "DATE":
            y, mo, d = (int(_num(ev(x))) for x in args[:3])
            return float(_dt.date(y, mo, d).toordinal() - _EXCEL_EPOCH.toordinal())
        if name == "YEAR":
            return float((_EXCEL_EPOCH + _dt.timedelta(days=int(_num(ev(args[0]))))).year)
        if name == "COLUMNS":
            v = ev(args[0])
            return float(len(v[0])) if isinstance(v, list) else 1.0
        if name == "SUMPRODUCT":
            arrays = [ev(a) for a in args]
            flats = [_flat(a) for a in arrays]
            if len({len(f) for f in flats}) != 1:
                raise FormulaError("#VALUE!")
            total = 0.0
            for items in zip(*flats):
                prod = 1.0
                for x in items:
                    prod *= float(x) if isinstance(x, (int, float)) else 0.0
                total += prod
            return total
        if name == "INDEX":
            rng = ev(args[0])
            if not isinstance(rng, list):
                rng = [[rng]]
            i = int(_num(ev(args[1])))
            if len(args) > 2:
                j = int(_num(ev(args[2])))
            elif len(rng) == 1:
                i, j = 1, i
            else:
                j = 1
            if not (1 <= i <= len(rng) and 1 <= j <= len(rng[0])):
                raise FormulaError("#REF!")
            return rng[i - 1][j - 1]
        if name == "MATCH":
            x = ev(args[0])
            items = _flat(ev(args[1]))
            mtype = int(_num(ev(args[2]))) if len(args) > 2 else 1
            if mtype == 0:
                for k, item in enumerate(items):
                    if _compare("=", item, x):
                        return float(k + 1)
                raise FormulaError("#N/A")
            best = None
            for k, item in enumerate(items):
                if isinstance(item, (int, float)) and item <= _num(x):
                    best = k + 1
            if best is None:
                raise FormulaError("#N/A")
            return float(best)
        if name == "COUNTIF":
            items = _flat(ev(args[0]))
            crit = ev(args[1])
            return float(sum(1 for it in items if it is not None and _compare("=", it, crit)))
        raise FormulaError(f"unsupported function {name}")


# --------------------------------------------------------------------------- #
# Workbook wrapper: formats, cell store, deferred formula writing
# --------------------------------------------------------------------------- #
class _Book:
    """Thin layer over ``xlsxwriter.Workbook`` with a cell store for evaluation."""

    def __init__(self, target: io.BytesIO, company_name: str,
                 sheet_order: tuple[str, ...] = SHEET_ORDER,
                 eval_order: tuple[str, ...] = EVAL_ORDER) -> None:
        self.sheet_order, self.eval_order = tuple(sheet_order), tuple(eval_order)
        self.wb = xlsxwriter.Workbook(target, {"in_memory": True})
        self.company = company_name
        self.today = _dt.date.today().strftime("%d %b %Y")
        self._fmts: dict[tuple, Any] = {}
        self.store: dict[tuple[str, int, int], tuple[str, Any]] = {}
        self.pending: list[tuple[Any, str, int, int, str, Any]] = []
        self.staleness_banners: list[tuple[str, int, int]] = []     # (sheet, row, col) of each v2.2 staleness banner
        self.errors: list[str] = []
        self.ws: dict[str, Any] = {}
        self.ai: dict | None = None                 # normalised ai_audit_log (None = deterministic run)
        self.ai_active = False
        self.ai_cells: list[tuple[str, int, int, str]] = []     # (sheet, row, col, key) of every AI-tagged cell
        self.snap: dict[str, Any] = {}              # export-time snapshot panel refs (staleness guard)
        self.truth: Any = None                      # TruthObject (optional)
        self.verif: dict | None = None              # verification dict (optional)
        self.sotp_refs: dict | None = None          # excel_sotp cell-reference map (optional)
        self.sotp_cached: dict[str, Any] = {}       # python-side cached values of the SOTP cells the dashboard links to
        self.research: Any = None                   # research ledger (optional)
        self.notes: list[str] = []                  # build-time diagnostics surfaced by the tie-out

    # -- formats ------------------------------------------------------------- #
    def fmt(self, **props: Any):
        base = {"font_name": "Arial", "font_size": 10, "valign": "vcenter"}
        base.update(props)
        key = tuple(sorted((k, str(v)) for k, v in base.items()))
        if key not in self._fmts:
            self._fmts[key] = self.wb.add_format(base)
        return self._fmts[key]

    def st(self, role: str = "calc", nf: str | None = None, **kw: Any):
        colors = {"input": BLUE, "calc": BLACK, "link": GREEN, "label": BLACK,
                  "muted": MUTED, "hdr": OFFWHITE}
        p: dict[str, Any] = {"font_color": colors[role]}
        if role == "input":
            p.update(bg_color=INPUT_BG, border=1, border_color="#C5D0E6", locked=False)
        if role == "hdr":
            p.update(bg_color=OBSIDIAN_2, bold=True)
        if nf:
            p["num_format"] = NF.get(nf, nf)
        p.update(kw)
        return self.fmt(**p)

    # -- writers ------------------------------------------------------------- #
    def put(self, ws, r: int, c: int, x: Any, role: str | None = None,
            nf: str | None = None, **kw: Any) -> None:
        """Write a value, text or formula (``'=...'``); colour auto-detected."""
        x = _noemdash(x)
        sheet = ws.get_name()
        is_f = isinstance(x, str) and x.startswith("=")
        if role is None:
            role = ("link" if "!" in x else "calc") if is_f else "label"
        f = self.st(role, nf, **kw)
        if isinstance(x, (np.floating, np.integer)):
            x = float(x)
        if is_f:
            self.store[(sheet, r, c)] = ("f", x)
            self.pending.append((ws, sheet, r, c, x, f))
        elif x is None:
            ws.write_blank(r, c, None, f)
        elif isinstance(x, str):
            ws.write_string(r, c, x, f)
            self.store[(sheet, r, c)] = ("v", x)
        elif isinstance(x, bool):
            ws.write_boolean(r, c, x, f)
            self.store[(sheet, r, c)] = ("v", x)
        else:
            ws.write_number(r, c, float(x), f)
            self.store[(sheet, r, c)] = ("v", float(x))

    def merge(self, ws, r1: int, c1: int, r2: int, c2: int, x: Any,
              role: str | None = None, nf: str | None = None, **kw: Any) -> None:
        """Merged range holding a value / text / formula in its top-left cell."""
        x = _noemdash(x)
        is_f = isinstance(x, str) and x.startswith("=")
        if role is None:
            role = ("link" if "!" in x else "calc") if is_f else "label"
        f = self.st(role, nf, **kw)
        if r1 == r2 and c1 == c2:
            self.put(ws, r1, c1, x, role, nf, **kw)
            return
        ws.merge_range(r1, c1, r2, c2, "", f)
        self.put(ws, r1, c1, x, role, nf, **kw)

    def title(self, ws, r: int, c1: int, c2: int, text: str, height: float = 30) -> None:
        """Main obsidian title banner with the Nothing-Red accent border."""
        ws.set_row(r, height)
        self.merge(ws, r, c1, r, c2, text, "hdr", bold=True, font_size=13,
                   bg_color=OBSIDIAN, bottom=5, bottom_color=NOTHING_RED, indent=1)

    def section(self, ws, r: int, c1: int, c2: int, text: str) -> None:
        """Deep-obsidian section banner."""
        self.merge(ws, r, c1, r, c2, text, "hdr", bold=True, bg_color=OBSIDIAN_2, indent=1)

    def header_cells(self, ws, r: int, c1: int, labels: list[str], **kw: Any) -> None:
        for k, lab in enumerate(labels):
            self.put(ws, r, c1 + k, lab, "hdr", align="center" if k else "left", text_wrap=True, **kw)

    def attrib(self, ws, r: int, c1: int, c2: int) -> None:
        """Muted gray attribution footer row (every tab)."""
        text = f"{ATTRIBUTION}  |  {self.company}  |  Generated {self.today}"
        self.merge(ws, r, c1, r, c2, text, "muted", italic=True, font_size=8, align="center",
                   top=1, top_color=GRID_LINE)

    # -- sheets -------------------------------------------------------------- #
    def add_sheets(self, tab_colors: dict[str, str]) -> None:
        for name in self.sheet_order:
            ws = self.wb.add_worksheet(name)
            ws.hide_gridlines(2)
            ws.set_footer(FOOTER_TEXT)
            ws.set_header("&L&\"Arial,Bold\"" + self.company.replace("&", "&&")
                          + "&R" + name.replace("&", "&&"))
            ws.set_landscape()
            ws.set_paper(9)
            ws.fit_to_pages(1, 0)
            ws.set_margins(left=0.5, right=0.5, top=0.75, bottom=0.75)
            ws.set_tab_color(tab_colors.get(name, OBSIDIAN))
            ws.set_zoom(90)
            self.ws[name] = ws

    def protect_all(self) -> None:
        """Lock formula cells: every sheet is protected with an EMPTY password (blue input cells are unlocked), so an
        analyst can still unprotect freely while accidental formula overwrites are prevented."""
        opts = {"select_locked_cells": True, "select_unlocked_cells": True, "format_columns": True, "format_rows": True,
                "objects": False, "scenarios": False, "autofilter": True, "sort": False}
        for ws in self.ws.values():
            ws.protect("", opts)

    # -- evaluation + deferred formula write -------------------------------- #
    def flush(self, strict: bool = False) -> None:
        old_limit = sys.getrecursionlimit()
        sys.setrecursionlimit(max(old_limit, 12000))
        try:
            ev = _Evaluator(self.store)
            rank = {n: i for i, n in enumerate(self.eval_order)}
            for ws, sheet, r, c, formula, fmt in sorted(
                    self.pending, key=lambda t: (rank[t[1]], t[2], t[3])):
                try:
                    value = ev.value(sheet, r, c)
                except (FormulaError, ZeroDivisionError, RecursionError) as exc:
                    self.errors.append(f"{sheet}!{_a(r, c, False)}: {exc} :: {formula}")
                    value = 0
                if value is None:
                    value = 0
                ws.write_formula(r, c, formula, fmt, value)
            if strict and self.errors:
                raise FormulaError("Formula evaluation errors:\n" + "\n".join(self.errors[:40]))
        finally:
            sys.setrecursionlimit(old_limit)
        self.evaluator = ev


def _lineage(res: DCFResult, key: str, company: bool = False) -> str:
    src = res.company.lineage if company else res.assumptions.assumption_lineage
    return str(src.get(key, TAG_ENGINE))



# --------------------------------------------------------------------------- #
# v2.1: number-backed notes + Analyst Review column (shared by both workbook families)
# --------------------------------------------------------------------------- #
_FCFF_NOTE_KEYS: dict[str, tuple[str, ...]] = {
    "Revenue Growth (Year 1)": ("initial_rev_growth",),
    "Target EBIT Margin": ("target_ebit_margin", "margin_convergence_year"),
    "Reinvestment (Sales-to-Capital)": ("sales_to_capital_ratio", "fade_s2c_to_terminal"),
    "Reinvestment (DSO / DIO / DPO)": ("dso_days", "dio_days", "dpo_days", "maint_capex_pct_rev",
                                       "growth_capex_pct_inc_rev", "use_bottom_up_ib"),
    "Beta": ("beta", "beta_override", "use_bottom_up_beta", "bottom_up_unlevered_beta", "use_cash_adjusted_beta",
             "esg_exclusion_premium_bps"),
    "Terminal Growth": ("terminal_growth",),
    "Terminal ROIC": ("terminal_roic", "terminal_roic_cap", "terminal_roic_fade"),
    "Non-Operating Investments": ("non_operating_investments_cr", "non_op_investments_haircut_pct"),
    "Minority Interest (NCI)": ("minority_interest_override_cr", "mi_override_on", "mi_estimate_cr", "auto_nci_on",
                                "nci_valuation_basis"),
    "ESOP Dilution": ("esop_options_cr", "esop_strike_price", "employee_option_value_cr"),
    "Macro Inputs (Rf / ERP)": ("india_10y_gsec", "sovereign_default_spread", "mature_market_erp", "india_crp"),
    "Cost of Debt": ("marginal_tax_rate",),
}
_ER_NOTE_KEYS: dict[str, tuple[str, ...]] = {
    "Initial ROE (Year 1)": ("initial_roe",),
    "Terminal ROE": ("terminal_roe_fixed", "terminal_roe_mode", "terminal_roe_spread"),
    "Dividend Payout (Retention)": ("initial_payout", "payout_link"),
    "Beta": ("beta", "beta_override", "use_bottom_up_beta", "bottom_up_unlevered_beta", "esg_exclusion_premium_bps"),
    "Terminal Growth": ("terminal_growth",),
    "ESOP Dilution": ("esop_options_cr", "esop_strike_price", "employee_option_value_cr"),
    "Macro Inputs (Rf / ERP)": ("india_10y_gsec", "sovereign_default_spread", "mature_market_erp", "india_crp"),
}
_SIGNOFF_STYLE: dict[str, tuple[str, dict[str, Any]]] = {
    "REQUIRED": ("REQUIRED", {"bold": True, "font_color": AMBER_TX, "bg_color": AMBER_BG}),
    "REVIEW": ("REVIEW", {"bold": True, "font_color": SLATE_TX, "bg_color": SLATE_BG}),
    "VERIFIED": ("VERIFIED", {"font_color": "#047857", "bg_color": "#ECFDF5"}),
}
_AI_CELL_STYLE: dict[str, Any] = {"bg_color": "#FFE8B3", "font_color": "#7A3E00", "bold": True, "border": 1,
                                  "border_color": "#E0A030"}
# AI-analyst field name -> builder input key(s) (Assumptions & Drivers rows)
_AI_FIELD_KEYS: dict[str, tuple[str, ...]] = {
    "initial_payout_ratio": ("initial_payout", "payout_link"),
    "terminal_roe": ("terminal_roe_fixed", "terminal_roe_mode"),
    "minority_interest_override_cr": ("minority_interest_override_cr", "mi_override_on"),
    "beta_override": ("beta_override",),
    "terminal_roic": ("terminal_roic",),
    "dso_days": ("dso_days",), "dio_days": ("dio_days",), "dpo_days": ("dpo_days",),
}
_AI_BALANCE_COLUMNS: dict[str, str] = {"lease_liabilities_cr": "lease_liabilities", "total_debt_cr": "total_debt",
                                       "cash_and_equivalents_cr": "cash_and_equivalents"}


_REVIEW_STYLE: dict[str, tuple[str, dict[str, Any]]] = {
    "HIGH": ("REVIEW REQUIRED", {"bold": True, "font_color": AMBER_TX, "bg_color": AMBER_BG}),
    "MEDIUM": ("MEDIUM", {"bold": True, "font_color": SLATE_TX, "bg_color": SLATE_BG}),
    "LOW": ("LOW", {"font_color": GREY_TX}),
}


def _notes_map(res: DCFResult, mapping: dict[str, tuple[str, ...]]) -> tuple[dict[str, dict], set[str]]:
    """``({input key: audit-note record}, {primary keys})``: a note's FIRST key carries the full text; every key
    carries its ``signoff_status`` so the Analyst Review column is populated on every related row."""
    full: dict[str, dict] = {}
    primary: set[str] = set()
    for rec in getattr(res, "assumption_audit_notes", []) or []:
        keys = mapping.get(str(rec.get("parameter", "")), ())
        for i, key in enumerate(keys):
            if key not in full:
                full[key] = rec
                if i == 0:
                    primary.add(key)
    return full, primary


def _fallback_signoff(lineage: str, ai: bool = False) -> str:
    """Sign-off status of a row without an engine note: mechanical origins = VERIFIED; judgmental = REVIEW."""
    if ai:
        return "REVIEW"
    text = str(lineage)
    if any(tag in text for tag in ("SECTOR", "CYCLE", "CONVERGENCE", "FADED", "ESTIMATED", "USER OVERRIDE", "AI OVERRIDE")):
        return "REVIEW"
    return "VERIFIED"


def _ai_norm(log: Any) -> dict | None:
    """Normalise an ``ai_audit_log`` (tolerates ``AIValuationOverlay.model_dump()`` shapes) -> plain dict or ``None``.

    Accepted keys: ``model_used``, ``mode_label``, ``timestamp`` | ``generated_at``, ``price_without_ai`` | ``baseline_price``,
    ``price_with_ai``, ``overrides`` | ``proposed_overrides`` (each: ``field``, ``label``, ``deterministic_value`` |
    ``without_ai``, ``ai_value`` | ``with_ai``, ``unit``, ``impact`` | ``impact_per_share``, ``confidence``,
    ``citation_check``, ``reference`` | ``source``, ``quote``), ``applied_fields``, ``ai_balance_sheet_fields``.
    """
    if not log:
        return None
    if hasattr(log, "model_dump"):
        log = log.model_dump()
    if not isinstance(log, dict):
        return None
    raw = log.get("overrides") or log.get("proposed_overrides") or []
    rows: list[dict] = []
    impacts = log.get("impacts") or {}
    for ov in raw:
        if hasattr(ov, "model_dump"):
            ov = ov.model_dump()
        field = str(ov.get("field", ov.get("parameter", "")))
        rows.append({
            "field": field, "label": str(ov.get("label", ov.get("parameter", field))), "unit": str(ov.get("unit", "")),
            "without": ov.get("deterministic_value", ov.get("without_ai")),
            "with": ov.get("ai_value", ov.get("with_ai")),
            "impact": ov.get("impact", ov.get("impact_per_share", impacts.get(field))),
            "confidence": str(ov.get("confidence", "")), "citation": str(ov.get("citation_check", "")),
            "reference": str(ov.get("reference", ov.get("source", ""))), "quote": str(ov.get("quote", "")),
            "reason": str(ov.get("reason", "")),
        })
    applied = list(_lget(log, "applied_fields", None) or [r["field"] for r in rows])
    out = {
        "model_used": str(log.get("model_used", "n/a")), "mode_label": str(log.get("mode_label", "n/a")),
        "timestamp": str(log.get("timestamp", log.get("generated_at", ""))),
        "price_without": log.get("price_without_ai", log.get("baseline_price")),
        "price_with": log.get("price_with_ai"), "rows": rows, "applied": applied,
        "bs_fields": list(log.get("ai_balance_sheet_fields") or []),
        "briefing": list(log.get("executive_briefing") or []),
        "rejected": list(log.get("rejected_overrides") or []),
        "role_banner": str(_lget(log, "ai_role_banner", "") or ""),
        "rejected_claims_count": _lget(log, "rejected_claims_count", None),
    }
    return out


def _ai_assumption_keys(res: DCFResult, ai: dict | None) -> set[str]:
    """Input keys that carry an approved AI value (lineage tag on the result and/or the audit log)."""
    keys: set[str] = set()
    for field, tag in (res.assumptions.assumption_lineage or {}).items():
        if tag == TAG_AI_OVERRIDE:
            keys.update(_AI_FIELD_KEYS.get(field, (field,)))
    if ai:
        for field in ai["applied"]:
            if field not in _AI_BALANCE_COLUMNS:
                keys.update(_AI_FIELD_KEYS.get(field, (field,)))
    return keys


def _ai_balance_columns(res: DCFResult, ai: dict | None) -> set[str]:
    """Latest-year balance-sheet columns overridden by the AI (``AppliedOverlay.ai_balance_sheet_fields``)."""
    cols = {c for c, t in (res.company.lineage or {}).items() if t == TAG_AI_OVERRIDE}
    if ai:
        for f in list(ai["bs_fields"]) + [f for f in ai["applied"] if f in _AI_BALANCE_COLUMNS]:
            if f in _AI_BALANCE_COLUMNS:
                cols.add(_AI_BALANCE_COLUMNS[f])
    return cols


def _note_text(rec: dict) -> str:
    """Exact ``quantitative_rationale`` + ``analyst_action`` of one ``assumption_audit_notes`` record."""
    return f"{rec['quantitative_rationale']}  ACTION: {rec['analyst_action']}"


def _notes_by_key(res: DCFResult, mapping: dict[str, str]) -> dict[str, dict]:
    """``{assumption key: audit-note record}`` for the notes that have a direct input row."""
    out: dict[str, dict] = {}
    for rec in getattr(res, "assumption_audit_notes", []) or []:
        key = mapping.get(str(rec.get("parameter", "")))
        if key and key not in out:
            out[key] = rec
    return out


def _wrap_height(text: str, width_chars: float, base: float = 13.0, floor: float = 15.0) -> float:
    lines = max(1, math.ceil(len(text) / max(width_chars, 1.0)))
    return max(floor, base * lines + 2)


def _write_review_queue(bk: "_Book", ws, res: DCFResult, r0: int, c1: int, c2: int) -> int:
    """Full Analyst Judgment Queue table (every ``assumption_audit_notes`` record); returns the next free row."""
    notes = list(getattr(res, "assumption_audit_notes", []) or [])
    if not notes:
        return r0
    bk.section(ws, r0, c1, c2, "ANALYST JUDGMENT QUEUE  (result.assumption_audit_notes, sorted HIGH to LOW)")
    bk.header_cells(ws, r0 + 1, c1, ["Parameter", "Model value", "Review", "Quantitative backing", "Analyst action"][: c2 - c1 + 1])
    r = r0 + 2
    for rec in notes:
        label, style = _REVIEW_STYLE[rec["human_review"]]
        hi = rec["human_review"] == "HIGH"
        row_kw = {"bg_color": AMBER_BG} if hi else {}
        bk.put(ws, r, c1, rec["parameter"], "label", bold=hi, indent=1, text_wrap=True, valign="top", **row_kw)
        bk.put(ws, r, c1 + 1, rec["value_display"], "label", align="right", text_wrap=True, valign="top", **row_kw)
        bk.put(ws, r, c1 + 2, label, "label", align="center", text_wrap=True, valign="top", **style)
        bk.put(ws, r, c1 + 3, rec["quantitative_rationale"], "muted", font_size=9, text_wrap=True, valign="top", **row_kw)
        bk.put(ws, r, c1 + 4, rec["analyst_action"], "muted", font_size=9, text_wrap=True, valign="top", **row_kw)
        ws.set_row(r, max(_wrap_height(rec["quantitative_rationale"], 46), _wrap_height(rec["analyst_action"], 78)))
        r += 1
    return r + 1


# --------------------------------------------------------------------------- #
# Tab 2: Assumptions & Drivers
# --------------------------------------------------------------------------- #
def _write_v4_anchor_rows(inp: Any, refs: dict[str, str], res: DCFResult) -> None:
    """Assumptions rows: valuation anchor, roll-forward, TTM regime trigger, macro vintage and the share bridge.

    ``inp`` is the local row writer of the Assumptions builder (FCFF or Excess Return).  Must be called after the
    ``stub_fraction`` row and before ``accrete_fy_end_value`` because the live accretion rows read these cells.
    """
    co = res.company
    plan = _roll_forward_plan(res)
    vd, stub_cal = refs["valuation_date"], refs["stub_cal"]
    fy_fallback = _dt.date(2000 + int(str(co.historical_years[-1])[2:]), 3, 31)
    anchor = plan["anchor"] or fy_fallback
    tg = f"{TAG_ENGINE} dcf_engine roll-forward"
    inp("rf_basis", "Valuation balance-sheet basis  (fy_end | interim_bs_date)", str(plan["basis"]), None, "enum", tg,
        "result.roll_forward_basis: fy_end = latest annual balance sheet; interim_bs_date = latest quarterly balance sheet.",
        role="calc", bold=True, bg_color=CARD_BG)
    inp("rf_anchor_date", "Roll-forward anchor date  (balance-sheet date)", _xl_serial(anchor), "date", "date", tg,
        "result.roll_forward_anchor_date: the date from which equity value is rolled forward to the valuation date.",
        role="calc", bold=True, bg_color=CARD_BG)
    inp("rf_interim", "Interim anchor?  (live flag, 1 = interim balance sheet)",
        f'=IF({refs["rf_basis"]}="interim_bs_date",1,0)', "int", "flag", tg, "Drives the roll-forward years and the accretion switch.",
        role="calc", bold=True, bg_color=CARD_BG, align="right")
    inp("rf_den", "Roll-forward day-count (days per year)", float(plan["den"]), "num2", "days", tg,
        "Calibrated at export so (valuation date - anchor) / day-count reproduces result.roll_forward_years to 1e-9.",
        role="calc", align="right")
    yrs = plan["years"]
    inp("rf_years_engine", "Engine roll-forward years  (snapshot)", _fnum(yrs if yrs is not None else 0.0), "num4", "years", tg,
        "result.roll_forward_years at export.", role="calc", align="right")
    if plan["mode"] == "snapshot":
        live = f"=IF({refs['rf_interim']}=1,{refs['rf_years_engine']},1-{stub_cal})"
        why = "Interim anchor: the engine value is carried as a snapshot (day-count not reproducible).  " + plan["note"]
    else:
        live = f"=IF({refs['rf_interim']}=1,MAX(({vd}-{refs['rf_anchor_date']})/{refs['rf_den']},0),1-{stub_cal})"
        why = "Interim anchor: (valuation date - anchor date) / day-count.  FY-end anchor: 1 - calendar stub (v3 rule)."
    inp("rf_years_live", "Roll-forward years applied  (live)", live, "num4", "years", f"{TAG_ENGINE} dcf_engine.compute_accretion_params",
        why, role="calc", bold=True, bg_color=CARD_BG, align="right")
    act = plan["active"]
    inp("rf_active_engine", "Engine roll-forward active?  (snapshot, 1 = yes)", 1 if act else 0, "int", "flag", tg,
        "result.roll_forward_active at export; compared with the live accretion switch below.", role="calc", align="right")
    inp("ttm_trigger_bps", "TTM regime-shift trigger  (margin shift above, bps)", float(TTM_SHOCK_TRIGGER_BPS), "num1", "bps",
        f"{TAG_ENGINE} TTM regime anchor", "A TTM EBIT-margin move above this level switches the TTM anchor on automatically.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("ttm_shock_auto", "TTM regime shift auto-triggered at export?  (engine, 1 = yes)",
        1 if getattr(res, "ttm_shock_auto_triggered", False) else 0, "int", "flag", f"{TAG_ENGINE} result.ttm_shock_auto_triggered",
        "When 1 the engine already ran on the TTM anchor (see the TTM switch in section 6).", role="calc", align="right")
    inp("ttm_shock_bps_eng", "TTM margin shock at export  (engine, bps)", _fnum(getattr(res, "ttm_shock_bps", 0.0) or 0.0), "num1",
        "bps", f"{TAG_ENGINE} result.ttm_shock_bps", "Live recomputation sits on Historical Data (TTM regime-shift block).",
        role="calc", align="right")
    inp("macro_source", "Macro data source  (engine)", str(getattr(res, "macro_source", "") or "n/a"), None, "text",
        f"{TAG_MACRO} result.macro_source", "Provenance of the Rf / ERP / CRP vintage.", role="calc")
    vday = _iso_day(getattr(res, "valuation_date_used", None)) or _valuation_day(res)
    inp("valdate_used", "Valuation date used by the engine  (stamp)", _xl_serial(vday), "date", "date",
        f"{TAG_ENGINE} result.valuation_date_used", "Pinned by run_dcf_valuation; the editable valuation date above drives the live stub.",
        role="calc", align="right")
    sb = getattr(res, "share_bridge", None) or {}
    for key, label, nf in (("basic_shares_cr", "Share bridge: basic shares (Cr)", "num4"),
                           ("esop_tsm_net_shares_cr", "Share bridge: ESOP net shares, Treasury Stock Method (Cr)", "num4"),
                           ("warrants_convertibles_cr", "Share bridge: warrants & convertibles (Cr)", "num4"),
                           ("fully_diluted_shares_cr", "Share bridge: fully diluted shares (Cr)", "num4"),
                           ("dilution_pct", "Share bridge: dilution", "num2")):
        inp(f"sb_{key}", label, _fnum(sb.get(key, 0.0) or 0.0), nf, "% of basic" if key == "dilution_pct" else "Cr shares",
            f"{TAG_ENGINE} result.share_bridge", "Engine snapshot; the live Treasury Stock Method sits on the DCF bridge and is "
            "reconciled by the Share Count Bridge Integrity check.", role="calc", align="right")


def _write_v4_post_rows(inp: Any, refs: dict[str, str]) -> None:
    """Rows that need ``accr_on``: live accretion switch versus the engine's roll-forward flag."""
    inp("rf_check", "Roll-forward switch vs engine  (live accretion flag = engine flag?)",
        f'=IF({refs["accr_on"]}={refs["rf_active_engine"]},"MATCH","DIFF")', None, "check",
        f"{TAG_ENGINE} dcf_engine roll-forward", "MATCH on an unedited export; DIFF after editing the stub / accretion toggles.",
        role="calc", bold=True, bg_color=CARD_BG, align="right")



def _build_assumptions(bk: _Book, res: DCFResult) -> dict[str, str]:
    """Write the inputs sheet; return ``{key: absolute sheet-qualified ref}``."""
    ws = bk.ws[S_ASM]
    a, co = res.assumptions, res.company
    NOTE, PRIM = _notes_map(res, _FCFF_NOTE_KEYS)
    AIK = _ai_assumption_keys(res, bk.ai)
    for c, w in ((0, 2), (1, 48), (2, 22), (3, 12), (4, 42), (5, 82), (6, 19)):
        ws.set_column(c, c, w)
    bk.title(ws, 0, 1, 6, "ASSUMPTIONS & DRIVERS  |  SINGLE SOURCE OF TRUTH FOR EVERY INPUT")
    bk.merge(ws, 1, 1, 1, 6,
             "Colour code:  BLUE = hard-coded input (edit here)   |   BLACK = same-sheet formula   |   "
             "GREEN = cross-sheet link.   All other tabs recalculate live from this sheet.   "
             "Analyst Review = engine sign-off status: REQUIRED (amber) / REVIEW (slate) / VERIFIED (green); rows without an engine "
             "note derive it from their lineage.   AMBER-BORDER cells tagged [AI OVERRIDE - USER APPROVED] carry an approved AI value.",
             "muted", italic=True, font_size=9)
    bk.header_cells(ws, 3, 1, ["Parameter", "Value", "Unit", "Data Lineage / Source", "Notes / Rationale", "Analyst Review"])
    ws.freeze_panes(4, 0)

    refs: dict[str, str] = {}
    row = [4]

    def sect(text: str) -> None:
        bk.section(ws, row[0], 1, 6, text)
        row[0] += 1

    def inp(key: str, label: str, value: Any, nf: str | None, unit: str, lineage: str,
            note: str, role: str = "input", validation: dict | None = None, **kw: Any) -> None:
        r = row[0]
        rec = NOTE.get(key)
        level = rec["human_review"] if rec else None
        if rec and key in PRIM:
            note = _note_text(rec)
        ai = key in AIK
        status = rec["signoff_status"] if rec else _fallback_signoff(lineage, ai)
        tint = {"bg_color": AMBER_BG} if (status == "REQUIRED" or level == "HIGH") else {}
        if ai:
            label = _format_label_tag(label, TAG_AI_OVERRIDE)
            lineage = _format_lineage_tag(lineage, TAG_AI_OVERRIDE)
        bk.put(ws, r, 1, label, "label", indent=1, bold=(level == "HIGH" or ai), **tint)
        extra = dict(kw)
        extra.setdefault("align", "left" if isinstance(value, str) else "right")
        if ai:
            extra.update(_AI_CELL_STYLE)
            bk.ai_cells.append((S_ASM, r, 2, key))
        bk.put(ws, r, 2, value, role, nf, **extra)
        bk.put(ws, r, 3, unit, "muted", align="center", font_size=9, **tint)
        bk.put(ws, r, 4, lineage, "muted", font_size=9, text_wrap=True, valign="top", **tint)
        bk.put(ws, r, 5, note, "muted", font_size=9, text_wrap=True, valign="top", **tint)
        text, style = _SIGNOFF_STYLE[status]
        bk.put(ws, r, 6, text, "label", align="center", valign="vcenter", text_wrap=True, **style)
        if len(note) > 95 or len(lineage) > 46:
            ws.set_row(r, max(_wrap_height(note, 88), _wrap_height(lineage, 44)))
        if validation:
            v = dict(validation)
            if v.get("validate") == "list":
                v.setdefault("input_title", "Toggle / choice")
                v.setdefault("input_message", "Pick a value from the dropdown." if len(str(v["source"])) > 12
                             else "Dropdown: 1 = on, 0 = off.")
                v.setdefault("error_title", "Invalid value")
                v.setdefault("error_message", "Choose one of the listed values.")
            ws.data_validation(r, 2, r, 2, v)
        refs[key] = _ref(S_ASM, r, 2)
        row[0] += 1

    sect("1.  COMPANY & MARKET DATA   (source: result.company)")
    cl = lambda k: _lineage(res, k, True)  # noqa: E731
    inp("company_name", "Company name", co.company_name, None, "text", cl("company_name"), "Display name.")
    inp("ticker", "Ticker", co.ticker, None, "text", cl("ticker"), "Exchange symbol.")
    inp("sector", "Sector", co.sector, None, "text", cl("sector"), "Drives sector benchmarks (beta, sales-to-capital).")
    industry_key = str(getattr(co, "industry_key", None) or getattr(co, "industry", None) or _sector_label(co)
                       or co.sector or "Unclassified")
    inp("industry", "Industry (granular sector key)", industry_key, None, "text", cl("industry"),
        "Resolved to the Damodaran industry benchmark when it matches; otherwise the sector benchmark applies.")
    inp("data_source", "Data source", co.data_source, None, "text", cl("data_source"), "Origin of the financial statements.")
    inp("annual_only_bs", "Annual-only balance sheet? (1 = yes)", 1 if co.annual_only_balance_sheet and _roll_forward_plan(res)["basis"] != "interim_bs_date" else 0, "int", "flag",
        cl("quarterly_balance_sheet_available"),
        "Structural: 1 when no quarter-aligned balance sheet exists; drives the default timing (stub off + FY-end accretion).",
        role="calc", bold=True, bg_color=CARD_BG)
    inp("current_price", "Current share price", _fnum(co.current_price), "price", "INR/share", cl("current_price"),
        "Market price used for upside / downside.")
    inp("diluted_shares_cr", "Diluted shares outstanding", _fnum(co.diluted_shares_cr), "num2", "Cr shares",
        cl("diluted_shares_cr"), "INR Cr / Cr shares = INR per share.")
    inp("market_cap_cr", "Market capitalisation (equity market value)", _fnum(co.market_cap_cr), "cr", "INR Cr",
        cl("market_cap_cr"), "WACC equity weight; also selects Large-Cap vs Small/Mid-Cap rating table.")
    inp("beta", "Regression beta (levered)", _fnum(co.beta), "num3", "x", cl("beta"),
        "Used unless a beta override or the bottom-up beta is switched on below.")
    inp("beta_source_code", "Beta source (ingest)", str(co.beta_source), None, "enum", cl("beta_source"),
        "nse_regression_2y = 2-year NSE regression; bottom_up_fallback = sector beta when the regression failed.")

    sect("2.  MACRO & COUNTRY RISK   (India)")
    ml = lambda k: _lineage(res, k)  # noqa: E731
    inp("india_10y_gsec", "India 10Y G-Sec yield", _fnum(a.india_10y_gsec), "pct2", "% p.a.", ml("india_10y_gsec"),
        "Nominal INR government yield; embeds sovereign default risk.")
    inp("sovereign_default_spread", "India sovereign default spread", _fnum(a.sovereign_default_spread), "pct2", "% p.a.",
        ml("sovereign_default_spread"), "Stripped from the G-Sec yield to obtain the clean INR risk-free rate.")
    inp("mature_market_erp", "Mature-market equity risk premium", _fnum(a.mature_market_erp), "pct2", "% p.a.",
        ml("mature_market_erp"), "Implied ERP of a mature market (US).")
    inp("india_crp", "India country risk premium", _fnum(a.india_crp), "pct2", "% p.a.", ml("india_crp"),
        "Default spread x relative equity-to-bond volatility; total ERP = mature ERP + CRP.")
    inp("marginal_tax_rate", "Marginal / terminal tax rate", _fnum(a.marginal_tax_rate), "pct2", "%", ml("marginal_tax_rate"),
        "Used for cost-of-debt tax shield, terminal NOPAT and the tax-rate convergence target.")

    as_of = _iso_day(getattr(res, "macro_as_of", None)) or _dt.date.fromisoformat(str(MACRO_DATA_AS_OF)[:10])
    inp("macro_as_of", "Macro data as-of date  (MACRO_DATA_AS_OF)", _xl_serial(as_of), "date", "date",
        f"{TAG_MACRO} damodaran_data.MACRO_DATA_AS_OF", "Vintage of the Rf / ERP / CRP table (shown on the Executive Dashboard).",
        role="calc", bold=True, bg_color=CARD_BG)
    inp("macro_age_days", "Macro table age at the valuation date (live)", "=0", "num1", "days",
        f"{TAG_ENGINE} damodaran_data.macro_data_age_days", "Valuation date - macro as-of date; > 60 days with no G-Sec override WARNs.",
        role="calc", align="right")
    inp("gsec_overridden", "10Y G-Sec yield analyst / AI overridden? (1 = yes)",
        1 if _lineage(res, "india_10y_gsec") in (TAG_USER, TAG_AI_OVERRIDE) else 0, "int", "flag", ml("india_10y_gsec"),
        "Static from the lineage at export: an overridden yield cannot be stale.", role="calc", bold=True, bg_color=CARD_BG)

    sect("3.  BETA SELECTION")
    inp("beta_override", "Levered beta override (0 = not used)", _fnum(a.beta_override or 0.0), "beta_ov", "x",
        ml("beta_override"), "Highest priority when > 0.", validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("use_bottom_up_beta", "Use bottom-up sector beta? (1 = yes, 0 = no)", 1 if a.use_bottom_up_beta else 0, "int", "toggle",
        ml("use_bottom_up_beta"), "Re-levers the sector unlevered beta at the company's D/E (Hamada).",
        validation={"validate": "list", "source": [0, 1]})
    bu_u, bu_seg = _bottom_up_unlevered(a)
    inp("bottom_up_unlevered_beta", "Sector unlevered beta" + (" (EBIT-weighted segments)" if bu_seg else ""), _fnum(bu_u),
        "num3", "x", ml("bottom_up_unlevered_beta"),
        "Business-risk beta ex-leverage (sector benchmark)." + ("  Resolved from segment_inputs (EBIT-weighted)." if bu_seg else ""))
    prec = res.wacc_breakdown.get("beta_precision") or {}
    ci = prec.get("ci_95")
    inp("use_cash_adjusted_beta", "Cash-adjusted operating beta? (1 = on, 0 = off)", 1 if a.use_cash_adjusted_beta else 0, "int",
        "toggle", ml("use_cash_adjusted_beta"),
        "On: when (cash + non-operating investments) / (market cap + debt) > 5 %, the regression beta is divided by "
        "(1 - ratio) (floored at 0.40): cash / investments carry ~zero beta.  Regression betas only.",
        validation={"validate": "list", "source": [0, 1]})
    inp("esg_exclusion_premium_bps", "ESG / exclusion premium on cost of equity", _fnum(a.esg_exclusion_premium_bps), "num1",
        "bps", ml("esg_exclusion_premium_bps"), "Visible surcharge added to Ke on every route (sin / excluded sectors); 0 = none.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("beta_is_regression", "Beta source is the 2-year NSE regression? (live)",
        f'=IF({refs["beta_source_code"]}="nse_regression_2y",1,0)', "int", "flag", f"{TAG_ENGINE} ingest.beta_source",
        "Cash adjustment and the precision blend apply to a regression beta only.", role="calc", bold=True, bg_color=CARD_BG)
    r2v, sev = prec.get("r_squared"), prec.get("std_error")
    inp("beta_r2", "Regression R-squared", _fnum(r2v) if (r2v is not None and math.isfinite(float(r2v))) else "n/a", "num3", "R2",
        cl("beta_diagnostics") if "beta_diagnostics" in co.lineage else f"{TAG_ENGINE} company.beta_diagnostics",
        "From ingest (2-year weekly regression).  'n/a' = not recorded.")
    inp("beta_se", "Regression standard error of beta", _fnum(sev) if (sev is not None and math.isfinite(float(sev))) else "n/a",
        "num3", "x", f"{TAG_ENGINE} company.beta_diagnostics", "From ingest.  'n/a' = not recorded.")
    inp("beta_ci_lo", "Beta 95 % CI low (Blume-adjusted)", _fnum(ci[0]) if ci else "n/a", "num3", "x",
        f"{TAG_ENGINE} company.beta_diagnostics", "Shown for transparency; scaled with the cash adjustment / blend on the WACC tab.")
    inp("beta_ci_hi", "Beta 95 % CI high (Blume-adjusted)", _fnum(ci[1]) if ci else "n/a", "num3", "x",
        f"{TAG_ENGINE} company.beta_diagnostics", "Shown for transparency.")
    tg = f"{TAG_ENGINE} dcf_engine beta constants"
    inp("cash_adj_thr", "Cash-adjustment trigger: (cash + non-op) / (mkt cap + debt) above", float(CASH_ADJ_BETA_THRESHOLD), "pct2",
        "ratio", tg, "CASH_ADJ_BETA_THRESHOLD.")
    inp("cash_adj_minden", "Cash-adjustment denominator floor", float(CASH_ADJ_MIN_DENOMINATOR), "num2", "x", tg,
        "CASH_ADJ_MIN_DENOMINATOR: (1 - ratio) is never allowed below this.")
    inp("beta_low_r2", "Low-precision test: R-squared below", float(BETA_LOW_R2), "num2", "R2", tg, "BETA_LOW_R2.")
    inp("beta_low_se", "Low-precision test: standard error above", float(BETA_LOW_SE), "num2", "x", tg, "BETA_LOW_SE.")
    inp("beta_blend_w", "Low-precision blend: weight on the regression beta", float(BETA_BLEND_WEIGHT), "num2", "weight", tg,
        "BETA_BLEND_WEIGHT: 50 / 50 with the bottom-up beta when the regression is imprecise.")

    sect("4.  OPERATING & GROWTH DRIVERS")
    inp("forecast_years", "Explicit forecast years (structural)", int(a.forecast_years), "int", "years",
        ml("forecast_years"), "STRUCTURAL: fixes the column count of the DCF tab; re-run the Python engine to change 5 <-> 10.",
        role="calc", bold=True, bg_color=CARD_BG)
    inp("initial_rev_growth", "Initial (Year 1) revenue growth", _fnum(a.initial_rev_growth), "pct2", "% p.a.",
        ml("initial_rev_growth"), "Fades linearly to terminal growth by Year N.")
    inp("terminal_growth", "Terminal growth rate", _fnum(a.terminal_growth), "pct2", "% p.a.", ml("terminal_growth"),
        "Framework ceiling: cannot exceed the clean risk-free rate.")
    inp("target_ebit_margin", "Target EBIT margin", _fnum(a.target_ebit_margin), "pct2", "% of revenue",
        ml("target_ebit_margin"), "Reached linearly from the last historical margin by the convergence year.")
    inp("margin_convergence_year", "Margin convergence year", int(a.margin_convergence_year), "int", "year (1..N)",
        ml("margin_convergence_year"), "Year by which the target margin is achieved.",
        validation={"validate": "integer", "criteria": "between", "minimum": 1, "maximum": int(a.forecast_years)})
    inp("sales_to_capital_ratio", "Sales-to-capital ratio", _fnum(a.sales_to_capital_ratio), "num2", "x",
        ml("sales_to_capital_ratio"), "Reinvestment = max(0, delta revenue) / sales-to-capital.",
        validation={"validate": "decimal", "criteria": ">", "value": 0})
    inp("fade_s2c_to_terminal", "Fade sales-to-capital to the terminal-implied ratio? (1 = on, 0 = off)",
        1 if a.fade_s2c_to_terminal else 0, "int", "toggle", ml("fade_s2c_to_terminal"),
        "On (sales-to-capital mode): the ratio is flat through the first half of the forecast, then fades LINEARLY (Years 6-10 on a "
        "10-year forecast) to terminal ROIC / (target margin x (1 - tax)); solved jointly with the faded terminal ROIC by an "
        f"unrolled {S2C_FADE_MAX_ITER}-pass fixed point on the DCF tab.  Off: the v2.2 constant ratio.",
        validation={"validate": "list", "source": [0, 1]})
    inp("s2c_min", "Terminal-implied sales-to-capital: lower bound", float(S2C_TARGET_BOUNDS[0]), "num2", "x",
        f"{TAG_ENGINE} dcf_engine.S2C_TARGET_BOUNDS", "Clamp of the fade target.")
    inp("s2c_max", "Terminal-implied sales-to-capital: upper bound", float(S2C_TARGET_BOUNDS[1]), "num2", "x",
        f"{TAG_ENGINE} dcf_engine.S2C_TARGET_BOUNDS", "Clamp of the fade target.")
    inp("s2c_tol", "Fade fixed-point convergence tolerance (terminal ROIC)", float(S2C_FADE_TOL), "0.0E+00", "abs",
        f"{TAG_ENGINE} dcf_engine.S2C_FADE_TOL", "The first pass whose terminal ROIC moves by less than this is used (as in the engine).")
    inp("initial_tax_rate", "Initial effective tax rate", _fnum(a.initial_tax_rate), "pct2", "%", ml("initial_tax_rate"),
        "Converges linearly to the marginal rate by Year N.",
        validation={"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 0.99})
    inp("terminal_roic", "Terminal ROIC on new capital (0 = faded ROIC)", _fnum(a.terminal_roic or 0.0), "roic_in", "%",
        ml("terminal_roic"),
        "0 = faded competitive advantage: MIN(cap, MAX(WACC, w x WACC + (1 - w) x Year-N ROIC)).  A value > 0 overrides it.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("terminal_roic_cap", "Faded terminal ROIC: hard cap", float(TERMINAL_ROIC_CAP), "pct2", "%",
        f"{TAG_ENGINE} dcf_engine.TERMINAL_ROIC_CAP", "Upper bound of the faded terminal ROIC.")
    inp("terminal_roic_fade", "Faded terminal ROIC: weight w on WACC", float(TERMINAL_ROIC_FADE_WEIGHT), "num2", "weight",
        f"{TAG_ENGINE} dcf_engine.TERMINAL_ROIC_FADE_WEIGHT", "Weight on WACC; (1 - w) is placed on the Year-N ROIC.")
    inp("use_nol_carryforward", "NOL carry-forward schedule? (1 = on, 0 = off)", 1 if a.use_nol_carryforward else 0, "int",
        "toggle", ml("use_nol_carryforward"),
        "On: negative EBIT feeds the NOL schedule on the DCF tab and later profits are sheltered before the tax rate applies.",
        validation={"validate": "list", "source": [0, 1]})
    inp("nol_opening_balance_cr", "Opening NOL balance", _fnum(a.nol_opening_balance_cr), "cr", "INR Cr",
        ml("nol_opening_balance_cr"), "Net operating loss pool carried into Year 1 (from the EBIT history on loss-making routes).",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})

    sect("5.  VALUATION SETTINGS")
    inp("mid_year_convention", "Mid-year convention (1 = on, 0 = off)", 1 if a.mid_year_convention else 0, "int", "toggle",
        ml("mid_year_convention"), "On: cash flows discounted at t - 0.5 (Gordon TV at N - 0.5, exit TV at N).",
        validation={"validate": "list", "source": [0, 1]})
    inp("terminal_method", "Active terminal-value method", str(a.terminal_method), None, "gordon / exit_multiple",
        ml("terminal_method"), "Selects the TV that feeds Enterprise Value; both are always shown.",
        validation={"validate": "list", "source": ["gordon", "exit_multiple"]})
    inp("exit_ev_ebitda_multiple", "Exit EV / EBITDA multiple", _fnum(a.exit_ev_ebitda_multiple), "mult", "x",
        ml("exit_ev_ebitda_multiple"), "Applied to Year-N EBITDA for the exit-multiple terminal value.",
        validation={"validate": "decimal", "criteria": ">", "value": 0})
    inp("employee_option_value_cr", "Employee option value deducted", _fnum(a.employee_option_value_cr), "cr", "INR Cr",
        ml("employee_option_value_cr"), "Deducted from equity value in the EV-to-equity bridge.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})

    sect("6.  IB ADJUSTMENTS  (stub period, FY-end accretion, TSM ESOP dilution, institutional EV-to-equity bridge, bottom-up mode)")
    inp("use_stub_period", "Stub-period discounting? (1 = on, 0 = off)", 1 if a.use_stub_period else 0, "int", "toggle",
        ml("use_stub_period"),
        "On: Year 1 carries only the stub fraction of its cash flow and is discounted at stub / 2 (mid-year); off: whole-year timing "
        "(plus FY-end accretion on annual-only balance sheets).",
        validation={"validate": "list", "source": [0, 1]})
    inp("valuation_date", "Valuation date", _xl_serial(_valuation_day(res)), "date", "date", ml("valuation_date"),
        "Stub fraction = share of the Indian fiscal year (ends 31-Mar) remaining after this date.",
        validation={"validate": "date", "criteria": ">=", "value": _dt.date(2000, 1, 1)})
    vd, use = refs["valuation_date"], refs["use_stub_period"]
    fy_end = f"IF({vd}>DATE(YEAR({vd}),3,31),DATE(YEAR({vd})+1,3,31),DATE(YEAR({vd}),3,31))"
    inp("stub_cal", "Calendar stub fraction (live)",
        f"=MIN(MAX(({fy_end}-{vd})/365,{MIN_STUB_FRACTION}),1)", "num4", "x of FY",
        f"{TAG_ENGINE} dcf_engine.compute_stub_fraction",
        "(next 31-Mar - valuation date) / 365, clamped to [0.05, 1.0]; independent of the stub switch.",
        role="calc", bold=True, bg_color=CARD_BG, align="right")
    inp("stub_fraction", "Stub fraction applied (live)", f"=IF({use}=1,{refs['stub_cal']},1)", "num4", "x of FY",
        f"{TAG_ENGINE} dcf_engine.DCFAssumptions.effective_stub_fraction",
        "Equals the calendar stub when stubbing is on; 1.0 when it is off.",
        role="calc", bold=True, bg_color=CARD_BG, align="right")
    _write_v4_anchor_rows(inp, refs, res)
    inp("accrete_fy_end_value", "Accrete FY-end equity value to valuation date? (1 = yes)", 1 if a.accrete_fy_end_value else 0,
        "int", "toggle", ml("accrete_fy_end_value"),
        "Annual-only balance sheet with stubbing off: equity x (1 + Ke)^(1 - stub fraction) less pro-rata interim dividends.",
        validation={"validate": "list", "source": [0, 1]})
    inp("accr_years", "Accretion years (live)  = roll-forward years", f"={refs['rf_years_live']}", "num4", "years",
        f"{TAG_ENGINE} dcf_engine.compute_accretion_params", "Elapsed time from the balance-sheet anchor (FY-end or interim) to the valuation date.",
        role="calc", align="right")
    inp("accr_on", "Accretion active? (live)",
        f"=IF(AND({use}=0,{refs['accrete_fy_end_value']}=1,OR({refs['annual_only_bs']}=1,{refs['rf_interim']}=1),{refs['accr_years']}>0),1,0)", "int",
        "flag", f"{TAG_ENGINE} dcf_engine.compute_accretion_params",
        "1 only when stubbing is off, the toggle is on and the balance sheet is annual-only OR anchored on an interim date.",
        role="calc", bold=True, bg_color=CARD_BG, align="right")
    _write_v4_post_rows(inp, refs)
    act = a.actual_interim_dividends_cr
    inp("actual_interim_on", "Use ACTUAL interim dividends instead of the pro-rata estimate? (1 = yes)", 1 if act is not None else 0,
        "int", "toggle", ml("actual_interim_dividends_cr"),
        "On: the dividends actually paid between FY-end and the valuation date replace latest annual dividends x elapsed share.",
        validation={"validate": "list", "source": [0, 1]})
    inp("actual_interim_dividends_cr", "Actual interim dividends paid (FY-end to valuation date)", _fnum(act if act is not None else 0.0),
        "cr", "INR Cr", ml("actual_interim_dividends_cr"), "Used only when the switch above is 1 and FY-end accretion is active.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("esop_options_cr", "ESOP options outstanding (Treasury Stock Method)", _fnum(a.esop_options_cr), "num3", "Cr options",
        ml("esop_options_cr"),
        "In-the-money options are exercised and the proceeds repurchase shares; do not also deduct them as an option value above.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("esop_strike_price", "ESOP weighted-average strike price", _fnum(a.esop_strike_price), "price", "INR/share",
        ml("esop_strike_price"), "No dilution when the pre-dilution intrinsic value per share is at or below the strike.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("non_operating_investments_cr", "Non-operating investments (added to EV)", _fnum(a.non_operating_investments_cr), "cr",
        "INR Cr", ml("non_operating_investments_cr"),
        "Investments whose income is outside EBIT; also deducted from the operating invested-capital base.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("non_op_haircut", "Non-operating investments haircut", _fnum(a.non_op_investments_haircut_pct), "pct2", "% of gross",
        ml("non_op_investments_haircut_pct"),
        "Fraction knocked off the non-operating investments added in the bridge (holding-company / illiquidity discount).  "
        "The capital base still deducts the GROSS amount.",
        validation={"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 0.99})
    mi_est = _fnum(getattr(co, "estimated_minority_interest_cr", 0.0))
    inp("auto_nci_on", "Auto-apply estimated minority interest? (1 = on, 0 = off)", 1 if a.auto_estimate_nci else 0, "int",
        "toggle", ml("auto_estimate_nci"),
        f"When the balance-sheet NCI is 0 and no override is set, the estimate below is deducted in the bridge "
        f"and tagged {TAG_ESTIMATED_NCI}.",
        validation={"validate": "list", "source": [0, 1]})
    inp("mi_estimate_cr", "Estimated minority interest (profit leakage x sector P/E)", mi_est, "cr", "INR Cr",
        f"{TAG_ESTIMATED_NCI} ingest.estimated_minority_interest_cr",
        "Static engine estimate: (EBT - Tax - Net Income) in >= 3 years x sector median P/E.  Verify against the filing.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("nci_valuation_basis", "NCI valuation basis  (book / market_value)", str(a.nci_valuation_basis), None, "book | market_value",
        ml("nci_valuation_basis"),
        "market_value: NCI = MAX(book NCI, NCI profit x sector median P/E) - tagged [NCI AT MARKET VALUE - P/E BASIS] when it binds.",
        validation={"validate": "list", "source": ["book", "market_value"]})
    inp("nci_pe", "Sector median P/E used for NCI at market value", _fnum(_sector_median_pe(co)), "mult", "x",
        f"{TAG_ENGINE} dcf_engine._sector_median_pe", "Midpoint of the sector P/E band (static from the engine).")
    inp("mi_override_on", "Minority interest override? (1 = use value below, 0 = balance sheet)",
        1 if a.minority_interest_override_cr is not None else 0, "int", "toggle", ml("minority_interest_override_cr"),
        f"Estimated NCI from profit leakage: INR {mi_est:,.1f} Cr.  Switch on and enter the filing figure below to replace "
        "both the balance sheet and the auto-estimate.",
        validation={"validate": "list", "source": [0, 1]})
    inp("minority_interest_override_cr", "Minority interest override value",
        _fnum(a.minority_interest_override_cr if a.minority_interest_override_cr is not None else mi_est), "cr", "INR Cr",
        ml("minority_interest_override_cr"), "Replaces the balance-sheet minority interest (and any auto-estimate) when the switch above is 1.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("preferred_stock_cr", "Preferred stock (deducted)", _fnum(a.preferred_stock_cr), "cr", "INR Cr",
        ml("preferred_stock_cr"), "Senior claim on enterprise value ahead of common equity.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("unfunded_pension_cr", "Unfunded pension liability (deducted)", _fnum(a.unfunded_pension_cr), "cr", "INR Cr",
        ml("unfunded_pension_cr"), "Debt-like obligation: funded status shortfall.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    ttm_rev = getattr(co, "ttm_revenue_cr", None)
    ttm_ebit = getattr(co, "ttm_ebit_cr", None)
    ttm_end = getattr(co, "ttm_period_end", None)
    ttm_ok = bool(getattr(co, "ttm_available", False) and ttm_rev and ttm_ebit is not None and float(ttm_rev) > 0.0)
    inp("use_ttm_anchor", "Anchor the projection on TTM revenue / EBIT margin? (1 = yes)", 1 if a.use_ttm_anchor else 0, "int",
        "toggle", ml("use_ttm_anchor"),
        "On (when TTM data exist): Year-1 growth starts from trailing-twelve-month revenue and the margin path from the TTM EBIT margin.",
        validation={"validate": "list", "source": [0, 1]})
    inp("ttm_ok", "TTM data available and usable? (flag)", 1 if ttm_ok else 0, "int", "flag", cl("ttm_revenue_cr"),
        "Structural: 1 when ingest produced a fresh TTM revenue / EBIT.", role="calc", bold=True, bg_color=CARD_BG)
    inp("ttm_revenue_cr", "TTM revenue", _fnum(ttm_rev or 0.0), "cr", "INR Cr", cl("ttm_revenue_cr"),
        "Trailing twelve months from quarterly data.")
    inp("ttm_ebit_cr", "TTM EBIT", _fnum(ttm_ebit or 0.0), "cr", "INR Cr", cl("ttm_ebit_cr"), "Trailing twelve months EBIT.")
    ttm_serial = _xl_serial(_dt.date.fromisoformat(str(ttm_end)[:10])) if ttm_end else 0.0
    inp("ttm_period_end", "TTM period end", ttm_serial, "date", "date", cl("ttm_period_end"), "Newest reported quarter-end (0 = none).")
    fy_serial = _xl_serial(_dt.date(2000 + int(str(co.historical_years[-1])[2:]), 3, 31))
    inp("fy_end_date", "Latest fiscal year-end", fy_serial, "date", "date", cl("historical_years") if "historical_years" in co.lineage else
        f"{TAG_ENGINE} company.historical_years", "31-Mar of the latest fiscal year (used to annualise TTM growth).",
        role="calc", bold=True, bg_color=CARD_BG)
    for key, label, nf, unit in (("ttm_rev_growth_yoy", "TTM revenue growth, YoY", "pct2", "%"),
                                 ("ttm_interest_cr", "TTM interest expense", "cr", "INR Cr")):
        raw = _opt_float(getattr(res, key, None))
        if raw is None:
            raw = _opt_float(getattr(co, key, None))
        inp(key, label, raw if raw is not None else "n/a", nf, unit, f"{TAG_ENGINE} {key}",
            "Used while the TTM anchor is on; n/a = not supplied, the fiscal-year figure is used.")
    try:
        bu = _resolve_bottom_up_inputs(co, a)
    except Exception:  # noqa: BLE001 - history too thin: inputs fall back to zero (mode stays off)
        bu = {"dso_days": 0.0, "dio_days": 0.0, "dpo_days": 0.0, "maint_capex_pct_rev": 0.0, "growth_capex_pct_inc_rev": 0.0,
              "sources": {}}
    src_ = bu.get("sources", {})
    inp("use_bottom_up_ib", "IB bottom-up operating mode? (1 = on, 0 = sales-to-capital)",
        1 if a.operating_mode == "bottom_up_ib" else 0, "int", "toggle", ml("operating_mode"),
        "On: reinvestment = capex - D&A + change in NWC (unfloored) from the drivers below instead of delta revenue / sales-to-capital.",
        validation={"validate": "list", "source": [0, 1]})
    wc_src = {"historical": "measured from the Receivables / Inventory / Payables rows", "user": "analyst input",
              "sector_benchmark": "sector benchmark", "mixed": "measured where available, sector benchmark elsewhere"}
    inp("dso_days", "Days sales outstanding (DSO)", _fnum(bu["dso_days"]), "x_days", "days", ml("dso_days"),
        f"Receivable days ({wc_src.get(src_.get('dso_days', 'historical'), 'resolved')}).",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("dio_days", "Days inventory outstanding (DIO)", _fnum(bu["dio_days"]), "x_days", "days", ml("dio_days"),
        f"Inventory days ({wc_src.get(src_.get('dio_days', 'historical'), 'resolved')}).",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("dpo_days", "Days payables outstanding (DPO)", _fnum(bu["dpo_days"]), "x_days", "days", ml("dpo_days"),
        f"Payable days ({wc_src.get(src_.get('dpo_days', 'historical'), 'resolved')}); reduce net working capital.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    gm_raw = next((v for v in (_opt_float(bu.get("gross_margin")), _opt_float(getattr(a, "gross_margin", None)),
                               _opt_float(getattr(co, "gross_margin", None))) if v is not None), None)
    if gm_raw is None and a.operating_mode == "bottom_up_ib":
        bk.notes.append("IB bottom-up: no gross margin supplied by the engine or ingest; COGS basis equals revenue")
    inp("gross_margin", "Gross margin (COGS basis for DIO / DPO)", gm_raw if gm_raw is not None else 0.0, "pct2",
        "% of revenue", f"{TAG_ENGINE} gross_margin" if gm_raw is not None else "Not supplied: edit this cell",
        "Change in COGS = change in revenue x (1 - gross margin). At 0% DIO / DPO apply to revenue.",
        validation={"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 1})
    inp("maint_capex_pct_rev", "Maintenance capex (% of revenue)", _fnum(bu["maint_capex_pct_rev"]), "pct2", "% of revenue",
        ml("maint_capex_pct_rev"), "Historical mean of MIN(capex, D&A) / revenue (capex-anomaly years excluded) unless overridden.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("growth_capex_pct_inc_rev", "Growth capex (% of incremental revenue)", _fnum(bu["growth_capex_pct_inc_rev"]), "pct2",
        "% of delta revenue", ml("growth_capex_pct_inc_rev"), "Capex above D&A per rupee of incremental revenue.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})

    sect("7.  SCENARIO SHOCKS & SENSITIVITY STEPS   (source: dcf_engine)")
    tag = f"{TAG_ENGINE} dcf_engine.SCENARIO_SHOCKS"
    SC_KEYS = {"Bear": "Bear", "Bull": "Bull", "Shock": "Regulatory/Macro Shock"}
    drivers = (("initial_rev_growth", "initial revenue growth (additive)", "pct2"),
               ("target_ebit_margin", "target EBIT margin (additive)", "pct2"),
               ("sales_to_capital_mult", "sales-to-capital (multiplier)", "x2"),
               ("terminal_growth", "terminal growth (additive; capped at Rf)", "pct2"),
               ("wacc", "WACC (additive)", "pct2"))
    for scen in ("Bear", "Bull", "Shock"):
        for key, text, nf in drivers:
            inp(f"{scen}_{key}", f"{SC_KEYS[scen]}: {text}", _fnum(SCENARIO_SHOCKS[SC_KEYS[scen]][key]), nf,
                "x" if nf == "x2" else "pts", tag, f"{SC_KEYS[scen]} scenario shock applied to the base case.")
    probs = a.scenario_probabilities or DEFAULT_SCENARIO_PROBABILITIES
    for scen in ("Bear", "Base", "Bull", "Shock"):
        inp(f"prob_{scen}", f"Probability: {SC_KEYS.get(scen, scen)}", _fnum(probs[SC_KEYS.get(scen, scen)]), "pct", "weight",
            ml("scenario_probabilities"), "Weight in the probability-weighted value; the four weights must sum to 100 %.",
            validation={"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 1})
    inp("prob_sum", "Probability check  (sum of the four weights)",
        f"={refs['prob_Bear']}+{refs['prob_Base']}+{refs['prob_Bull']}+{refs['prob_Shock']}", "pct", "check", f"{TAG_ENGINE}",
        "Must equal 100 %.", role="calc", bold=True, bg_color=CARD_BG, align="right")
    ttag = f"{TAG_ENGINE} dcf_engine.TORNADO_* / TERMINAL_ROIC_GRID"
    for key, label, val, nf in (("tor_wacc", "Tornado: WACC +/-", TORNADO_WACC_BPS, "pct2"), ("tor_beta", "Tornado: operating beta +/-", TORNADO_BETA, "num2"),
                                ("tor_growth", "Tornado: Year-1 growth +/-", TORNADO_GROWTH, "pct2"),
                                ("tor_margin", "Tornado: target margin +/-", TORNADO_MARGIN, "pct2"),
                                ("tor_g", "Tornado: terminal g +/-", TORNADO_G, "pct2"),
                                ("tor_roic_lo", "Tornado: terminal ROIC low", TORNADO_ROIC[0], "pct2"),
                                ("tor_roic_hi", "Tornado: terminal ROIC high", TORNADO_ROIC[1], "pct2"),
                                ("tor_hc_lo", "Tornado: non-op haircut low", TORNADO_HAIRCUT[0], "pct2"),
                                ("tor_hc_hi", "Tornado: non-op haircut high", TORNADO_HAIRCUT[1], "pct2")):
        inp(key, label, float(val), nf, "range", ttag, "One-way sensitivity range of the tornado table.")
    for k, lv in enumerate(TERMINAL_ROIC_GRID):
        inp(f"roic_grid_{k + 1}", f"Terminal-ROIC strip level {k + 1}", float(lv), "pct", "ROIC", ttag,
            "Column of Grid 3 / the terminal-ROIC strip (the fifth column pins ROIC to each row's own WACC).")
    stag = f"{TAG_ENGINE} dcf_engine.SENSITIVITY_*_STEPS"
    inp("wacc_step", "Grid 1 / Grid 3 WACC step", _fnum(SENSITIVITY_WACC_STEPS[3] - SENSITIVITY_WACC_STEPS[2]), "pct2", "pts", stag,
        "Row axis = base WACC + {-2..+2} x step.")
    inp("g_step", "Grid 1 terminal-growth step", _fnum(SENSITIVITY_G_STEPS[3] - SENSITIVITY_G_STEPS[2]), "pct2", "pts", stag,
        "Column axis = base g + {-2..+2} x step; every column re-fades the Year 2-N growth path toward that g.")
    inp("margin_step", "Grid 2 target-margin step", _fnum(SENSITIVITY_MARGIN_STEPS[3] - SENSITIVITY_MARGIN_STEPS[2]), "pct2",
        "pts", stag, "Row axis = base target margin + {-2..+2} x step.")
    inp("growth_step", "Grid 2 initial-growth step", _fnum(SENSITIVITY_GROWTH_STEPS[3] - SENSITIVITY_GROWTH_STEPS[2]), "pct2",
        "pts", stag, "Column axis = base initial growth + {-2..+2} x step.")

    end = _write_review_queue(bk, ws, res, row[0] + 1, 1, 5)
    bk.merge(ws, end, 1, end, 5, "Methodology: valuation framework adapted from Prof. Aswath Damodaran (NYU Stern).",
             "muted", italic=True, font_size=8)
    ws.set_row(end + 1, 40)
    bk.merge(ws, end + 1, 1, end + 1, 6, _disclaimer(bk.ai_active), "muted", italic=True, font_size=8, text_wrap=True, valign="top")
    bk.attrib(ws, end + 3, 1, 6)
    refs["_disclaimer_row"] = str(end + 1)
    # live macro age (needs the valuation date row, which is defined later in the sheet)
    bk.put(ws, int(refs["macro_age_days"].split("$")[-1]) - 1, 2,
           f"=MAX({refs['valuation_date'].split('!')[1]}-{refs['macro_as_of'].split('!')[1]},0)", "calc", "num1", align="right")
    return refs


# --------------------------------------------------------------------------- #
# Tab 3: Historical Data
# --------------------------------------------------------------------------- #
class _Hist:
    """Addresses of the Historical Data tab (rows by key, columns by year)."""

    def __init__(self, rows: dict[str, int], c0: int, n: int) -> None:
        self.rows, self.c0, self.n = rows, c0, n

    def at(self, key: str, i: int) -> str:
        """Sheet-qualified absolute reference for year index ``i`` (negative ok)."""
        i = i % self.n
        return _ref(S_HIS, self.rows[key], self.c0 + i)

    def last(self, key: str) -> str:
        return self.at(key, self.n - 1)

    def rng(self, key: str) -> str:
        return _rng(S_HIS, self.rows[key], self.c0, self.rows[key], self.c0 + self.n - 1)

    def bs(self, key: str) -> str:
        """Valuation-date balance-sheet reference (anchor) for ``debt`` / ``lease`` / ``cash`` / ``mi``.

        Falls back to the latest fiscal year when the Historical tab carries no valuation balance-sheet block.
        """
        row = self.rows.get(f"vbs_{key}")
        if row is None:
            return self.last(key)
        return _ref(S_HIS, row, self.c0 + self.n - 1)


def _ttm_pick(ASM: dict[str, str], ttm_ref: str, fy_ref: str) -> str:
    """Excel expression: the TTM cell while the TTM anchor is on and usable, else the fiscal-year cell."""
    return (f"IF(AND({ASM['use_ttm_anchor']}=1,{ASM['ttm_ok']}=1,ISNUMBER({ttm_ref})),"
            f"{ttm_ref},{fy_ref})")


def _mi_market_expr(ASM: dict[str, str], H: "_Hist") -> str:
    """NCI at market value: MAX(EBT - tax - NI, 0) x sector median P/E (latest fiscal year)."""
    return f"(MAX({H.last('ebt')}-{H.last('tax')}-{H.last('ni')},0)*{ASM['nci_pe']})"


def _mi_used_expr(ASM: dict[str, str], H: "_Hist") -> str:
    """Live minority interest deducted (positive INR Cr): override > market-value basis > balance sheet > auto estimate."""
    last = H.bs("mi")
    mk = _mi_market_expr(ASM, H)
    return (f"IF({ASM['mi_override_on']}=1,{ASM['minority_interest_override_cr']},"
            f"IF(AND({ASM['nci_valuation_basis']}=\"market_value\",{mk}>{last}),{mk},"
            f"IF(AND({ASM['auto_nci_on']}=1,{last}<=0,{ASM['mi_estimate_cr']}>0),{ASM['mi_estimate_cr']},{last})))")


def _mi_estimated_flag_expr(ASM: dict[str, str], H: "_Hist") -> str:
    """1 when the minority interest in the bridge is an estimate (auto-estimate or market-value NCI), not override / book."""
    last = H.bs("mi")
    mk = _mi_market_expr(ASM, H)
    return (f"IF({ASM['mi_override_on']}=1,0,IF(AND({ASM['nci_valuation_basis']}=\"market_value\",{mk}>{last}),1,"
            f"IF(AND({ASM['auto_nci_on']}=1,{last}<=0,{ASM['mi_estimate_cr']}>0),1,0)))")


def _mi_label_suffix(ASM: dict[str, str], H: "_Hist") -> str:
    """Excel text expression: the lineage tag appended to the minority-interest label."""
    mk = _mi_market_expr(ASM, H)
    return (f"IF(AND({ASM['mi_override_on']}=0,{ASM['nci_valuation_basis']}=\"market_value\",{mk}>{H.bs('mi')}),"
            f"\"  {TAG_NCI_MARKET}\",IF({_mi_estimated_flag_expr(ASM, H)}=1,\"  {TAG_ESTIMATED_NCI}\",\"\"))")


def _idiv_expr(ASM: dict[str, str], H: "_Hist") -> str:
    """Interim dividends deducted after accretion (positive): ACTUAL when switched on, else pro-rata; 0 when inactive."""
    return (f"IF({ASM['accr_on']}=1,IF({ASM['actual_interim_on']}=1,MAX({ASM['actual_interim_dividends_cr']},0),"
            f"MAX({H.last('div')},0)*{ASM['accr_years']}),0)")


def _bs_label(ASM: dict[str, str], interim: str, fy: str) -> str:
    """Live label: interim-balance-sheet wording when the valuation is anchored on the interim balance sheet."""
    return f'=IF({ASM["rf_basis"]}="interim_bs_date","{interim}","{fy}")'


def _write_s2c_solver(bk: "_Book", ws, r0: int, c0: int, ref: dict[str, str]) -> dict[str, str]:
    """Unrolled fixed-point solver of the S2C fade (mirrors ``project_explicit_fcff``), ``S2C_FADE_MAX_ITER`` passes.

    Layout (row ``r0`` = header, then passes 0..N): columns ``c0`` pass label, ``c0+1`` target S2C, ``c0+2`` Year-N ROIC,
    ``c0+3`` terminal ROIC, ``c0+4`` converged flag.  Pass 0 is the constant-ratio projection; pass k >= 1 fades the ratio to
    the target implied by pass k-1's terminal ROIC.  The FIRST converged pass is used (exactly the engine's early break);
    without convergence the last pass is used.  ``ref`` keys: ``wacc, roic_in, cap, wt, tax_m, tgt, s, c0, nopat_n,
    drev, w, fade_on, bu, smin, smax, tol`` (absolute refs / ranges).  Returns ``{tgt_eff, tgt_final, passes, applied}``.
    """
    a_ = lambda r, c: _a(r, c)       # noqa: E731
    hdr = ["Fade solver pass", "Target S2C", "Year-N ROIC", "Terminal ROIC", "Converged?"]
    for k, lab in enumerate(hdr):
        bk.put(ws, r0, c0 + k, lab, "hdr", align="center" if k else "left", font_size=8)
    P = S2C_FADE_MAX_ITER
    roic_in, wacc, cap, wt = ref["roic_in"], ref["wacc"], ref["cap"], ref["wt"]

    def term(rn: str) -> str:
        return (f"IF({roic_in}>0,{roic_in},MIN({cap},MAX({wacc},IF(ISNUMBER({rn}),{wt}*{wacc}+(1-{wt})*{rn},{wacc}))))")

    rows_ = [r0 + 1 + k for k in range(P + 1)]
    for k, r in enumerate(rows_):
        bk.put(ws, r, c0, f"Pass {k}" + ("  (constant S2C)" if k == 0 else ""), "label", indent=1, font_size=9)
        if k == 0:
            cap_k = f"({ref['c0']}+SUM({ref['drev']})/{ref['s']})"
        else:
            tg = a_(r, c0 + 1)
            prev_roic = a_(rows_[k - 1], c0 + 3)
            bk.put(ws, r, c0 + 1,
                   f"=MIN(MAX({prev_roic}/MAX({ref['tgt']}*(1-{ref['tax_m']}),0.000001),{ref['smin']}),{ref['smax']})",
                   None, "num4", align="right")
            cap_k = f"({ref['c0']}+SUMPRODUCT({ref['drev']}/({ref['s']}+({tg}-{ref['s']})*{ref['w']})))"
        bk.put(ws, r, c0 + 2, f'=IF({cap_k}>0,{ref["nopat_n"]}/{cap_k},"n/a")', None, "pct2", align="right")
        bk.put(ws, r, c0 + 3, "=" + term(a_(r, c0 + 2)), None, "pct2", align="right")
        if k >= 1:
            bk.put(ws, r, c0 + 4, f"=IF(ABS({a_(r, c0 + 3)}-{a_(rows_[k - 1], c0 + 3)})<{ref['tol']},1,0)", None, "int",
                   align="center")
    # first converged pass (engine's early break); the last pass when none converges
    tgt_expr = f"{a_(rows_[P], c0 + 1)}"
    pas_expr = f"{P}"
    for k in range(P - 1, 0, -1):
        tgt_expr = f"IF({a_(rows_[k], c0 + 4)}=1,{a_(rows_[k], c0 + 1)},{tgt_expr})"
        pas_expr = f"IF({a_(rows_[k], c0 + 4)}=1,{k},{pas_expr})"
    r = rows_[-1] + 1
    items = [("tgt_final", "Final target S2C  (first converged pass)", "=" + tgt_expr, "num4"),
             ("passes", "Passes used", "=" + pas_expr, "int"),
             ("applied", "Fade applied?  (switch on AND sales-to-capital mode)",
              f"=IF(AND({ref['fade_on']}=1,{ref['bu']}=0),1,0)", "int")]
    out: dict[str, Any] = {}
    pos: dict[str, tuple[int, int]] = {}
    for i, (key, label, formula, nf) in enumerate(items):
        bk.put(ws, r + i, c0, label, "label", indent=1, bold=True, font_size=9)
        bk.put(ws, r + i, c0 + 1, formula, None, nf, align="right", bold=True)
        out[key] = a_(r + i, c0 + 1)
        pos[key] = (r + i, c0 + 1)
    bk.put(ws, r + 3, c0, "Effective terminal S2C  (fade target, else the input ratio)", "label", indent=1, bold=True, font_size=9)
    bk.put(ws, r + 3, c0 + 1, f"=IF({out['applied']}=1,{out['tgt_final']},{ref['s']})", None, "num4", align="right", bold=True)
    out["tgt_eff"] = a_(r + 3, c0 + 1)
    pos["tgt_eff"] = (r + 3, c0 + 1)
    out["pos"] = pos
    return out


def _write_vbs_block(bk: "_Book", ws, res: DCFResult, rows: dict[str, int], row: list[int], c0: int, cL: int, cLin: int,
                     AIB: set[str]) -> None:
    """Ind AS 116 alignment: the valuation-date balance sheet from ``result.valuation_balance_sheet``.

    Borrowings are EX-leases and leases are separate, so ``total_debt + lease_liabilities == total_borrowings_incl_leases``;
    WACC (capital structure) and the DCF bridge both read these cells, so leases can never be counted twice.
    """
    vbs = _vbs(res)
    if vbs is None:
        bk.notes.append("valuation_balance_sheet unavailable: WACC / DCF bridge use the latest fiscal year (v3 behaviour)")
        return
    sect_r = row[0]
    bk.section(ws, sect_r, 1, cLin, "VALUATION-DATE BALANCE SHEET  (anchor: result.valuation_balance_sheet; "
                                    "borrowings EXCLUDE Ind AS 116 leases)")
    row[0] += 1
    rng_all = lambda r: _a(r, cL, False, False)    # noqa: E731
    f = lambda k: _fnum(vbs.get(k, 0.0) or 0.0)    # noqa: E731

    def memo(key: str, label: str, value: Any, nf: str | None, note: str, *, col: str = "", locked: bool = False) -> None:
        r = row[0]
        rows[key] = r
        bk.put(ws, r, 1, label, "label", indent=1, bold=key in ("vbs_debt", "vbs_lease", "vbs_recon"))
        kw: dict[str, Any] = {"align": "right"}
        is_f = isinstance(value, str) and value.startswith("=")
        if col and col in AIB:
            kw.update(_AI_CELL_STYLE)
            bk.ai_cells.append((S_HIS, r, cL, col))
        if locked and not is_f:
            kw["locked"] = True
        bk.put(ws, r, cL, value, None if is_f else "input", nf, **kw)
        bk.put(ws, r, cLin, note, "muted", font_size=8)
        row[0] += 1

    r = row[0]
    rows["vbs_anchor"] = r
    bk.put(ws, r, 1, "Anchor  |  balance-sheet date  |  fiscal year", "label", indent=1)
    bk.merge(ws, r, c0, r, cL, f"{vbs.get('anchor', 'n/a')}  |  {vbs.get('bs_date', 'n/a')}  |  {vbs.get('fiscal_year', 'n/a')}",
             "muted", font_size=9, align="right")
    bk.put(ws, r, cLin, "result.valuation_balance_sheet: anchor, bs_date, fiscal_year", "muted", font_size=8)
    row[0] += 1
    memo("vbs_debt", "Total debt at the valuation date  (EX leases)", f("total_debt_cr"), "cr",
         "result.valuation_balance_sheet['total_debt_cr']  (already ex-leases)", col="total_debt")
    memo("vbs_lease", "Lease liabilities at the valuation date  (Ind AS 116)", f("lease_liabilities_cr"), "cr",
         "result.valuation_balance_sheet['lease_liabilities_cr']", col="lease_liabilities")
    incl_engine = vbs.get("total_borrowings_incl_leases_cr")
    memo("vbs_incl_engine", "Total borrowings incl. leases  (engine)", _fnum(incl_engine if incl_engine is not None
                                                                              else f("total_debt_cr") + f("lease_liabilities_cr")),
         "cr", "result.valuation_balance_sheet['total_borrowings_incl_leases_cr']", locked=True)
    memo("vbs_incl", "Total borrowings incl. leases  (live: debt + leases)",
         f"={rng_all(rows['vbs_debt'])}+{rng_all(rows['vbs_lease'])}", "cr", "Used for the WACC capital structure; leases counted once")
    memo("vbs_recon", "Ind AS 116 non-double-count check  (debt + leases = engine total)",
         f'=IF(ABS({rng_all(rows["vbs_incl"])}-{rng_all(rows["vbs_incl_engine"])})<=0.000001*MAX(1,ABS({rng_all(rows["vbs_incl_engine"])})),'
         f'"RECONCILED","CHECK")', None, "RECONCILED when the two lines tie to 1e-6 relative")
    memo("vbs_cash", "Cash & equivalents at the valuation date", f("cash_cr"), "cr",
         "result.valuation_balance_sheet['cash_cr']", col="cash_and_equivalents")
    memo("vbs_mi", "Minority interest at the valuation date  (book)", f("minority_interest_cr"), "cr",
         "result.valuation_balance_sheet['minority_interest_cr']")
    memo("vbs_inv", "Memo: investments at the valuation date", f("investments_cr"), "cr",
         "result.valuation_balance_sheet['investments_cr']  (bridge uses the Assumptions non-operating line)", locked=True)
    eq_val: Any = f("equity_cr")
    if vbs.get("equity_cr") is None and "eq" in rows:
        eq_val = f"={rng_all(rows['eq'])}"
    memo("vbs_eq", "Memo: book equity at the valuation date", eq_val, "cr",
         "result.valuation_balance_sheet['equity_cr']", locked=True)
    nd = vbs.get("net_debt_ex_leases_cr")
    memo("vbs_netdebt", "Memo: net debt ex-leases  (engine)", _fnum(nd) if nd is not None else "n/a", "cr",
         "result.valuation_balance_sheet['net_debt_ex_leases_cr']", locked=True)
    if "debt" in rows and "lease" in rows:
        memo("vbs_d_debt", "Delta vs latest fiscal year: borrowings ex-leases",
             f"={rng_all(rows['vbs_debt'])}-{_a(rows['debt'], cL, False, False)}", "cr",
             "Zero on an FY-end anchor; non-zero when the interim balance sheet is used")
        memo("vbs_d_lease", "Delta vs latest fiscal year: lease liabilities",
             f"={rng_all(rows['vbs_lease'])}-{_a(rows['lease'], cL, False, False)}", "cr", "As above")
    py_gap = abs(f("total_debt_cr") + f("lease_liabilities_cr") - float(incl_engine if incl_engine is not None else
                                                                          f("total_debt_cr") + f("lease_liabilities_cr")))
    if py_gap > 1e-6 * max(1.0, abs(float(incl_engine or 0.0))):
        bk.notes.append(f"Ind AS 116 identity breaks in the engine data: debt + leases differ from total borrowings by {py_gap:,.4f}")
    row[0] += 1



def _build_historical(bk: _Book, res: DCFResult, ASM: dict[str, str]) -> _Hist:
    ws = bk.ws[S_HIS]
    co = res.company
    df, years = co.historical_df, list(co.historical_years)
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"historical_df is missing columns: {missing}")
    n, c0 = len(years), 2
    cL, cLin = c0 + n - 1, c0 + n
    AIB = _ai_balance_columns(res, bk.ai)
    ws.set_column(0, 0, 2)
    ws.set_column(1, 1, 46)
    ws.set_column(c0, cL, 12.5)
    ws.set_column(cLin, cLin, 34)
    bk.title(ws, 0, 1, cLin, "HISTORICAL DATA  |  INR CRORE  |  LIVE HISTORICAL RATIOS")
    bk.merge(ws, 1, 1, 1, cLin,
             f"{co.company_name} ({co.ticker})  |  Source: {co.data_source}  |  Fiscal years oldest -> newest  |  "
             "Blue = reported data input, Black = ratio formula, Green = cross-sheet link", "muted", italic=True, font_size=9)
    bk.header_cells(ws, 3, 1, ["INR Crore"] + years + ["Data Lineage"])
    ws.freeze_panes(4, 2)

    rows: dict[str, int] = {}
    row = [4]

    def sect(text: str) -> None:
        bk.section(ws, row[0], 1, cLin, text)
        row[0] += 1

    def data(key: str, label: str, col: str, bold: bool = False) -> None:
        r = row[0]
        rows[key] = r
        bk.put(ws, r, 1, label, "label", indent=1, bold=bold)
        for i in range(n):
            kw: dict[str, Any] = {}
            if col in AIB and i == n - 1:
                kw = dict(_AI_CELL_STYLE)
                bk.ai_cells.append((S_HIS, r, c0 + i, col))
            bk.put(ws, r, c0 + i, _fnum(df[col].iloc[i]), "input", "cr", **kw)
        bk.put(ws, r, cLin, str(co.lineage.get(col, "")), "muted", font_size=8)
        row[0] += 1

    def calc(key: str, label: str, fn, nf: str, first: Any = None, bold: bool = False,
             note: str = "", only_last: bool = False) -> None:
        """``fn(i)`` returns the formula string for year index i (or None)."""
        r = row[0]
        rows[key] = r
        bk.put(ws, r, 1, label, "label", indent=1, bold=bold)
        for i in range(n):
            if only_last and i != n - 1:
                continue
            if i == 0 and first is not None:
                bk.put(ws, r, c0, first, "muted", align="right")
                continue
            bk.put(ws, r, c0 + i, fn(i), None, nf, bold=bold, align="right")
        if note:
            bk.put(ws, r, cLin, note, "muted", font_size=8)
        row[0] += 1

    L = lambda key, i: _a(rows[key], c0 + i, False, False)  # noqa: E731

    sect("INCOME STATEMENT")
    data("rev", "Revenue", "revenue", True)
    data("ebitda", "EBITDA", "ebitda")
    data("dep", "Depreciation & amortisation", "depreciation")
    data("ebit", "EBIT (operating income)", "ebit", True)
    data("int", "Interest expense", "interest_expense")
    data("ebt", "Profit before tax (EBT)", "ebt")
    data("tax", "Tax expense", "tax_expense")
    data("ni", "Net income", "net_income", True)
    sect("BALANCE SHEET  (invested-capital items)")
    data("debt", "Total debt (excl. lease liabilities)", "total_debt")
    data("lease", "Lease liabilities", "lease_liabilities")
    data("cash", "Cash & equivalents", "cash_and_equivalents")
    data("mi", "Minority interest", "minority_interest")
    data("eq", "Total equity (book)", "total_equity", True)
    data("nonop_hist", "Non-operating investments (deducted in OPERATING invested capital)", "non_operating_investments")
    sect("CASH FLOW ITEMS")
    calc("da_cf", "Depreciation & amortisation", lambda i: f"={L('dep', i)}", "cr", note="Link to income statement")
    data("capex", "Capital expenditure", "capex")
    data("nwc", "Change in net working capital (+ = cash absorbed)", "change_in_nwc")
    data("div", "Dividends paid", "dividends_paid")
    calc("netre", "Net reinvestment  (capex - D&A + change in NWC)",
         lambda i: f"={L('capex', i)}-{L('da_cf', i)}+{L('nwc', i)}", "cr", bold=True, note="Net reinvestment")

    sect("LIVE HISTORICAL RATIOS  (Excel formulas)")
    calc("yoy", "Revenue growth, YoY %",
         lambda i: f'=IF({L("rev", i - 1)}>0,{L("rev", i)}/{L("rev", i - 1)}-1,"n/a")', "pct", first="n/a")
    calc("cagr", "Revenue CAGR  (first -> last FY)",
         lambda i: (f'=IF(AND({L("rev", 0)}>0,{L("rev", n - 1)}>0),({L("rev", n - 1)}/{L("rev", 0)})'
                    f'^(1/(COLUMNS({_lrng(rows["rev"], c0, rows["rev"], cL)})-1))-1,"n/a")'),
         "pct", bold=True, only_last=True, note="(End / Start)^(1/n) - 1")
    calc("ebit_m", "EBIT margin %", lambda i: f'=IF({L("rev", i)}>0,{L("ebit", i)}/{L("rev", i)},"n/a")', "pct")
    calc("ebitda_m", "EBITDA margin %", lambda i: f'=IF({L("rev", i)}>0,{L("ebitda", i)}/{L("rev", i)},"n/a")', "pct")
    calc("eff", "Effective tax rate %", lambda i: f'=IF({L("ebt", i)}>0,{L("tax", i)}/{L("ebt", i)},"n/a")', "pct")
    calc("ic", "Invested capital  (equity + debt + leases - cash)",
         lambda i: f"={L('eq', i)}+{L('debt', i)}+{L('lease', i)}-{L('cash', i)}", "cr", bold=True,
         note="Book invested capital")
    marg = ASM["marginal_tax_rate"]
    calc("nopat", "NOPAT  (EBIT x (1 - effective tax; marginal if n/a))",
         lambda i: f"=IF(ISNUMBER({L('eff', i)}),{L('ebit', i)}*(1-{L('eff', i)}),{L('ebit', i)}*(1-{marg}))", "cr",
         note="Falls back to the marginal rate")
    calc("roic", "ROIC %  (NOPAT / beginning invested capital)",
         lambda i: f'=IF({L("ic", i - 1)}>0,{L("nopat", i)}/{L("ic", i - 1)},"n/a")', "pct", first="n/a", bold=True)
    calc("sc", "Sales-to-capital  (revenue / invested capital)",
         lambda i: f'=IF({L("ic", i)}>0,{L("rev", i)}/{L("ic", i)},"n/a")', "x2")
    from dcf_engine import _anomalous_set
    bad = _anomalous_set(co)
    sect("CLEANED HISTORY  (anomalous years excluded; single lineage shared with Assumptions & Drivers)")
    r = row[0]
    rows["anom"] = r
    bk.put(ws, r, 1, "Anomalous-year flag  (1 = demerger / one-off / capex <= 0; excluded from cleaned medians)", "label", indent=1)
    for i, y in enumerate(years):
        bk.put(ws, r, c0 + i, 1 if str(y) in bad else 0, "input", "int", align="center")
    reasons = "; ".join(f"{y}: {', '.join(v)}" for y, v in (co.anomaly_reasons or {}).items() if v) or "none flagged"
    bk.put(ws, r, cLin, reasons, "muted", font_size=8)
    row[0] += 1
    anom_rng = _lrng(rows["anom"], c0, rows["anom"], cL)
    calc("anom_eff", "Effective exclusion flag  (all years flagged -> use all)",
         lambda i: f"=IF(SUM({anom_rng})>={n},0,{L('anom', i)})", "int", note="Engine never ends with an empty sample")
    calc("ebit_m_clean", "EBIT margin % - clean years only",
         lambda i: f'=IF(AND({L("anom_eff", i)}=0,ISNUMBER({L("ebit_m", i)})),{L("ebit_m", i)},"n/a")', "pct")
    clean_rng = _lrng(rows["ebit_m_clean"], c0, rows["ebit_m_clean"], cL)
    calc("ebit_m_best", "Best clean-year EBIT margin  (governance: Target margin vs history)",
         lambda i: f'=IF(COUNT({clean_rng})>0,MAX({clean_rng}),"n/a")', "pct", bold=True, only_last=True,
         note="Ties to historical_summary['ebit_margin_best_clean']")
    nr_rng_all = _lrng(rows["netre"], c0, rows["netre"], cL)
    calc("s2c_year", "Yearly incremental sales-to-capital  (clean years, clamped 0.2-8)",
         lambda i: (f'=IF(AND({L("anom", i)}=0,{L("rev", i)}-{L("rev", i - 1)}>0,{L("netre", i)}>0),'
                    f'MIN(8,MAX(0.2,({L("rev", i)}-{L("rev", i - 1)})/{L("netre", i)})),"n/a")'),
         "x2", first="n/a", note="dRevenue_t / (CapEx - D&A + dNWC)_t; years with dRevenue <= 0 or reinvestment <= 0 skipped")
    sec_s2c = float(get_sector_benchmarks(_sector_label(co))["avg_sales_to_capital"])
    r = row[0]
    rows["sector_s2c"] = r
    bk.put(ws, r, 1, "Sector benchmark sales-to-capital  (fallback)", "label", indent=1)
    bk.put(ws, r, cL, sec_s2c, "input", "x2", align="right")
    bk.put(ws, r, cLin, f"{TAG_SECTOR} get_sector_benchmarks", "muted", font_size=8)
    row[0] += 1
    s2c_rng = _lrng(rows["s2c_year"], c0 + 1, rows["s2c_year"], cL)
    calc("incsc", "Incremental sales-to-capital  (median of clean yearly ratios)",
         lambda i: f'=IF(COUNT({s2c_rng})>0,MEDIAN({s2c_rng}),{_a(rows["sector_s2c"], cL, False, False)})', "x2", bold=True,
         only_last=True, note="Engine default for the sales-to-capital input (shared lineage)")

    sect("DUAL INVESTED CAPITAL & ROIC  (v3.0: Total vs Operating, reconciled to company.historical_capital_frame())")
    marg_ = ASM["marginal_tax_rate"]
    calc("ic_total", "Total invested capital  (equity + debt + leases)",
         lambda i: f"={L('eq', i)}+{L('debt', i)}+{L('lease', i)}", "cr", bold=True, note="Cash and investments NOT netted")
    calc("ic_op", "Operating invested capital  (total - cash - non-operating investments)",
         lambda i: f"={L('ic_total', i)}-{L('cash', i)}-{L('nonop_hist', i)}", "cr", bold=True, note="Basis of the DCF capital base")
    calc("nopat_c", "NOPAT  (EBIT x (1 - tax); tax = clip(tax / EBT, 0, 40 %), marginal if EBT <= 0)",
         lambda i: (f"={L('ebit', i)}*(1-IF({L('ebt', i)}>0,MIN(MAX({L('tax', i)}/{L('ebt', i)},0),0.4),{marg_}))"), "cr",
         note="Same NOPAT as the engine's dual-capital frame")
    calc("roic_tot", "ROIC % on TOTAL invested capital  (NOPAT / opening capital)",
         lambda i: f'=IF({L("ic_total", i - 1)}>0,{L("nopat_c", i)}/{L("ic_total", i - 1)},"n/a")', "pct", first="n/a", bold=True)
    calc("roic_op", "ROIC % on OPERATING invested capital  (NOPAT / opening capital)",
         lambda i: f'=IF({L("ic_op", i - 1)}>0,{L("nopat_c", i)}/{L("ic_op", i - 1)},"n/a")', "pct", first="n/a", bold=True)
    calc("recon_gap", "Reconciliation: total - operating capital  (= cash + non-operating investments)",
         lambda i: f"={L('ic_total', i)}-{L('ic_op', i)}", "cr")
    calc("recon_chk", "Reconciliation check  (gap - cash - non-operating investments; must be 0)",
         lambda i: f"={L('recon_gap', i)}-{L('cash', i)}-{L('nonop_hist', i)}", "cr")
    try:
        cap = co.historical_capital_frame()
    except Exception:  # noqa: BLE001
        cap = None
    if cap is not None:
        for key, label, col, nf in (("snap_tot", "Engine snapshot: total invested capital", "total_invested_capital", "cr"),
                                    ("snap_op", "Engine snapshot: operating invested capital", "operating_invested_capital", "cr"),
                                    ("snap_rt", "Engine snapshot: ROIC % total", "roic_total", "pct"),
                                    ("snap_ro", "Engine snapshot: ROIC % operating", "roic_operating", "pct")):
            r = row[0]
            rows[key] = r
            bk.put(ws, r, 1, label, "label", indent=1, italic=True)
            for i in range(n):
                v = float(cap[col].iloc[i])
                bk.put(ws, r, c0 + i, v if math.isfinite(v) else "n/a", "input", nf, align="right", locked=True)
            bk.put(ws, r, cLin, "company.historical_capital_frame()  (static at export)", "muted", font_size=8)
            row[0] += 1
        r = row[0]
        rows["recon_status"] = r
        bk.put(ws, r, 1, "Workbook vs engine capital frame  (|total| + |operating| + |ROIC| differences)", "label", indent=1, bold=True)
        tot_d = f"SUMPRODUCT(ABS({_lrng(rows['ic_total'], c0, rows['ic_total'], cL)}-{_lrng(rows['snap_tot'], c0, rows['snap_tot'], cL)}))"
        op_d = f"SUMPRODUCT(ABS({_lrng(rows['ic_op'], c0, rows['ic_op'], cL)}-{_lrng(rows['snap_op'], c0, rows['snap_op'], cL)}))"
        rt_d = (f"SUMPRODUCT(ABS({_lrng(rows['roic_tot'], c0 + 1, rows['roic_tot'], cL)}-{_lrng(rows['snap_rt'], c0 + 1, rows['snap_rt'], cL)}))")
        ro_d = (f"SUMPRODUCT(ABS({_lrng(rows['roic_op'], c0 + 1, rows['roic_op'], cL)}-{_lrng(rows['snap_ro'], c0 + 1, rows['snap_ro'], cL)}))")
        bk.put(ws, r, cL, f'=IF(IFERROR({tot_d}+{op_d}+{rt_d}+{ro_d},1)<0.000001,"RECONCILED","CHECK")', None, None, bold=True,
               align="right")
        row[0] += 1
    r2 = lambda key: _lrng(rows[key], c0 + 1, rows[key], cL)
    calc("roic_tot_clean", "ROIC % total - clean years only",
         lambda i: f'=IF(AND({L("anom_eff", i)}=0,ISNUMBER({L("roic_tot", i)})),{L("roic_tot", i)},"n/a")', "pct", first="n/a")
    calc("roic_op_clean", "ROIC % operating - clean years only",
         lambda i: f'=IF(AND({L("anom_eff", i)}=0,ISNUMBER({L("roic_op", i)})),{L("roic_op", i)},"n/a")', "pct", first="n/a")
    calc("roic_tot_med", "Median ROIC %, total capital (clean years)",
         lambda i: f'=IF(COUNT({r2("roic_tot_clean")})>0,MEDIAN({r2("roic_tot_clean")}),"n/a")', "pct", only_last=True,
         note="Ties to historical_summary['roic_total_median']")
    calc("roic_op_med", "Median ROIC %, operating capital (clean years)",
         lambda i: f'=IF(COUNT({r2("roic_op_clean")})>0,MEDIAN({r2("roic_op_clean")}),"n/a")', "pct", only_last=True,
         note="Ties to historical_summary['roic_operating_median']")

    sect("TTM RUN-RATE, 52-WEEK RANGE & LATEST ACTUAL GROWTH  (v3.0)")

    def memo(key: str, label: str, value: Any, nf: str | None, note: str = "") -> None:
        r = row[0]
        rows[key] = r
        bk.put(ws, r, 1, label, "label", indent=1)
        bk.put(ws, r, cL, value, "input" if not (isinstance(value, str) and value.startswith("=")) else None, nf, align="right")
        if note:
            bk.put(ws, r, cLin, note, "muted", font_size=8)
        row[0] += 1

    memo("wk_lo", "52-week low (INR / share)", _fnum(co.week_52_low) if co.week_52_low is not None else "n/a", "price", "company.week_52_low")
    memo("wk_hi", "52-week high (INR / share)", _fnum(co.week_52_high) if co.week_52_high is not None else "n/a", "price",
         "company.week_52_high")
    memo("ttm_mem_rev", "TTM revenue", f"={ASM['ttm_revenue_cr']}", "cr", "Assumptions link")
    memo("ttm_mem_ebit", "TTM EBIT", f"={ASM['ttm_ebit_cr']}", "cr", "Assumptions link")
    d_last, r_last0 = _a(rows["dep"], cL, False, False), _a(rows["rev"], cL, False, False)
    memo("ttm_mem_da", "TTM D&A  (estimate: TTM revenue x latest fiscal-year D&A %)",
         f"=IF({r_last0}>0,{ASM['ttm_revenue_cr']}*{d_last}/{r_last0},0)", "cr",
         "Same D&A % convention as the DCF forecast; not a reported figure")
    memo("ttm_mem_ebitda", "TTM EBITDA  (TTM EBIT + TTM D&A estimate)",
         f"={ASM['ttm_ebit_cr']}+{_a(rows['ttm_mem_da'], cL, False, False)}", "cr", "Used when the TTM anchor is on")
    ttm_ni = _opt_float(getattr(co, "ttm_net_income_cr", None))
    memo("ttm_mem_ni", "TTM net income  (reported; n/a = not available)", ttm_ni if ttm_ni is not None else "n/a", "cr",
         "Type the reported TTM PAT here; while n/a, the P/E check stays on fiscal-year net income")
    memo("ttm_months", "Months from the fiscal year-end to the TTM period end",
         f"=IF({ASM['ttm_period_end']}>0,({ASM['ttm_period_end']}-{ASM['fy_end_date']})/30.4375,0)", "num2",
         "(TTM period end - FY end) / 30.4375")
    yoy_last = H_last = _a(rows["yoy"], cL, False, False)
    rev_last = _a(rows["rev"], cL, False, False)
    ttm_g = ASM["ttm_rev_growth_yoy"]
    memo("latgr", "Latest ACTUAL revenue growth  (FY YoY, or TTM YoY when anchored)",
         f'=IF(AND({ASM["use_ttm_anchor"]}=1,{ASM["ttm_ok"]}=1,ISNUMBER({ttm_g})),{ttm_g},{yoy_last})', "pct2",
         "Feeds the 'Year-1 Growth vs. Latest Actual' check and the reverse-DCF wording")
    # --- TTM regime-shift anchor (live) vs engine snapshot --------------------------------------------- #
    sect("TTM REGIME-SHIFT ANCHOR  (: TTM EBIT margin vs latest fiscal-year margin)")
    ebm_last = _a(rows["ebit_m"], cL, False, False)
    memo("ttm_m_ttm", "TTM EBIT margin", f'=IF(AND({ASM["ttm_ok"]}=1,{ASM["ttm_revenue_cr"]}>0),{ASM["ttm_ebit_cr"]}/{ASM["ttm_revenue_cr"]},"n/a")',
         "pct2", "TTM EBIT / TTM revenue (Assumptions)")
    memo("ttm_m_fy", "Latest fiscal-year EBIT margin", f"={ebm_last}", "pct2", "Historical ratio above")
    m_t, m_f = _a(rows["ttm_m_ttm"], cL, False, False), _a(rows["ttm_m_fy"], cL, False, False)
    memo("ttm_shock_live", "TTM margin shock (live, bps)", f'=IF(AND(ISNUMBER({m_t}),ISNUMBER({m_f})),({m_t}-{m_f})*10000,"n/a")',
         '#,##0.0;(#,##0.0);"-"', "(TTM margin - FY margin) x 10,000")
    sh_l = _a(rows["ttm_shock_live"], cL, False, False)
    memo("ttm_flag_live", "Regime shift triggered (live; 1 = yes)",
         f'=IF(ISNUMBER({sh_l}),IF(ABS({sh_l})>{ASM["ttm_trigger_bps"]},1,0),0)', "int", "Trigger level on Assumptions (bps)")
    memo("ttm_shock_engine", "Engine snapshot: TTM shock (bps)", _fnum(getattr(res, "ttm_shock_bps", 0.0) or 0.0),
         '#,##0.0;(#,##0.0);"-"', "result.ttm_shock_bps", )
    eng_c = _a(rows["ttm_shock_engine"], cL, False, False)
    memo("ttm_status", "Live shock vs engine snapshot",
         f'=IF(ISNUMBER({sh_l}),IF(ABS({sh_l}-{eng_c})<=0.01,"MATCH","DIFF"),IF(ABS({eng_c})<=0.01,"MATCH","DIFF"))', None,
         "Informational: DIFF means the engine used a different margin basis for the trigger")
    row[0] += 1
    _write_vbs_block(bk, ws, res, rows, row, c0, cL, cLin, AIB)
    bk.attrib(ws, row[0] + 1, 1, cLin)
    return _Hist(rows, c0, n)


# --------------------------------------------------------------------------- #
# Tab 4: WACC & Cost of Capital
# --------------------------------------------------------------------------- #
def _build_wacc(bk: _Book, res: DCFResult, ASM: dict[str, str], H: _Hist) -> dict[str, str]:
    """Write the WACC tab; return ``{key: absolute sheet-qualified ref}``."""
    ws = bk.ws[S_WAC]
    for c, w in ((0, 2), (1, 50), (2, 30), (3, 10), (4, 62), (5, 3), (6, 9), (7, 11), (8, 11), (9, 11),
                 (10, 3), (11, 9), (12, 11), (13, 11), (14, 11)):
        ws.set_column(c, c, w)
    bk.title(ws, 0, 1, 14, "WACC & COST OF CAPITAL  |  CAPM + SYNTHETIC CREDIT RATING")
    bk.merge(ws, 1, 1, 1, 14,
             "Clean INR Rf = G-Sec - sovereign spread;  Ke = Rf + beta x (mature ERP + India CRP);  "
             "Kd = Rf + sovereign spread + firm spread (ICR -> synthetic rating);  WACC on market-value weights.",
             "muted", italic=True, font_size=9)
    bk.header_cells(ws, 3, 1, ["Item", "Value", "Unit", "Formula / source"])

    refs: dict[str, str] = {}
    loc: dict[str, str] = {}      # local absolute addresses
    row = [4]

    # ---- rating tables (right-hand side) ---------------------------------- #
    T0 = 5                         # first data row of the rating tables
    n_rows = len(SYNTHETIC_RATING_TABLE_LARGE_CAP)
    tabs = ((6, "LARGE CAP TABLE  (Mkt Cap >= threshold)", SYNTHETIC_RATING_TABLE_LARGE_CAP),
            (11, "SMALL / MID CAP TABLE", SYNTHETIC_RATING_TABLE_SMALL_CAP))
    for c0, label, table in tabs:
        bk.merge(ws, 3, c0, 3, c0 + 3, label, "hdr", bold=True, bg_color=OBSIDIAN_2, align="center", font_size=9)
        bk.header_cells(ws, 4, c0, ["Rating", "Min ICR", "Max ICR", "Spread"])
        for k, rec in enumerate(reversed(table)):          # ascending min-ICR for MATCH(...,1)
            r = T0 + k
            lo = max(float(rec["min_icr"]), -1e6)
            hi = min(float(rec["max_icr"]), 1e6)
            bk.put(ws, r, c0, str(rec["rating"]), "input", align="center")
            bk.put(ws, r, c0 + 1, lo, "input", "icr_edge")
            bk.put(ws, r, c0 + 2, hi, "input", "icr_edge")
            bk.put(ws, r, c0 + 3, float(rec["default_spread"]), "input", "pct2")
    T1 = T0 + n_rows - 1
    bk.merge(ws, T1 + 1, 6, T1 + 1, 14,
             f"Source: {SOURCE_TAG_RATING}  (reference tables module).  Buckets are half-open: min <= ICR < max; "
             "table sorted ascending for INDEX/MATCH.  The active rating row is highlighted.",
             "muted", italic=True, font_size=8)

    def sect(text: str) -> None:
        bk.section(ws, row[0], 1, 4, text)
        row[0] += 1

    def line(key: str, label: str, x: Any, nf: str | None, unit: str, note: str,
             role: str | None = None, **kw: Any) -> None:
        r = row[0]
        bk.put(ws, r, 1, label, "label", indent=1, bold=kw.get("bold", False))
        extra = {"align": "right"}
        extra.update(kw)
        bk.put(ws, r, 2, x, role, nf, **extra)
        bk.put(ws, r, 3, unit, "muted", align="center", font_size=9)
        bk.put(ws, r, 4, note, "muted", font_size=9)
        loc[key] = _a(r, 2)
        refs[key] = _ref(S_WAC, r, 2)
        row[0] += 1

    A = ASM
    sect("1.  RISK-FREE RATE & EQUITY RISK PREMIUM")
    line("gsec", "India 10Y G-Sec yield", f"={A['india_10y_gsec']}", "pct2", "%", "Assumptions link")
    line("sov", "India sovereign default spread", f"={A['sovereign_default_spread']}", "pct2", "%", "Assumptions link")
    line("rf", "Clean INR risk-free rate",
         f"={A['india_10y_gsec']}-{A['sovereign_default_spread']}", "pct2", "%",
         "Formula: Assumptions!GSec - Assumptions!SovSpread", bold=True)
    line("mature", "Mature-market ERP", f"={A['mature_market_erp']}", "pct2", "%", "Assumptions link")
    line("crp", "India country risk premium", f"={A['india_crp']}", "pct2", "%", "Assumptions link")
    line("erp", "Total India equity risk premium",
         f"={A['mature_market_erp']}+{A['india_crp']}", "pct2", "%", "Formula: Assumptions!MatureERP + Assumptions!IndiaCRP", bold=True)

    sect("2.  BETA STACK & CAPM COST OF EQUITY   (v3.0: cash-adjusted operating beta, precision blend, ESG premium)")
    line("beta_reg", "Regression beta (equity, levered)", f"={A['beta']}", "num3", "x", "Assumptions link  (Blume-adjusted 2Y NSE regression)")
    line("beta_ov", "Beta override (0 = not used)", f"={A['beta_override']}", "beta_ov", "x", "Assumptions link")
    line("bu_flag", "Bottom-up beta switch (1 = on)", f"={A['use_bottom_up_beta']}", "int", "toggle", "Assumptions link")
    line("beta_u", "Sector unlevered beta" + (" (EBIT-weighted segments)" if res.assumptions.segment_inputs else ""),
         f"={A['bottom_up_unlevered_beta']}", "num3", "x", "Assumptions link")
    line("tax", "Marginal tax rate", f"={A['marginal_tax_rate']}", "pct2", "%", "Assumptions link")
    line("mcap", "Market value of equity (market cap)", f"={A['market_cap_cr']}", "cr", "INR Cr", "Assumptions link")
    line("debt_l", "Debt incl. lease liabilities (valuation date)", f"={H.bs('debt')}+{H.bs('lease')}", "cr", "INR Cr",
         "Historical Data valuation-date balance sheet: borrowings ex-leases + Ind AS 116 leases, each counted once")
    line("de", "Debt / equity", f"=IF({loc['mcap']}>0,{loc['debt_l']}/{loc['mcap']},0)", "num3", "x", "Formula: D / E")
    line("beta_rl", "Re-levered bottom-up beta",
         f"=IF({loc['mcap']}>0,{loc['beta_u']}*(1+(1-{loc['tax']})*{loc['de']}),{loc['beta_u']})", "num3", "x",
         "Hamada: beta_U x (1 + (1 - t) x D/E)")
    line("is_reg", "Regression beta source? (1 = nse_regression_2y)", f"={A['beta_is_regression']}", "int", "flag", "Assumptions link")
    line("ca_cash", "Cash & equivalents (valuation date)", f"={H.bs('cash')}", "cr", "INR Cr", "Historical Data valuation-date balance sheet")
    line("ca_nonop", "Non-operating investments (Assumptions)", f"={A['non_operating_investments_cr']}", "cr", "INR Cr", "Assumptions link")
    line("ca_base", "Market cap + total debt (incl. leases)", f"=MAX({loc['mcap']},0)+MAX({loc['debt_l']},0)", "cr", "INR Cr",
         "Denominator of the cash ratio")
    line("ca_ratio", "Cash ratio  (cash + non-op) / (market cap + debt)",
         f"=IF({loc['ca_base']}>0,(MAX({loc['ca_cash']},0)+MAX({loc['ca_nonop']},0))/{loc['ca_base']},0)", "pct2", "ratio",
         "Cash / investments carry ~zero beta and dilute the observed equity beta")
    line("ca_applied", "Cash adjustment applied? (1 = yes)",
         f"=IF(AND({A['use_cash_adjusted_beta']}=1,{loc['is_reg']}=1,{loc['ca_ratio']}>{A['cash_adj_thr']}),1,0)", "int", "flag",
         "Switch on AND regression beta AND ratio above the trigger", bold=True)
    line("ca_den", "Denominator  1 - ratio  (floored)",
         f"=IF({loc['ca_applied']}=1,MAX(1-{loc['ca_ratio']},{A['cash_adj_minden']}),1)", "num4", "x", "Floored at 0.40 (engine constant)")
    line("ca_factor", "Operating-beta factor  1 / denominator", f"=1/{loc['ca_den']}", "num4", "x", "")
    line("beta_op", "Operating beta (cash-adjusted)", f"={loc['beta_reg']}*{loc['ca_factor']}", "num3", "x",
         "beta_equity / (1 - ratio) when applied; otherwise the equity beta", bold=True)
    line("low_prec", "Regression imprecise?  (R2 < floor or SE > ceiling)",
         f'=IF(AND({loc["is_reg"]}=1,OR(AND(ISNUMBER({A["beta_r2"]}),{A["beta_r2"]}<{A["beta_low_r2"]}),'
         f'AND(ISNUMBER({A["beta_se"]}),{A["beta_se"]}>{A["beta_low_se"]}))),1,0)', "int", "flag",
         "R2 and SE from the ingest regression diagnostics")
    line("blend_on", "50 / 50 blend with the bottom-up beta applied? (1 = yes)",
         f"=IF(AND({loc['low_prec']}=1,{loc['beta_ov']}<=0,{loc['bu_flag']}<>1),1,0)", "int", "flag",
         "Only on the regression path (no override, bottom-up switch off)", bold=True)
    line("beta_bl", "Beta after precision blend",
         f"=IF({loc['blend_on']}=1,{A['beta_blend_w']}*{loc['beta_op']}+(1-{A['beta_blend_w']})*{loc['beta_rl']},{loc['beta_op']})",
         "num3", "x", "w x operating beta + (1 - w) x re-levered bottom-up beta")
    line("beta", "Levered beta used",
         f"=IF({loc['beta_ov']}>0,{loc['beta_ov']},IF({loc['bu_flag']}=1,{loc['beta_rl']},{loc['beta_bl']}))", "num3", "x",
         "Priority: override > bottom-up > regression (cash-adjusted, precision-blended)", bold=True)
    seg_word = "EBIT-weighted segment" if res.assumptions.segment_inputs else "sector"
    line("beta_src", "Beta source",
         f'=IF({loc["beta_ov"]}>0,"user override",IF({loc["bu_flag"]}=1,"bottom-up {seg_word} beta (re-levered)",'
         f'"regression beta (ingest)"&IF({loc["ca_applied"]}=1,", cash-adjusted operating beta","")&'
         f'IF({loc["blend_on"]}=1," blended 50/50 with bottom-up {seg_word} beta","")))', None, "text", "Selector outcome", align="left")
    line("beta_code", "Beta source code (strict enum)",
         f'=IF({loc["beta_ov"]}>0,"user_override",IF({loc["bu_flag"]}=1,"bottom_up_fallback",{A["beta_source_code"]}))',
         None, "enum", "user_override | bottom_up_fallback | nse_regression_2y", align="left")
    line("ci_f", "Beta CI scale factor", f"=IF(OR({loc['beta_ov']}>0,{loc['bu_flag']}=1),0,{loc['ca_factor']})", "num4", "x",
         "0 = CI not defined (override / bottom-up)")
    for key, lab, src in (("ci_lo", "Beta 95 % CI low", A["beta_ci_lo"]), ("ci_hi", "Beta 95 % CI high", A["beta_ci_hi"])):
        line(key, lab, f'=IF(AND({loc["ci_f"]}>0,ISNUMBER({src})),IF({loc["blend_on"]}=1,{A["beta_blend_w"]}*({src}*{loc["ci_f"]})'
                       f'+(1-{A["beta_blend_w"]})*{loc["beta_rl"]},{src}*{loc["ci_f"]}),"n/a")', "num3", "x",
             "Blume 95 % CI x cash factor, then blended like the beta", align="right")
    line("rf_c", "Clean INR risk-free rate", f"={loc['rf']}", "pct2", "%", "Section 1")
    line("esg_bps", "ESG / exclusion premium (bps)", f"={A['esg_exclusion_premium_bps']}", "num1", "bps", "Assumptions link")
    line("esg", "ESG / exclusion premium (decimal)", f"={loc['esg_bps']}/10000", "pct2", "%", "bps / 10,000")
    line("ke_pre", "CAPM cost of equity before ESG premium", f"={loc['rf']}+{loc['beta']}*{loc['erp']}", "pct2", "%",
         "Formula: Rf + Beta x Total ERP")
    line("ke", "Cost of equity (Ke) incl. ESG premium", f"={loc['ke_pre']}+{loc['esg']}", "pct2", "%",
         "Formula: Rf + Beta x Total ERP + ESG premium", bold=True, bg_color=CARD_BG)

    sect("3.  SYNTHETIC CREDIT RATING & COST OF DEBT")
    line("ebit", "EBIT for interest cover (latest FY; TTM when anchored)",
         f"=IF(AND({A['use_ttm_anchor']}=1,{A['ttm_ok']}=1),{A['ttm_ebit_cr']},{H.last('ebit')})", "cr", "INR Cr",
         "Assumptions TTM EBIT while the TTM anchor is on, else Historical Data")
    line("intexp", "Interest expense (latest FY; TTM when anchored)",
         f"=IF(AND({A['use_ttm_anchor']}=1,{A['ttm_ok']}=1,ISNUMBER({A['ttm_interest_cr']})),{A['ttm_interest_cr']},{H.last('int')})",
         "cr", "INR Cr", "Assumptions TTM interest while the TTM anchor is on, else Historical Data")
    line("icr", "Interest coverage ratio (EBIT / interest)",
         f"=IF({loc['intexp']}=0,1000000,{loc['ebit']}/ABS({loc['intexp']}))", "icr", "x",
         "Zero interest -> 1,000,000 (treated as AAA)", bold=True)
    line("icr_l", "ICR used for table lookup (clamped +/-1,000,000)",
         f"=MAX(-1000000,MIN(1000000,{loc['icr']}))", "num2", "x", "Matches reference-table clamp")
    line("cap_thr", "Large-cap threshold (market cap, INR Cr)", float(LARGE_CAP_THRESHOLD_INR_CR), "cr", "INR Cr",
         f"{SOURCE_TAG_RATING}  (~USD 5B)", role="input")
    line("tier", "Rating table applied",
         f'=IF({loc["mcap"]}>={loc["cap_thr"]},"Large Cap","Small/Mid Cap")', None, "text",
         "Large-cap table if market cap >= threshold", align="left")
    lo_l, lo_s = _lrng(T0, 7, T1, 7), _lrng(T0, 12, T1, 12)
    rg_l, rg_s = _lrng(T0, 6, T1, 6), _lrng(T0, 11, T1, 11)
    sp_l, sp_s = _lrng(T0, 9, T1, 9), _lrng(T0, 14, T1, 14)
    line("rating", "Synthetic rating",
         f"=IF({loc['mcap']}>={loc['cap_thr']},INDEX({rg_l},MATCH({loc['icr_l']},{lo_l},1)),"
         f"INDEX({rg_s},MATCH({loc['icr_l']},{lo_s},1)))", None, "rating", "INDEX / MATCH on ICR", bold=True, align="right")
    line("spread", "Company default spread",
         f"=IF({loc['mcap']}>={loc['cap_thr']},INDEX({sp_l},MATCH({loc['icr_l']},{lo_l},1)),"
         f"INDEX({sp_s},MATCH({loc['icr_l']},{lo_s},1)))", "pct2", "%", "Spread from the applied table", bold=True)
    line("kd_pre", "Pre-tax cost of debt (Kd)", f"={loc['rf']}+{loc['sov']}+{loc['spread']}", "pct2", "%",
         "Formula: Rf + sovereign spread + company spread", bold=True)
    line("kd_at", "After-tax cost of debt", f"={loc['kd_pre']}*(1-{loc['tax']})", "pct2", "%", "Formula: Kd x (1 - t)", bold=True,
         bg_color=CARD_BG)

    sect("4.  CAPITAL STRUCTURE (MARKET VALUE) & WACC")
    line("E", "Market value of equity (E)", f"=MAX({loc['mcap']},0)", "cr", "INR Cr", "Market capitalisation")
    line("D", "Market value of debt incl. leases (D)", f"=MAX({loc['debt_l']},0)", "cr", "INR Cr", "Book value proxy")
    line("DE", "Total capital (D + E)", f"={loc['E']}+{loc['D']}", "cr", "INR Cr", "")
    line("wE", "Equity weight  E / (D + E)", f"=IF({loc['DE']}>0,{loc['E']}/{loc['DE']},0)", "pct", "%", "")
    line("wD", "Debt weight  D / (D + E)", f"=IF({loc['DE']}>0,{loc['D']}/{loc['DE']},0)", "pct", "%", "")
    line("wacc", "WACC", f"={loc['wE']}*{loc['ke']}+{loc['wD']}*{loc['kd_at']}", "pct2", "%",
         "Formula: E/(D+E) x Ke + D/(D+E) x Kd x (1 - t)", bold=True, bg_color=CARD_BG, top=2, bottom=2)

    line("lowdebt", "Low debt weight note", f'=IF({loc["wD"]}<{LOW_DEBT_WEIGHT},"{LOW_DEBT_WEIGHT_NOTE}","")', None, "text",
         "Shown when debt weight < 2 %", align="left")

    # highlight the applied rating row in the active table
    hl = bk.fmt(bg_color="#FFE3E5", bold=True, font_color=BLACK)
    for c0, name in ((6, "Large Cap"), (11, "Small/Mid Cap")):
        ws.conditional_format(T0, c0, T1, c0 + 3, {
            "type": "formula",
            "criteria": f'=AND({loc["tier"]}="{name}",${xl_col_to_name(c0)}{T0 + 1}={loc["rating"]})',
            "format": hl})
    bk.attrib(ws, row[0] + 1, 1, 14)
    return refs


# --------------------------------------------------------------------------- #
# Tab 5: DCF & 10Y Projections
# --------------------------------------------------------------------------- #
def _build_dcf(bk: _Book, res: DCFResult, ASM: dict[str, str], H: _Hist,
               W: dict[str, str]) -> dict[str, Any]:
    """Write the DCF tab; return a dict of named addresses for downstream tabs."""
    ws = bk.ws[S_DCF]
    a = res.assumptions
    n = int(a.forecast_years)
    last_year = res.company.historical_years[-1]
    base_fy = int(last_year[2:])
    cY = lambda t: 2 + t          # noqa: E731  (t = 0 -> base column C)
    cT, cN = 3 + n, 4 + n
    ws.set_column(0, 0, 2)
    ws.set_column(1, 1, 48)
    ws.set_column(2, cT, 13)
    ws.set_column(cN, cN, 66)
    bk.title(ws, 0, 1, cN, "DCF & PROJECTIONS  |  FCFF  |  SALES-TO-CAPITAL FADE  |  DUAL TERMINAL VALUE  |  EV-TO-EQUITY BRIDGE")
    bk.merge(ws, 1, 1, 1, cN,
             f"{res.company.company_name}  |  INR Crore  |  Every row is a live formula driven by Assumptions & Drivers, "
             "Historical Data and WACC & Cost of Capital.", "muted", italic=True, font_size=9)
    hv = lambda k: _ref(S_HIS, H.rows[k], H.c0 + H.n - 1) if k in H.rows else None    # noqa: E731
    banner_f = (f'="Valuation anchor: "&{ASM["rf_basis"]}&"   |   roll-forward "&TEXT({ASM["accr_years"]},"0.0000")&" yrs, "&'
                f'IF({ASM["accr_on"]}=1,"accretion ACTIVE","no accretion")')
    if hv("ttm_shock_live"):
        banner_f += (f'&"   |   TTM shock "&IF(ISNUMBER({hv("ttm_shock_live")}),TEXT({hv("ttm_shock_live")},"0"),"n/a")&" bps, "&'
                     f'IF({hv("ttm_flag_live")}=1,"regime shift","no regime shift")')
    if hv("vbs_recon"):
        banner_f += f'&"   |   Ind AS 116 debt + leases: "&{hv("vbs_recon")}'
    bk.merge(ws, 2, 1, 2, cN, banner_f, None, bold=True, font_size=9, bg_color=CARD_BG, indent=1)
    bk.section(ws, 3, 1, cN, f"EXPLICIT FORECAST  (Years 1-{n})  +  NORMALISED TERMINAL YEAR")

    R = dict(hdr=4, fy=5, t=6, g=7, fyrev=8, rev=9, m=10, ebit=11, da=12, ebitda=13, tax=14, nols=15, nolu=16, txe=17,
             nole=18, nopat=19, drev=20, s2cw=21, s2cu=22, reinv=23, fcffy=24, frac=25, fcff=26, per=27, df=28, pv=29,
             ic=30, roic=31)
    sv_r = 33                               # S2C fade solver section
    sv_hdr = sv_r + 1
    base_r = sv_hdr + 1 + (S2C_FADE_MAX_ITER + 1) + 4 + 2
    G = {k: base_r + 2 + i for i, k in enumerate(
        ["g", "wacc", "roicn", "roic", "rr", "tnopat", "tfcff", "spread", "tv", "tim", "df", "pv", "feas", "fcffn", "cliff"])}
    ex_r = base_r + 2 + len(G) + 1
    E = {k: ex_r + 1 + i for i, k in enumerate(
        ["mult", "ebitda", "etv", "etim", "edf", "epv", "impl", "method"])}
    br_r = ex_r + 1 + len(E) + 1
    B = {k: br_r + 2 + i for i, k in enumerate(
        ["pvx", "pvtv", "ev", "debt", "lease", "mi", "cash", "opt", "nonop", "pref", "pen", "eqfy", "accf", "idiv",
         "eq", "shb", "tsm", "war", "sh", "px", "cur", "up", "tvpct", "nogross", "nohair"])}
    fw_r = br_r + 2 + len(B) + 1
    FW = {k: fw_r + 1 + i for i, k in enumerate(["ke", "dps", "fwd", "fwdup"])}

    L = lambda key, col: _a(R[key], col, False, False)   # noqa: E731  relative local ref
    Lc = lambda key, col: _a(R[key], col)                # noqa: E731  absolute local ref
    wacc = W["wacc"]
    s2c, mid = ASM["sales_to_capital_ratio"], ASM["mid_year_convention"]
    stub, use_stub = ASM["stub_fraction"], ASM["use_stub_period"]
    rr_abs = _a(G["rr"], 2)
    Nref = ASM["forecast_years"]
    ttm_on = f"AND({ASM['use_ttm_anchor']}=1,{ASM['ttm_ok']}=1)"

    # ---- header rows ------------------------------------------------------ #
    bk.put(ws, R["hdr"], 1, "INR Crore unless stated", "hdr")
    bk.put(ws, R["hdr"], 2, f"Base ({last_year}A)", "hdr", align="center")
    for t in range(1, n + 1):
        bk.put(ws, R["hdr"], cY(t), f"Year {t}", "hdr", align="center")
    bk.put(ws, R["hdr"], cT, "Terminal (N+1)", "hdr", align="center")
    bk.put(ws, R["hdr"], cN, "Method / formula  (glass-box)", "hdr")
    bk.put(ws, R["fy"], 1, "Fiscal year", "label", indent=1, italic=True)
    bk.put(ws, R["fy"], 2, last_year + "A", "muted", align="center")
    for t in range(1, n + 1):
        bk.put(ws, R["fy"], cY(t), f"FY{(base_fy + t) % 100:02d}E", "muted", align="center")
    bk.put(ws, R["fy"], cT, f"FY{(base_fy + n + 1) % 100:02d}E (norm.)", "muted", align="center")
    bk.put(ws, R["t"], 1, "Forecast year index (t)", "label", indent=1, italic=True)
    bk.put(ws, R["t"], 2, 0, "muted", "int", align="center")
    for t in range(1, n + 1):
        bk.put(ws, R["t"], cY(t), t, "hdr", "int", align="center")
    bk.put(ws, R["t"], cT, "TV", "hdr", align="center")

    labels = {
        "g": ("Revenue growth %", "pct", "g_t = g_1 + (g_T - g_1) x (t - 1)/(N - 1)   [linear fade]"),
        "fyrev": ("Last fiscal-year revenue (actual)", "cr", "Reference for D&A % and the capital-base fallback (never the TTM figure)"),
        "rev": ("Revenue", "cr", "Rev_t = Rev_(t-1) x (1 + g_t);  base = TTM revenue when the TTM anchor is on;  Terminal = Rev_N x (1 + g_T)"),
        "m": ("EBIT margin %", "pct", "m_t = m_0 + (m_target - m_0) x MIN(t / convergence year, 1);  m_0 = last FY (or TTM) margin"),
        "ebit": ("EBIT", "cr", "EBIT_t = Rev_t x m_t"),
        "da": ("D&A % of revenue (held at latest actual)", "pct", "Latest depreciation / FY revenue, held flat (for EBITDA)"),
        "ebitda": ("EBITDA", "cr", "EBITDA_t = EBIT_t + Rev_t x D&A %"),
        "tax": ("Tax rate %", "pct", "tax_t = tax_0 + (marginal - tax_0) x t / N;  Terminal = marginal rate"),
        "nols": ("NOL schedule: opening balance", "cr", "Year 1 = opening NOL pool (Assumptions) when the carry-forward switch is on;  later years = prior closing balance"),
        "nolu": ("NOL schedule: utilised", "cr", "MIN(opening NOL, MAX(EBIT, 0))  -  earlier losses shelter later profits before the tax rate applies"),
        "txe": ("Taxable EBIT (after NOL)", "cr", "MAX(EBIT, 0) - NOL utilised  (= MAX(EBIT, 0) when the switch is off)"),
        "nole": ("NOL schedule: closing balance", "cr", "Opening - utilised + MAX(-EBIT, 0)  (cumulative negative EBIT carried forward)"),
        "nopat": ("NOPAT", "cr", "NOPAT = EBIT - Taxable EBIT x tax rate   [NOL-aware]"),
        "drev": ("Incremental revenue  MAX(0, dRev)", "cr", "Revenue growth that needs funding"),
        "s2cw": ("S2C fade weight  w_t", "num3", "0 through the first half (t <= N/2), then (t - h)/(N - h): linear fade over Years 6-10 (3-5 on a 5-year forecast)"),
        "s2cu": ("Sales-to-capital used", "x2", "S2C_t = start + (effective target - start) x w_t   [flat when the fade is off / bottom-up mode]"),
        "reinv": ("Reinvestment", "cr", "Sales-to-capital: MAX(0, dRev) / S2C_t;  IB bottom-up: capex - D&A + dNWC (unfloored);  Terminal = NOPAT x g / ROIC"),
        "fcffy": ("FCFF, full fiscal year", "cr", "FCFF = NOPAT - Reinvestment"),
        "frac": ("Cash-flow fraction (stub)", "num4", "Year 1 = stub fraction of the fiscal year remaining; every later year = 1.0"),
        "fcff": ("FCFF discounted (stub-adjusted)", "cr", "FCFF_disc = FCFF full-year x cash-flow fraction"),
        "per": ("Discount period (years)", "period",
                "Mid-year: Year 1 = stub/2, Year t = stub + t - 1.5.  Year-end: stub, stub + t - 1.  Terminal column = Gordon TV timing"),
        "df": ("Discount factor", "df", "1 / (1 + WACC) ^ period"),
        "pv": ("PV of FCFF", "cr", "PV = FCFF x discount factor"),
        "ic": ("Invested capital (end of period)", "cr", "IC_t = IC_(t-1) + Reinvestment_t;  base = equity + debt + leases - cash - non-operating investments (interim anchor: valuation-date balance sheet, plus minority interest)"),
        "roic": ("ROIC % (NOPAT / beginning capital)", "pct", "NOPAT_t / IC_(t-1)"),
    }
    bold_rows = {"rev", "ebit", "nopat", "fcff", "pv"}
    for key, (lab, nf, note) in labels.items():
        bk.put(ws, R[key], 1, lab, "label", indent=1, bold=key in bold_rows)
        bk.put(ws, R[key], cN, note, "muted", font_size=8)

    def w(key: str, col: int, formula: str, **kw: Any) -> None:
        nf = labels[key][1]
        extra = {"bold": key in bold_rows, "align": "right"}
        extra.update(kw)
        bk.put(ws, R[key], col, formula, None, nf, **extra)

    t_cell = lambda t: L("t", cY(t))   # noqa: E731
    # ---- base column ------------------------------------------------------ #
    w("g", 2, f"={H.last('yoy')}")
    w("fyrev", 2, f"={H.last('rev')}")
    w("rev", 2, f"=IF({ttm_on},{ASM['ttm_revenue_cr']},{L('fyrev', 2)})")
    w("m", 2, f"=IF({ttm_on},{ASM['ttm_ebit_cr']}/{ASM['ttm_revenue_cr']},IF({L('fyrev', 2)}>0,{H.last('ebit')}/{L('fyrev', 2)},0))")
    w("ebit", 2, f"={L('rev', 2)}*{L('m', 2)}")
    w("da", 2, f"=IF({L('fyrev', 2)}>0,{H.last('dep')}/{L('fyrev', 2)},0)")
    w("ebitda", 2, f"=IF({ttm_on},{L('ebit', 2)}+{L('rev', 2)}*{L('da', 2)},{H.last('ebitda')})")
    w("tax", 2, f"={ASM['initial_tax_rate']}")
    bs_ic = f"{H.bs('eq')}+{H.bs('debt')}+{H.bs('lease')}+{H.bs('mi')}-{H.bs('cash')}"
    cap_pre = f"(IF({ASM['rf_interim']}=1,{bs_ic},{H.last('ic')})-{ASM['non_operating_investments_cr']})"
    w("ic", 2, f"=IF({cap_pre}>0,{cap_pre},{L('fyrev', 2)}/{s2c})")
    nol_on, nol_open = ASM["use_nol_carryforward"], ASM["nol_opening_balance_cr"]
    # solver outputs are placed on this sheet (see below); addresses are needed by the reinvestment rows
    sv_ref = {
        "wacc": wacc, "roic_in": ASM["terminal_roic"], "cap": ASM["terminal_roic_cap"], "wt": ASM["terminal_roic_fade"],
        "tax_m": ASM["marginal_tax_rate"], "tgt": ASM["target_ebit_margin"], "s": s2c, "c0": _a(R["ic"], 2),
        "nopat_n": _a(R["nopat"], cY(n)), "drev": _lrng(R["drev"], cY(1), R["drev"], cY(n - 1)),
        "w": _lrng(R["s2cw"], cY(1), R["s2cw"], cY(n - 1)), "fade_on": ASM["fade_s2c_to_terminal"],
        "bu": ASM["use_bottom_up_ib"], "smin": ASM["s2c_min"], "smax": ASM["s2c_max"], "tol": ASM["s2c_tol"]}
    bk.section(ws, sv_r, 1, cN, "SALES-TO-CAPITAL FADE SOLVER  (v3.0: terminal ROIC and the terminal-implied S2C solved jointly, "
                                f"unrolled {S2C_FADE_MAX_ITER}-pass fixed point)")
    sol = _write_s2c_solver(bk, ws, sv_hdr, 1, sv_ref)
    bk.merge(ws, sv_hdr + 1, 7, sv_hdr + 6, cN,
             "Pass 0 projects at the constant input ratio and yields a faded terminal ROIC.  Pass k fades S2C linearly (second half "
             "of the forecast) to ROIC_(k-1) / (target margin x (1 - marginal tax)), clamped to the bounds on Assumptions, re-projects "
             "and re-derives the terminal ROIC.  The first pass whose terminal ROIC moves by less than the tolerance is used, exactly as "
             "dcf_engine.project_explicit_fcff breaks out of its loop.  A user-entered terminal ROIC converges in pass 1.",
             "muted", font_size=8, text_wrap=True, valign="top")
    tgt_eff = sol["tgt_eff"]
    # ---- explicit years --------------------------------------------------- #
    for t in range(1, n + 1):
        c, p = cY(t), cY(t) - 1
        w("g", c, f"={ASM['initial_rev_growth']}+({ASM['terminal_growth']}-{ASM['initial_rev_growth']})"
                  f"*({t_cell(t)}-1)/MAX({Nref}-1,1)")
        w("rev", c, f"={L('rev', p)}*(1+{L('g', c)})")
        w("m", c, f"={Lc('m', 2)}+({ASM['target_ebit_margin']}-{Lc('m', 2)})"
                  f"*MIN({t_cell(t)}/MAX({ASM['margin_convergence_year']},1),1)")
        w("ebit", c, f"={L('rev', c)}*{L('m', c)}")
        w("da", c, f"={Lc('da', 2)}")
        w("ebitda", c, f"={L('ebit', c)}+{L('rev', c)}*{L('da', c)}")
        w("tax", c, f"={Lc('tax', 2)}+({ASM['marginal_tax_rate']}-{Lc('tax', 2)})*{t_cell(t)}/MAX({Nref},1)")
        w("nols", c, f"=IF({nol_on}=1,{nol_open},0)" if t == 1 else f"={L('nole', p)}")
        w("nolu", c, f"=IF({nol_on}=1,MIN({L('nols', c)},MAX({L('ebit', c)},0)),0)")
        w("txe", c, f"=MAX({L('ebit', c)},0)-{L('nolu', c)}")
        w("nole", c, f"=IF({nol_on}=1,{L('nols', c)}-{L('nolu', c)}+MAX(-{L('ebit', c)},0),0)")
        w("nopat", c, f"={L('ebit', c)}-{L('txe', c)}*{L('tax', c)}")
        w("drev", c, f"=MAX({L('rev', c)}-{L('rev', p)},0)")
        w("s2cw", c, f"=IF({t_cell(t)}>INT({Nref}/2),({t_cell(t)}-INT({Nref}/2))/({Nref}-INT({Nref}/2)),0)")
        w("s2cu", c, f"={s2c}+({tgt_eff}-{s2c})*{L('s2cw', c)}")
        w("reinv", c, "=" + _reinv_expr(ASM, L("rev", c), L("rev", p), L("s2cu", c), Lc("da", 2)))
        w("fcffy", c, f"={L('nopat', c)}-{L('reinv', c)}")
        w("frac", c, f"=IF({t_cell(t)}=1,{stub},1)")
        w("fcff", c, f"={L('fcffy', c)}*{L('frac', c)}")
        w("per", c, "=" + _stub_timing(t_cell(t), use_stub, stub, mid))
        w("df", c, f"=1/(1+{wacc})^{L('per', c)}")
        w("pv", c, f"={L('fcff', c)}*{L('df', c)}", bold=True)
        w("ic", c, f"={L('ic', p)}+{L('reinv', c)}")
        w("roic", c, f'=IF({L("ic", p)}>0,{L("nopat", c)}/{L("ic", p)},"n/a")')
    # ---- terminal column -------------------------------------------------- #
    cn, tN = cY(n), t_cell(n)
    w("g", cT, f"={ASM['terminal_growth']}")
    w("rev", cT, f"={L('rev', cn)}*(1+{L('g', cT)})")
    w("m", cT, f"={L('m', cn)}")
    w("ebit", cT, f"={L('rev', cT)}*{L('m', cT)}")
    w("da", cT, f"={Lc('da', 2)}")
    w("ebitda", cT, f"={L('ebit', cT)}+{L('rev', cT)}*{L('da', cT)}")
    w("tax", cT, f"={ASM['marginal_tax_rate']}")
    w("nopat", cT, f"={L('ebit', cT)}-MAX({L('ebit', cT)},0)*{L('tax', cT)}")
    w("reinv", cT, f"={L('nopat', cT)}*{rr_abs}")
    w("fcffy", cT, f"={L('nopat', cT)}-{L('reinv', cT)}")
    w("frac", cT, "=1")
    w("fcff", cT, f"={L('fcffy', cT)}*{L('frac', cT)}")
    w("per", cT, f"=IF({mid}=1,IF({tN}=1,{stub}/2,{stub}+{tN}-1.5),{stub}+{tN}-1)")
    w("df", cT, f"=1/(1+{wacc})^{L('per', cT)}")
    bk.put(ws, R["pv"], cT, "n/a (see TV)", "muted", align="right", font_size=8)
    w("ic", cT, f"={L('ic', cn)}+{L('reinv', cT)}")
    w("roic", cT, f'=IF({L("ic", cn)}>0,{L("nopat", cT)}/{L("ic", cn)},"n/a")')
    for key in ("fcffy", "fcff", "pv"):
        ws.set_row(R[key], 18)

    # ---- terminal value block --------------------------------------------- #
    bk.section(ws, base_r, 1, cN, "TERMINAL VALUE  -  DUAL METHOD")
    bk.merge(ws, base_r + 1, 1, base_r + 1, cN,
             "A.  GORDON GROWTH   (fundamental growth law: terminal reinvestment rate = g / terminal ROIC)",
             "label", bold=True, bg_color=CARD_BG, indent=1)

    def tv_line(rowmap: dict[str, int], key: str, label: str, formula: str, nf: str | None, note: str,
                bold: bool = False, **kw: Any) -> None:
        r = rowmap[key]
        bk.put(ws, r, 1, label, "label", indent=1, bold=bold)
        extra = {"bold": bold, "align": "right"}
        extra.update(kw)
        bk.put(ws, r, 2, formula, None, nf, **extra)
        bk.merge(ws, r, 3, r, cN, note, "muted", font_size=8)

    gT_ = lambda k: _a(G[k], 2)   # noqa: E731
    tv_line(G, "g", "Terminal growth rate (g)", f"={ASM['terminal_growth']}", "pct2", "Assumptions link")
    tv_line(G, "wacc", "WACC", f"={wacc}", "pct2", "WACC & Cost of Capital link")
    cnn = cY(n)
    tv_line(G, "roicn", "Year-N ROIC  (NOPAT / beginning invested capital)", f"={L('roic', cnn)}", "pct2",
            "From the Year N column above (with the faded S2C path); the anchor of the faded terminal ROIC")
    tv_line(G, "roic", "Terminal ROIC used  (faded competitive advantage)",
            f"=IF({ASM['terminal_roic']}>0,{ASM['terminal_roic']},MIN({ASM['terminal_roic_cap']},MAX({gT_('wacc')},"
            f"{ASM['terminal_roic_fade']}*{gT_('wacc')}+(1-{ASM['terminal_roic_fade']})*"
            f"IF(ISNUMBER({gT_('roicn')}),{gT_('roicn')},{gT_('wacc')}))))", "pct2",
            "Analyst value if > 0; otherwise MIN(cap, MAX(WACC, w x WACC + (1 - w) x Year-N ROIC)) - the (WACC - g) term no longer cancels",
            bold=True)
    tv_line(G, "rr", "Terminal reinvestment rate  = g / ROIC",
            f"=IF({gT_('roic')}>0,{gT_('g')}/{gT_('roic')},0)", "pct2", "Fundamental growth equation", bold=True)
    tv_line(G, "tnopat", "Terminal NOPAT (N+1)", f"={L('nopat', cT)}", "cr", "From the Terminal column above")
    tv_line(G, "tfcff", "Terminal FCFF (N+1)  = NOPAT x (1 - g/ROIC)", f"={gT_('tnopat')}*(1-{gT_('rr')})", "cr", "")
    tv_line(G, "spread", "WACC - g", f"={gT_('wacc')}-{gT_('g')}", "pct2", "Must be > 0 for a Gordon TV to exist")
    tv_line(G, "tv", "Gordon terminal value", f"=IF({gT_('spread')}>0,{gT_('tfcff')}/{gT_('spread')},0)", "cr",
            "TV = FCFF_(N+1) / (WACC - g)", bold=True)
    tv_line(G, "tim", "Discount timing (years)", f"={L('per', cT)}", "period",
            "Mid-year: stub + N - 1.5 (== N - 0.5 without a stub; first TV cash flow lands half a year later), else stub + N - 1")
    tv_line(G, "df", "Discount factor", f"={L('df', cT)}", "df", "")
    tv_line(G, "pv", "PV of Gordon terminal value", f"=IF({gT_('spread')}>0,{gT_('tv')}*{gT_('df')},0)", "cr", "", bold=True,
            bg_color=CARD_BG)
    tv_line(G, "feas", "Gordon TV defined?", f'=IF({gT_("spread")}>0,"YES","NO: WACC <= g")', None, "", align="right")
    tv_line(G, "fcffn", "Year-N FCFF, full fiscal year", f"={L('fcffy', cnn)}", "cr", "From the Year N column (carries the faded reinvestment)")
    tv_line(G, "cliff", "Terminal FCFF cliff vs Year-N FCFF x (1 + g)",
            f'=IF({gT_("fcffn")}>0,{gT_("tfcff")}/({gT_("fcffn")}*(1+{gT_("g")}))-1,"n/a")', "pct",
            "Jump BEYOND ordinary growth when the cash flow is normalised to the terminal reinvestment rate (near zero once the S2C fade is on)")

    bk.merge(ws, ex_r, 1, ex_r, cN, "B.  EXIT EV / EBITDA MULTIPLE", "label", bold=True, bg_color=CARD_BG, indent=1)
    eT_ = lambda k: _a(E[k], 2)   # noqa: E731
    tv_line(E, "mult", "Exit EV/EBITDA multiple", f"={ASM['exit_ev_ebitda_multiple']}", "mult", "Assumptions link")
    tv_line(E, "ebitda", "EBITDA (Year N)", f"={L('ebitda', cn)}", "cr", "From the Year N column above")
    tv_line(E, "etv", "Exit-multiple terminal value", f"={eT_('ebitda')}*{eT_('mult')}", "cr", "TV = EBITDA_N x multiple", bold=True)
    tv_line(E, "etim", "Discount timing (years)", f"={stub}+{tN}-1", "period",
            "Exit TV is struck at the end of Year N: stub + N - 1 (== N without a stub)")
    tv_line(E, "edf", "Discount factor", f"=1/(1+{gT_('wacc')})^{eT_('etim')}", "df", "")
    tv_line(E, "epv", "PV of exit-multiple terminal value", f"={eT_('etv')}*{eT_('edf')}", "cr", "", bold=True, bg_color=CARD_BG)
    tv_line(E, "impl", "Implied exit EV/EBITDA (from Gordon TV)",
            f'=IF(AND({gT_("spread")}>0,{eT_("ebitda")}>0),{gT_("tv")}*(1+{gT_("wacc")})^IF({mid}=1,0.5,0)/{eT_("ebitda")},"n/a")',
            "mult", "Gordon TV restated to the end of Year N / EBITDA_N", bold=True)
    tv_line(E, "method", "Active terminal-value method", f"={ASM['terminal_method']}", None, "Assumptions link (feeds the Active column)",
            align="right")

    # ---- EV -> equity bridge --------------------------------------------- #
    bk.section(ws, br_r, 1, cN, "COMPLETE EV-TO-EQUITY VALUE BRIDGE  ->  INTRINSIC VALUE PER SHARE")
    bk.header_cells(ws, br_r + 1, 1, ["INR Crore unless stated", "Gordon Growth", "Exit Multiple", "Active (selected)"])
    lab = {"pvx": "PV of explicit FCFF", "pvtv": "PV of terminal value", "ev": "Enterprise value",
           "debt": "Less: total debt (ex-leases, valuation date)", "lease": "Less: lease liabilities (Ind AS 116)", "mi": "Less: minority interest",
           "cash": "Plus: cash & equivalents", "opt": "Less: employee options",
           "nonop": "Plus: non-operating investments (net of haircut)", "pref": "Less: preferred stock",
           "pen": "Less: unfunded pension", "eqfy": "Equity value at fiscal year-end",
           "accf": "Accretion factor  (1 + Ke)^(1 - stub)", "idiv": "Less: interim dividends (actual or pro-rata)",
           "eq": "Equity value (at valuation date)",
           "shb": "Basic shares (Cr)", "tsm": "Plus: ESOP dilution, Treasury Stock Method (Cr)",
           "war": "Plus: warrants & convertibles (Cr)",
           "sh": "Diluted shares (Cr)", "px": "Intrinsic value per share", "cur": "Current share price",
           "up": "% upside / (downside)", "tvpct": "Terminal value as % of EV",
           "nogross": "Memo: non-operating investments, gross", "nohair": "Memo: non-operating investments haircut"}
    pvx = f"=SUM({_lrng(R['pv'], cY(1), R['pv'], cY(n))})"
    lab["eqfy"] = _bs_label(ASM, "Equity value at balance-sheet date", lab["eqfy"])
    lab["accf"] = _bs_label(ASM, "Balance-sheet accretion factor", lab["accf"])
    for key, label in lab.items():
        bold = key in ("ev", "eq", "px", "up")
        if key == "mi":      # live label carries the estimate / market-value tag
            label = f'="{label}"&{_mi_label_suffix(ASM, H)}'
        bk.put(ws, B[key], 1, label, "label", indent=1, bold=bold)
    ws.conditional_format(B["mi"], 1, B["mi"], 1, {
        "type": "text", "criteria": "containing", "value": "[",
        "format": bk.wb.add_format({"bold": True, "font_color": AMBER_TX, "bg_color": AMBER_BG})})
    for col in (2, 3, 4):
        cc = lambda k, col=col: _a(B[k], col, False, False)   # noqa: E731
        f = {
            "pvx": pvx,
            "pvtv": (f"={_a(G['pv'], 2)}" if col == 2 else f"={_a(E['epv'], 2)}" if col == 3 else
                     f'=IF({ASM["terminal_method"]}="gordon",{_a(B["pvtv"], 2, False, False)},{_a(B["pvtv"], 3, False, False)})'),
            "ev": f"={cc('pvx')}+{cc('pvtv')}",
            "debt": f"=-{H.bs('debt')}", "lease": f"=-{H.bs('lease')}",
            "mi": f"=-{_mi_used_expr(ASM, H)}",
            "cash": f"={H.bs('cash')}", "opt": f"=-{ASM['employee_option_value_cr']}",
            "nonop": f"={ASM['non_operating_investments_cr']}-{ASM['non_operating_investments_cr']}*{ASM['non_op_haircut']}",
            "pref": f"=-{ASM['preferred_stock_cr']}",
            "pen": f"=-{ASM['unfunded_pension_cr']}",
            "eqfy": f"=SUM({cc('ev')}:{cc('pen')})",
            "accf": f"=IF({ASM['accr_on']}=1,(1+{W['ke']})^{ASM['accr_years']},1)",
            "idiv": f"=-{_idiv_expr(ASM, H)}",
            "eq": f"={cc('eqfy')}*{cc('accf')}+{cc('idiv')}",
            "shb": f"={ASM['diluted_shares_cr']}",
            "tsm": (f"=IF(AND({ASM['esop_options_cr']}>0,{cc('shb')}>0,{cc('eq')}>0,{cc('eq')}/{cc('shb')}>{ASM['esop_strike_price']}),"
                    f"({cc('shb')}+{ASM['esop_options_cr']})*{cc('eq')}/({cc('eq')}+{ASM['esop_options_cr']}*{ASM['esop_strike_price']})"
                    f"-{cc('shb')},0)"),
            "war": f"={ASM['sb_warrants_convertibles_cr']}",
            "sh": f"={cc('shb')}+{cc('tsm')}+{cc('war')}",
            "px": f"=IF({cc('sh')}>0,{cc('eq')}/{cc('sh')},0)",
            "cur": f"={ASM['current_price']}",
            "up": f"=IF({cc('cur')}>0,{cc('px')}/{cc('cur')}-1,0)",
            "tvpct": f"=IF({cc('ev')}>0,{cc('pvtv')}/{cc('ev')},0)",
            "nogross": f"={ASM['non_operating_investments_cr']}",
            "nohair": f"={ASM['non_operating_investments_cr']}*{ASM['non_op_haircut']}",
        }
        nfs = {"accf": "num4", "shb": "num2", "tsm": "num3", "war": "num3", "sh": "num2", "px": "price", "cur": "price", "up": "pct", "tvpct": "pct"}
        for key in lab:
            bold = key in ("ev", "eq", "px", "up")
            extra: dict[str, Any] = {"bold": bold, "align": "right"}
            if key in ("ev", "eqfy", "eq"):
                extra.update(top=1)
            if key in ("px", "up"):
                extra.update(bg_color=CARD_BG)
            bk.put(ws, B[key], col, f[key], None, nfs.get(key, "cr"), **extra)
    for key, note in (("pvtv", "Active column follows the terminal-method selector on Assumptions"),
                      ("mi", "Override > market-value basis (MAX(book, NCI profit x sector P/E)) > balance sheet > auto-estimate"),
                      ("nonop", "Assumptions: gross investments less the haircut %; income outside EBIT"),
                      ("pref", "Assumptions: senior claim ahead of common equity"),
                      ("pen", "Assumptions: debt-like unfunded obligation"),
                      ("eqfy", "Equity = EV - debt - leases - minority + cash - options + net non-operating investments - preferred - pension"),
                      ("accf", _bs_label(ASM, "Balance-sheet value rolled forward at Ke from the balance-sheet date (1.0 when inactive)",
                                         "Annual-only balance sheet with stubbing off: FY-end value rolled forward at Ke (1.0 otherwise)")),
                      ("idiv", "ACTUAL interim dividends when switched on, else latest annual dividends x elapsed share; 0 when accretion is inactive"),
                      ("eq", _bs_label(ASM, "Equity at valuation date = balance-sheet-date equity x accretion factor - interim dividends",
                                       "Equity at valuation date = FY-end equity x accretion factor - interim dividends")),
                      ("tsm", "N x (1 - K / diluted price) = (basic + N) x equity / (equity + N x K) - basic when equity / basic > K; else 0"),
                      ("war", "result.share_bridge warrants & convertibles, added after the Treasury Stock Method (0 for most issuers)"),
                      ("px", "Equity value / diluted shares (post Treasury Stock Method)"),
                      ("tvpct", "> 80 % signals over-reliance on the terminal value")):
        bk.merge(ws, B[key], 5, B[key], cN, note, "muted", font_size=8)
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    ws.conditional_format(B["up"], 2, B["up"], 4, {"type": "cell", "criteria": ">", "value": 0, "format": good})
    ws.conditional_format(B["up"], 2, B["up"], 4, {"type": "cell", "criteria": "<", "value": 0, "format": bad})

    # ---- Intrinsic value in 12M (Active terminal method) ---------------------------------------
    bk.section(ws, fw_r, 1, cN, "INTRINSIC VALUE IN 12M  (TIME-VALUE ACCRETED:  intrinsic value x (1 + Ke), less expected dividends)")
    fwl = {"ke": ("Cost of equity (Ke)", "pct2", f"={W['ke']}", "WACC & Cost of Capital link (incl. any ESG premium)"),
           "dps": ("Expected dividends per share, next 12 months (INR)", "price",
                   f"=IF({_a(B['sh'], 4)}>0,MAX({H.last('div')}/{_a(B['sh'], 4)}*(1+{ASM['initial_rev_growth']}),0),0)",
                   "Latest dividends paid / diluted shares x (1 + Year-1 revenue growth); never negative"),
           "fwd": ("Intrinsic value in 12M (time-value accreted, INR)", "price", f"={_a(B['px'], 4)}*(1+{_a(FW['ke'], 2)})-{_a(FW['dps'], 2)}",
                   "Intrinsic value x (1 + Ke) - expected DPS.  A time-value roll-forward of the model value, NOT a market price target"),
           "fwdup": ("12M intrinsic value vs current price", "pct", f"=IF({_a(B['cur'], 4)}>0,{_a(FW['fwd'], 2)}/{_a(B['cur'], 4)}-1,0)",
                     "% difference of the accreted value against today's market price")}
    for key, (label, nf, formula, note) in fwl.items():
        bold = key in ("fwd", "fwdup")
        bk.put(ws, FW[key], 1, label, "label", indent=1, bold=bold)
        extra = {"bold": bold, "align": "right"}
        if bold:
            extra["bg_color"] = CARD_BG
        bk.put(ws, FW[key], 2, formula, None, nf, **extra)
        bk.merge(ws, FW[key], 3, FW[key], cN, note, "muted", font_size=8)
    ws.conditional_format(FW["fwdup"], 2, FW["fwdup"], 2, {"type": "cell", "criteria": ">", "value": 0, "format": good})
    ws.conditional_format(FW["fwdup"], 2, FW["fwdup"], 2, {"type": "cell", "criteria": "<", "value": 0, "format": bad})
    bk.attrib(ws, FW["fwdup"] + 2, 1, cN)
    ws.freeze_panes(R["t"] + 1, 2)

    X: dict[str, Any] = {"R": R, "n": n, "cY": cY, "cT": cT, "G": G, "E": E, "B": B, "FW": FW}
    rowrng = lambda key: _rng(S_DCF, R[key], cY(1), R[key], cY(n))   # noqa: E731
    X.update({f"r_{k}": rowrng(k) for k in ("fcff", "fcffy", "frac", "per", "tax", "df", "rev", "fy", "pv", "m", "ebit",
                                            "nopat", "reinv", "s2cw", "s2cu")})
    X["etim"] = _ref(S_DCF, E["etim"], 2)
    X["edf_e"] = _ref(S_DCF, E["edf"], 2)
    X["fwd"], X["dps"], X["fwdup"] = (_ref(S_DCF, FW[k], 2) for k in ("fwd", "dps", "fwdup"))
    X["stub"] = stub
    X["cell"] = lambda key, col: _ref(S_DCF, R[key], col)
    X["tN"] = _ref(S_DCF, R["t"], cY(n))
    X["base_rev"], X["base_m"] = _ref(S_DCF, R["rev"], 2), _ref(S_DCF, R["m"], 2)
    X["fy_rev"] = _ref(S_DCF, R["fyrev"], 2)
    X["da"] = _ref(S_DCF, R["da"], 2)
    X["tnopat"] = _ref(S_DCF, R["nopat"], cT)
    X["tim"] = _ref(S_DCF, R["per"], cT)
    X["df_T"] = _ref(S_DCF, R["df"], cT)
    X["rev_N"], X["m_N"] = _ref(S_DCF, R["rev"], cY(n)), _ref(S_DCF, R["m"], cY(n))
    X["ebitda_N"] = _ref(S_DCF, E["ebitda"], 2)
    X["impl"], X["spread"] = _ref(S_DCF, E["impl"], 2), _ref(S_DCF, G["spread"], 2)
    X["roic_used"], X["rr"], X["feas"] = _ref(S_DCF, G["roic"], 2), _ref(S_DCF, G["rr"], 2), _ref(S_DCF, G["feas"], 2)
    X["tv_g"], X["pv_g"] = _ref(S_DCF, G["tv"], 2), _ref(S_DCF, G["pv"], 2)
    X["tv_e"], X["pv_e"] = _ref(S_DCF, E["etv"], 2), _ref(S_DCF, E["epv"], 2)
    X["cliff"], X["fcffn"] = _ref(S_DCF, G["cliff"], 2), _ref(S_DCF, G["fcffn"], 2)
    for name, col in (("g", 2), ("e", 3), ("a", 4)):
        for key in B:
            X[f"{key}_{name}"] = _ref(S_DCF, B[key], col)
    X["claims_rng"] = _rng(S_DCF, B["debt"], 4, B["pen"], 4)
    X["cap_pre"] = cap_pre
    X["roicn"] = _ref(S_DCF, G["roicn"], 2)
    X["nol_rows"] = {k: R[k] for k in ("nols", "nolu", "txe", "nole")}
    for key in ("tgt_eff", "passes", "applied", "tgt_final"):
        X[f"s2c_{key}"] = _ref(S_DCF, *sol["pos"][key])
    X["idiv_expr"] = _idiv_expr(ASM, H)
    return X


# --------------------------------------------------------------------------- #
# Shared v2 block: Reverse DCF & Monte Carlo summary (both workbook families)
# --------------------------------------------------------------------------- #
_MC_BINS = 24


def _mc_histogram(prices: Any, bins: int = _MC_BINS) -> list[tuple[float, float, int]]:
    """Histogram of the finite Monte Carlo prices between their 0.5th and 99.5th percentile."""
    arr = np.asarray(prices, dtype=float).ravel()
    arr = arr[np.isfinite(arr)]
    if arr.size == 0:
        return []
    lo, hi = (float(v) for v in np.percentile(arr, [0.5, 99.5]))
    if not hi > lo:
        lo, hi = lo - 0.5, hi + 0.5
    counts, edges = np.histogram(np.clip(arr, lo, hi), bins=bins, range=(lo, hi))
    return [(float(edges[i]), float(edges[i + 1]), int(counts[i])) for i in range(bins)]


def _write_v2_block(bk: _Book, ws, res: DCFResult, r0: int, last_c: int, live: dict[str, Any]) -> dict[str, Any]:
    """Write the staleness guard + expanded Reverse DCF + Monte Carlo at row ``r0``; return ``{"end", "flag", "price_snap"}``.

    ``live`` keys: ``price`` (current price ref), ``px`` (base intrinsic price ref), ``guards`` (list of
    ``(label, snapshot value, live ref/formula, nf)`` key-driver checks), ``rd_rows`` (reverse-DCF rows
    ``(rd key, label, live ref, nf)``), ``latest_growth`` (live latest actual growth ref), ``model_value`` / ``model_nf``.
    Engine outputs (bisection roots, the seeded simulation) are static snapshots; the guard turns the banner red
    (``STALE SNAPSHOT``) when ANY key driver or the base price differs from its export-time value.
    """
    rd, mc = res.reverse_dcf, res.monte_carlo
    static = {"bg_color": "#FFFFFF", "border": 0, "align": "right", "locked": True}
    row = r0
    bk.section(ws, row, 1, last_c,
               f"REVERSE DCF & MONTE CARLO  (market-implied expectations and the {int(mc['n_trials']):,}-trial valuation "
               "distribution; WACC / Ke band, beta-SE-driven noise, simulated terminal ROIC)" if mc else
               "REVERSE DCF & MONTE CARLO  (market-implied expectations and the valuation distribution)")
    row += 1
    bk.merge(ws, row, 1, row, last_c,
             "Blue figures without a fill are static outputs of the Python engine at export time (a bisection solve and a seeded "
             "simulation cannot be Excel formulas); black / green cells are live formulas comparing them with the live model.  "
             "The guard below compares EVERY key driver and the base price with their export-time snapshot.",
             "muted", italic=True, font_size=8, text_wrap=True, valign="top")
    ws.set_row(row, 26)
    row += 2

    # ---- v3.0 staleness guard: key drivers + base price vs the export-time snapshot ------------------------------- #
    bk.header_cells(ws, row, 1, ["STALENESS GUARD  (export-time snapshot vs live model)", "Snapshot", "Live", "Delta", "Changed?"])
    row += 1
    g0 = row
    price_snap_cell = None
    items = list(live["guards"]) + [("Base intrinsic price (INR / share)", _fnum(res.equity_bridge["intrinsic_price"]), live["px"], "price")]
    for label, snap, live_ref, nf in items:
        bk.put(ws, row, 1, label, "label", indent=1)
        bk.put(ws, row, 2, _fnum(snap if snap is not None else 0.0), "input", nf, **static)
        bk.put(ws, row, 3, f"={live_ref}", None, nf, align="right")
        bk.put(ws, row, 4, f"={_a(row, 3, False, False)}-{_a(row, 2, False, False)}", None, "0.000000;-0.000000;0", align="right")
        tol = "0.05" if "price" in str(nf) else f"0.000001*MAX(1,ABS({_a(row, 2, False, False)}))"
        bk.put(ws, row, 5, f"=IF(ABS({_a(row, 4, False, False)})>{tol},1,0)", None, "int", align="center")
        if label.startswith("Base intrinsic"):
            price_snap_cell = _a(row, 2)
        row += 1
    flag_rng = _lrng(g0, 5, row - 1, 5)
    bk.put(ws, row, 1, "Number of snapshot inputs that changed", "label", indent=1, bold=True)
    bk.put(ws, row, 5, f"=SUM({flag_rng})", None, "int", bold=True, align="center")
    count_cell = _a(row, 5)
    row += 1
    flag_cell = count_cell
    stale_f = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    synced_f = bk.fmt(font_color="#047857", bold=False, italic=True)
    bk.snap["count_cell"] = _ref(ws.get_name(), int(count_cell.split("$")[-1]) - 1, 5)
    bk.snap["price_snap"] = _ref(ws.get_name(), int(price_snap_cell.split("$")[-1]) - 1, 2)

    def staleness_banner(r: int) -> None:
        """Live banner directly above a static-snapshot block: red STALE when ANY key driver or the base price drifted."""
        bk.staleness_banners.append((ws.get_name(), r, 1))
        bk.merge(ws, r, 1, r, last_c,
                 f'=IF({flag_cell}>0,"STALE SNAPSHOT ("&TEXT({flag_cell},"0")&" key input(s) differ from export): re-run the MANTIS '
                 f'Python engine to update Reverse DCF & Monte Carlo","SYNCED WITH LIVE MODEL")', None, bold=True, align="left", indent=1)
        ws.conditional_format(r, 1, r, last_c, {"type": "text", "criteria": "begins with", "value": "STALE", "format": stale_f})
        ws.conditional_format(r, 1, r, last_c, {"type": "text", "criteria": "begins with", "value": "SYNCED", "format": synced_f})

    staleness_banner(row)
    row += 2

    # ---- reverse DCF ----------------------------------------------------------------------- #
    bk.header_cells(ws, row, 1, ["REVERSE DCF  (what the market price implies)", "Market-implied", "Model (live)", "Spread (bps)"])
    row += 1
    if rd is None:
        bk.put(ws, row, 1, "Reverse DCF was not computed for this run (include_simulations = False).", "muted", italic=True)
        row += 2
    else:
        def val(x: Any) -> Any:
            try:
                v = float(x)
            except (TypeError, ValueError):
                return "n/a"
            return v if math.isfinite(v) else "n/a"

        for key, label, live_ref, nf in live["rd_rows"]:
            v = val(rd.get(key))
            bk.snap.setdefault("rd_cells", {})[key] = _ref(ws.get_name(), row, 2)
            bk.put(ws, row, 1, label, "label", indent=1, bold=(key == "implied_equity_irr"))
            bk.put(ws, row, 2, v, "input", nf, **static)
            bk.put(ws, row, 3, f"={live_ref}", None, nf, align="right")
            bk.put(ws, row, 4, f'=IF(ISNUMBER({_a(row, 2, False, False)}),({_a(row, 2, False, False)}-{_a(row, 3, False, False)})*10000,"n/a")',
                   None, '#,##0;(#,##0);"-"', align="right")
            row += 1
        bk.put(ws, row, 1, "Latest ACTUAL revenue growth  (FY YoY or TTM YoY)", "label", indent=1)
        bk.put(ws, row, 2, val(rd.get("latest_actual_growth", res.latest_actual_growth)), "input", "pct2", **static)
        bk.put(ws, row, 3, f"={live['latest_growth']}", None, "pct2", align="right")
        row += 1
        bk.put(ws, row, 1, "Driver solved for in the headline reading", "label", indent=1)
        bk.put(ws, row, 2, str(rd.get("driver_name", "")).replace("_", " "), "input", None, **static)
        row += 1
        bk.put(ws, row, 1, "Current market price  (live link)", "label", indent=1)
        bk.put(ws, row, 3, f"={live['price']}", None, "price", align="right")
        row += 1
        bk.put(ws, row, 1, "Model intrinsic price  (live link)", "label", indent=1)
        bk.put(ws, row, 3, f"={live['px']}", None, "price", align="right")
        row += 1
        solved = rd.get("solved") or {}
        conv = "; ".join(f"{k.replace('_', ' ')}: {'solved' if v.get('converged') else 'not bracketed'}" for k, v in solved.items())
        bk.put(ws, row, 1, "Solver status", "label", indent=1)
        bk.merge(ws, row, 2, row, last_c, conv or ("solved" if rd.get("converged") else "closest value shown"), "muted", font_size=9)
        row += 1
        bk.put(ws, row, 1, "Interpretation  (engine; neutral run-rate wording)", "label", indent=1)
        bk.merge(ws, row, 2, row, last_c, str(rd.get("interpretation", "")), "muted", font_size=9, text_wrap=True, valign="top")
        ws.set_row(row, 44)
        row += 2

    # ---- Monte Carlo ------------------------------------------------------------------------ #
    staleness_banner(row)
    row += 1
    bk.header_cells(ws, row, 1, ["MONTE CARLO  (correlated draws, seeded, model-conditional)", "Value"])
    row += 1
    if mc is None:
        bk.put(ws, row, 1, "Monte Carlo was not computed for this run (include_simulations = False).", "muted", italic=True)
        return {"end": row + 1, "flag": flag_cell}
    start = row
    pct_key = "pct_trials_above_price" if "pct_trials_above_price" in mc else "prob_undervalued"
    stats = [("Trials", float(mc["n_trials"]), "#,##0"), ("Random seed", float(mc["seed"]), "0"),
             ("Valid trials", float(mc.get("valid_trials", mc["n_trials"])), "#,##0"),
             ("P10 intrinsic value (INR)", _fnum(mc["p10"]), "price"), ("P25 intrinsic value (INR)", _fnum(mc["p25"]), "price"),
             ("P50 median intrinsic value (INR)", _fnum(mc["p50"]), "price"), ("P75 intrinsic value (INR)", _fnum(mc["p75"]), "price"),
             ("P90 intrinsic value (INR)", _fnum(mc["p90"]), "price"), ("Mean intrinsic value (INR)", _fnum(mc["mean"]), "price"),
             ("Standard deviation (INR)", _fnum(mc["std"]), "price"),
             ("% of Trials Above Price (Model-Conditional)", _fnum(mc[pct_key]), "pct"),
             ("WACC / Ke noise: standard deviation", _fnum(mc.get("wacc_sd", 0.0)), "pct2"),
             ("Beta standard error used", _fnum(mc.get("beta_se_used", 0.0)), "num3"),
             ("Risk-free rate noise: standard deviation", _fnum(mc.get("rf_sd", 0.0)), "pct2"),
             ("Regulatory / macro jump probability per trial", _fnum(mc.get("jump_prob", 0.0)), "pct"),
             ("Trials that drew a jump shock", _fnum(mc.get("n_jump_trials", 0)), "#,##0")]
    for label, value, nf in stats:
        bk.put(ws, row, 1, label, "label", indent=1, bold=label.startswith(("P50", "% of Trials")))
        bk.put(ws, row, 2, value, "input", nf, **static)
        row += 1
    bk.merge(ws, start + 10, 3, start + 10, last_c,
             "Share of simulated trials whose intrinsic value exceeds the market price - conditional on the model's own distributions; "
             "NOT a forecast probability that the stock outperforms.", "muted", font_size=8, text_wrap=True, valign="top")
    p50_cell = _a(start + 5, 2)
    for label, formula, nf in (
            ("Median vs current market price  (live)", f"=IF({live['price']}>0,{p50_cell}/{live['price']}-1,0)", "pct"),
            ("Model intrinsic price vs Monte Carlo median  (live)", f"=IF({p50_cell}<>0,{live['px']}/{p50_cell}-1,0)", "pct")):
        bk.put(ws, row, 1, label, "label", indent=1)
        bk.put(ws, row, 2, formula, None, nf, align="right")
        row += 1
    row += 1

    # ---- driver envelope ---------------------------------------------------------------------- #
    bk.header_cells(ws, row, 1, ["Simulated driver", "Minimum", "Base", "Maximum"])
    row += 1
    pct_drivers = {"initial_rev_growth", "target_ebit_margin", "wacc", "terminal_growth", "initial_roe", "terminal_roe",
                   "initial_payout", "cost_of_equity", "terminal_roic", "rf"}
    for name, (lo, base, hi) in mc.get("drivers", {}).items():
        nf = "pct2" if name in pct_drivers else "x2"
        bk.put(ws, row, 1, name.replace("_", " ").capitalize(), "label", indent=1)
        for j, v in enumerate((lo, base, hi)):
            bk.put(ws, row, 2 + j, _fnum(v), "input", nf, **static)
        row += 1
    row += 1

    # ---- histogram + native chart ---------------------------------------------------------------- #
    hist = _mc_histogram(mc.get("prices", []))
    bk.header_cells(ws, row, 1, ["Distribution of intrinsic value (INR)  -  bin low", "Bin high", "Bin mid", "Trials", "% of trials"])
    row += 1
    h0 = row
    for lo, hi, cnt in hist:
        bk.put(ws, row, 1, lo, "input", "price", **static)
        bk.put(ws, row, 2, hi, "input", "price", **static)
        bk.put(ws, row, 3, f"=({_a(row, 1, False, False)}+{_a(row, 2, False, False)})/2", None, "price", align="right")
        bk.put(ws, row, 4, float(cnt), "input", "#,##0", **static)
        bk.put(ws, row, 5, f"={_a(row, 4, False, False)}/SUM({_lrng(h0, 4, h0 + len(hist) - 1, 4)})", None, "pct", align="right")
        row += 1
    if hist:
        ch = bk.wb.add_chart({"type": "column"})
        ch.add_series({"name": "Trials", "categories": [ws.get_name(), h0, 3, row - 1, 3], "values": [ws.get_name(), h0, 4, row - 1, 4],
                       "fill": {"color": OBSIDIAN}, "border": {"none": True}, "gap": 8})
        _style_chart(ch, f"Monte Carlo Valuation Distribution  ({int(mc['n_trials']):,} trials, INR / share)", legend=None)
        ch.set_x_axis({**_axis('"₹"#,##0', "Intrinsic value per share (bin mid)", grid=False),
                       "num_font": {"name": "Arial", "size": 7, "color": "#555555", "rotation": -45}})
        ch.set_y_axis(_axis("#,##0", "Trials"))
        ch.set_size({"width": 640, "height": 320})
        ws.insert_chart(h0 - 1, 7, ch, {"x_offset": 6, "y_offset": 2})
    return {"end": max(row, h0 + 16), "flag": flag_cell}


def _write_live_reverse(bk: _Book, ws, r0: int, last_c: int, price: str, items: list[dict[str, Any]],
                        derived: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    """Live reverse DCF: market-implied drivers interpolated on the live sensitivity grids (no static floats).

    ``items``: ``key, label, x (axis range), y (grid-price range), n (points), up (prices rise with x), nf``.
    ``derived``: ``key, label, formula(refs) -> str, nf`` rows that combine solved rows (for example implied IRR).
    Returns ``{"end": next free row, "refs": {key: sheet-qualified cell}}``.
    """
    row = r0
    bk.section(ws, row, 1, last_c, "LIVE REVERSE DCF  (market-implied drivers interpolated on the live grids; recalculates with every input)")
    row += 1
    bk.merge(ws, row, 1, row, last_c,
             "Each row finds where the live grid crosses the current market price and interpolates linearly between the two bracketing "
             "grid points (n/a = the price lies outside the grid range).  The exact bisection solve of the engine is kept as a static "
             "snapshot in the REVERSE DCF & MONTE CARLO block above.", "muted", italic=True, font_size=8, text_wrap=True, valign="top")
    ws.set_row(row, 26)
    row += 1
    bk.header_cells(ws, row, 1, ["Market-implied driver", "Implied (live)", "Grid prices below market", "Bracket start", "Reading"])
    row += 1
    refs: dict[str, str] = {}
    local: dict[str, str] = {}
    for it in items:
        n_cell, k_cell = _a(row, 3), _a(row, 4)
        n_f, x_f = _interp_formulas(it["x"], it["y"], it["n"], price, k_cell, n_cell)
        bk.put(ws, row, 1, it["label"], "label", indent=1, bold=True)
        bk.put(ws, row, 3, n_f, None, "int", align="center")
        bk.put(ws, row, 4, f"={n_cell}" if it["up"] else f"={it['n']}-{n_cell}", None, "int", align="center")
        bk.put(ws, row, 2, x_f, None, it["nf"], align="right", bold=True)
        bk.merge(ws, row, 5, row, last_c, "Increasing grid: bracket = count below market" if it["up"] else
                 "Decreasing grid: bracket = points - count below market", "muted", font_size=8)
        refs[it["key"]] = _ref(ws.get_name(), row, 2)
        local[it["key"]] = _a(row, 2)
        row += 1
    for d in derived or []:
        bk.put(ws, row, 1, d["label"], "label", indent=1, bold=True)
        bk.put(ws, row, 2, d["formula"](local), None, d["nf"], align="right", bold=True)
        bk.merge(ws, row, 5, row, last_c, d.get("note", ""), "muted", font_size=8)
        refs[d["key"]] = _ref(ws.get_name(), row, 2)
        row += 1
    return {"end": row + 1, "refs": refs}



# --------------------------------------------------------------------------- #
# Tab 6: Sensitivity & Scenarios
# --------------------------------------------------------------------------- #
_SCEN_ROWS = (["title", "hdr", "t", "g0", "tgt", "s2c", "gT", "wacc", "ke", "roic_in", "ic0", "g", "rev", "m", "ebit", "nols",
               "nolu", "txe", "nole", "nopat", "drev", "s2cu", "reinv", "fcff", "df", "pv", "ic", "roic", "sv_hdr"]
              + [f"sv_{k}" for k in range(S2C_FADE_MAX_ITER + 1)] + ["sv_a", "sv_b", "sv_c", "sv_d"]
              + ["roicT", "rr", "tv_g", "pv_g", "ebitda", "tv_e", "pv_e", "pvtv", "pvx", "ev", "eqfy", "accf", "eq", "px", "up",
                 "feas"])


def _build_sensitivity(bk: _Book, res: DCFResult, ASM: dict[str, str], W: dict[str, str],
                       D: dict[str, Any], H: "_Hist | None" = None) -> dict[str, Any]:
    """Write the sensitivity tab; return refs of the scenario summary table, grids and the tornado."""
    ws = bk.ws[S_SEN]
    n, cY, cT, R = D["n"], D["cY"], D["cT"], D["R"]
    cN = cT + 1
    ws.set_column(0, 0, 2)
    ws.set_column(1, 1, 46)
    ws.set_column(2, cT, 13)
    ws.set_column(cN, cN, 40)
    last_c = cN
    bk.title(ws, 0, 1, last_c, "SENSITIVITY & SCENARIOS  |  LIVE FULL-PROJECTION GRIDS  |  TORNADO  |  PROBABILITY-WEIGHTED SCENARIOS")
    bk.merge(ws, 1, 1, 1, last_c,
             "No Data Tables: every grid cell is an ordinary formula (one live engine block each, incl. the S2C-fade solver), so it "
             "recalculates natively in Excel, Google Sheets and LibreOffice.  Wherever the discount rate moves, Ke moves with it inside "
             "the accretion factor (v3.0: no frozen Ke).", "muted", italic=True, font_size=9)

    # ---- linked drivers panel -------------------------------------------- #
    bk.section(ws, 3, 1, last_c, "LINKED DRIVERS  (live links used by the grids)")
    P: dict[str, str] = {}
    prow = [4]

    def panel(key: str, label: str, formula: str, nf: str | None, note: str) -> None:
        r = prow[0]
        bk.put(ws, r, 1, label, "label", indent=1)
        bk.put(ws, r, 2, formula, None, nf, align="right")
        bk.merge(ws, r, 3, r, last_c, note, "muted", font_size=8)
        P[key] = _a(r, 2)
        prow[0] += 1

    panel("wacc", "Base WACC", f"={W['wacc']}", "pct2", "WACC & Cost of Capital")
    panel("ke", "Base cost of equity (Ke)", f"={W['ke']}", "pct2", "WACC & Cost of Capital (incl. ESG premium); flexed 1:1 with WACC inside the accretion factor")
    panel("g", "Base terminal growth", f"={ASM['terminal_growth']}", "pct2", "Assumptions")
    panel("roic", "Terminal ROIC input (0 = faded)", f"={ASM['terminal_roic']}", "roic_in", "Assumptions")
    panel("tim", "Gordon TV discount timing", f"={D['tim']}", "period", "DCF tab")
    panel("claims", "Net debt & other claims", f"=-SUM({D['claims_rng']})", "cr",
          "Debt + leases + minority + options + preferred + pension - cash - net non-operating investments  (Active bridge column)")
    panel("accr_on", _bs_label(ASM, "Balance-sheet accretion active? (1 = yes)", "FY-end accretion active? (1 = yes)"), f"={ASM['accr_on']}", "int", "Assumptions")
    panel("accr_years", "Accretion years  (1 - stub)", f"={ASM['accr_years']}", "num4", "Assumptions")
    panel("accf", _bs_label(ASM, "Balance-sheet accretion factor (base)", "FY-end accretion factor (base)"), f"={D['accf_a']}", "num4", "DCF tab bridge: (1 + Ke)^(1 - stub), 1.0 when inactive")
    panel("idiv", "Interim dividends (negative = deducted)", f"={D['idiv_a']}", "cr", "DCF tab bridge (actual or pro-rata)")
    panel("shares", "Basic shares (Cr)", f"={ASM['diluted_shares_cr']}", "num2", "Assumptions (pre ESOP dilution)")
    panel("esop_n", "ESOP options outstanding (Cr)", f"={ASM['esop_options_cr']}", "num3", "Assumptions (Treasury Stock Method)")
    panel("esop_k", "ESOP weighted-average strike (INR)", f"={ASM['esop_strike_price']}", "price", "Assumptions")
    panel("warr", "Warrants & convertibles (Cr)", f"={ASM['sb_warrants_convertibles_cr']}", "num3", "Assumptions (share bridge; added after the Treasury Stock Method)")
    panel("price", "Current share price", f"={ASM['current_price']}", "price", "Assumptions")
    panel("pvx", "PV of explicit FCFF (base)", f"={D['pvx_a']}", "cr", "DCF tab")
    panel("method", "Active terminal method", f"={ASM['terminal_method']}", None, "All grids and scenarios follow this")

    scale = {"type": "3_color_scale", "min_color": "#F8696B", "mid_color": "#FFEB84", "max_color": "#63BE7B"}
    ks = (-2, -1, 0, 1, 2)
    hdr_kw = dict(bold=True, bg_color="#E9E9ED")

    # ---- Grid headers -------------------------------------------------------- #
    g1 = prow[0] + 1
    bk.section(ws, g1, 1, last_c, "GRID 1  -  INTRINSIC VALUE PER SHARE (INR):  WACC  vs.  TERMINAL GROWTH   [one engine block per cell; Ke flexes with WACC]")
    bk.merge(ws, g1 + 1, 1, g1 + 1, last_c,
             "Each cell re-fades the Year 2-N growth path toward its g, re-solves the S2C fade for its own WACC / terminal ROIC and "
             "re-runs the NOL-aware projection; Ke inside the accretion factor moves 1:1 with the row's WACC.  Centre cell = base case.",
             "muted", italic=True, font_size=8)
    h1 = g1 + 2
    bk.put(ws, h1, 1, "WACC (down)  /  Terminal growth (across)", "hdr")
    for j, k in enumerate(ks):
        bk.put(ws, h1, 2 + j, f"={P['g']}+({k})*{ASM['g_step']}", None, "pct2", align="center", bottom=1, **hdr_kw)
    for i, k in enumerate(ks):
        bk.put(ws, h1 + 1 + i, 1, f"={P['wacc']}+({k})*{ASM['wacc_step']}", None, "pct2", align="right", right=1, **hdr_kw)

    g2 = h1 + 7
    bk.section(ws, g2, 1, last_c, "GRID 2  -  INTRINSIC VALUE PER SHARE (INR):  TARGET EBIT MARGIN  vs.  INITIAL REVENUE GROWTH")
    bk.merge(ws, g2 + 1, 1, g2 + 1, last_c,
             "Every cell is one live engine block (revenue, margin, NOL schedule, S2C fade, faded terminal ROIC, bridge, accretion, ESOP); "
             "the active terminal method applies.  Centre cell = base case.", "muted", italic=True, font_size=8)
    h2 = g2 + 2
    bk.put(ws, h2, 1, "Target EBIT margin (down)  /  Initial growth (across)", "hdr")
    for j, k in enumerate(ks):
        bk.put(ws, h2, 2 + j, f"={ASM['initial_rev_growth']}+({k})*{ASM['growth_step']}", None, "pct2", align="center", bottom=1, **hdr_kw)
    for i, k in enumerate(ks):
        bk.put(ws, h2 + 1 + i, 1, f"={ASM['target_ebit_margin']}+({k})*{ASM['margin_step']}", None, "pct2", align="right", right=1, **hdr_kw)

    g3 = h2 + 7
    bk.section(ws, g3, 1, last_c, "GRID 3  -  INTRINSIC VALUE PER SHARE (INR):  WACC  vs.  TERMINAL ROIC   [v3.0; Ke flexes with WACC]")
    bk.merge(ws, g3 + 1, 1, g3 + 1, last_c,
             "Terminal ROIC is pinned to each column (12 % / 15 % / 20 % / 25 % by default; levels on Assumptions) or, in the last "
             "column, to the row's own WACC (zero value creation in perpetuity).  The centre ROIC row is the Terminal-ROIC strip below.",
             "muted", italic=True, font_size=8)
    h3 = g3 + 2
    bk.put(ws, h3, 1, "WACC (down)  /  Terminal ROIC (across)", "hdr")
    for j in range(4):
        bk.put(ws, h3, 2 + j, f"={ASM[f'roic_grid_{j + 1}']}", None, "pct", align="center", bottom=1, **hdr_kw)
    bk.put(ws, h3, 6, "ROIC = WACC", None, None, align="center", bottom=1, **hdr_kw)
    for i, k in enumerate(ks):
        bk.put(ws, h3 + 1 + i, 1, f"={P['wacc']}+({k})*{ASM['wacc_step']}", None, "pct2", align="right", right=1, **hdr_kw)

    # ---- strip, scenarios, tornado shells ---------------------------------------- #
    st0 = h3 + 7
    SC = [("Bear", "Bear"), ("Base", "Base"), ("Bull", "Bull"), ("Shock", "Regulatory/Macro Shock")]
    sum_keys = [("g0", "Initial revenue growth", "pct2"), ("tgt", "Target EBIT margin", "pct2"),
                ("s2c", "Sales-to-capital ratio (start)", "x2"), ("gT", "Terminal growth", "pct2"), ("wacc", "WACC", "pct2"),
                ("ev", "Enterprise value (INR Cr)", "cr"), ("eq", "Equity value (INR Cr)", "cr"),
                ("px", "Implied share price (INR)", "price"), ("cur", "Current share price (INR)", "price"),
                ("up", "% upside / (downside)", "pct"), ("prob", "Scenario probability", "pct"),
                ("feas", "Valid scenario? (1 = yes)", "int")]
    s0 = st0 + 5
    sum_row = {k: s0 + 2 + i for i, (k, _, _) in enumerate(sum_keys)}
    pw_row = s0 + 2 + len(sum_keys)
    t0 = pw_row + 3
    TOR = ["wacc", "beta", "roic", "growth", "margin", "g", "haircut"]
    t_row = {k: t0 + 2 + i for i, k in enumerate(TOR)}

    # ---- guards (export-time snapshot vs live) + reverse DCF / Monte Carlo ----------------------- #
    a = res.assumptions
    wb = res.wacc_breakdown
    eb = res.equity_bridge
    guards = [
        ("Year-1 revenue growth", a.initial_rev_growth, ASM["initial_rev_growth"], "pct2"),
        ("Target EBIT margin", a.target_ebit_margin, ASM["target_ebit_margin"], "pct2"),
        ("Terminal growth (g)", a.terminal_growth, ASM["terminal_growth"], "pct2"),
        ("Terminal ROIC input", a.terminal_roic, ASM["terminal_roic"], "roic_in"),
        ("Sales-to-capital ratio", a.sales_to_capital_ratio, ASM["sales_to_capital_ratio"], "x2"),
        ("Levered beta used", wb["levered_beta"], W["beta"], "num3"),
        ("Clean risk-free rate (Rf)", wb["rf"], W["rf"], "pct2"),
        ("Exit EV/EBITDA multiple", a.exit_ev_ebitda_multiple, ASM["exit_ev_ebitda_multiple"], "mult"),
        ("Non-operating investments (INR Cr)", a.non_operating_investments_cr, ASM["non_operating_investments_cr"], "cr"),
        ("Minority interest deducted (INR Cr)", eb["less_minority_interest"], f"-{D['mi_a']}", "cr"),
    ]
    rd_rows = [("implied_rev_growth", "Year-1 revenue growth", ASM["initial_rev_growth"], "pct2"),
               ("implied_wacc", "WACC (discount rate that equates the model to the price)", W["wacc"], "pct2"),
               ("implied_equity_irr", "Implied equity IRR at the market price  (vs model Ke)", W["ke"], "pct2"),
               ("implied_terminal_roic", "Terminal ROIC", D["roic_used"], "pct2")]
    snap_info = _write_v2_block(bk, ws, res, t_row["haircut"] + 3, last_c,
                                {"model_value": ASM["initial_rev_growth"], "model_nf": "pct2", "price": P["price"],
                                 "px": D["px_a"], "guards": guards, "rd_rows": rd_rows,
                                 "latest_growth": (H.last("latgr") if H else ASM["initial_rev_growth"])})
    mc_end = snap_info["end"]
    g1r, g2r, g3r = h1 + 1, h2 + 1, h3 + 1
    rl = _write_live_reverse(
        bk, ws, mc_end, last_c, P["price"],
        [{"key": "implied_wacc", "label": "WACC the price implies", "x": _lrng(g1r, 1, g1r + 4, 1), "y": _lrng(g1r, 4, g1r + 4, 4),
          "n": 5, "up": False, "nf": "pct2"},
         {"key": "implied_rev_growth", "label": "Year-1 revenue growth the price implies", "x": _lrng(h2, 2, h2, 6),
          "y": _lrng(g2r + 2, 2, g2r + 2, 6), "n": 5, "up": True, "nf": "pct2"},
         {"key": "implied_terminal_roic", "label": "Terminal ROIC the price implies", "x": _lrng(h3, 2, h3, 5),
          "y": _lrng(g3r + 2, 2, g3r + 2, 5), "n": 4, "up": True, "nf": "pct2"}],
        [{"key": "implied_equity_irr", "label": "Implied equity IRR  (Ke moves 1:1 with the implied WACC)",
          "formula": lambda loc: f'=IF(ISNUMBER({loc["implied_wacc"]}),{P["ke"]}+({loc["implied_wacc"]}-{P["wacc"]}),"n/a")',
          "nf": "pct2", "note": "Ke + (implied WACC - base WACC): the grids flex Ke with WACC"}])
    mc_end = rl["end"]

    # ---- calculation engine: one full block per grid cell / scenario / tornado case ------------------------- #
    e0 = mc_end + 2
    bk.section(ws, e0, 1, last_c, "CALCULATION ENGINE  -  live full-projection blocks behind Grids 1-3 (75), the four scenarios and the tornado (12)  |  grouped and collapsed: unprotect the sheet (blank password) and click + to expand; every cell stays live")
    height = len(_SCEN_ROWS) + 2
    cursor = [e0 + 1]

    def new_block() -> dict[str, int]:
        rs = cursor[0]
        cursor[0] += height
        return {k: rs + i for i, k in enumerate(_SCEN_ROWS)}

    base_drv = {"g0": f"={ASM['initial_rev_growth']}", "tgt": f"={ASM['target_ebit_margin']}",
                "s2c": f"={ASM['sales_to_capital_ratio']}", "gT": f"={P['g']}", "wacc": f"={P['wacc']}", "ke": f"={P['ke']}",
                "roic": f"={P['roic']}"}
    flex_ke = lambda wc: f"={P['ke']}+({wc}-{P['wacc']})"       # noqa: E731
    D = dict(D)
    D["w_rng"] = _rng(S_DCF, R["s2cw"], cY(1), R["s2cw"], cY(n - 1))
    blk: dict[str, dict] = {"g1": {}, "g2": {}, "g3": {}, "scen": {}, "tor": {}}
    for i in range(5):
        for j in range(5):
            rows = new_block()
            blk["g1"][(i, j)] = rows
            wc = _a(h1 + 1 + i, 1)
            _write_case_block(bk, ws, f"GRID 1 ENGINE  -  WACC row {i + 1}, terminal-growth column {j + 1}", rows, ASM, W, D, P,
                              {**base_drv, "gT": f"={_a(h1, 2 + j)}", "wacc": f"={wc}", "ke": flex_ke(wc)})
    for i in range(5):
        for j in range(5):
            rows = new_block()
            blk["g2"][(i, j)] = rows
            _write_case_block(bk, ws, f"GRID 2 ENGINE  -  margin row {i + 1}, growth column {j + 1}", rows, ASM, W, D, P,
                              {**base_drv, "g0": f"={_a(h2, 2 + j)}", "tgt": f"={_a(h2 + 1 + i, 1)}"})
    for i in range(5):
        for j in range(5):
            rows = new_block()
            blk["g3"][(i, j)] = rows
            wc = _a(h3 + 1 + i, 1)
            roic_src = _a(h3, 2 + j) if j < 4 else wc
            _write_case_block(bk, ws, f"GRID 3 ENGINE  -  WACC row {i + 1}, terminal-ROIC column {j + 1}", rows, ASM, W, D, P,
                              {**base_drv, "wacc": f"={wc}", "ke": flex_ke(wc), "roic": f"=MAX({roic_src},0.0001)"})
    for sk, name in SC:
        rows = new_block()
        blk["scen"][sk] = rows
        sh = (lambda key, sk=sk: ASM[f"{sk}_{key}"]) if sk != "Base" else None
        gT_base = f"{ASM['terminal_growth']}+{sh('terminal_growth')}" if sh else ASM["terminal_growth"]
        wexpr = f"{W['wacc']}+{sh('wacc')}" if sh else W["wacc"]
        scen_drv = {
            "g0": f"={ASM['initial_rev_growth']}+{sh('initial_rev_growth')}" if sh else base_drv["g0"],
            "tgt": f"={ASM['target_ebit_margin']}+{sh('target_ebit_margin')}" if sh else base_drv["tgt"],
            "s2c": f"={ASM['sales_to_capital_ratio']}*{sh('sales_to_capital_mult')}" if sh else base_drv["s2c"],
            "gT": f"=MIN({gT_base},{W['rf']})", "wacc": f"={wexpr}",
            "ke": f"={W['ke']}+(({wexpr})-{W['wacc']})", "roic": base_drv["roic"]}
        _write_case_block(bk, ws, f"SCENARIO ENGINE  -  {name.upper()}", rows, ASM, W, D, P, scen_drv)
    # tornado cases (12 blocks, each exactly as dcf_engine.compute_tornado_sensitivity builds them)
    tw, tb = ASM["tor_wacc"], ASM["tor_beta"]
    dke = f"{tb}*{W['erp']}"
    tor_cases = {
        "wacc": [({"wacc": f"={P['wacc']}-{tw}", "ke": f"={P['ke']}+(({P['wacc']}-{tw})-{P['wacc']})"}),
                 ({"wacc": f"={P['wacc']}+{tw}", "ke": f"={P['ke']}+(({P['wacc']}+{tw})-{P['wacc']})"})],
        "beta": [({"wacc": f"={P['wacc']}-{W['wE']}*({dke})", "ke": f"={P['ke']}-({dke})"}),
                 ({"wacc": f"={P['wacc']}+{W['wE']}*({dke})", "ke": f"={P['ke']}+({dke})"})],
        "roic": [({"roic": f"={ASM['tor_roic_lo']}"}), ({"roic": f"={ASM['tor_roic_hi']}"})],
        "growth": [({"g0": f"={ASM['initial_rev_growth']}-{ASM['tor_growth']}"}),
                   ({"g0": f"={ASM['initial_rev_growth']}+{ASM['tor_growth']}"})],
        "margin": [({"tgt": f"={ASM['target_ebit_margin']}-{ASM['tor_margin']}"}),
                   ({"tgt": f"={ASM['target_ebit_margin']}+{ASM['tor_margin']}"})],
        "g": [({"gT": f"={P['g']}-{ASM['tor_g']}"}), ({"gT": f"=MIN({P['g']}+{ASM['tor_g']},{W['rf']})"})],
    }
    for key, pair in tor_cases.items():
        blk["tor"][key] = []
        for side, over in zip(("low", "high"), pair):
            rows = new_block()
            blk["tor"][key].append(rows)
            _write_case_block(bk, ws, f"TORNADO ENGINE  -  {key.upper()} ({side})", rows, ASM, W, D, P, {**base_drv, **over})
    last_row = cursor[0]

    # ---- grid cells ------------------------------------------------------------------------------------------ #
    hi_fmt = {"align": "center", "bold": True, "border": 2, "border_color": OBSIDIAN}
    cell_fmt = lambda i, j: hi_fmt if (i == 2 and j == 2) else {"align": "center"}   # noqa: E731

    def grid_cell(rows: dict[str, int]) -> str:
        return f'=IF({_a(rows["feas"], 2)}=1,{_a(rows["px"], 2)},"n/a")'

    for key, hr in (("g1", h1), ("g2", h2), ("g3", h3)):
        for i in range(5):
            for j in range(5):
                bk.put(ws, hr + 1 + i, 2 + j, grid_cell(blk[key][(i, j)]), None, "price", **cell_fmt(i, j))
        ws.conditional_format(hr + 1, 2, hr + 5, 6, scale)
    G1, G2, G3 = (h1 + 1, 2, h1 + 5, 6), (h2 + 1, 2, h2 + 5, 6), (h3 + 1, 2, h3 + 5, 6)

    # ---- Terminal ROIC strip (centre row of Grid 3) --------------------------------------------------------------------- #
    bk.section(ws, st0, 1, last_c, "TERMINAL ROIC STRIP  -  intrinsic value per share at the base WACC (centre row of Grid 3)")
    bk.header_cells(ws, st0 + 1, 1, ["Terminal ROIC", "12%", "15%", "20%", "25%", "WACC"])
    for j in range(5):
        bk.put(ws, st0 + 1, 2 + j, (f"={_a(h3, 2 + j)}" if j < 4 else "ROIC = WACC"), "hdr", "pct", align="center")
    bk.put(ws, st0 + 2, 1, "Intrinsic value per share (INR)", "label", indent=1, bold=True)
    for j in range(5):
        bk.put(ws, st0 + 2, 2 + j, f"={_a(h3 + 3, 2 + j)}", None, "price", bold=True, align="center", bg_color=CARD_BG)
    bk.put(ws, st0 + 3, 1, "vs base-case intrinsic value", "label", indent=1)
    for j in range(5):
        bk.put(ws, st0 + 3, 2 + j, f'=IF(ISNUMBER({_a(st0 + 2, 2 + j)}),{_a(st0 + 2, 2 + j)}/{D["px_a"]}-1,"n/a")', None, "pct",
                align="center")
    strip_refs = {lab: _ref(S_SEN, st0 + 2, 2 + j) for j, lab in enumerate(("12%", "15%", "20%", "25%", "WACC"))}

    # ---- scenario table ---------------------------------------------------------------------------------------------------- #
    bk.section(ws, s0, 1, last_c, "BEAR / BASE / BULL / REGULATORY-MACRO SHOCK  +  PROBABILITY-WEIGHTED VALUE  (live; shocks and weights set on Assumptions)")
    bk.header_cells(ws, s0 + 1, 1, ["Metric", "Bear", "Base", "Bull", "Reg./Macro Shock"])
    refs: dict[str, dict[str, str]] = {}
    for ci, (sk, name) in enumerate(SC):
        rows = blk["scen"][sk]
        refs[name] = {}
        src = {k: _a(rows[k], 2) for k in ("g0", "tgt", "s2c", "gT", "wacc", "ev", "eq", "px", "up", "feas")}
        src["cur"] = P["price"]
        src["prob"] = ASM[f"prob_{sk}"]
        for key, label, nf in sum_keys:
            bold = key in ("px", "up", "ev")
            extra = {"bold": bold, "align": "right"}
            if key in ("px", "up"):
                extra["bg_color"] = CARD_BG
            bk.put(ws, sum_row[key], 2 + ci, f"={src[key]}", None, nf, **extra)
            refs[name][key] = _ref(S_SEN, sum_row[key], 2 + ci)
    for key, label, nf in sum_keys:
        bk.put(ws, sum_row[key], 1, label, "label", indent=1, bold=key in ("px", "up", "ev"))
    num = "+".join(f"{_a(sum_row['prob'], 2 + c)}*{_a(sum_row['feas'], 2 + c)}*{_a(sum_row['px'], 2 + c)}" for c in range(4))
    den = "+".join(f"{_a(sum_row['prob'], 2 + c)}*{_a(sum_row['feas'], 2 + c)}" for c in range(4))
    bk.put(ws, pw_row, 1, "PROBABILITY-WEIGHTED INTRINSIC VALUE (INR / share)", "label", indent=1, bold=True)
    bk.put(ws, pw_row, 2, f'=IF(({den})>0,({num})/({den}),"n/a")', None, "price", bold=True, align="right", bg_color=CARD_BG)
    bk.put(ws, pw_row + 1, 1, "Probability-weighted value vs current price", "label", indent=1)
    bk.put(ws, pw_row + 1, 2, f'=IF(AND(ISNUMBER({_a(pw_row, 2)}),{P["price"]}>0),{_a(pw_row, 2)}/{P["price"]}-1,"n/a")', None, "pct",
           align="right")
    bk.merge(ws, sum_row["g0"], 7, sum_row["up"], last_c,
             "Scenario shocks apply to initial growth, target margin, sales-to-capital (start of the fade), terminal growth (capped at the "
             "clean Rf) and WACC; each shock also moves Ke inside the accretion factor.  Weights are renormalised over valid scenarios "
             "(an infeasible Gordon cell is dropped), exactly as compute_probability_weighted_price does.  The Base column ties to the DCF tab.",
             "muted", italic=True, font_size=8, text_wrap=True, valign="top")
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    ws.conditional_format(sum_row["up"], 2, sum_row["up"], 5, {"type": "cell", "criteria": ">", "value": 0, "format": good})
    ws.conditional_format(sum_row["up"], 2, sum_row["up"], 5, {"type": "cell", "criteria": "<", "value": 0, "format": bad})

    # ---- tornado table ---------------------------------------------------------------------------------------------------------- #
    bk.section(ws, t0, 1, last_c, "TORNADO  -  ONE-WAY SENSITIVITY OF INTRINSIC VALUE PER SHARE (INR; ranges set on Assumptions)")
    bk.header_cells(ws, t0 + 1, 1, ["Driver", "Low input", "High input", "Price @ low", "Price @ high", "Downside vs base",
                                    "Upside vs base", "Swing", "Rank"])
    b0 = D["px_a"]
    w0, ke0, b_lev = P["wacc"], P["ke"], W["beta"]
    px_of = lambda rows: f'IF({_a(rows["feas"], 2)}=1,{_a(rows["px"], 2)},"n/a")'    # noqa: E731
    lab_in = {"wacc": (f"={w0}-{tw}", f"={w0}+{tw}", "pct2", "WACC +/-"),
              "beta": (f"={b_lev}-{tb}", f"={b_lev}+{tb}", "num3", "Operating beta +/-"),
              "roic": (f"={ASM['tor_roic_lo']}", f"={ASM['tor_roic_hi']}", "pct", "Terminal ROIC"),
              "growth": (f"={ASM['initial_rev_growth']}-{ASM['tor_growth']}", f"={ASM['initial_rev_growth']}+{ASM['tor_growth']}", "pct2",
                         "Year-1 growth +/-"),
              "margin": (f"={ASM['target_ebit_margin']}-{ASM['tor_margin']}", f"={ASM['target_ebit_margin']}+{ASM['tor_margin']}", "pct2",
                         "Target margin +/-"),
              "g": (f"={P['g']}-{ASM['tor_g']}", f"=MIN({P['g']}+{ASM['tor_g']},{W['rf']})", "pct2", "Terminal g +/-"),
              "haircut": (f"={ASM['tor_hc_lo']}", f"={ASM['tor_hc_hi']}", "pct", "Non-op investments haircut")}
    for key in TOR:
        r = t_row[key]
        lo_f, hi_f, nf, lab = lab_in[key]
        bk.put(ws, r, 1, lab, "label", indent=1, bold=True)
        bk.put(ws, r, 2, lo_f, None, nf, align="right")
        bk.put(ws, r, 3, hi_f, None, nf, align="right")
        if key != "haircut":
            lo_b, hi_b = blk["tor"][key]
            bk.put(ws, r, 4, "=" + px_of(lo_b), None, "price", align="right")
            bk.put(ws, r, 5, "=" + px_of(hi_b), None, "price", align="right")
        else:
            for col, hc in ((4, _a(r, 2)), (5, _a(r, 3))):
                eq = f"(({D['eqfy_a']}-{D['nonop_a']}+{D['nogross_a']}*(1-{hc}))*{P['accf']}+{P['idiv']})"
                bk.put(ws, r, col, f"=IF({P['shares']}>0,{_tsm_px(eq + '/' + P['shares'], P['shares'], P['esop_n'], P['esop_k'], P['warr'])},0)",
                       None, "price", align="right")
        lo_c, hi_c = _a(r, 4), _a(r, 5)
        bk.put(ws, r, 6, f"=MIN({lo_c},{hi_c})-{b0}", None, '#,##0.00;(#,##0.00);"-"', align="right")
        bk.put(ws, r, 7, f"=MAX({lo_c},{hi_c})-{b0}", None, '#,##0.00;(#,##0.00);"-"', align="right")
        bk.put(ws, r, 8, f"={_a(r, 7)}-{_a(r, 6)}", None, "price", align="right", bold=True)
    swing_rng = _lrng(t_row["wacc"], 8, t_row["haircut"], 8)
    for key in TOR:
        r = t_row[key]
        bk.put(ws, r, 9, f"=SUMPRODUCT(({swing_rng}>{_a(r, 8)})*1)+1", None, "int", align="center")
    bk.merge(ws, t0 + 2, 10, t0 + 2 + len(TOR) - 1, last_c,
             "Each end of every driver is one live engine block (WACC and beta cases also move Ke inside the accretion factor; the beta "
             "case shifts WACC by equity weight x beta delta x ERP).  The haircut case is closed-form on the base bridge.  Rank 1 = "
             "largest swing; ties with dcf_engine.compute_tornado_sensitivity.", "muted", font_size=8, text_wrap=True, valign="top")
    tor_chart_rows = (t_row["wacc"], t_row["haircut"])

    for r in range(e0 + 1, last_row):
        ws.set_row(r, None, None, {"level": 1, "hidden": True})
    ws.set_row(e0, None, None, {"collapsed": True})
    ws.outline_settings(True, False, True, False)
    bk.attrib(ws, last_row + 1, 1, last_c)
    ws.freeze_panes(3, 2)
    return {"refs": refs, "G1": G1, "G2": G2, "G3": G3, "P": P, "strip": strip_refs, "t_row": t_row,
            "tor_rows": tor_chart_rows, "pw": _ref(S_SEN, pw_row, 2), "sum_row": sum_row, "snap": snap_info, "rd_live": rl["refs"],
            "scen_names": [name for _, name in SC]}


def _write_case_block(bk: _Book, ws, title: str, rows: dict[str, int], ASM: dict[str, str], W: dict[str, str],
                      D: dict[str, Any], P: dict[str, str], drv: dict[str, str]) -> None:
    """One live engine block (grid cell / scenario / tornado case) laid out on DCF-aligned columns.

    ``drv`` supplies the driver formulas (``g0, tgt, s2c, gT, wacc, ke, roic``); everything else mirrors
    ``dcf_engine.project_explicit_fcff`` (incl. the unrolled S2C-fade solver) + ``compute_terminal_value`` +
    ``compute_equity_bridge`` exactly.  ``ke`` is the cost of equity inside the accretion factor (it flexes with WACC).
    """
    n, cY, cT, R = D["n"], D["cY"], D["cT"], D["R"]
    cN = cT + 1
    A = lambda k: _a(rows[k], 2)                    # noqa: E731  driver / summary value (col C)
    rel = lambda k, c: _a(rows[k], c, False, False)  # noqa: E731
    bk.merge(ws, rows["title"], 1, rows["title"], cN, title, "hdr", bold=True, bg_color=OBSIDIAN_2, indent=1)
    bk.put(ws, rows["hdr"], 1, "INR Crore unless stated", "hdr")
    bk.put(ws, rows["hdr"], 2, "Base / value", "hdr", align="center")
    for t in range(1, n + 1):
        bk.put(ws, rows["hdr"], cY(t), f"Year {t}", "hdr", align="center")
    bk.put(ws, rows["hdr"], cT, "Terminal", "hdr", align="center")
    bk.put(ws, rows["t"], 1, "Forecast year index (t)", "label", indent=1, italic=True)
    for t in range(1, n + 1):
        bk.put(ws, rows["t"], cY(t), f"={D['cell']('t', cY(t))}", None, "int", align="center")

    def drive(key: str, label: str, formula: str, nf: str) -> None:
        bk.put(ws, rows[key], 1, label, "label", indent=1)
        bk.put(ws, rows[key], 2, formula, None, nf, align="right", bold=True)

    drive("g0", "Initial revenue growth", drv["g0"], "pct2")
    drive("tgt", "Target EBIT margin", drv["tgt"], "pct2")
    drive("s2c", "Sales-to-capital ratio (start)", drv["s2c"], "x2")
    drive("gT", "Terminal growth", drv["gT"], "pct2")
    drive("wacc", "WACC", drv["wacc"], "pct2")
    drive("ke", "Cost of equity inside the accretion factor (flexes with WACC)", drv["ke"], "pct2")
    drive("roic_in", "Terminal ROIC input (0 = faded)", drv["roic"], "roic_in")
    drive("ic0", "Base invested capital (ex non-operating investments)",
          f"=IF({D['cap_pre']}>0,{D['cap_pre']},{D['fy_rev']}/{A('s2c')})", "cr")

    labels = {"g": "Revenue growth %", "rev": "Revenue", "m": "EBIT margin %", "ebit": "EBIT", "nols": "NOL opening balance",
              "nolu": "NOL utilised", "txe": "Taxable EBIT", "nole": "NOL closing balance", "nopat": "NOPAT",
              "drev": "Incremental revenue MAX(0, dRev)", "s2cu": "Sales-to-capital used", "reinv": "Reinvestment",
              "fcff": "FCFF (stub-adjusted)", "df": "Discount factor", "pv": "PV of FCFF", "ic": "Invested capital (end of period)",
              "roic": "ROIC %"}
    for key, lab in labels.items():
        bk.put(ws, rows[key], 1, lab, "label", indent=1)
    Nref, conv = ASM["forecast_years"], ASM["margin_convergence_year"]
    nol_on, nol_open = ASM["use_nol_carryforward"], ASM["nol_opening_balance_cr"]
    bk.put(ws, rows["rev"], 2, f"={D['base_rev']}", None, "cr", align="right")
    bk.put(ws, rows["m"], 2, f"={D['base_m']}", None, "pct", align="right")
    bk.put(ws, rows["ic"], 2, f"={A('ic0')}", None, "cr", align="right")
    cn = cY(n)
    # ---- S2C fade solver (before the reinvestment rows that consume it) ---------------------------- #
    sv = _write_s2c_solver(bk, ws, rows["sv_hdr"], 1, {
        "wacc": A("wacc"), "roic_in": A("roic_in"), "cap": ASM["terminal_roic_cap"], "wt": ASM["terminal_roic_fade"],
        "tax_m": ASM["marginal_tax_rate"], "tgt": A("tgt"), "s": A("s2c"), "c0": A("ic0"),
        "nopat_n": _a(rows["nopat"], cn), "drev": _lrng(rows["drev"], cY(1), rows["drev"], cY(n - 1)),
        "w": D["w_rng"], "fade_on": ASM["fade_s2c_to_terminal"], "bu": ASM["use_bottom_up_ib"],
        "smin": ASM["s2c_min"], "smax": ASM["s2c_max"], "tol": ASM["s2c_tol"]})
    tgt_eff = sv["tgt_eff"]
    for t in range(1, n + 1):
        c, p = cY(t), cY(t) - 1
        tc = _a(rows["t"], c, True, False)
        tax = _ref(S_DCF, R["tax"], c)
        per = _ref(S_DCF, R["per"], c)
        put = lambda key, f, nf, **kw: bk.put(ws, rows[key], c, f, None, nf, align="right", **kw)  # noqa: E731
        put("g", f"={A('g0')}+({A('gT')}-{A('g0')})*({tc}-1)/MAX({Nref}-1,1)", "pct")
        put("rev", f"={rel('rev', p)}*(1+{rel('g', c)})", "cr")
        put("m", f"={A('m')}+({A('tgt')}-{A('m')})*MIN({tc}/MAX({conv},1),1)", "pct")
        put("ebit", f"={rel('rev', c)}*{rel('m', c)}", "cr")
        put("nols", f"=IF({nol_on}=1,{nol_open},0)" if t == 1 else f"={rel('nole', p)}", "cr")
        put("nolu", f"=IF({nol_on}=1,MIN({rel('nols', c)},MAX({rel('ebit', c)},0)),0)", "cr")
        put("txe", f"=MAX({rel('ebit', c)},0)-{rel('nolu', c)}", "cr")
        put("nole", f"=IF({nol_on}=1,{rel('nols', c)}-{rel('nolu', c)}+MAX(-{rel('ebit', c)},0),0)", "cr")
        put("nopat", f"={rel('ebit', c)}-{rel('txe', c)}*{tax}", "cr")
        put("drev", f"=MAX({rel('rev', c)}-{rel('rev', p)},0)", "cr")
        put("s2cu", f"={A('s2c')}+({tgt_eff}-{A('s2c')})*{_ref(S_DCF, R['s2cw'], c)}", "x2")
        put("reinv", "=" + _reinv_expr(ASM, rel("rev", c), rel("rev", p), rel("s2cu", c), D["da"]), "cr")
        put("fcff", f"=({rel('nopat', c)}-{rel('reinv', c)})*{_ref(S_DCF, R['frac'], c)}", "cr")
        put("df", f"=1/(1+{A('wacc')})^{per}", "df")
        put("pv", f"={rel('fcff', c)}*{rel('df', c)}", "cr", bold=True)
        put("ic", f"={rel('ic', p)}+{rel('reinv', c)}", "cr")
        put("roic", f'=IF({rel("ic", p)}>0,{rel("nopat", c)}/{rel("ic", p)},"n/a")', "pct")
    taxT, perT = _ref(S_DCF, R["tax"], cT), _ref(S_DCF, R["per"], cT)
    put = lambda key, f, nf: bk.put(ws, rows[key], cT, f, None, nf, align="right")  # noqa: E731
    put("g", f"={A('gT')}", "pct")
    put("rev", f"={rel('rev', cn)}*(1+{rel('g', cT)})", "cr")
    put("m", f"={rel('m', cn)}", "pct")
    put("ebit", f"={rel('rev', cT)}*{rel('m', cT)}", "cr")
    put("nopat", f"={rel('ebit', cT)}-MAX({rel('ebit', cT)},0)*{taxT}", "cr")
    put("reinv", f"={rel('nopat', cT)}*{A('rr')}", "cr")
    put("fcff", f"={rel('nopat', cT)}-{rel('reinv', cT)}", "cr")
    put("df", f"=1/(1+{A('wacc')})^{perT}", "df")

    mult, method = ASM["exit_ev_ebitda_multiple"], ASM["terminal_method"]
    wt, cap = ASM["terminal_roic_fade"], ASM["terminal_roic_cap"]
    rN = rel("roic", cn)
    summ = [
        ("roicT", "Terminal ROIC used (faded unless overridden)",
         f"=IF({A('roic_in')}>0,{A('roic_in')},MIN({cap},MAX({A('wacc')},{wt}*{A('wacc')}+(1-{wt})*IF(ISNUMBER({rN}),{rN},{A('wacc')}))))",
         "pct2"),
        ("rr", "Terminal reinvestment rate (g / ROIC)", f"=IF({A('roicT')}>0,{A('gT')}/{A('roicT')},0)", "pct2"),
        ("tv_g", "Gordon terminal value",
         f"=IF({A('wacc')}>{A('gT')},{rel('nopat', cT)}*(1-{A('rr')})/({A('wacc')}-{A('gT')}),0)", "cr"),
        ("pv_g", "PV of Gordon TV", f"={A('tv_g')}*{rel('df', cT)}", "cr"),
        ("ebitda", "EBITDA (Year N)", f"={rel('rev', cn)}*({rel('m', cn)}+{D['da']})", "cr"),
        ("tv_e", "Exit-multiple terminal value", f"={A('ebitda')}*{mult}", "cr"),
        ("pv_e", "PV of exit TV", f"={A('tv_e')}/(1+{A('wacc')})^{D['etim']}", "cr"),
        ("pvtv", "PV of terminal value (active method)", f'=IF({method}="gordon",{A("pv_g")},{A("pv_e")})', "cr"),
        ("pvx", "PV of explicit FCFF", f"=SUM({_lrng(rows['pv'], cY(1), rows['pv'], cY(n))})", "cr"),
        ("ev", "Enterprise value", f"={A('pvx')}+{A('pvtv')}", "cr"),
        ("eqfy", _bs_label(ASM, "Equity value at balance-sheet date", "Equity value at fiscal year-end"), f"={A('ev')}-{P['claims']}", "cr"),
        ("accf", _bs_label(ASM, "Balance-sheet accretion factor, Ke flexed with WACC",
                          "Accretion factor (1 + Ke)^(1 - stub), Ke flexed with WACC"),
         f"=IF({P['accr_on']}=1,(1+{A('ke')})^{P['accr_years']},1)", "num4"),
        ("eq", "Equity value (at valuation date)", f"={A('eqfy')}*{A('accf')}+{P['idiv']}", "cr"),
        ("px", "Implied share price (INR)",
         f"=IF({P['shares']}>0,{_tsm_px(A('eq') + '/' + P['shares'], P['shares'], P['esop_n'], P['esop_k'], P['warr'])},0)", "price"),
        ("up", "% upside / (downside)", f"=IF({P['price']}>0,{A('px')}/{P['price']}-1,0)", "pct"),
        ("feas", "Valid cell?  (1 = Gordon TV defined or exit method)",
         f'=IF(OR({method}<>"gordon",{A("wacc")}>{A("gT")}),1,0)', "int"),
    ]
    for key, label, formula, nf in summ:
        bold = key in ("ev", "eq", "px", "up")
        bk.put(ws, rows[key], 1, label, "label", indent=1, bold=bold)
        bk.put(ws, rows[key], 2, formula, None, nf, align="right", bold=bold)


# --------------------------------------------------------------------------- #
# Tab 7: Model Governance & Audit
# --------------------------------------------------------------------------- #
def _build_audit(bk: _Book, res: DCFResult, ASM: dict[str, str], H: _Hist, W: dict[str, str],
                 D: dict[str, Any]) -> dict[str, str]:
    """Write the governance tab; return refs (overall status etc.)."""
    ws = bk.ws[S_AUD]
    for c, w in ((0, 2), (1, 5), (2, 44), (3, 17), (4, 17), (5, 12), (6, 104)):
        ws.set_column(c, c, w)
    bk.title(ws, 0, 1, 6, "MODEL GOVERNANCE & AUDIT  |  AUTOMATED VALUATION GOVERNANCE")
    bk.merge(ws, 1, 1, 1, 6,
             f"Every status is a live IF() formula on the model's current outputs (all {len(_gov_checks(res, bk.truth))} engine checks exported 1-to-1); "
             "thresholds are editable (blue) in the parameter table below.  PASS = consistent with the valuation framework, WARN = review, FAIL = invalid.",
             "muted", italic=True, font_size=9)
    bk.header_cells(ws, 3, 1, ["#", "Check", "Live value", "Key threshold", "Status", "Rule / explanation"])
    ws.freeze_panes(4, 0)

    checks = _gov_checks(res, bk.truth)             #: every engine governance check (incl. those appended after #23), in engine order
    n_checks = len(checks)
    first = 4
    prm0 = first + n_checks + 14         # parameter table start (after summary + PDF-sync block)
    keys = ["tv_cap", "roic_lo", "roic_warn", "roic_cap", "mult_lo", "mult_hi", "icr_warn", "spread_min",
            "margin_tol", "sc_ratio", "sector_sc", "other_inc", "mi_leak", "dual_tv",
            "peer_ev_lo", "peer_ev_hi", "peer_pe_lo", "peer_pe_hi", "peer_pb_lo", "peer_pb_hi",
            "sotp_pct", "is_cong", "sc_lo", "sector_margin", "growth_tol", "macro_days", "beta_se", "beta_r2", "cliff",
            "nci_frac", "debt_mult", "debt_min"]
    PR = {k: _a(prm0 + 2 + i, 3) for i, k in enumerate(keys)}

    bench = get_sector_benchmarks(res.company.sector)
    bands = get_sector_multiples(_sector_label(res.company))
    st = lambda r: _a(r, 5, False, False)      # noqa: E731
    X = D
    hist_best = H.last("ebit_m_best")
    is_conv = getattr(res, "model_type", "") == "convergence_fcff"

    def row(i: int, name: str, desc: str, val: str | None, vnf: str | None, thr: str | None, tnf: str | None,
            status: str, rule: str) -> None:
        r = first + i
        bk.put(ws, r, 1, i + 1, "label", "int", align="center")
        bk.put(ws, r, 2, name, "label", bold=True)
        if val is not None:
            bk.put(ws, r, 3, val, None, vnf, align="right")
        if thr is not None:
            bk.put(ws, r, 4, thr, None, tnf, align="right")
        if status.startswith("="):
            bk.put(ws, r, 5, status.replace("{v}", _a(r, 3, False, False)).replace("{t}", _a(r, 4, False, False)),
                   None, None, bold=True, align="center")
        else:      # static engine snapshot for an unknown (future) check
            bk.put(ws, r, 5, status, "input", None, bold=True, align="center")
        bk.put(ws, r, 6, (f"Live value: {desc}.  " if desc else "") + rule, "muted", font_size=9, text_wrap=True)
        ws.set_row(r, 30)

    ebit_l, ebt_l, int_l, ni_l, tax_l = (H.last(k) for k in ("ebit", "ebt", "int", "ni", "tax"))
    ebitda_l, eq_l = H.last("ebitda"), H.last("eq")
    capex_rng, rev_rng = H.rng("capex"), H.rng("rev")
    mi_used = _mi_used_expr(ASM, H)
    shares, px_a, ev_a = ASM["diluted_shares_cr"], X["px_a"], X["ev_a"]
    roic_in = ASM["terminal_roic"]
    ebitda_d, ni_d = ebitda_l, ni_l
    if "ttm_mem_ebitda" in H.rows:
        ebitda_d = _ttm_pick(ASM, H.last("ttm_mem_ebitda"), ebitda_l)
        ni_d = _ttm_pick(ASM, H.last("ttm_mem_ni"), ni_l)
    peer_rule = ("Relative-valuation cross-check: an intrinsic value far outside the sector's normal trading band needs "
                 "an explicit, defensible reason.  WARN when outside the band (parameter table) or not meaningful.")

    # name (exactly as result.audit_checks) -> (live-value description, value, value fmt, threshold, threshold fmt, status, rule)
    specs: dict[str, tuple] = {
        "Terminal growth <= clean risk-free rate": (
            "terminal growth g vs clean INR risk-free rate", f"={ASM['terminal_growth']}", "pct2", f"={W['rf']}", "pct2",
            '=IF({v}<={t}+0.000000001,"PASS","FAIL")',
            "A stable-growth rate cannot exceed the risk-free rate (the economy-wide growth cap).  "
            "PASS if g <= clean Rf, otherwise FAIL."),
        "Terminal ROIC vs WACC": (
            "terminal ROIC - WACC", f"={X['roic_used']}-{W['wacc']}", "pct2", f"={PR['roic_warn']}", "pct2",
            f'=IF({X["roic_used"]}>{PR["roic_cap"]}+0.000000001,"FAIL",IF({{v}}<{PR["roic_lo"]},"WARN",'
            f'IF({roic_in}>0,IF({{v}}>{PR["roic_warn"]},"WARN","PASS"),'
            f'IF({X["roic_used"]}>={PR["roic_cap"]}-0.000000001,"WARN","PASS"))))',
            "v2.1 faded ROIC may exceed WACC by construction: PASS unless pinned at the cap (WARN); any ROIC above the cap "
            "is FAIL; a user-entered ROIC is WARN when it exceeds WACC by more than the warn spread; WARN if ROIC < WACC."),
        "Terminal value share of EV": (
            "terminal value % of enterprise value", f"={X['tvpct_a']}", "pct", f"={PR['tv_cap']}", "pct",
            f'=IF({X["ev_a"]}<=0,"FAIL",IF({{v}}>1,"FAIL",IF({{v}}>{PR["tv_cap"]},"WARN","PASS")))',
            "A terminal value above ~80 % of EV signals over-reliance on perpetuity assumptions.  "
            "PASS <= cap, WARN above the cap, FAIL if explicit cash flows are negative or EV <= 0."),
        "Implied exit EV/EBITDA": (
            "implied exit EV/EBITDA from the Gordon TV", f"={X['impl']}", "mult", f"={PR['mult_hi']}", "mult",
            f'=IF(NOT(ISNUMBER({{v}})),"FAIL",IF({{v}}<=0,"FAIL",IF(AND({{v}}>={PR["mult_lo"]},{{v}}<={PR["mult_hi"]}),"PASS","WARN")))',
            "Cross-check the Gordon TV against the pricing multiple it implies.  PASS inside the sane band "
            "(lower / upper bound in the parameter table), WARN outside, FAIL if undefined."),
        "Interest coverage / distress": (
            "interest coverage ratio (EBIT / interest)", f"={W['icr']}", "icr", f"={PR['icr_warn']}", "x2",
            f'=IF({{v}}<0,"FAIL",IF({{v}}<{PR["icr_warn"]},"WARN","PASS"))',
            "Synthetic ratings come from EBIT / interest.  ICR < 1.5 indicates distress risk embedded in the cost of "
            "debt; negative EBIT coverage is FAIL."),
        "WACC minus terminal growth": (
            "WACC - terminal growth", f"={X['spread']}", "pct2", f"={PR['spread_min']}", "pct2",
            '=IF({v}<=0,"FAIL",IF({v}<{t},"WARN","PASS"))',
            "A thin WACC - g spread makes the Gordon TV explode; avoid WACC ~ g.  FAIL if WACC <= g."),
        "Equity value positive": (
            "equity value (INR Cr)", f"={X['eq_a']}", "cr", "=0", "cr", '=IF({v}>{t},"PASS","FAIL")',
            "Limited liability: equity cannot be worth less than zero."),
        "Target margin vs history": (
            ("target EBIT margin vs sector benchmark (convergence model)" if is_conv else
             "target EBIT margin vs best CLEANED historical margin"), f"={ASM['target_ebit_margin']}", "pct2",
            (f"={PR['sector_margin']}" if is_conv else f"={hist_best}"), "pct2",
            ('=IF(ABS({v}-{t})>0.05,"WARN","PASS")' if is_conv else
             f'=IF(AND(ISNUMBER({{t}}),{{v}}>{{t}}+{PR["margin_tol"]}),"WARN","PASS")'),
            "Margin-convergence targets must be defensible against cleaned history (anomalous years excluded) and the sector.  "
            "WARN if the target exceeds the best clean historical margin by more than the 250 bp tolerance (convergence model: "
            "WARN if more than 5 pts from the sector benchmark)."),
        "Sales-to-capital vs sector": (
            "sales-to-capital / sector benchmark (ratio)", f"={ASM['sales_to_capital_ratio']}/{PR['sector_sc']}", "x2",
            f"={PR['sc_ratio']}", "x2", f'=IF(OR({{v}}>{{t}},{{v}}<{PR["sc_lo"]}),"WARN","PASS")',
            "Reinvestment efficiency should be consistent with industry capital intensity.  WARN if the company ratio "
            "is more than 2x above or more than 3x below the sector benchmark."),
        "Peer check: implied EV/EBITDA": (
            "active EV / EBITDA (TTM when anchored)", f"=IF(AND({ebitda_d}>0,{ev_a}>0),{ev_a}/({ebitda_d}),0)", "mult",
            f"={PR['peer_ev_hi']}", "mult",
            f'=IF(OR({ebitda_d}<=0,{ev_a}<=0),"WARN",IF(OR({{v}}<{PR["peer_ev_lo"]},{{v}}>{PR["peer_ev_hi"]}),"WARN","PASS"))',
            peer_rule),
        "Peer check: implied P/E": (
            "intrinsic price / EPS (TTM when anchored and reported)",
            f"=IF(AND({shares}>0,{ni_d}>0),{px_a}/(({ni_d})/{shares}),0)", "mult",
            f"={PR['peer_pe_hi']}", "mult",
            f'=IF(OR({shares}<=0,{ni_d}<=0),"WARN",IF(OR({{v}}<{PR["peer_pe_lo"]},{{v}}>{PR["peer_pe_hi"]}),"WARN","PASS"))',
            peer_rule),
        "Peer check: implied P/B": (
            "intrinsic price / latest book value per share",
            f"=IF(AND({shares}>0,{eq_l}>0),{px_a}/({eq_l}/{shares}),0)", "mult", f"={PR['peer_pb_hi']}", "mult",
            f'=IF(OR({shares}<=0,{eq_l}<=0),"WARN",IF(OR({{v}}<{PR["peer_pb_lo"]},{{v}}>{PR["peer_pb_hi"]}),"WARN","PASS"))',
            peer_rule),
        "ESOP dilution counted once": (
            "ESOP options outstanding (Cr)", f"={ASM['esop_options_cr']}", "num3", "=0", "num3",
            f'=IF(AND({ASM["esop_options_cr"]}>0,{ASM["employee_option_value_cr"]}>0),"WARN","PASS")',
            "Count each option once: dilute the share count (Treasury Stock Method) OR deduct an option value, not both.  "
            "WARN when both the option count and an option value are set."),
        "Historical CapEx Integrity": (
            "years with CapEx <= 0 and revenue > 0", f"=SUMPRODUCT(({rev_rng}>0)*({capex_rng}<=0))", "int", "=0", "int",
            '=IF({v}>{t},"WARN","PASS")',
            "Demerger / disposal artifacts or missing data make historical reinvestment unobservable; those years are "
            "excluded from the incremental sales-to-capital estimate.  WARN if any year has capex <= 0 with positive revenue."),
        "Non-Op Investments Omission": (
            "other income / EBIT", f"=IF({ebit_l}>0,({ebt_l}-{ebit_l}+{int_l})/{ebit_l},0)", "pct", f"={PR['other_inc']}", "pct",
            f'=IF(AND({ebit_l}>0,{{v}}>{{t}},{ASM["non_operating_investments_cr"]}=0),"FAIL","PASS")',
            "Investment income sits outside EBIT, so the investments that earn it must be added to equity value.  FAIL when "
            "other income exceeds the threshold share of EBIT while non-operating investments are zero."),
        "Minority Interest Omission": (
            "(EBT - Tax - NI) / NI", f"=IF({ni_l}>0,({ebt_l}-{tax_l}-{ni_l})/{ni_l},0)", "pct", f"={PR['mi_leak']}", "pct",
            f'=IF(AND({ni_l}>0,{{v}}>{{t}},{mi_used}=0),"WARN","PASS")',
            "Consolidated EV includes 100 % of subsidiaries; the non-controlling share must be deducted (balance sheet, "
            "override or the auto-estimated NCI).  WARN when profit leaks to minorities (above the threshold) but the "
            "bridge deducts no minority interest."),
        "Dual Terminal Value Divergence": (
            "|Gordon EV - exit EV| / active EV",
            f'=IF(AND({X["spread"]}>0,{X["ev_a"]}>0),ABS({X["pvx_a"]}+{X["pv_g"]}-({X["pvx_a"]}+{X["pv_e"]}))/{X["ev_a"]},0)',
            "pct", f"={PR['dual_tv']}", "pct", '=IF({v}>{t},"WARN","PASS")',
            "Two independent terminal-value methods should corroborate each other.  WARN when the Gordon and exit-multiple "
            "enterprise values differ by more than the threshold share of the active EV."),
        "Fallback Beta Alert": (
            "beta used (flag when exactly 1.000 and not an analyst override)", f"={W['beta']}", "num3", "=1", "num3",
            f'=IF(AND(ABS({{v}}-{{t}})<0.000001,{W["beta_code"]}<>"user_override"),"WARN","PASS")',
            "A beta of exactly 1.0 that the analyst did not enter signals a silent failure of the beta source.  Source code: "
            "see the WACC tab (user_override | bottom_up_fallback | nse_regression_2y)."),
        "Conglomerate SOTP Recommended": (
            "non-operating investments / active EV", f"=IF({ev_a}>0,{ASM['non_operating_investments_cr']}/{ev_a},0)", "pct",
            f"={PR['sotp_pct']}", "pct", f'=IF(AND({PR["is_cong"]}=1,{ev_a}>0),"WARN","PASS")',
            "A diversified / conglomerate whose non-operating investments exceed the threshold share of EV should be "
            "valued Sum-of-the-Parts alongside the consolidated DCF.  WARN when the classification flag, EV > 0 and the "
            "share test all hold."),
        "Year-1 Growth vs. Latest Actual": (
            "Year-1 growth (threshold = latest actual growth, FY YoY or TTM YoY)", f"={ASM['initial_rev_growth']}", "pct2",
            f"={H.last('latgr')}", "pct2", f'=IF(ISNUMBER({{t}}),IF({{v}}>{{t}}+{PR["growth_tol"]},"WARN","PASS"),"PASS")',
            "A forecast that starts above the current run-rate needs an explicit catalyst.  WARN if Year-1 growth exceeds the latest "
            "actual growth by more than 150 bps; PASS when the latest growth is not computable."),
        "Macro Input Freshness": (
            "macro table age at the valuation date (days)", f"={ASM['macro_age_days']}", "num1", f"={PR['macro_days']}", "int",
            f'=IF(AND({{v}}>{{t}},{ASM["gsec_overridden"]}=0),"WARN","PASS")',
            "Risk-free rate and ERP move with the market.  WARN when the macro table is older than the limit AND the 10Y G-Sec yield "
            "was not analyst-overridden (MACRO_DATA_AS_OF is shown on the dashboard)."),
        "Beta Precision (SE / R\u00b2)": (
            "regression standard error of beta (threshold = SE ceiling)", f"={ASM['beta_se']}", "num3", f"={PR['beta_se']}", "num3",
            f'=IF({ASM["beta_is_regression"]}=0,"PASS",IF(OR(AND(ISNUMBER({ASM["beta_se"]}),{ASM["beta_se"]}>{PR["beta_se"]}),'
            f'AND(ISNUMBER({ASM["beta_r2"]}),{ASM["beta_r2"]}<{PR["beta_r2"]})),"WARN","PASS"))',
            "A regression beta with SE > 0.12 or R-squared < 0.20 is mostly noise (the engine then blends it 50/50 with the bottom-up "
            "beta).  Not applicable to override / bottom-up betas."),
        "Minority Interest Adequacy": (
            "NCI profit leakage / net income  (deducted NCI must cover 50 % of leakage x sector P/E)",
            f'=IF({ni_l}>0,({ebt_l}-{tax_l}-{ni_l})/{ni_l},"n/a")', "pct", f"={PR['mi_leak']}", "pct",
            f'=IF(AND(ISNUMBER({{v}}),{{v}}>{{t}}),IF(-{X["mi_a"]}<{PR["nci_frac"]}*MAX({ebt_l}-{tax_l}-{ni_l},0)*{ASM["nci_pe"]},"WARN","PASS"),"PASS")',
            "The deducted NCI must be commensurate with the profit share that leaks to outside holders: WARN when leakage exceeds the "
            "threshold and the deducted NCI is below 50 % of leakage x sector median P/E (book value understates the claim)."),
        "Terminal FCFF Cliff": (
            "terminal FCFF vs Year-N FCFF x (1 + g) - 1", f"={X['cliff']}", "pct", f"={PR['cliff']}", "pct",
            '=IF(ISNUMBER({v}),IF(ABS({v})>{t},"WARN","PASS"),"PASS")',
            "Explicit-period reinvestment should flow smoothly into the terminal reinvestment rate g / ROIC.  WARN when the normalised "
            "terminal FCFF jumps by more than 5 % beyond ordinary growth (the S2C fade is designed to remove the cliff)."),
        "Lease Double-Count Check": (
            "valuation-date lease liabilities (INR Cr); borrowings jump test on the right", f"={H.bs('lease')}", "cr",
            f"={PR['debt_mult']}", "x2",
            (f'=IF(AND({H.bs("lease")}>0,{H.bs("debt")}>{PR["debt_mult"]}*{H.at("debt", -2)},'
             f'{H.bs("debt")}-{H.at("debt", -2)}>{PR["debt_min"]}),"WARN","PASS")'),
            "Debt and Ind AS 116 leases are deducted separately; a lease sitting in both double-counts.  WARN when leases are reported "
            "AND borrowings jumped more than 3x year-on-year by more than INR 500 Cr (verify that Borrowings excludes leases)."),
    }
    # checks appended after #23: live value / threshold beside the engine's status (its rule is not re-derived here)
    eng = {str(c["check_name"]): (str(c["status"]), str(c.get("detail", ""))) for c in checks}

    def live_spec(name: str, desc: str, val: str | None, vnf: str | None, thr: str | None, tnf: str | None,
                  status: str, rule: str) -> None:
        if name in eng:
            specs[name] = (desc, val, vnf, thr, tnf, status, f"{rule}  Engine note at export: {eng[name][1]}")

    hl = lambda k: _ref(S_HIS, H.rows[k], H.c0 + H.n - 1)    # noqa: E731
    live_spec("Share Count Bridge Integrity", "live basic + TSM + warrants - engine fully diluted shares (Cr)",
              f"={shares}+{X['tsm_a']}+{X['war_a']}-{ASM['sb_fully_diluted_shares_cr']}", "num4", "=0.001", "num4",
              '=IF(ABS({v})<={t},"PASS","WARN")', "PASS when the share bridge ties within the tolerance.")
    if "vbs_incl_engine" in H.rows:
        live_spec("Valuation Balance Sheet Anchor", "live debt + leases at the valuation date - engine total borrowings (INR Cr)",
                  f"={hl('vbs_debt')}+{hl('vbs_lease')}-{hl('vbs_incl_engine')}", "cr", "=0.01", "num2",
                  '=IF(ABS({v})<={t},"PASS","WARN")', "PASS when debt + leases tie to total borrowings.")
    if "ttm_shock_live" in H.rows:
        live_spec("TTM Regime Shift Anchor", "live TTM margin shock (bps) vs trigger", f"={hl('ttm_shock_live')}",
                  '#,##0.0;(#,##0.0);"-"', f"={ASM['ttm_trigger_bps']}", "num1",
                  f'=IF(NOT(ISNUMBER({{v}})),"PASS",IF(AND(ABS({{v}})>{{t}},{ASM["use_ttm_anchor"]}<>1),"WARN","PASS"))',
                  "WARN when the margin shift exceeds the trigger while the TTM anchor is off.")
    y1_fcff = X["cell"]("fcffy", 3)
    live_spec("Dividend Coverage vs Year-1 FCFF", "FY actual dividends / Year-1 FCFF",
              f'=IF({y1_fcff}>0,{H.last("div")}/{y1_fcff},"n/a")', "pct", f"={DDM_PAYOUT_FLAG!r}", "pct",
              f'=IF({H.last("div")}<=0,"PASS",IF({y1_fcff}<=0,"WARN",IF({{v}}>={{t}},"WARN","PASS")))',
              "WARN when dividends reach the payout flag or Year-1 FCFF does not cover them.")
    live_spec("Market price divergence", "absolute gap between intrinsic value and market price",
              f'=IF({ASM["current_price"]}>0,ABS({px_a}/{ASM["current_price"]}-1),"n/a")', "pct", "=0.25", "pct",
              '=IF(NOT(ISNUMBER({v})),"PASS",IF({v}>{t},"WARN","PASS"))',
              "WARN when intrinsic value diverges more than 25% from market price: review WACC, cycle margin, growth, and leverage.")

    for i, chk in enumerate(checks):
        name = str(chk["check_name"])
        if name in specs:
            row(i, name, *specs[name])
        else:      # unknown future engine check: export it 1-to-1 as a static snapshot rather than dropping it
            row(i, name, "", None, None, None, None, str(chk["status"]), str(chk.get("detail", "")))

    last = first + n_checks - 1
    rng_status = _lrng(first, 5, last, 5)
    ov = first + n_checks + 1
    bk.section(ws, ov, 1, 6, "OVERALL VALUATION GOVERNANCE STATUS")
    bk.put(ws, ov + 1, 2, "Overall status", "label", bold=True, indent=1)
    bk.put(ws, ov + 1, 5, f'=IF(COUNTIF({rng_status},"FAIL")>0,"FAIL",IF(COUNTIF({rng_status},"WARN")>0,"WARN","PASS"))',
           None, None, bold=True, align="center")
    for k, name in enumerate(("PASS", "WARN", "FAIL")):
        bk.put(ws, ov + 2 + k, 2, f"Checks with status {name}", "label", indent=1)
        bk.put(ws, ov + 2 + k, 5, f'=COUNTIF({rng_status},"{name}")', None, "int", align="center")
    bk.merge(ws, ov + 1, 6, ov + 4, 6,
             "FAIL = at least one check is invalid (valuation should not be relied on); WARN = review the flagged assumption; "
             "PASS = all checks consistent with the valuation framework.", "muted", italic=True, font_size=9,
             text_wrap=True, valign="top")
    # v3.0: 1-to-1 sync with the PDF tear sheet: pass counts AND the exact exported values (price, EV, WACC)
    snap_pass = sum(1 for c in checks if c["status"] == "PASS")
    bk.put(ws, ov + 5, 2, "PDF tear sheet (engine snapshot): pass count / overall status", "label", bold=True, indent=1)
    bk.put(ws, ov + 5, 4, snap_pass, "input", "int", align="center", locked=True)
    bk.put(ws, ov + 5, 5, _snapshot_status(res, checks), "input", None, bold=True, align="center", locked=True)
    snap_vals = (("PDF / engine snapshot: intrinsic value per share (INR)", _fnum(res.equity_bridge["intrinsic_price"]), "price", X["px_a"], 0.005),
                 ("PDF / engine snapshot: enterprise value (INR Cr)", _fnum(res.equity_bridge["enterprise_value"]), "cr", X["ev_a"], 0.5),
                 ("PDF / engine snapshot: WACC", _fnum(res.wacc_breakdown["wacc"]), "pct2", W["wacc"], 0.000001))
    for k, (label, snap, nf, live_ref, tol) in enumerate(snap_vals):
        r = ov + 6 + k
        bk.put(ws, r, 2, label, "label", indent=1)
        bk.put(ws, r, 3, snap, "input", nf, align="right", locked=True)
        bk.put(ws, r, 4, f"={live_ref}", None, nf, align="right")
        bk.put(ws, r, 5, f'=IF(ABS({_a(r, 4, False, False)}-{_a(r, 3, False, False)})<={tol},"MATCH","DIFF")', None, None,
               bold=True, align="center")
    r_sync = ov + 9
    bk.put(ws, r_sync, 2, f"Workbook vs PDF in sync  ({n_checks} checks exported; pass counts + exact values)", "label", bold=True, indent=1)
    bk.put(ws, r_sync, 5,
           f'=IF(AND({_a(ov + 1, 5, False, False)}={_a(ov + 5, 5, False, False)},'
           f'{_a(ov + 2, 5, False, False)}={_a(ov + 5, 4, False, False)},'
           f'{_a(ov + 6, 5, False, False)}="MATCH",{_a(ov + 7, 5, False, False)}="MATCH",{_a(ov + 8, 5, False, False)}="MATCH"),'
           f'"SYNCED","DIVERGED: re-run engine")', None, None, bold=True, align="center")
    ws.conditional_format(r_sync, 5, r_sync, 5, {"type": "text", "criteria": "begins with", "value": "DIVERGED",
                                                 "format": bk.fmt(bg_color=AMBER_BG, font_color=AMBER_TX, bold=True)})

    bk.section(ws, prm0, 1, 6, "GOVERNANCE PARAMETERS  (editable thresholds used by the formulas above)")
    bk.header_cells(ws, prm0 + 1, 2, ["Parameter", "Value", "", "", "Lineage / note"])
    tag = f"{TAG_ENGINE} dcf_engine.run_governance_audit_checks"
    params = [("tv_cap", "Terminal value share of EV: WARN above", 0.80, "pct"),
              ("roic_lo", "ROIC - WACC: WARN below", -0.005, "pct2"),
              ("roic_warn", "ROIC - WACC: WARN above", 0.05, "pct2"),
              ("roic_cap", "Terminal ROIC hard cap (FAIL above; faded ROIC pinned here = WARN)", float(TERMINAL_ROIC_CAP), "pct2"),
              ("mult_lo", "Implied exit EV/EBITDA: lower bound", 4.0, "mult"),
              ("mult_hi", "Implied exit EV/EBITDA: upper bound", 25.0, "mult"),
              ("icr_warn", "Interest coverage: WARN below", 1.5, "x2"),
              ("spread_min", "WACC - g: WARN below", 0.015, "pct2"),
              ("margin_tol", "Target margin tolerance over best CLEANED historical", float(GOV_MARGIN_TOLERANCE), "pct2"),
              ("sc_ratio", "Sales-to-capital: WARN above (x sector)", float(GOV_S2C_TOLERANCE), "x2"),
              ("sector_sc", f"Sector benchmark sales-to-capital ({bench['sector']})", float(bench["avg_sales_to_capital"]), "x2"),
              ("other_inc", "Non-op omission: other income / EBIT above", 0.05, "pct"),
              ("mi_leak", "Minority omission: profit leakage above", 0.01, "pct"),
              ("dual_tv", "Dual terminal value: EV gap above", 0.25, "pct"),
              ("peer_ev_lo", f"Peer EV/EBITDA band: lower ({bands['sector']})", float(bands["ev_ebitda_range"][0]), "mult"),
              ("peer_ev_hi", f"Peer EV/EBITDA band: upper ({bands['sector']})", float(bands["ev_ebitda_range"][1]), "mult"),
              ("peer_pe_lo", "Peer P/E band: lower", float(bands["pe_range"][0]), "mult"),
              ("peer_pe_hi", "Peer P/E band: upper", float(bands["pe_range"][1]), "mult"),
              ("peer_pb_lo", "Peer P/B band: lower", float(bands["pb_range"][0]), "mult"),
              ("peer_pb_hi", "Peer P/B band: upper", float(bands["pb_range"][1]), "mult"),
              ("sotp_pct", "Conglomerate SOTP: non-op investments / EV above", float(SOTP_NON_OP_PCT_OF_EV_THRESHOLD), "pct"),
              ("is_cong", "Conglomerate classification (1 = Diversified / conglomerate)",
               1 if (not (getattr(res.assumptions, "segment_inputs", None) or getattr(res, "sotp_summary", None)
                          or (bk.truth is not None and getattr(bk.truth, "sotp", None)))
                     and (_is_conglomerate(res.company) or _route_id(res, bk.truth) == "conglomerate")) else 0, "int"),
              ("sc_lo", "Sales-to-capital: WARN below (x sector)", 1.0 / 3.0, "num3"),
              ("sector_margin", f"Sector benchmark target EBIT margin ({bench['sector']})", float(bench["target_operating_margin"]), "pct"),
              ("growth_tol", "Year-1 growth above latest actual: WARN beyond", float(GOV_GROWTH_TOLERANCE), "pct2"),
              ("macro_days", "Macro table age: WARN beyond (days)", float(GOV_MACRO_STALE_DAYS), "int"),
              ("beta_se", "Beta precision: standard-error ceiling", float(GOV_BETA_SE), "num2"),
              ("beta_r2", "Beta precision: R-squared floor", float(GOV_BETA_R2), "num2"),
              ("cliff", "Terminal FCFF cliff: WARN beyond +/-", float(GOV_TERMINAL_CLIFF), "pct"),
              ("nci_frac", "Minority adequacy: deducted NCI must cover", float(NCI_ADEQUACY_FRACTION), "pct"),
              ("debt_mult", "Lease double-count: borrowings jump multiple", float(DEBT_JUMP_MULTIPLE), "x2"),
              ("debt_min", "Lease double-count: minimum borrowings jump (INR Cr)", float(DEBT_JUMP_MIN_DELTA_CR), "cr")]
    for i, (k, label, value, nf) in enumerate(params):
        r = prm0 + 2 + i
        bk.put(ws, r, 2, label, "label", indent=1)
        bk.put(ws, r, 3, value, "input", nf, align="right")
        note = f"{bench['source_tag']}  get_sector_benchmarks('{res.company.sector}')" if k == "sector_sc" else tag
        bk.merge(ws, r, 4, r, 6, note, "muted", font_size=8)
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    warn = bk.fmt(bg_color="#FFEB9C", font_color="#9C5700", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    for target in ((first, 5, last, 5), (ov + 1, 5, ov + 1, 5), (ov + 6, 5, ov + 8, 5)):
        for text, f in (("PASS", good), ("WARN", warn), ("FAIL", bad), ("MATCH", good), ("DIFF", bad)):
            ws.conditional_format(*target, {"type": "cell", "criteria": "==", "value": f'"{text}"', "format": f})
    bk.merge(ws, prm0 + 2 + len(params) + 1, 1, prm0 + 2 + len(params) + 1, 6, _disclaimer(bk.ai_active), "muted", italic=True,
             font_size=8, text_wrap=True, valign="top")
    ws.set_row(prm0 + 2 + len(params) + 1, 36)
    bk.attrib(ws, prm0 + 2 + len(params) + 3, 1, 6)
    return {"overall": _ref(S_AUD, ov + 1, 5), "first_row": first, "n_checks": n_checks,
            "names": [str(c["check_name"]) for c in checks], "sync": _ref(S_AUD, r_sync, 5),
            "pass_count": _ref(S_AUD, ov + 2, 5)}


# --------------------------------------------------------------------------- #
# Tab 1: Executive Dashboard
# --------------------------------------------------------------------------- #
def _style_chart(chart, title: str, legend: str | None = "bottom") -> None:
    chart.set_title({"name": title, "name_font": {"name": "Arial", "size": 11, "bold": True, "color": OBSIDIAN}})
    chart.set_chartarea({"border": {"color": GRID_LINE}, "fill": {"color": "#FFFFFF"}})
    chart.set_plotarea({"fill": {"none": True}, "border": {"none": True}})
    if legend:
        chart.set_legend({"position": legend, "font": {"name": "Arial", "size": 8, "color": "#444444"}})
    else:
        chart.set_legend({"none": True})
    chart.set_size({"width": 568, "height": 292})


def _axis(numfmt: str | None = None, name: str | None = None, grid: bool = True) -> dict[str, Any]:
    ax: dict[str, Any] = {"num_font": {"name": "Arial", "size": 8, "color": "#555555"},
                          "line": {"color": GRID_LINE}}
    if numfmt:
        ax["num_format"] = numfmt
    if name:
        ax["name"] = name
        ax["name_font"] = {"name": "Arial", "size": 8, "bold": False, "color": "#555555"}
    ax["major_gridlines"] = {"visible": grid, "line": {"color": "#EDEDF0", "width": 0.75}}
    return ax


def _exit_multiple_source(res: DCFResult) -> str:
    """Plain-English provenance of the exit EV/EBITDA multiple: peer-derived, analyst-set or sector / engine default."""
    a = res.assumptions
    mult = float(a.exit_ev_ebitda_multiple)
    tag = str((a.assumption_lineage or {}).get("exit_ev_ebitda_multiple", TAG_ENGINE))
    peers = a.live_peer_multiples or {}
    band = peers.get("ev_ebitda") if isinstance(peers, dict) else None
    if band:
        med = band.get("median") if isinstance(band, dict) else None
        if med is not None and abs(float(med) - mult) < 1e-9:
            return f"{mult:.1f}x is PEER-DERIVED (live peer median EV/EBITDA)."
    if tag in (TAG_USER, TAG_AI_OVERRIDE):
        return (f"{mult:.1f}x is ANALYST-SET ({'AI-proposed, user-approved' if tag == TAG_AI_OVERRIDE else 'user override'}); "
                "it is not mechanically peer-derived.")
    return f"{mult:.1f}x is the SECTOR / ENGINE DEFAULT {tag} - NOT peer-derived; treat the exit-multiple value as a cross-check."


# --------------------------------------------------------------------------- #
# shared dashboard blocks: stamp, provenance, SOTP cross-check, live football field
# --------------------------------------------------------------------------- #
SOTP_XCHECK_ROWS = 11

# Canonical deterministic badge. A ``canonical_badge`` attribute on the TruthObject wins when present.
CANONICAL_BADGE: str = "100% MATH VERIFIED (DETERMINISTIC)"
_NO_CLAIMS_PREFIX = "No claims supplied"


def canonical_verification(verification: dict | None, truth_obj: Any = None) -> dict | None:
    """Copy of ``verification`` carrying the canonical badge (passed runs only) without the no-claims notice.

    A failed or missing verification keeps its own badge: it is never upgraded to "verified".
    """
    if not verification:
        return verification
    out = dict(verification)
    if out.get("verified"):
        out["badge"] = str(_lget(truth_obj, "canonical_badge", None) or CANONICAL_BADGE)
    if out.get("warnings"):
        out["warnings"] = [w for w in out["warnings"] if not str(w).startswith(_NO_CLAIMS_PREFIX)]
    return out


def _verif_state(bk: "_Book") -> tuple[str, str, str]:
    """``(badge text, font colour, fill)`` of the verification badge."""
    v = bk.verif
    if not v:
        return "VERIFICATION NOT RUN", "#475569", "#EEF1F5"
    badge = str(v.get("badge", "VERIFICATION NOT RUN"))
    if v.get("verified"):
        return badge, "#047857", "#ECFDF5"
    return badge, "#9C0006", "#FFC7CE"


def _truth_hash_text(bk: "_Book") -> str:
    th = _lget(bk.truth, "truth_hash", "") or (bk.verif or {}).get("truth_hash", "")
    return str(th) if th else "n/a (no truth object)"


def _write_stamp(bk: "_Book", ws, r: int, c1: int, c2: int) -> None:
    """One-line header stamp: truth hash and verification badge (Executive Dashboard masthead)."""
    badge, fc, bg = _verif_state(bk)
    bk.merge(ws, r, c1, r, c2, f"{_truth_hash_text(bk)}   |   {badge}", None, bold=True, font_size=8, font_color=fc, bg_color=bg,
             align="center", valign="vcenter", text_wrap=True, border=1, border_color=GRID_LINE)


def _write_provenance(bk: "_Book", ws, r0: int, ASM: dict[str, str], res: DCFResult, last_col: int = 12) -> int:
    """Provenance & verification block; returns the next free row."""
    bk.section(ws, r0, 1, last_col, "PROVENANCE & VERIFICATION  (MANTIS truth hash, engine dates, roll-forward anchor)")
    badge, fc, bg = _verif_state(bk)
    v = bk.verif or {}
    items: list[tuple[str, Any, str | None]] = [
        ("Model", "MANTIS", None),
        ("Truth hash", _truth_hash_text(bk), None),
        ("Content digest", str(_lget(bk.truth, "content_digest", "") or "n/a"), None),
        ("Verification badge", badge, None),
        ("Verification checks run / errors / warnings",
         (f"{v.get('checks_run', 'n/a')} / {len(v.get('errors', []) or [])} / {len(v.get('warnings', []) or [])}" if v else "n/a"), None),
        ("Valuation date used (engine, result.valuation_date_used)", f"={ASM['valdate_used']}", "date"),
        ("Valuation date (live, Assumptions)", f"={ASM['valuation_date']}", "date"),
        ("Macro data as-of  (result.macro_as_of)", f"={ASM['macro_as_of']}", "date"),
        ("Macro data source  (result.macro_source)", f"={ASM['macro_source']}", None),
        ("Balance-sheet basis  |  roll-forward years  |  TTM shock (bps)",
         f'={ASM["rf_basis"]}&"  |  "&TEXT({ASM["rf_years_live"]},"0.0000")&" yrs  |  "&TEXT({ASM["ttm_shock_bps_eng"]},"0")', None),
    ]
    r = r0 + 1
    for label, value, nf in items:
        bk.merge(ws, r, 1, r, 4, label, "label", indent=1, font_size=9)
        if label == "Verification badge":
            bk.merge(ws, r, 5, r, last_col, value, None, bold=True, font_size=9, font_color=fc, bg_color=bg, align="left", indent=1)
        else:
            bk.merge(ws, r, 5, r, last_col, value, None, nf, font_size=9, align="left", indent=1)
        r += 1
    return r + 1


def _sotp_py_cache(sotp_result: dict, dcf_price: float | None) -> dict[str, Any]:
    """Python-side values of the SOTP cells linked from the Dashboard (used as cached results)."""
    import excel_sotp as _es

    base = float(sotp_result["sotp_value_per_share"])
    low, high = float(sotp_result["price_low"]), float(sotp_result["price_high"])
    out: dict[str, Any] = {"sotp_low_cell": low, "sotp_base_cell": base, "sotp_high_cell": high}
    div = None
    if dcf_price is not None and dcf_price > 0:
        div = (base - dcf_price) / dcf_price
        warn = getattr(_es, "_WARN_TEXT", "WARN: >20% Divergence - Review Segment Mix & HoldCo Discount")
        ok_t = getattr(_es, "_PASS_TEXT", "PASS: Within 20% Triangulation Band")
        out["divergence_cell"] = div
        out["triangulation_check_cell"] = warn if abs(div) > 0.20 else ok_t
    status = "PASS"
    try:
        d = _es._normalise(sotp_result)
        segs = d["segments"]
        s_lo, s_ba, s_hi = (sum(x[k] for x in segs) for k in ("ev_low", "ev", "ev_high"))
        assoc = sum(a["net"] for a in d["associates"])
        claims = sum(c[1] for c in d["claims"])
        tre = d["treasury_cash_and_investments_cr"]
        shares = d["shares"]
        eq = [x + assoc + tre - claims for x in (s_lo, s_ba, s_hi)]
        pairs = [(s_ba, d["operating_ev_cr"]), (assoc, d["associates_value_cr"]), (eq[1], d["equity_value_cr"]),
                 (eq[0] / shares, d["price_low"]), (eq[1] / shares, d["sotp_value_per_share"]), (eq[2] / shares, d["price_high"])]
        if not all(abs(a - b) <= 1e-9 * max(1.0, abs(b)) for a, b in pairs):
            status = "FAIL"
    except Exception:  # noqa: BLE001 - cached text only; Excel recalculates the real status
        status = "PASS"
    out["tieout_status_cell"] = status
    return out


def _register_sotp_cells(bk: "_Book", refs: dict, sotp_result: dict, dcf_price: float | None) -> None:
    """Place the SOTP sheet's linked cells into the evaluator store so Dashboard links get correct cached values."""
    cache = _sotp_py_cache(sotp_result, dcf_price)
    for key, value in cache.items():
        ref = refs.get(key)
        if ref:
            sheet, r, c = _sheet_ref_parts(ref)
            bk.store[(sheet, r, c)] = ("v", value)
            bk.sotp_cached[key] = value


def _write_sotp_xcheck(bk: "_Book", ws, r0: int, ASM: dict[str, str], dcf_px: str, label_dcf: str = "DCF intrinsic value per share (INR, live)") -> None:
    """SOTP Cross-Check & Triangulation block: live links to the SOTP Valuation tab."""
    refs = bk.sotp_refs or {}
    bk.section(ws, r0, 1, 12, "SOTP CROSS-CHECK & TRIANGULATION  (live links to the SOTP Valuation tab)")
    bk.header_cells(ws, r0 + 1, 1, ["Measure", "", "", "Low", "Base", "High"])
    r = r0 + 2
    bk.merge(ws, r, 1, r, 3, "SOTP value per share (INR)", "label", bold=True, indent=1, font_size=9)
    for j, key in enumerate(("sotp_low_cell", "sotp_base_cell", "sotp_high_cell")):
        bk.put(ws, r, 4 + j, f"={refs[key]}", None, "price", align="right", bold=(j == 1))
    sotp_base = _a(r, 5)
    r += 1
    bk.merge(ws, r, 1, r, 3, label_dcf, "label", indent=1, font_size=9)
    bk.put(ws, r, 5, f"={dcf_px}", None, "price", align="right")
    dcf_cell = _a(r, 5)
    r += 1
    bk.merge(ws, r, 1, r, 3, "SOTP vs DCF divergence  (live, this tab)", "label", indent=1, font_size=9)
    bk.put(ws, r, 5, f'=IF({dcf_cell}>0,{sotp_base}/{dcf_cell}-1,"n/a")', None, "pct", align="right", bold=True)
    r += 1
    bk.merge(ws, r, 1, r, 3, "SOTP vs DCF divergence  (SOTP tab, at export)", "label", indent=1, font_size=9)
    if refs.get("divergence_cell"):
        bk.put(ws, r, 5, f"={refs['divergence_cell']}", None, "pct", align="right")
    else:
        bk.put(ws, r, 5, "n/a", "muted", align="right")
    r += 1
    bk.merge(ws, r, 1, r, 3, "Triangulation check  (+/-20% band)", "label", indent=1, font_size=9)
    if refs.get("triangulation_check_cell"):
        bk.merge(ws, r, 4, r, 12, f"={refs['triangulation_check_cell']}", None, bold=True, align="left", indent=1)
    else:
        bk.merge(ws, r, 4, r, 12, "DCF intrinsic price was not supplied to the SOTP tab; triangulation not performed.", "muted", italic=True, font_size=9)
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    ws.conditional_format(r, 4, r, 12, {"type": "text", "criteria": "begins with", "value": "PASS", "format": good})
    ws.conditional_format(r, 4, r, 12, {"type": "text", "criteria": "begins with", "value": "WARN", "format": bad})
    r += 1
    bk.merge(ws, r, 1, r, 3, "SOTP tab Python tie-out status", "label", indent=1, font_size=9)
    bk.put(ws, r, 5, f"={refs['tieout_status_cell']}", None, None, align="right", bold=True)
    ws.conditional_format(r, 5, r, 5, {"type": "cell", "criteria": "==", "value": '"PASS"', "format": good})
    ws.conditional_format(r, 5, r, 5, {"type": "cell", "criteria": "==", "value": '"FAIL"', "format": bad})
    r += 1
    bk.merge(ws, r, 1, r, 3, "SOTP base upside / (downside) vs current price", "label", indent=1, font_size=9)
    bk.put(ws, r, 5, f'=IF({ASM["current_price"]}>0,{sotp_base}/{ASM["current_price"]}-1,"n/a")', None, "pct", align="right")
    r += 1
    msg = str(_lget(_lget(bk.truth, "triangulation", None), "message", "") or "")
    if msg:
        ws.set_row(r, 28)
        bk.merge(ws, r, 1, r, 12, "Truth object note: " + msg.replace("-", "-"), "muted", italic=True, font_size=8, text_wrap=True,
                 valign="top", indent=1)


def _gordon_window(res: DCFResult, rec: dict | None) -> tuple[int, int, int, int]:
    """Grid-1 window (row lo, row hi, col lo, col hi) that reproduces the engine's Gordon football-field band."""
    default = (1, 3, 1, 3)
    try:
        grid = np.asarray(res.sensitivity_wacc_vs_g, dtype=float)
        if grid.shape != (5, 5) or not rec:
            return default
        lo_t, hi_t = float(rec["low"]), float(rec["high"])
        for win in ((1, 3, 1, 3), (1, 3, 2, 2), (2, 2, 1, 3), (0, 4, 0, 4), (0, 4, 2, 2), (2, 2, 0, 4), (1, 3, 0, 4), (0, 4, 1, 3)):
            sub = grid[win[0]:win[1] + 1, win[2]:win[3] + 1]
            sub = sub[np.isfinite(sub)]
            if sub.size and abs(sub.min() - lo_t) <= 1e-6 * max(1.0, abs(lo_t)) and abs(sub.max() - hi_t) <= 1e-6 * max(1.0, abs(hi_t)):
                return win
    except Exception:  # noqa: BLE001 - calibration only
        pass
    return default


def _ff_live_map(bk: "_Book", res: DCFResult, kind: str, ctx: dict[str, Any]) -> dict[str, tuple[str | None, str | None, str | None]]:
    """Live football-field formulas per key: ``(low, point, high)`` strings (``None`` keeps that bound a static snapshot).

    ``ctx``: ``ASM, S, H, price, point_gordon, ddm_cell, dps, ke, g`` and, for ``kind == "fcff"``, the DCF refs ``D`` plus
    ``legacy_sotp_pt``.  Peer comps are market inputs (not driven by WACC, growth or ROIC) and stay engine snapshots.
    """
    ffr = res.football_field_ranges or {}
    ASM, S, H = ctx["ASM"], ctx["S"], ctx["H"]
    price = ctx["price"]
    out: dict[str, tuple[str | None, str | None, str | None]] = {}

    # 52-week range: live links to the Historical Data memo rows
    rec = ffr.get("52_week_range")
    if rec and H is not None and "wk_lo" in H.rows and "wk_hi" in H.rows:
        lo, hi = H.last("wk_lo"), H.last("wk_hi")
        pt: str | None = None
        cur = _opt_float(res.company.current_price)
        if cur is not None and abs(float(rec["point"]) - cur) <= 1e-6 * max(1.0, abs(cur)):
            pt = f"={price}"
        elif abs(float(rec["point"]) - 0.5 * (float(rec["low"]) + float(rec["high"]))) <= 1e-6 * max(1.0, abs(float(rec["point"]))):
            pt = f'=IF(AND(ISNUMBER({lo}),ISNUMBER({hi})),({lo}+{hi})/2,"n/a")'
        out["52_week_range"] = (f'=IF(ISNUMBER({lo}),{lo},"n/a")', pt, f'=IF(ISNUMBER({hi}),{hi},"n/a")')

    # Gordon / excess-return DCF band: live window of Grid 1
    rec = ffr.get("gordon_dcf")
    if rec and S.get("G1"):
        r0, c0 = S["G1"][0], S["G1"][1]
        i1, i2, j1, j2 = _gordon_window(res, rec)
        rng = _rng(S_SEN, r0 + i1, c0 + j1, r0 + i2, c0 + j2)
        out["gordon_dcf"] = (f"=MIN({rng})", f"={ctx['point_gordon']}", f"=MAX({rng})")

    # Exit-multiple DCF band (+/-2x on the exit multiple): closed form on the live bridge
    rec = ffr.get("exit_multiple_dcf")
    D = ctx.get("D")
    if rec and kind == "fcff" and D:
        mult, shares = ASM["exit_ev_ebitda_multiple"], ASM["diluted_shares_cr"]
        n_o, k_o, w_o = ASM["esop_options_cr"], ASM["esop_strike_price"], ASM["sb_warrants_convertibles_cr"]

        def exit_px(delta: str) -> str:
            ev = f"({D['pvx_e']}+{D['ebitda_N']}*({mult}{delta})*{D['edf_e']})"
            eq = f"(({ev}+SUM({D['claims_rng']}))*{D['accf_e']}+{D['idiv_e']})"
            return f"=IF({shares}>0,{_tsm_px(eq + '/' + shares, shares, n_o, k_o, w_o)},0)"

        out["exit_multiple_dcf"] = (exit_px("-2"), f"={D['px_e']}", exit_px("+2"))

    # DDM band (Ke +/- 100 bp): 2-Stage DDM on Excess Return, 1-Stage Gordon on FCFF
    rec = ffr.get("ddm_value")
    if rec and ctx.get("ddm_cell"):
        dps, ke, g = ctx["dps"], ctx["ke"], ctx["g"]
        if kind == "er" and ctx.get("X"):
            _X = ctx["X"]
            _div = _X["row"]("div")
            _fr = _X["row"]("frac")
            _tim = _X["row"]("tim")
            _tdiv = _X["cell"]("div", _X["cT"])
            _ttim = _X["cell"]("tim", _X["cT"])

            def _ddm2_f(delta: str) -> str:
                _k = f"({ke}{delta})"
                return (f'=IF(AND({_k}>{g},{_X["sh"]}>0),'
                        f'((SUMPRODUCT({_div}*{_fr}/(1+{_k})^{_tim})+{_tdiv}/({_k}-{g})/(1+{_k})^{_ttim}+{_X["opt"]})'
                        f'*IF({ASM["accr_on"]}=1,(1+{_k})^{ASM["accr_years"]},1)-{_X["idiv"]})/{_X["sh"]},"n/a")')

            out["ddm_value"] = (_ddm2_f("+0.01"), f"={ctx['ddm_cell']}", _ddm2_f("-0.01"))
        else:
            out["ddm_value"] = (f'=IF({ke}+0.01>{g},{dps}/({ke}+0.01-{g}),"n/a")', f"={ctx['ddm_cell']}",
                                f'=IF({ke}-0.01>{g},{dps}/({ke}-0.01-{g}),"n/a")')

    # SOTP: the live SOTP tab when supplied, else the legacy dashboard SOTP point with a scaled engine band
    rec = ffr.get("sotp_range")
    refs = bk.sotp_refs
    if rec and refs:
        out["sotp_range"] = (f"={refs['sotp_low_cell']}", f"={refs['sotp_base_cell']}", f"={refs['sotp_high_cell']}")
    elif rec and ctx.get("legacy_sotp_pt") and float(rec["point"]) > 0:
        pt = ctx["legacy_sotp_pt"]
        lo_r, hi_r = float(rec["low"]) / float(rec["point"]), float(rec["high"]) / float(rec["point"])
        out["sotp_range"] = (f"={pt}*{lo_r!r}", f"={pt}", f"={pt}*{hi_r!r}")
    return out


def _ff_engine_cols(bk: "_Book", ws, r: int, rec: dict | None, live: bool, snap: dict[str, Any]) -> None:
    """Chart-data columns 5-8: engine snapshot of one football-field row and the live-vs-engine gap."""
    if not rec:
        return
    for j, kk in enumerate(("low", "point", "high")):
        bk.put(ws, r, 5 + j, _fnum(rec[kk]), "input", "price", **snap)
    lo, pt, hi = (_a(r, c, False, False) for c in (2, 3, 4))
    e1, e2, e3 = (_a(r, c, False, False) for c in (5, 6, 7))
    # columns 2-4 hold base / point-low / high-point; rebuild live low, point, high from them
    gap = (f'=IF(AND(ISNUMBER({lo}),ISNUMBER({pt}),ISNUMBER({hi})),MAX(ABS({lo}-{e1}),ABS({lo}+{pt}-{e2}),ABS({lo}+{pt}+{hi}-{e3})),"n/a")')
    bk.put(ws, r, 8, gap if live else "static", None if live else "muted", "price", align="right")



def _rd_fallback(bk: "_Book", rd: dict, key: str, live_ref: str) -> str:
    """Dashboard reverse-DCF cell: live grid solve, else the exact engine solve while synced, else "Outside Grid".

    An engine solve flagged as not converged (a search-bound value) is never presented as a solution.
    """
    snap_cell = bk.snap.get("rd_cells", {}).get(key)
    solved = rd.get("solved") or {}
    rec = solved.get(key) or solved.get(key.replace("implied_", ""))
    if snap_cell is None or (isinstance(rec, dict) and not rec.get("converged", True)):
        return f'=IF(ISNUMBER({live_ref}),{live_ref},"Outside Grid")'
    return f'=IF(ISNUMBER({live_ref}),{live_ref},IF({bk.snap["count_cell"]}=0,{snap_cell},"Outside Grid"))'


def _rd_spread(implied: str, model: str) -> str:
    return (f'=IF(ISNUMBER({implied}),({implied}-{model})*10000,'
            f'IF({implied}="Outside Grid","Outside Grid","n/a"))')


def _build_dashboard(bk: _Book, res: DCFResult, ASM: dict[str, str], W: dict[str, str],
                     D: dict[str, Any], S: dict[str, Any], AUD: dict[str, str], H: "_Hist | None" = None) -> dict[str, Any]:
    ws = bk.ws[S_DASH]
    wb = bk.wb
    n, cY, R = D["n"], D["cY"], D["R"]
    a = res.assumptions
    ws.set_column(0, 0, 2)
    ws.set_column(1, 12, 13)
    ws.set_column(13, 13, 2)
    ai_n = len(bk.ai["applied"]) if bk.ai else 0
    out: dict[str, Any] = {}
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)

    # ---- masthead --------------------------------------------------------- #
    ws.set_row(0, 38)
    bk.merge(ws, 0, 1, 0, 12, f"MANTIS  |  INSTITUTIONAL INTRINSIC VALUATION TERMINAL  |  ENGINEERED BY DINU DENNY CULAS", "hdr",
             bold=True, font_size=15, bg_color=OBSIDIAN, align="center", bottom=5, bottom_color=NOTHING_RED)
    ws.set_row(1, 22)
    bk.merge(ws, 1, 1, 1, 8,
             f'={ASM["company_name"]}&"  ("&{ASM["ticker"]}&")   |   "&{ASM["sector"]}&"   |   Source: "&{ASM["data_source"]}',
             None, bold=True, font_size=10, indent=1)
    bk.merge(ws, 1, 9, 1, 12, f'="Model audit status:  "&{AUD["overall"]}', None, bold=True, align="right")
    ws.set_row(2, 34)
    bk.merge(ws, 2, 1, 2, 7, f"MODEL:  {MODEL_LABELS.get(res.model_type, res.model_type.upper())}   |   {res.routing_reason}",
             "muted", italic=True, font_size=8, indent=1, text_wrap=True, valign="top")
    _write_stamp(bk, ws, 2, 8, 12)
    # version stamp + valuation as-of + macro as-of + engine badge
    ws.set_row(3, 22)
    stamp = dict(bold=True, font_size=9, bg_color=CARD_BG, align="center", valign="vcenter")
    bk.merge(ws, 3, 1, 3, 2, f"MANTIS", None, **stamp)
    bk.put(ws, 3, 3, "VALUATION AS-OF", "muted", bold=True, font_size=8, bg_color=CARD_BG, align="right")
    bk.put(ws, 3, 4, f"={ASM['valuation_date']}", None, "date", **stamp)
    bk.put(ws, 3, 5, "MACRO DATA AS-OF", "muted", bold=True, font_size=8, bg_color=CARD_BG, align="right")
    bk.put(ws, 3, 6, f"={ASM['macro_as_of']}", None, "date", **stamp)
    bk.put(ws, 3, 7, f'="age "&TEXT({ASM["macro_age_days"]},"0")&" d"', None, **stamp)
    badge = (f"ENGINE: AI-AUGMENTED ({ai_n} OVERRIDES APPLIED)" if bk.ai_active else "ENGINE: DETERMINISTIC (NO AI OVERRIDES)")
    bk.merge(ws, 3, 8, 3, 12, badge, None, bold=True, font_size=9, align="center", valign="vcenter",
             bg_color=("#FFE8B3" if bk.ai_active else CARD_BG), font_color=("#7A3E00" if bk.ai_active else "#047857"))

    # ---- KPI cards -------------------------------------------------------- #
    bk.section(ws, 4, 1, 12, "EXECUTIVE KPI SUMMARY  (live cross-sheet links)")

    def card(r: int, c1: int, c2: int, label: str, formula: str, nf: str) -> None:
        ws.set_row(r, 18)
        ws.set_row(r + 1, 36)
        bk.merge(ws, r, c1, r, c2, label, "muted", bold=True, font_size=8, bg_color=CARD_BG, align="center",
                 top=5, top_color=NOTHING_RED)
        bk.merge(ws, r + 1, c1, r + 1, c2, formula, None, nf, bold=True, font_size=18, bg_color=CARD_BG,
                 align="center", bottom=1, bottom_color=GRID_LINE)

    card(5, 1, 3, "CURRENT SHARE PRICE", f"={ASM['current_price']}", "price")
    card(5, 4, 6, "INTRINSIC VALUE / SHARE  (GORDON GROWTH)", f"={D['px_g']}", "price")
    card(5, 7, 9, "INTRINSIC VALUE / SHARE  (EXIT MULTIPLE)", f"={D['px_e']}", "price")
    card(5, 10, 12, '="% UPSIDE / (DOWNSIDE)  |  "&UPPER(' + ASM["terminal_method"] + ")", f"={D['up_a']}", "pct")
    ws.set_row(7, 6)
    card(8, 1, 3, "WACC", f"={W['wacc']}", "pct2")
    card(8, 4, 6, "ENTERPRISE VALUE  (INR CR)", f"={D['ev_a']}", "cr")
    card(8, 7, 9, "IMPLIED EQUITY VALUE  (INR CR)", f"={D['eq_a']}", "cr")
    card(8, 10, 12, "INTRINSIC VALUE IN 12M (TIME-VALUE ACCRETED)", f"={D['fwd']}", "price")
    big_good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True, font_size=18)
    big_bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True, font_size=18)
    ws.conditional_format(6, 10, 6, 12, {"type": "cell", "criteria": ">", "value": 0, "format": big_good})
    ws.conditional_format(6, 10, 6, 12, {"type": "cell", "criteria": "<", "value": 0, "format": big_bad})
    ws.set_row(10, 26)
    bk.merge(ws, 10, 1, 10, 12,
             '="Intrinsic value in 12M = intrinsic value x (1 + cost of equity) - expected dividends per share over the next 12 months '
             '(a time-value roll-forward of the model value, not a market price target).  "&"Valuation is struck at the valuation date on '
             f'the Assumptions tab "&IF({ASM["use_stub_period"]}=1,"(stub-period discounting)",IF({ASM["rf_basis"]}="interim_bs_date","(interim balance sheet - BS-date accreted)",'
             '"(annual balance sheet - FY-end accreted)"))',
             "muted", italic=True, font_size=8, indent=1, text_wrap=True, valign="top")

    # ---- primary terminal-value method ------------------------------------------------------------------------- #
    bk.section(ws, 11, 1, 12, "TERMINAL VALUE  -  GORDON GROWTH vs EXIT MULTIPLE  (active primary method stated)")
    bk.header_cells(ws, 12, 1, ["Method", "", "", "Value / share", "EV (INR Cr)", "TV % of EV", "Role"])
    method = ASM["terminal_method"]
    for k, (nm, pxk, evk, tvk, mine) in enumerate((("Gordon growth  (fundamental)", "px_g", "ev_g", "tvpct_g", "gordon"),
                                                   ("Exit EV/EBITDA multiple  (market)", "px_e", "ev_e", "tvpct_e", "exit_multiple"))):
        r = 13 + k
        bk.merge(ws, r, 1, r, 3, nm, "label", bold=True, indent=1)
        bk.put(ws, r, 4, f"={D[pxk]}", None, "price", bold=True, align="right")
        bk.put(ws, r, 5, f"={D[evk]}", None, "cr", align="right")
        bk.put(ws, r, 6, f"={D[tvk]}", None, "pct", align="right")
        bk.put(ws, r, 7, f'=IF({method}="{mine}","PRIMARY","CROSS-CHECK")', None, bold=True, align="center")
    ws.conditional_format(13, 7, 14, 7, {"type": "cell", "criteria": "==", "value": '"PRIMARY"',
                                         "format": bk.fmt(bg_color=OBSIDIAN, font_color="#FFFFFF", bold=True)})
    ws.set_row(15, 46)
    why_g = ("the perpetuity is tied to the fundamental growth law (reinvestment = g / terminal ROIC) and is not exposed to market-multiple "
             "noise; the exit-multiple value is a market cross-check")
    why_e = ("the analyst selected the exit-multiple method: terminal value is capitalised at the exit EV/EBITDA multiple; the Gordon "
             "value is the fundamental cross-check")
    bk.merge(ws, 15, 1, 15, 12,
             f'="ACTIVE PRIMARY METHOD:  "&IF({method}="gordon","GORDON GROWTH","EXIT MULTIPLE")&"  -  because "&'
             f'IF({method}="gordon","{why_g}","{why_e}")&".   Exit multiple: {_exit_multiple_source(res)}"',
             None, bold=True, font_size=9, indent=1, text_wrap=True, valign="top", bg_color=CARD_BG)
    bk.put(ws, 16, 1, "Gordon vs exit-multiple value divergence", "label", indent=1)
    bk.merge(ws, 16, 1, 16, 3, "Gordon vs exit-multiple value divergence", "label", indent=1)
    bk.put(ws, 16, 4, f'=IF({D["px_e"]}>0,{D["px_g"]}/{D["px_e"]}-1,"n/a")', None, "pct", align="right")
    ws.set_row(17, 6)

    # ---- scenario table (4 scenarios + probability weighting) ------------------------------------------------------- #
    bk.section(ws, 18, 1, 12, "BEAR / BASE / BULL / REGULATORY-MACRO SHOCK  +  PROBABILITY-WEIGHTED VALUE  (linked to Sensitivity & Scenarios)")
    ws.set_row(19, 32)
    bk.header_cells(ws, 19, 1, ["Scenario", "Probability", "Initial Rev Growth", "Target EBIT Margin", "Sales / Capital",
                                "Terminal Growth", "WACC", "Enterprise Value", "Equity Value", "Intrinsic Price",
                                "Upside / (Downside)", "Value Gap (INR/sh)"])
    cols = (("prob", "pct"), ("g0", "pct2"), ("tgt", "pct2"), ("s2c", "x2"), ("gT", "pct2"), ("wacc", "pct2"), ("ev", "cr"),
            ("eq", "cr"), ("px", "price"), ("up", "pct"))
    for k, scen in enumerate(S["scen_names"]):
        r = 20 + k
        refs = S["refs"][scen]
        bk.put(ws, r, 1, {"Regulatory/Macro Shock": "Reg./Macro Shock"}.get(scen, scen), "label", bold=True, indent=1, font_size=9)
        for j, (key, nf) in enumerate(cols):
            bk.put(ws, r, 2 + j, f"={refs[key]}", None, nf, align="right", bold=key in ("px", "up"))
        bk.put(ws, r, 12, f"={refs['px']}-{refs['cur']}", None, "price", align="right")
        ws.set_row(r, 20)
    bk.put(ws, 24, 1, "Prob.-weighted", "label", bold=True, indent=1, bg_color=CARD_BG)
    bk.put(ws, 24, 2, f"=SUM({_lrng(20, 2, 23, 2)})", None, "pct", align="right", bg_color=CARD_BG)
    for c in range(3, 10):
        bk.put(ws, 24, c, None, "calc", bg_color=CARD_BG)
    bk.put(ws, 24, 10, f"={S['pw']}", None, "price", bold=True, align="right", bg_color=CARD_BG)
    bk.put(ws, 24, 11, f'=IF(AND(ISNUMBER({_a(24, 10, False, False)}),{ASM["current_price"]}>0),{_a(24, 10, False, False)}/{ASM["current_price"]}-1,"n/a")',
           None, "pct", bold=True, align="right", bg_color=CARD_BG)
    bk.put(ws, 24, 12, f'=IF(ISNUMBER({_a(24, 10, False, False)}),{_a(24, 10, False, False)}-{ASM["current_price"]},"n/a")', None, "price",
           align="right", bg_color=CARD_BG)
    ws.conditional_format(20, 11, 24, 11, {"type": "cell", "criteria": ">", "value": 0, "format": good})
    ws.conditional_format(20, 11, 24, 11, {"type": "cell", "criteria": "<", "value": 0, "format": bad})
    out["pw_cell"] = _ref(S_DASH, 24, 10)
    ws.set_row(25, 6)

    # ---- staleness banner for engine-snapshot blocks ---------------------------------------------------------------------- #
    cnt = bk.snap["count_cell"]
    stale_f = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    synced_f = bk.fmt(font_color="#047857", italic=True)

    def banner(r: int) -> None:
        bk.staleness_banners.append((S_DASH, r, 1))
        bk.merge(ws, r, 1, r, 12,
                 f'=IF({cnt}>0,"STALE SNAPSHOT ("&TEXT({cnt},"0")&" key input(s) differ from export): the blocks below are engine '
                 f'snapshots - re-run the MANTIS Python engine","SYNCED WITH LIVE MODEL")', None, bold=True, align="left", indent=1)
        ws.conditional_format(r, 1, r, 12, {"type": "text", "criteria": "begins with", "value": "STALE", "format": stale_f})
        ws.conditional_format(r, 1, r, 12, {"type": "text", "criteria": "begins with", "value": "SYNCED", "format": synced_f})

    # ---- implied equity IRR / reverse DCF / DDM / probability-weighted -------------------------------------------------------- #
    bk.section(ws, 26, 1, 12, "IMPLIED EQUITY IRR  |  EXPANDED REVERSE DCF  |  DDM CROSS-CHECK  (engine snapshot vs live model)")
    banner(27)
    rd = res.reverse_dcf or {}
    ddm = res.ddm_crosscheck
    snap = {"bg_color": "#FFFFFF", "border": 0, "align": "right", "locked": True}

    def val(x: Any) -> Any:
        try:
            v = float(x)
        except (TypeError, ValueError):
            return "n/a"
        return v if math.isfinite(v) else "n/a"

    bk.merge(ws, 28, 1, 28, 3, "Reverse DCF (market-implied)", "hdr")
    bk.header_cells(ws, 28, 4, ["Implied (live)", "Model (live)", "Spread (bps)"])
    lat_live = H.last("latgr") if H else ASM["initial_rev_growth"]
    rows_l = [("Implied equity IRR  (vs model Ke)", "implied_equity_irr", W["ke"], "pct2"),
              ("Year-1 growth the price implies", "implied_rev_growth", ASM["initial_rev_growth"], "pct2"),
              ("WACC the price implies", "implied_wacc", W["wacc"], "pct2"),
              ("Terminal ROIC the price implies", "implied_terminal_roic", D["roic_used"], "pct2")]
    for k, (lab, key, live_ref, nf) in enumerate(rows_l):
        r = 29 + k
        bk.merge(ws, r, 1, r, 3, lab, "label", indent=1, bold=(k == 0), font_size=9)
        if key in S.get("rd_live", {}):
            bk.put(ws, r, 4, _rd_fallback(bk, rd, key, S["rd_live"][key]), None, nf, align="right")
        else:
            bk.put(ws, r, 4, val(rd.get(key)), "input", nf, **snap)
        bk.put(ws, r, 5, f"={live_ref}", None, nf, align="right")
        bk.put(ws, r, 6, _rd_spread(_a(r, 4, False, False), _a(r, 5, False, False)), None,
               '#,##0;(#,##0);"-"', align="right")
    r = 33
    bk.merge(ws, r, 1, r, 3, "Latest actual revenue growth", "label", indent=1, font_size=9)
    bk.put(ws, r, 4, f"={lat_live}", None, "pct2", align="right")
    bk.put(ws, r, 5, f"={lat_live}", None, "pct2", align="right")
    # right: probability-weighted + DDM
    bk.merge(ws, 28, 7, 28, 9, "Probability-weighted & DDM", "hdr")
    bk.header_cells(ws, 28, 10, ["Value"])
    pr = {"font_size": 9}
    items = [("Probability-weighted intrinsic value (INR)", f"={S['pw']}", "price"),
             ("  vs current price", f'=IF(AND(ISNUMBER({S["pw"]}),{ASM["current_price"]}>0),{S["pw"]}/{ASM["current_price"]}-1,"n/a")', "pct")]
    for k, (lab, f, nf) in enumerate(items):
        bk.merge(ws, 29 + k, 7, 29 + k, 9, lab, "label", indent=1, bold=(k == 0), **pr)
        bk.put(ws, 29 + k, 10, f, None, nf, align="right", bold=(k == 0))
    if ddm:
        dr = 31
        rows_d = [
            ("DDM value / share  = D1 / (Ke - g)", f'=IF({W["ke"]}>{ASM["terminal_growth"]},{D["dps"]}/({W["ke"]}-{ASM["terminal_growth"]}),"n/a")', "price"),
            ("  D1: expected DPS, next 12M (INR)", f"={D['dps']}", "price"),
            ("  Dividends / Year-1 FCFF", f'=IF({_ref(S_DCF, R["fcffy"], cY(1))}>0,{H.last("div")}/{_ref(S_DCF, R["fcffy"], cY(1))},"n/a")', "pct"),
            ("  DDM premium vs intrinsic value", f'=IF(AND(ISNUMBER({_a(dr, 10)}),{D["px_a"]}>0),{_a(dr, 10)}/{D["px_a"]}-1,"n/a")', "pct"),
            ("  Payout flag", f'=IF(OR(NOT(ISNUMBER({_a(dr + 2, 10)})),IF(ISNUMBER({_a(dr + 2, 10)}),{_a(dr + 2, 10)}>={DDM_PAYOUT_FLAG},FALSE)),'
                              f'IF({_ref(S_DCF, R["fcffy"], cY(1))}<=0,"FLAG: payout not covered","OK"),'
                              f'"FLAG: payout not covered")', None),
        ]
        rows_d[4] = ("  Payout flag", f'=IF({_ref(S_DCF, R["fcffy"], cY(1))}<=0,"FLAG: payout not covered",IF({_a(dr + 2, 10)}>={DDM_PAYOUT_FLAG},'
                                      f'"FLAG: payout not covered","OK"))', None)
        for k, (lab, f, nf) in enumerate(rows_d):
            bk.merge(ws, dr + k, 7, dr + k, 9, lab, "label", indent=1, bold=(k == 0), **pr)
            bk.put(ws, dr + k, 10, f, None, nf, align="right", bold=(k == 0))
        out["ddm_cell"] = _ref(S_DASH, dr, 10)
        out["ddm_ratio_cell"] = _ref(S_DASH, dr + 2, 10)
        out["ddm_flag_cell"] = _ref(S_DASH, dr + 4, 10)
        ws.merge_range(dr, 11, dr + 4, 12, "", bk.fmt(text_wrap=True, valign="top", font_size=8, italic=True, font_color="#666666"))
        bk.put(ws, dr, 11, "Gordon DDM cross-check: D1 / (Ke - g) with the model Ke (incl. ESG premium).  FLAG when dividends consume "
                           "95 %+ of Year-1 FCFF.", "muted", font_size=8, text_wrap=True, valign="top", italic=True)
    else:
        bk.merge(ws, 31, 7, 31, 12, "DDM cross-check not applicable (the company pays no dividends).", "muted", italic=True, font_size=9)
    ws.set_row(36, 36)
    bk.merge(ws, 36, 1, 36, 12, "Reverse-DCF reading:  " + str(rd.get("interpretation", "Reverse DCF not computed for this run.")), "muted",
             font_size=8, text_wrap=True, valign="top", italic=True, indent=1)
    ws.set_row(37, 6)

    # ---- tornado ---------------------------------------------------------------------------------------------------------------- #
    TR = 38
    bk.section(ws, TR, 1, 12, "TORNADO SENSITIVITY  (one-way, INR per share vs base; live links to Sensitivity & Scenarios)")
    bk.header_cells(ws, TR + 1, 1, ["Driver", "", "", "Downside", "Upside", "Swing"])
    keymap = (("WACC", "wacc"), ("Beta", "beta"), ("ROIC", "roic"), ("Growth", "growth"), ("Margin", "margin"), ("Terminal g", "g"),
              ("Haircut", "haircut"))
    order = []
    for rec in (res.tornado_sensitivity or []):
        for kw_, key in keymap:
            if kw_.lower() in str(rec["driver"]).lower() and key not in order:
                order.append(key)
                break
    for key in ("wacc", "beta", "roic", "growth", "margin", "g", "haircut"):
        if key not in order:
            order.append(key)
    tn = len(order)
    tr_ = S["t_row"]
    for k, key in enumerate(order):
        r = TR + 2 + k
        src = tr_[key]
        bk.merge(ws, r, 1, r, 3, f"={_ref(S_SEN, src, 1)}", None, indent=1, font_size=9)
        bk.put(ws, r, 4, f"={_ref(S_SEN, src, 6)}", None, '#,##0.00;(#,##0.00);"-"', align="right")
        bk.put(ws, r, 5, f"={_ref(S_SEN, src, 7)}", None, '#,##0.00;(#,##0.00);"-"', align="right")
        bk.put(ws, r, 6, f"={_ref(S_SEN, src, 8)}", None, "price", align="right", bold=True)
    tor_first, tor_last = TR + 2, TR + 1 + tn
    bk.merge(ws, tor_last + 1, 1, tor_last + 1, 6, "Sorted by swing at export; ranks stay live on the Sensitivity tab.", "muted", italic=True,
             font_size=8)
    tch = wb.add_chart({"type": "bar"})
    tch.add_series({"name": "Downside vs base", "categories": [S_DASH, tor_first, 1, tor_last, 1], "values": [S_DASH, tor_first, 4, tor_last, 4],
                    "fill": {"color": NOTHING_RED}, "gap": 40, "overlap": 100})
    tch.add_series({"name": "Upside vs base", "categories": [S_DASH, tor_first, 1, tor_last, 1], "values": [S_DASH, tor_first, 5, tor_last, 5],
                    "fill": {"color": "#2E7D32"}})
    _style_chart(tch, "Tornado: change in value per share vs base (INR)")
    tch.set_x_axis(_axis('#,##0', None))
    tch.set_y_axis({**_axis(grid=False), "reverse": True, "label_position": "low"})
    tch.set_size({"width": 560, "height": 290})
    ws.insert_chart(TR + 2, 7, tch, {"x_offset": 4, "y_offset": 4})
    ff0 = TR + 2 + 16
    sotp = res.sotp_summary
    sotp_h = (len(sotp["segments"]) + 9) if sotp else 0
    XH = SOTP_XCHECK_ROWS if bk.sotp_refs else 0
    cd = ff0 + 2 + 16 + sotp_h + XH + 1 + 17 + 17 + 2      # chart-data block sits below the four charts

    # ---- football field ------------------------------------------------------------------------------------------------------------- #
    bk.section(ws, ff0, 1, 12, "VALUATION FOOTBALL FIELD  (INR per share; Gordon DCF, exit multiple, peer comps, DDM, SOTP, 52-week range)")
    banner(ff0 + 1)
    bk.header_cells(ws, ff0 + 2, 1, ["Method", "", "", "Low", "Point", "High"])
    names = {"52_week_range": "52-week trading range", "gordon_dcf": "Gordon DCF (WACC / g band)",
             "exit_multiple_dcf": "Exit-multiple DCF (+/-2x)", "peer_comps_band": "Peer comps (EV/EBITDA band)",
             "ddm_value": "DDM (Ke +/-100 bp)", "sotp_range": "Sum-of-the-parts"}
    ffr = res.football_field_ranges or {}
    ff_live = _ff_live_map(bk, res, "fcff", {"ASM": ASM, "S": S, "H": H, "D": D, "price": ASM["current_price"],
                                              "point_gordon": D["px_g"], "ddm_cell": out.get("ddm_cell"), "dps": D["dps"],
                                              "ke": W["ke"], "g": ASM["terminal_growth"],
                                              "legacy_sotp_pt": (_a(ff0 + 2 + 16 + 2 + len(sotp["segments"]) + 2, 8) if sotp else None)})
    ff_rows = []
    for k, key in enumerate(FOOTBALL_FIELD_KEYS):
        r = ff0 + 3 + k
        rec = ffr.get(key)
        bk.merge(ws, r, 1, r, 3, names.get(key, key) + ("" if rec else "  (not available)"), "label", indent=1, font_size=9)
        if rec:
            lv = ff_live.get(key) or (None, None, None)
            if key == "peer_comps_band":
                # the engine band is already on TTM EBITDA: link to its chart-data columns, never re-base again
                lv = tuple(f"={_a(cd + 2 + k, c)}" for c in (5, 6, 7))
            for j, kk in enumerate(("low", "point", "high")):
                if lv[j]:
                    bk.put(ws, r, 4 + j, lv[j], None, "price", align="right", bold=(j == 1))
                else:
                    bk.put(ws, r, 4 + j, _fnum(rec[kk]), "input", "price", **snap)
        else:
            for j in range(3):
                bk.put(ws, r, 4 + j, "n/a", "muted", align="right")
        ff_rows.append((names.get(key, key) if rec else f"{names.get(key, key)} (n/a)", rec))
    rp = ff0 + 3 + len(FOOTBALL_FIELD_KEYS)
    bk.merge(ws, rp, 1, rp, 3, "Current market price  (live; drawn as a tick)", "label", indent=1, bold=True, font_size=9)
    bk.put(ws, rp, 5, f"={ASM['current_price']}", None, "price", bold=True, align="right")
    # chart helper block (below)
    bk.section(ws, cd, 1, 12, "CHART DATA  (live links feeding the charts above)")
    fh = cd + 1
    bk.header_cells(ws, fh, 1, ["Football field", "Base (hidden)", "Point - low", "High - point", "Engine low", "Engine point", "Engine high", "Max gap (live vs engine)"])
    pr_ = ASM["current_price"]
    for k, (label, rec) in enumerate(ff_rows):
        r = fh + 1 + k
        lo_c, pt_c, hi_c = (_a(ff0 + 3 + k, c) for c in (4, 5, 6))
        bk.put(ws, r, 1, label, "label", text_wrap=True, font_size=9)
        if rec:
            bk.put(ws, r, 2, f"=IF(ISNUMBER({lo_c}),{lo_c},0)", None, "price", align="right")
            bk.put(ws, r, 3, f"=IFERROR(MAX({pt_c}-{lo_c},0),0)", None, "price", align="right")
            bk.put(ws, r, 4, f"=IFERROR(MAX({hi_c}-{pt_c},0),0)", None, "price", align="right")
            _ff_engine_cols(bk, ws, r, rec, bool(ff_live.get(FOOTBALL_FIELD_KEYS[k])), snap)
        else:
            for c in (2, 3, 4):
                bk.put(ws, r, c, 0, None, "price", align="right")
    r = fh + 1 + len(ff_rows)
    bk.put(ws, r, 1, "Current price", "label", font_size=9)
    bk.put(ws, r, 2, f"={pr_}*0.995", None, "price", align="right")
    bk.put(ws, r, 3, f"={pr_}*0.01", None, "price", align="right")
    bk.put(ws, r, 4, 0, None, "price", align="right")
    ffc = wb.add_chart({"type": "bar", "subtype": "stacked"})
    cats = [S_DASH, fh + 1, 1, r, 1]
    ffc.add_series({"name": "Base", "categories": cats, "values": [S_DASH, fh + 1, 2, r, 2], "fill": {"none": True},
                    "border": {"none": True}, "gap": 50})
    pts = [{"fill": {"color": OBSIDIAN}} for _ in ff_rows] + [{"fill": {"color": NOTHING_RED}}]
    ffc.add_series({"name": "Low to point", "categories": cats, "values": [S_DASH, fh + 1, 3, r, 3], "points": pts})
    ffc.add_series({"name": "Point to high", "categories": cats, "values": [S_DASH, fh + 1, 4, r, 4],
                    "points": [{"fill": {"color": "#8E8E93"}} for _ in ff_rows] + [{"fill": {"color": NOTHING_RED}}]})
    _style_chart(ffc, "Valuation Football Field (INR / share; red tick = current price)", legend=None)
    floor = [float(v["low"]) for v in ffr.values() if v] + [float(res.company.current_price)]
    ffc.set_x_axis({**_axis('#,##0', None), "min": max(0.0, float(int(min(floor) * 0.8 / 10) * 10))})
    ffc.set_y_axis({**_axis(grid=False), "reverse": True})
    ffc.set_size({"width": 560, "height": 300})
    ws.insert_chart(ff0 + 2, 7, ffc, {"x_offset": 4, "y_offset": 2})
    nxt = ff0 + 2 + 16

    # ---- SOTP ------------------------------------------------------------------------------------------------------------------------ #
    if sotp:
        bk.section(ws, nxt, 1, 12, "SUM-OF-THE-PARTS CROSS-CHECK  (segment EBITDA x EV/EBITDA, bridged with the DCF's net claims)")
        bk.header_cells(ws, nxt + 1, 1, ["Segment", "", "Sector", "", "Revenue", "EBITDA", "EV/EBITDA", "Segment EV", "Weight", "Valued?"])
        s_first = nxt + 2
        for k, seg in enumerate(sotp["segments"]):
            r = s_first + k
            bk.merge(ws, r, 1, r, 2, seg["name"], "label", indent=1, font_size=9)
            bk.merge(ws, r, 3, r, 4, seg["sector"], "muted", font_size=9)
            bk.put(ws, r, 5, _fnum(seg["revenue_cr"]), "input", "cr", **snap)
            bk.put(ws, r, 6, _fnum(seg["ebitda_cr"]), "input", "cr", **snap)
            bk.put(ws, r, 7, _fnum(seg["multiple"]), "input", "mult", **snap)
            bk.put(ws, r, 10, 1 if seg["valued"] else 0, "input", "int", align="center", locked=True)
            bk.put(ws, r, 8, f"=IF({_a(r, 10, False, False)}=1,{_a(r, 6, False, False)}*{_a(r, 7, False, False)},0)", None, "cr", align="right")
        s_last = s_first + len(sotp["segments"]) - 1
        ev_rng = _lrng(s_first, 8, s_last, 8)
        for k in range(len(sotp["segments"])):
            r = s_first + k
            bk.put(ws, r, 9, f'=IF(SUM({ev_rng})>0,{_a(r, 8, False, False)}/SUM({ev_rng}),"n/a")', None, "pct", align="right")
        rt = s_last + 1
        bk.merge(ws, rt, 1, rt, 3, "Total segment EV  (INR Cr)", "label", bold=True, indent=1)
        bk.put(ws, rt, 8, f"=SUM({ev_rng})", None, "cr", bold=True, align="right")
        bk.merge(ws, rt + 1, 1, rt + 1, 3, "Plus: DCF net bridge (cash, investments less debt & claims)", "label", indent=1, font_size=9)
        bk.put(ws, rt + 1, 8, f"=SUM({D['claims_rng']})", None, "cr", align="right")
        bk.merge(ws, rt + 2, 1, rt + 2, 3, "SOTP value per share (INR)", "label", bold=True, indent=1)
        bk.put(ws, rt + 2, 8, f"=IF({D['sh_a']}>0,(({_a(rt, 8)}+{_a(rt + 1, 8)})*{D['accf_a']}+{D['idiv_a']})/{D['sh_a']},0)", None, "price",
               bold=True, align="right", bg_color=CARD_BG)
        bk.merge(ws, rt + 3, 1, rt + 3, 3, "SOTP premium / (discount) to DCF", "label", indent=1)
        bk.put(ws, rt + 3, 8, f"=IF({D['px_a']}>0,{_a(rt + 2, 8)}/{D['px_a']}-1,0)", None, "pct", align="right")
        bk.merge(ws, rt + 4, 1, rt + 4, 3, "SOTP range (engine snapshot, multiples +/-15 % or band)", "label", indent=1, font_size=9)
        bk.put(ws, rt + 4, 7, _fnum(sotp["price_low"]), "input", "price", **snap)
        bk.put(ws, rt + 4, 8, _fnum(sotp["price_high"]), "input", "price", **snap)
        bk.merge(ws, rt + 5, 1, rt + 5, 12,
                 f"Segment coverage: revenue {sotp['revenue_coverage_pct']:.0%}, EBIT {sotp['ebit_coverage_pct']:.0%} of consolidated "
                 f"({'reconciles' if sotp['reconciles'] else 'does NOT reconcile'}).  {sotp['method']}", "muted", italic=True, font_size=8)
        out["sotp_cell"] = _ref(S_DASH, rt + 2, 8)
        nxt = rt + 7
    if bk.sotp_refs:
        _write_sotp_xcheck(bk, ws, nxt, ASM, D["px_a"])
        out["sotp_xcheck_row"] = nxt
        nxt += XH

    # ---- charts -------------------------------------------------------------------------------------------------------------------- #
    CH0, CH1 = nxt + 1, nxt + 17
    bk.section(ws, nxt, 1, 12, "VALUATION CHARTS  (native Excel charts, driven by live cells)")
    cd2 = cd + 3 + len(ff_rows) + 3
    bk.section(ws, cd2, 1, 12, "CHART DATA  (continued)")
    bk.header_cells(ws, cd2 + 1, 1, ["EV-to-Equity bridge", "Base (hidden)", "Increase", "Decrease", "Total"])
    ev, pvx, pvtv = D["ev_a"], D["pvx_a"], D["pvtv_a"]
    debt, lease, mi, cash, opt, eq = D["debt_a"], D["lease_a"], D["mi_a"], D["cash_a"], D["opt_a"], D["eq_a"]
    nonop, pref, pen = D["nonop_a"], D["pref_a"], D["pen_a"]
    after_debt = f"{ev}+{debt}+{lease}"
    after_mi = f"{after_debt}+{mi}+{opt}"
    after_cash = f"{after_mi}+{cash}"
    after_nonop = f"{after_cash}+{nonop}"
    after_pp = f"{after_nonop}+{pref}+{pen}"
    acc_step = f"{D['eqfy_a']}*({D['accf_a']}-1)+{D['idiv_a']}"
    wf = [
        ("PV Explicit FCFF", None, f"={pvx}", None, None),
        ("PV Terminal Value", f"={pvx}", f"={pvtv}", None, None),
        ("Enterprise Value", None, None, None, f"={ev}"),
        ("Less: Debt & Leases", f"=MAX(0,{after_debt})", None, f"=-({debt}+{lease})", None),
        ("Less: Minority & Options", f"=MAX(0,{after_mi})", None, f"=-({mi}+{opt})", None),
        ("Plus: Cash", f"=MAX(0,{after_mi})", f"={cash}", None, None),
        ("Plus: Non-Op Investments", f"=MAX(0,{after_cash})", f"=MAX({nonop},0)", None, None),
        ("Less: Preferred & Pension", f"=MAX(0,{after_pp})", None, f"=-({pref}+{pen})", None),
        ("FY-End Accretion, net", f"=MAX(0,MIN({after_pp},{after_pp}+{acc_step}))", f"=MAX({acc_step},0)", f"=MAX(-({acc_step}),0)", None),
        ("Equity Value", None, None, None, f"={eq}"),
    ]
    for i, (label, base, inc, dec, tot) in enumerate(wf):
        r = cd2 + 2 + i
        bk.put(ws, r, 1, label, "label", text_wrap=True)
        ws.set_row(r, 28)
        for j, x in enumerate((base, inc, dec, tot)):
            if x is None:
                bk.put(ws, r, 2 + j, None, "calc", "cr")
            else:
                bk.put(ws, r, 2 + j, x, None, "cr", align="right")
    bk.header_cells(ws, cd2 + 1, 7, ["Scenario valuation", "INR / share"])
    scen_rows = [(nm, f"={S['refs'][nm]['px']}") for nm in S["scen_names"]] + [("Current Market Price", f"={ASM['current_price']}")]
    for i, (label, x) in enumerate(scen_rows):
        bk.put(ws, cd2 + 2 + i, 7, label, "label", text_wrap=True)
        bk.put(ws, cd2 + 2 + i, 8, x, None, "price", align="right")
    bk.header_cells(ws, cd2 + 1, 10, ["Capital structure", "Weight"])
    bk.put(ws, cd2 + 2, 10, "Market Value of Equity", "label", text_wrap=True)
    bk.put(ws, cd2 + 2, 11, f"={W['wE']}", None, "pct", align="right")
    bk.put(ws, cd2 + 3, 10, "Market Value of Debt (incl. leases)", "label", text_wrap=True)
    bk.put(ws, cd2 + 3, 11, f"={W['wD']}", None, "pct", align="right")
    # disclaimers + attribution at the very bottom of the dashboard
    dr_ = _write_provenance(bk, ws, cd2 + 2 + len(wf) + 1, ASM, res) + 0
    ws.set_row(dr_, 46)
    bk.merge(ws, dr_, 1, dr_, 12, _disclaimer(bk.ai_active), "muted", italic=True, font_size=8, text_wrap=True, valign="top", indent=1)
    bk.attrib(ws, dr_ + 2, 1, 12)

    sd = S_DASH
    col = wb.add_chart({"type": "column"})
    cats = [S_DCF, R["fy"], cY(1), R["fy"], cY(n)]
    col.add_series({"name": "Revenue", "categories": cats, "values": [S_DCF, R["rev"], cY(1), R["rev"], cY(n)],
                    "fill": {"color": OBSIDIAN}, "gap": 60})
    line = wb.add_chart({"type": "line"})
    line.add_series({"name": "FCFF (right axis)", "categories": cats,
                     "values": [S_DCF, R["fcffy"], cY(1), R["fcffy"], cY(n)], "y2_axis": True,
                     "line": {"color": NOTHING_RED, "width": 2.5},
                     "marker": {"type": "circle", "size": 6, "fill": {"color": NOTHING_RED}, "border": {"color": NOTHING_RED}}})
    col.combine(line)
    _style_chart(col, "Revenue & FCFF Projection  (INR Cr)")
    col.set_x_axis(_axis(grid=False))
    col.set_y_axis(_axis("#,##0", "Revenue"))
    line.set_y2_axis({"name": "FCFF", "num_format": "#,##0", "num_font": {"name": "Arial", "size": 8, "color": "#555555"},
                      "name_font": {"name": "Arial", "size": 8, "bold": False, "color": "#555555"}})
    ws.insert_chart(CH0, 1, col, {"x_offset": 4, "y_offset": 4})
    wfc = wb.add_chart({"type": "column", "subtype": "stacked"})
    r1, r2 = cd2 + 2, cd2 + 11
    names_ = ("Base", "Increase", "Decrease", "Total")
    colors = (None, "#8FD19E", "#F4949A", "#B5B5BC")
    for j in range(4):
        spec: dict[str, Any] = {"name": names_[j], "categories": [sd, r1, 1, r2, 1], "values": [sd, r1, 2 + j, r2, 2 + j], "gap": 40}
        if j == 0:
            spec.update({"fill": {"none": True}, "border": {"none": True}})
        else:
            spec.update({"fill": {"color": colors[j]}, "border": {"none": True},
                         "data_labels": {"value": True, "num_format": '#,##0;;;', "font": {"name": "Arial", "size": 7, "bold": True,
                                                                                         "color": "#111111"}}})
        wfc.add_series(spec)
    _style_chart(wfc, "EV-to-Equity Valuation Bridge  (INR Cr)", legend=None)
    wfc.set_x_axis({**_axis(grid=False), "num_font": {"name": "Arial", "size": 7, "color": "#555555"}})
    wfc.set_y_axis(_axis("#,##0"))
    ws.insert_chart(CH0, 7, wfc, {"x_offset": 4, "y_offset": 4})
    dn = wb.add_chart({"type": "doughnut"})
    dn.add_series({"name": "Capital structure", "categories": [sd, cd2 + 2, 10, cd2 + 3, 10], "values": [sd, cd2 + 2, 11, cd2 + 3, 11],
                   "points": [{"fill": {"color": OBSIDIAN}}, {"fill": {"color": NOTHING_RED}}],
                   "data_labels": {"percentage": True, "font": {"name": "Arial", "size": 10, "bold": True, "color": "#FFFFFF"}}})
    dn.set_hole_size(55)
    _style_chart(dn, "WACC Capital Structure  (Market Value Weights)")
    ws.insert_chart(CH1, 1, dn, {"x_offset": 4, "y_offset": 4})
    sc = wb.add_chart({"type": "column"})
    ns = len(scen_rows)
    sc.add_series({"name": "Value per share (INR)", "categories": [sd, cd2 + 2, 7, cd2 + 1 + ns, 7],
                   "values": [sd, cd2 + 2, 8, cd2 + 1 + ns, 8], "gap": 70,
                   "points": [{"fill": {"color": NOTHING_RED}}, {"fill": {"color": OBSIDIAN}}, {"fill": {"color": "#2E7D32"}},
                              {"fill": {"color": "#B26A00"}}, {"fill": {"color": "#8E8E93"}}],
                   "data_labels": {"value": True, "num_format": '"₹"#,##0', "font": {"name": "Arial", "size": 9, "bold": True}}})
    _style_chart(sc, "Scenario Valuation vs Current Market Price  (INR / share)", legend=None)
    sc.set_x_axis(_axis(grid=False))
    sc.set_y_axis(_axis('"₹"#,##0'))
    ws.insert_chart(CH1, 7, sc, {"x_offset": 4, "y_offset": 4})
    ws.set_first_sheet()
    ws.activate()
    return out


# =========================================================================== #
# EXCESS RETURN (RESIDUAL INCOME) WORKBOOK  -  Banks / NBFCs / Insurance
# =========================================================================== #
# Model (identical to dcf_engine.compute_excess_return_*; every figure below is an
# ordinary Excel formula, so the sheet recalculates natively):
#
#     NI_t    = BV_start_t x ROE_t            ROE / payout fade linearly Year 1 -> Year N
#     Charge  = BV_start_t x Ke
#     ER_t    = NI_t - Charge                 PV_t = ER_t / (1 + Ke)^t
#     BV_end  = BV_start + NI x (1 - payout)
#     TV_ER   = BV_end_N x (ROE_T - Ke) / (Ke - g);   PV = TV_ER / (1 + Ke)^N
#     Equity  = BV_0 + sum PV(ER_t) + PV(TV_ER) - options;   Price = Equity / diluted shares
# --------------------------------------------------------------------------- #
def _er_inputs(res: DCFResult) -> dict[str, Any]:
    """Resolved Excess Return inputs, read back from the engine's ``DCFResult``.

    The engine resolves several defaults at run time (terminal ROE = Ke + moat
    spread, Year-1 ROE / payout fall-backs); reading them from the result makes the
    workbook start from exactly the numbers the Python engine used.
    """
    a, wb, tv, proj = res.assumptions, res.wacc_breakdown, res.terminal_value_breakdown, res.projection_df
    n = int(a.forecast_years)
    return {
        "n": n, "ke": float(wb["cost_of_equity"]), "rf": float(wb["rf"]), "erp": float(wb["erp_india"]),
        "beta": float(wb["levered_beta"]),
        "g": float(a.terminal_growth),
        "roe0": float(proj["roe"].iloc[0]), "roet": float(tv["terminal_roe"]),
        "p0": float(proj["payout_ratio"].iloc[0]), "pt": float(tv["terminal_payout_ratio"]),
        "roet_linked": a.terminal_roe is None,        # terminal ROE = Ke + spread
        "p0_linked": a.initial_payout_ratio is None,  # Year-1 payout = sustainable terminal payout
        "bv0": float(res.company.historical_df["total_equity"].iloc[-1]),
    }


# --------------------------------------------------------------------------- #
# ER Tab 2: Assumptions & Drivers
# --------------------------------------------------------------------------- #
def _er_assumptions(bk: _Book, res: DCFResult) -> dict[str, str]:
    """Inputs sheet of the Excess Return workbook; returns ``{key: absolute sheet-qualified ref}``."""
    ws = bk.ws[S_ASM]
    a, co = res.assumptions, res.company
    P = _er_inputs(res)
    NOTE, PRIM = _notes_map(res, _ER_NOTE_KEYS)
    AIK = _ai_assumption_keys(res, bk.ai)
    for c, w in ((0, 2), (1, 52), (2, 22), (3, 12), (4, 42), (5, 82), (6, 19)):
        ws.set_column(c, c, w)
    bk.title(ws, 0, 1, 6, "ASSUMPTIONS & DRIVERS  |  EXCESS RETURN MODEL  |  SINGLE SOURCE OF TRUTH FOR EVERY INPUT")
    bk.merge(ws, 1, 1, 1, 6,
             "Colour code:  BLUE = hard-coded input (edit here)   |   BLACK = same-sheet formula   |   "
             "GREEN = cross-sheet link.   All other tabs recalculate live from this sheet.   "
             "Analyst Review = engine sign-off status (REQUIRED / REVIEW / VERIFIED); AMBER cells tagged [AI OVERRIDE - USER APPROVED] carry an approved AI value.",
             "muted", italic=True, font_size=9)
    bk.merge(ws, 2, 1, 2, 6,
             f"Route: {MODEL_LABELS['excess_return']}.  Equity is valued directly: debt is raw material for a lender, so there "
             "is no WACC, no enterprise value, no debt deduction and no working-capital forecast.",
             "muted", italic=True, font_size=9)
    bk.header_cells(ws, 3, 1, ["Parameter", "Value", "Unit", "Data Lineage / Source", "Notes / Rationale", "Analyst Review"])
    ws.freeze_panes(4, 0)

    refs: dict[str, str] = {}
    row = [4]

    def sect(text: str) -> None:
        bk.section(ws, row[0], 1, 6, text)
        row[0] += 1

    def inp(key: str, label: str, value: Any, nf: str | None, unit: str, lineage: str,
            note: str, role: str = "input", validation: dict | None = None, **kw: Any) -> None:
        r = row[0]
        rec = NOTE.get(key)
        level = rec["human_review"] if rec else None
        if rec and key in PRIM:
            note = _note_text(rec)
        ai = key in AIK
        status = rec["signoff_status"] if rec else _fallback_signoff(lineage, ai)
        tint = {"bg_color": AMBER_BG} if (status == "REQUIRED" or level == "HIGH") else {}
        if ai:
            label = _format_label_tag(label, TAG_AI_OVERRIDE)
            lineage = _format_lineage_tag(lineage, TAG_AI_OVERRIDE)
        bk.put(ws, r, 1, label, "label", indent=1, bold=(level == "HIGH" or ai), **tint)
        extra = dict(kw)
        extra.setdefault("align", "left" if isinstance(value, str) else "right")
        if ai:
            extra.update(_AI_CELL_STYLE)
            bk.ai_cells.append((S_ASM, r, 2, key))
        bk.put(ws, r, 2, value, role, nf, **extra)
        bk.put(ws, r, 3, unit, "muted", align="center", font_size=9, **tint)
        bk.put(ws, r, 4, lineage, "muted", font_size=9, text_wrap=True, valign="top", **tint)
        bk.put(ws, r, 5, note, "muted", font_size=9, text_wrap=True, valign="top", **tint)
        text, style = _SIGNOFF_STYLE[status]
        bk.put(ws, r, 6, text, "label", align="center", valign="vcenter", text_wrap=True, **style)
        if len(note) > 95 or len(lineage) > 46:
            ws.set_row(r, max(_wrap_height(note, 88), _wrap_height(lineage, 44)))
        if validation:
            v = dict(validation)
            if v.get("validate") == "list":
                v.setdefault("input_title", "Toggle / choice")
                v.setdefault("input_message", "Dropdown: 1 = on, 0 = off.")
                v.setdefault("error_title", "Invalid value")
                v.setdefault("error_message", "Choose one of the listed values.")
            ws.data_validation(r, 2, r, 2, v)
        refs[key] = _ref(S_ASM, r, 2)
        row[0] += 1

    cl = lambda k: _lineage(res, k, True)  # noqa: E731
    ml = lambda k: _lineage(res, k)        # noqa: E731

    sect("1.  COMPANY & MARKET DATA   (source: result.company)")
    inp("company_name", "Company name", co.company_name, None, "text", cl("company_name"), "Display name.")
    inp("ticker", "Ticker", co.ticker, None, "text", cl("ticker"), "Exchange symbol.")
    inp("sector", "Sector", co.sector, None, "text", cl("sector"), "Sector label; selects the sector beta.")
    inp("data_source", "Data source", co.data_source, None, "text", cl("data_source"), "Origin of the financial statements.")
    inp("archetype", "Pre-flight archetype", co.archetype, None, "text", "[PRE-FLIGHT CLASSIFIER] ingest.classify_archetype",
        "Layer 2 classification that routed this company to the Excess Return model.")
    inp("current_price", "Current share price", _fnum(co.current_price), "price", "INR/share", cl("current_price"),
        "Market price used for upside / downside and the current P/B.")
    inp("diluted_shares_cr", "Diluted shares outstanding", _fnum(co.diluted_shares_cr), "num2", "Cr shares",
        cl("diluted_shares_cr"), "INR Cr / Cr shares = INR per share.")
    inp("market_cap_cr", "Market capitalisation", _fnum(co.market_cap_cr), "cr", "INR Cr", cl("market_cap_cr"),
        "Reference only (current P/B uses price x diluted shares).")
    inp("beta", "Regression beta (levered)", _fnum(co.beta), "num3", "x", cl("beta"),
        "Used unless a beta override or the bottom-up beta is switched on below.")
    inp("beta_source_code", "Beta source (ingest)", str(co.beta_source), None, "enum", cl("beta_source"),
        "nse_regression_2y = 2-year NSE regression; bottom_up_fallback = sector beta when the regression failed.")
    inp("annual_only_bs", "Annual-only balance sheet? (1 = yes)", 1 if co.annual_only_balance_sheet and _roll_forward_plan(res)["basis"] != "interim_bs_date" else 0, "int", "flag",
        cl("quarterly_balance_sheet_available"),
        "Structural: 1 when no quarter-aligned balance sheet exists; drives the default timing (stub off + FY-end accretion).",
        role="calc", bold=True, bg_color=CARD_BG)

    sect("2.  MACRO & COUNTRY RISK   (India: risk-free rate and equity risk premium)")
    inp("india_10y_gsec", "India 10Y G-Sec yield", _fnum(a.india_10y_gsec), "pct2", "% p.a.", ml("india_10y_gsec"),
        "Nominal INR government yield; embeds sovereign default risk.")
    inp("sovereign_default_spread", "India sovereign default spread", _fnum(a.sovereign_default_spread), "pct2", "% p.a.",
        ml("sovereign_default_spread"), "Stripped from the G-Sec yield to obtain the clean INR risk-free rate (Rf).")
    inp("mature_market_erp", "Mature-market equity risk premium", _fnum(a.mature_market_erp), "pct2", "% p.a.",
        ml("mature_market_erp"), "Implied ERP of a mature market (US).")
    inp("india_crp", "India country risk premium", _fnum(a.india_crp), "pct2", "% p.a.", ml("india_crp"),
        "Total India ERP = mature ERP + CRP.")

    as_of = _iso_day(getattr(res, "macro_as_of", None)) or _dt.date.fromisoformat(str(MACRO_DATA_AS_OF)[:10])
    inp("macro_as_of", "Macro data as-of date  (MACRO_DATA_AS_OF)", _xl_serial(as_of), "date", "date",
        f"{TAG_MACRO} damodaran_data.MACRO_DATA_AS_OF", "Vintage of the Rf / ERP / CRP table (shown on the Executive Dashboard).",
        role="calc", bold=True, bg_color=CARD_BG)
    inp("macro_age_days", "Macro table age at the valuation date (live)", "=0", "num1", "days",
        f"{TAG_ENGINE} damodaran_data.macro_data_age_days", "Valuation date - macro as-of date; > 60 days with no G-Sec override WARNs.",
        role="calc", align="right")
    inp("gsec_overridden", "10Y G-Sec yield analyst / AI overridden? (1 = yes)",
        1 if _lineage(res, "india_10y_gsec") in (TAG_USER, TAG_AI_OVERRIDE) else 0, "int", "flag", ml("india_10y_gsec"),
        "Static from the lineage at export: an overridden yield cannot be stale.", role="calc", bold=True, bg_color=CARD_BG)

    sect("3.  BETA SELECTION")
    inp("beta_override", "Levered beta override (0 = not used)", _fnum(a.beta_override or 0.0), "beta_ov", "x",
        ml("beta_override"), "Highest priority when > 0.", validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("use_bottom_up_beta", "Use bottom-up sector beta? (1 = yes, 0 = no)", 1 if a.use_bottom_up_beta else 0, "int",
        "toggle", ml("use_bottom_up_beta"),
        "Financials are NOT re-levered (debt is raw material): the sector beta below is used as is.",
        validation={"validate": "list", "source": [0, 1]})
    inp("bottom_up_unlevered_beta", "Sector beta (bottom-up)", _fnum(_bottom_up_unlevered(a)[0]), "num3", "x",
        ml("bottom_up_unlevered_beta"), "Sector benchmark beta.")
    prec = res.wacc_breakdown.get("beta_precision") or {}
    ci = prec.get("ci_95")
    inp("esg_exclusion_premium_bps", "ESG / exclusion premium on cost of equity", _fnum(a.esg_exclusion_premium_bps), "num1",
        "bps", ml("esg_exclusion_premium_bps"), "Visible surcharge added to Ke (sin / excluded sectors); 0 = none.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("beta_is_regression", "Beta source is the 2-year NSE regression? (live)",
        f'=IF({refs["beta_source_code"]}="nse_regression_2y",1,0)', "int", "flag", f"{TAG_ENGINE} ingest.beta_source",
        "The precision blend applies to a regression beta only (the cash adjustment is an FCFF-route feature).",
        role="calc", bold=True, bg_color=CARD_BG)
    r2v, sev = prec.get("r_squared"), prec.get("std_error")
    inp("beta_r2", "Regression R-squared", _fnum(r2v) if (r2v is not None and math.isfinite(float(r2v))) else "n/a", "num3", "R2",
        f"{TAG_ENGINE} company.beta_diagnostics", "From ingest.  'n/a' = not recorded.")
    inp("beta_se", "Regression standard error of beta", _fnum(sev) if (sev is not None and math.isfinite(float(sev))) else "n/a",
        "num3", "x", f"{TAG_ENGINE} company.beta_diagnostics", "From ingest.  'n/a' = not recorded.")
    inp("beta_ci_lo", "Beta 95 % CI low (Blume-adjusted)", _fnum(ci[0]) if ci else "n/a", "num3", "x",
        f"{TAG_ENGINE} company.beta_diagnostics", "Shown for transparency.")
    inp("beta_ci_hi", "Beta 95 % CI high (Blume-adjusted)", _fnum(ci[1]) if ci else "n/a", "num3", "x",
        f"{TAG_ENGINE} company.beta_diagnostics", "Shown for transparency.")
    tg = f"{TAG_ENGINE} dcf_engine beta constants"
    inp("beta_low_r2", "Low-precision test: R-squared below", float(BETA_LOW_R2), "num2", "R2", tg, "BETA_LOW_R2.")
    inp("beta_low_se", "Low-precision test: standard error above", float(BETA_LOW_SE), "num2", "x", tg, "BETA_LOW_SE.")
    inp("beta_blend_w", "Low-precision blend: weight on the regression beta", float(BETA_BLEND_WEIGHT), "num2", "weight", tg,
        "BETA_BLEND_WEIGHT: 50 / 50 with the (non-relevered) sector beta when the regression is imprecise.")

    sect("4.  RETURN ON EQUITY, PAYOUT & GROWTH DRIVERS")
    inp("initial_roe", "Initial ROE (Year 1)", P["roe0"], "pct2", "% of book equity", ml("initial_roe"),
        "Fades linearly to the terminal ROE by the final forecast year (latest ROE on average equity)."
        + ("  (Not available in history: starts at the terminal ROE.)" if a.initial_roe is None else ""),
        validation={"validate": "decimal", "criteria": "between", "minimum": -0.5, "maximum": 1.0})
    inp("terminal_roe_mode", "Terminal ROE mode (1 = Ke + moat spread, 0 = fixed input)", 1 if P["roet_linked"] else 0, "int",
        "toggle", ml("terminal_roe"), "1: terminal ROE tracks the cost of equity (Ke + spread).  0: use the fixed value below.",
        validation={"validate": "list", "source": [0, 1]})
    inp("terminal_roe_spread", "Terminal ROE moat spread over Ke", _fnum(a.terminal_roe_spread), "pct2", "pts",
        ml("terminal_roe_spread"), "Durable-franchise premium of ROE over Ke in perpetuity (mode 1).")
    inp("terminal_roe_fixed", "Terminal ROE (fixed input)", P["roet"], "pct2", "% of book equity", ml("terminal_roe"),
        "Used when the mode switch above is 0; holds the engine-resolved value otherwise.",
        validation={"validate": "decimal", "criteria": "between", "minimum": 0.001, "maximum": 1.0})
    inp("terminal_growth", "Terminal growth rate (g)", _fnum(a.terminal_growth), "pct2", "% p.a.", ml("terminal_growth"),
        "Framework ceiling: cannot exceed the clean risk-free rate; must stay below Ke.")
    inp("initial_payout", "Initial dividend payout ratio (Year 1)", P["p0"], "pct2", "% of net income",
        ml("initial_payout_ratio"), "Fades linearly to the sustainable terminal payout (1 - g / terminal ROE).",
        validation={"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 1})
    inp("payout_link", "Year-1 payout = sustainable terminal payout? (1 = yes, 0 = use input)",
        1 if P["p0_linked"] else 0, "int", "toggle", ml("initial_payout_ratio"),
        "Fall-back to the sustainable payout when no dividend history exists.", validation={"validate": "list", "source": [0, 1]})
    inp("forecast_years", "Forecast horizon", int(a.forecast_years), "int", "years", ml("forecast_years"),
        "5 or 10 explicit years; the projection tab always carries 10 columns and masks years beyond the horizon.",
        validation={"validate": "list", "source": [5, 10]})
    inp("employee_option_value_cr", "Employee option value deducted", _fnum(a.employee_option_value_cr), "cr", "INR Cr",
        ml("employee_option_value_cr"), "Deducted from equity value.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    _est_nci = max(float(getattr(co, "estimated_minority_interest_cr", 0.0) or 0.0),
                   float(co.historical_df["minority_interest"].iloc[-1]) if "minority_interest" in co.historical_df.columns else 0.0)
    inp("er_nci_cr", "Subsidiary / NCI exposure (SOTP governance flag)", _est_nci, "cr", "INR Cr",
        cl("estimated_minority_interest_cr"),
        "Max of reported minority interest and pre-flight estimated NCI value (> 0 triggers SOTP review WARN).",
        role="calc", align="right")

    sect("5.  IB ADJUSTMENTS  (v2: stub period and Treasury Stock Method ESOP dilution)")
    inp("use_stub_period", "Stub-period discounting? (1 = on, 0 = off)", 1 if a.use_stub_period else 0, "int", "toggle",
        ml("use_stub_period"),
        "On: Year 1 carries only the stub fraction of its excess return and all years are discounted from the valuation date; "
        "off: v1 end-of-year timing (t).",
        validation={"validate": "list", "source": [0, 1]})
    inp("mid_year_convention", "Mid-year convention (1 = yes, 0 = no)", 1 if a.mid_year_convention else 0,
        "int", "toggle", ml("mid_year_convention"),
        "On: Year 1 at stub / 2 and Year t at stub + t - 1.5 (collapses to t - 0.5 when stub = 1.0); off: year-end timing.",
        validation={"validate": "list", "source": [0, 1]})
    inp("valuation_date", "Valuation date", _xl_serial(_valuation_day(res)), "date", "date", ml("valuation_date"),
        "Stub fraction = share of the Indian fiscal year (ends 31-Mar) remaining after this date.",
        validation={"validate": "date", "criteria": ">=", "value": _dt.date(2000, 1, 1)})
    vd, use = refs["valuation_date"], refs["use_stub_period"]
    fy_end = f"IF({vd}>DATE(YEAR({vd}),3,31),DATE(YEAR({vd})+1,3,31),DATE(YEAR({vd}),3,31))"
    inp("stub_cal", "Calendar stub fraction (live)",
        f"=MIN(MAX(({fy_end}-{vd})/365,{MIN_STUB_FRACTION}),1)", "num4", "x of FY",
        f"{TAG_ENGINE} dcf_engine.compute_stub_fraction",
        "(next 31-Mar - valuation date) / 365, clamped to [0.05, 1.0]; independent of the stub switch.",
        role="calc", bold=True, bg_color=CARD_BG, align="right")
    inp("stub_fraction", "Stub fraction applied (live)", f"=IF({use}=1,{refs['stub_cal']},1)", "num4", "x of FY",
        f"{TAG_ENGINE} dcf_engine.DCFAssumptions.effective_stub_fraction",
        "Equals the calendar stub when stubbing is on; 1.0 when it is off.",
        role="calc", bold=True, bg_color=CARD_BG, align="right")
    _write_v4_anchor_rows(inp, refs, res)
    inp("accrete_fy_end_value", "Accrete FY-end equity value to valuation date? (1 = yes)", 1 if a.accrete_fy_end_value else 0,
        "int", "toggle", ml("accrete_fy_end_value"),
        "Annual-only balance sheet with stubbing off: equity x (1 + Ke)^(1 - stub fraction) less pro-rata interim dividends.",
        validation={"validate": "list", "source": [0, 1]})
    inp("accr_years", "Accretion years (live)  = roll-forward years", f"={refs['rf_years_live']}", "num4", "years",
        f"{TAG_ENGINE} dcf_engine.compute_accretion_params", "Elapsed time from the balance-sheet anchor (FY-end or interim) to the valuation date.",
        role="calc", align="right")
    inp("accr_on", "Accretion active? (live)",
        f"=IF(AND({use}=0,{refs['accrete_fy_end_value']}=1,OR({refs['annual_only_bs']}=1,{refs['rf_interim']}=1),{refs['accr_years']}>0),1,0)", "int",
        "flag", f"{TAG_ENGINE} dcf_engine.compute_accretion_params",
        "1 only when stubbing is off, the toggle is on and the balance sheet is annual-only OR anchored on an interim date.",
        role="calc", bold=True, bg_color=CARD_BG, align="right")
    _write_v4_post_rows(inp, refs)
    act = a.actual_interim_dividends_cr
    inp("actual_interim_on", "Use ACTUAL interim dividends instead of the pro-rata estimate? (1 = yes)", 1 if act is not None else 0,
        "int", "toggle", ml("actual_interim_dividends_cr"),
        "On: dividends actually paid between FY-end and the valuation date replace latest annual dividends x elapsed share.",
        validation={"validate": "list", "source": [0, 1]})
    inp("actual_interim_dividends_cr", "Actual interim dividends paid (FY-end to valuation date)", _fnum(act if act is not None else 0.0),
        "cr", "INR Cr", ml("actual_interim_dividends_cr"), "Used only when the switch above is 1 and FY-end accretion is active.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("esop_options_cr", "ESOP options outstanding (Treasury Stock Method)", _fnum(a.esop_options_cr), "num3", "Cr options",
        ml("esop_options_cr"),
        "In-the-money options are exercised and the proceeds repurchase shares; do not also deduct them as an option value above.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    inp("esop_strike_price", "ESOP weighted-average strike price", _fnum(a.esop_strike_price), "price", "INR/share",
        ml("esop_strike_price"), "No dilution when the pre-dilution intrinsic value per share is at or below the strike.",
        validation={"validate": "decimal", "criteria": ">=", "value": 0})
    bk.merge(ws, row[0], 1, row[0], 6,
             "Non-operating investments, preferred stock and unfunded pension are enterprise-value bridge items: the Excess Return "
             "model values equity directly from book value, so they do not apply here.", "muted", italic=True, font_size=8)
    row[0] += 1

    sect("6.  SCENARIO SHOCKS & SENSITIVITY STEPS   (source: dcf_engine)")
    tag = f"{TAG_ENGINE} dcf_engine.ER_SCENARIO_SHOCKS"
    drivers = (("initial_roe", "initial ROE (additive)"), ("terminal_roe", "terminal ROE (additive)"),
               ("terminal_growth", "terminal growth (additive; capped at Rf)"), ("ke", "cost of equity (additive)"))
    SC_KEYS = {"Bear": "Bear", "Bull": "Bull", "Shock": "Regulatory/Macro Shock"}
    for scen in ("Bear", "Bull", "Shock"):
        for key, text in drivers:
            inp(f"{scen}_{key}", f"{SC_KEYS[scen]}: {text}", _fnum(ER_SCENARIO_SHOCKS[SC_KEYS[scen]][key]), "pct2", "pts", tag,
                f"{SC_KEYS[scen]} scenario shock applied to the base case.")
    probs = a.scenario_probabilities or DEFAULT_SCENARIO_PROBABILITIES
    for scen in ("Bear", "Base", "Bull", "Shock"):
        inp(f"prob_{scen}", f"Probability: {SC_KEYS.get(scen, scen)}", _fnum(probs[SC_KEYS.get(scen, scen)]), "pct", "weight",
            ml("scenario_probabilities"), "Weight in the probability-weighted value; the four weights must sum to 100 %.",
            validation={"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 1})
    inp("prob_sum", "Probability check  (sum of the four weights)",
        f"={refs['prob_Bear']}+{refs['prob_Base']}+{refs['prob_Bull']}+{refs['prob_Shock']}", "pct", "check", f"{TAG_ENGINE}",
        "Must equal 100 %.", role="calc", bold=True, bg_color=CARD_BG, align="right")
    ttag = f"{TAG_ENGINE} dcf_engine._er_tornado"
    for key, label, val_, nf in (("tor_ke", "Tornado: cost of equity +/-", 0.01, "pct2"), ("tor_beta", "Tornado: beta +/-", TORNADO_BETA, "num2"),
                                 ("tor_roet", "Tornado: terminal ROE +/-", 0.01, "pct2"), ("tor_roe0", "Tornado: initial ROE +/-", 0.02, "pct2"),
                                 ("tor_g", "Tornado: terminal g +/-", TORNADO_G, "pct2")):
        inp(key, label, float(val_), nf, "range", ttag, "One-way sensitivity range of the tornado table.")
    stag = f"{TAG_ENGINE} dcf_engine.SENSITIVITY_*_STEPS"
    inp("ke_step", "Grid 1 cost-of-equity step", _fnum(SENSITIVITY_WACC_STEPS[3] - SENSITIVITY_WACC_STEPS[2]), "pct2", "pts",
        stag, "Row axis = base Ke + {-2..+2} x step.")
    inp("g_step", "Grid 1 terminal-growth step", _fnum(SENSITIVITY_G_STEPS[3] - SENSITIVITY_G_STEPS[2]), "pct2", "pts",
        stag, "Column axis = base g + {-2..+2} x step.")
    inp("roe_step", "Grid 2 ROE step (terminal and initial)", _fnum(SENSITIVITY_ROE_STEPS[3] - SENSITIVITY_ROE_STEPS[2]),
        "pct2", "pts", stag, "Row axis = terminal ROE, column axis = initial ROE, both base + {-2..+2} x step.")

    end = _write_review_queue(bk, ws, res, row[0] + 1, 1, 5)
    bk.merge(ws, end, 1, end, 5, "Methodology: valuation framework adapted from Prof. Aswath Damodaran (NYU Stern).",
             "muted", italic=True, font_size=8)
    ws.set_row(end + 1, 40)
    bk.merge(ws, end + 1, 1, end + 1, 6, _disclaimer(bk.ai_active), "muted", italic=True, font_size=8, text_wrap=True, valign="top")
    bk.attrib(ws, end + 3, 1, 6)
    bk.put(ws, int(refs["macro_age_days"].split("$")[-1]) - 1, 2,
           f"=MAX({refs['valuation_date'].split('!')[1]}-{refs['macro_as_of'].split('!')[1]},0)", "calc", "num1", align="right")
    return refs


# --------------------------------------------------------------------------- #
# ER Tab 3: Historical Data
# --------------------------------------------------------------------------- #
def _er_historical(bk: _Book, res: DCFResult, ASM: dict[str, str]) -> _Hist:
    """Historical statements plus live Book Equity / ROE / payout ratios."""
    ws = bk.ws[S_HIS]
    co = res.company
    df, years = co.historical_df, list(co.historical_years)
    n, c0 = len(years), 2
    cL, cLin = c0 + n - 1, c0 + n
    ws.set_column(0, 0, 2)
    ws.set_column(1, 1, 50)
    ws.set_column(c0, cL, 12.5)
    ws.set_column(cLin, cLin, 34)
    bk.title(ws, 0, 1, cLin, "HISTORICAL DATA  |  INR CRORE  |  LIVE BOOK EQUITY, ROE & PAYOUT")
    bk.merge(ws, 1, 1, 1, cLin,
             f"{co.company_name} ({co.ticker})  |  Source: {co.data_source}  |  Fiscal years oldest -> newest  |  "
             "Blue = reported data input, Black = ratio formula, Green = cross-sheet link", "muted", italic=True, font_size=9)
    bk.header_cells(ws, 3, 1, ["INR Crore"] + years + ["Data Lineage"])
    ws.freeze_panes(4, 2)

    rows: dict[str, int] = {}
    row = [4]

    def sect(text: str) -> None:
        bk.section(ws, row[0], 1, cLin, text)
        row[0] += 1

    def data(key: str, label: str, col: str, bold: bool = False) -> None:
        r = row[0]
        rows[key] = r
        bk.put(ws, r, 1, label, "label", indent=1, bold=bold)
        for i in range(n):
            bk.put(ws, r, c0 + i, _fnum(df[col].iloc[i]), "input", "cr")
        bk.put(ws, r, cLin, str(co.lineage.get(col, "")), "muted", font_size=8)
        row[0] += 1

    def calc(key: str, label: str, fn, nf: str, first: Any = None, bold: bool = False,
             note: str = "", only_last: bool = False) -> None:
        r = row[0]
        rows[key] = r
        bk.put(ws, r, 1, label, "label", indent=1, bold=bold)
        for i in range(n):
            if only_last and i != n - 1:
                continue
            if i == 0 and first is not None:
                bk.put(ws, r, c0, first, "muted", align="right")
                continue
            bk.put(ws, r, c0 + i, fn(i), None, nf, bold=bold, align="right")
        if note:
            bk.put(ws, r, cLin, note, "muted", font_size=8)
        row[0] += 1

    L = lambda key, i: _a(rows[key], c0 + i, False, False)  # noqa: E731

    sect("INCOME STATEMENT  (net of interest expense, as reported for financials)")
    data("rev", "Net revenue / total income", "revenue")
    data("ebt", "Profit before tax (EBT)", "ebt")
    data("tax", "Tax expense", "tax_expense")
    data("ni", "Net income (PAT)", "net_income", True)
    data("div", "Dividends paid", "dividends_paid")
    sect("BALANCE SHEET  (equity-model items)")
    data("eq", "Total equity (book value of shareholders' equity)", "total_equity", True)
    data("debt", "Borrowings (total debt; raw material, not deducted)", "total_debt")
    vbs_er = _vbs(res)
    if vbs_er is not None:
        is_int = (vbs_er.get("anchor") == "interim" and float(vbs_er.get("equity_cr") or 0.0) > 0.0)
        bs_lbl = str(vbs_er.get("balance_sheet_basis") or ("Interim balance sheet" if is_int else "FY annual balance sheet"))
        r_veq = row[0]
        rows["vbs_eq"] = r_veq
        bk.put(ws, r_veq, 1, f"Valuation-date book equity ({bs_lbl})", "label", indent=1, bold=True)
        bk.put(ws, r_veq, cL, float(vbs_er["equity_cr"]) if is_int else f"={L('eq', n - 1)}",
               "input" if is_int else None, "cr", bold=True, align="right")
        bk.put(ws, r_veq, cLin, str(co.lineage.get("bs_anchor_date") or bs_lbl), "muted", font_size=8)
        row[0] += 1

    sect("LIVE BOOK EQUITY, RETURN & PAYOUT RATIOS  (Excel formulas)")
    calc("bv", "Book equity used in the valuation", lambda i: f"={L('eq', i)}", "cr", bold=True,
         note="Latest value = BV0 of the roll-forward")
    calc("impl", "Implied book equity  (prior BV + net income - dividends)",
         lambda i: f"={L('bv', i - 1)}+{L('ni', i)}-{L('div', i)}", "cr", first="n/a", note="Clean-surplus roll-forward")
    calc("oth", "Other equity movements  (reported - implied)",
         lambda i: f"={L('bv', i)}-{L('impl', i)}", "cr", first="n/a", note="Buybacks, issuance, OCI, reserves")
    calc("roe_end", "ROE on closing equity %", lambda i: f'=IF({L("bv", i)}>0,{L("ni", i)}/{L("bv", i)},"n/a")', "pct")
    calc("roe_avg", "ROE on average equity %",
         lambda i: f'=IF(AVERAGE({L("bv", i - 1)},{L("bv", i)})>0,{L("ni", i)}/AVERAGE({L("bv", i - 1)},{L("bv", i)}),"n/a")',
         "pct", first="n/a", bold=True, note="Net income / average book equity")
    calc("payout", "Dividend payout ratio %", lambda i: f'=IF({L("ni", i)}>0,{L("div", i)}/{L("ni", i)},"n/a")', "pct",
         bold=True, note="Dividends / net income")
    calc("reten", "Retention ratio %", lambda i: f'=IF(ISNUMBER({L("payout", i)}),1-{L("payout", i)},"n/a")', "pct")
    calc("bvg", "Book equity growth %", lambda i: f'=IF({L("bv", i - 1)}>0,{L("bv", i)}/{L("bv", i - 1)}-1,"n/a")', "pct",
         first="n/a")
    calc("nig", "Net income growth %", lambda i: f'=IF({L("ni", i - 1)}>0,{L("ni", i)}/{L("ni", i - 1)}-1,"n/a")', "pct",
         first="n/a")
    calc("eff", "Effective tax rate %", lambda i: f'=IF({L("ebt", i)}>0,{L("tax", i)}/{L("ebt", i)},"n/a")', "pct")
    calc("sg", "Sustainable growth  (ROE x retention) %",
         lambda i: f'=IF(AND(ISNUMBER({L("roe_avg", i)}),ISNUMBER({L("reten", i)})),{L("roe_avg", i)}*{L("reten", i)},"n/a")',
         "pct", first="n/a", note="Growth financeable without new equity")
    calc("lev", "Borrowings / book equity", lambda i: f'=IF({L("bv", i)}>0,{L("debt", i)}/{L("bv", i)},"n/a")', "x2")
    calc("eng_roe", "Engine-default initial ROE  (latest, avg. equity, clamped 2-40 %)",
         lambda i: (f'=IF(AND({L("ni", i)}>0,AVERAGE({L("bv", i - 1)},{L("bv", i)})>0),'
                    f'MIN(0.4,MAX(0.02,{L("ni", i)}/AVERAGE({L("bv", i - 1)},{L("bv", i)}))),"n/a")'),
         "pct", bold=True, only_last=True, note="Default for the Initial ROE input")
    calc("eng_pay", "Engine-default initial payout  (latest dividends / net income)",
         lambda i: f'=IF({L("ni", i)}>0,MIN(1,MAX(0,{L("div", i)}/{L("ni", i)})),"n/a")', "pct", bold=True, only_last=True,
         note="Default for the Initial payout input")
    calc("latgr", "Latest ACTUAL revenue growth  (FY YoY)", lambda i: f'=IF({L("rev", i - 1)}>0,{L("rev", i)}/{L("rev", i - 1)}-1,"n/a")',
         "pct2", first="n/a", bold=True, only_last=True, note="Feeds the reverse-DCF comparison on Sensitivity")
    bk.attrib(ws, row[0] + 1, 1, cLin)
    return _Hist(rows, c0, n)


# --------------------------------------------------------------------------- #
# ER Tab 4: Cost of Equity
# --------------------------------------------------------------------------- #
def _er_coe(bk: _Book, res: DCFResult, ASM: dict[str, str]) -> dict[str, str]:
    """Clean INR Rf, total India ERP, beta selection and CAPM cost of equity (no WACC)."""
    ws = bk.ws[S_COE]
    for c, w in ((0, 2), (1, 52), (2, 30), (3, 10), (4, 72)):
        ws.set_column(c, c, w)
    bk.title(ws, 0, 1, 4, "COST OF EQUITY  |  CLEAN INR Rf + BETA x TOTAL INDIA ERP  |  NO WACC, NO DEBT DISTORTION")
    bk.merge(ws, 1, 1, 1, 4,
             "Clean INR Rf = G-Sec - sovereign spread;  Ke = Rf + beta x (mature ERP + India CRP).  Debt is raw material for a "
             "financial, so no cost of debt or capital weights: Ke discounts every cash flow.", "muted", italic=True, font_size=9)
    bk.header_cells(ws, 3, 1, ["Item", "Value", "Unit", "Formula / source"])

    refs: dict[str, str] = {}
    loc: dict[str, str] = {}
    row = [4]

    def sect(text: str) -> None:
        bk.section(ws, row[0], 1, 4, text)
        row[0] += 1

    def line(key: str, label: str, x: Any, nf: str | None, unit: str, note: str,
             role: str | None = None, **kw: Any) -> None:
        r = row[0]
        bk.put(ws, r, 1, label, "label", indent=1, bold=kw.get("bold", False))
        extra = {"align": "right"}
        extra.update(kw)
        bk.put(ws, r, 2, x, role, nf, **extra)
        bk.put(ws, r, 3, unit, "muted", align="center", font_size=9)
        bk.put(ws, r, 4, note, "muted", font_size=9)
        loc[key] = _a(r, 2)
        refs[key] = _ref(S_COE, r, 2)
        row[0] += 1

    A = ASM
    sect("1.  CLEAN INR RISK-FREE RATE & TOTAL INDIA EQUITY RISK PREMIUM")
    line("gsec", "India 10Y G-Sec yield", f"={A['india_10y_gsec']}", "pct2", "%", "Assumptions link")
    line("sov", "India sovereign default spread", f"={A['sovereign_default_spread']}", "pct2", "%", "Assumptions link")
    line("rf", "Clean INR risk-free rate (Rf)", f"={A['india_10y_gsec']}-{A['sovereign_default_spread']}", "pct2", "%",
         "Formula: Assumptions!GSec - Assumptions!SovSpread", bold=True)
    line("mature", "Mature-market ERP", f"={A['mature_market_erp']}", "pct2", "%", "Assumptions link")
    line("crp", "India country risk premium", f"={A['india_crp']}", "pct2", "%", "Assumptions link")
    line("erp", "Total India equity risk premium", f"={A['mature_market_erp']}+{A['india_crp']}", "pct2", "%",
         "Formula: Assumptions!MatureERP + Assumptions!IndiaCRP", bold=True)

    sect("2.  BETA STACK   (v3.0: precision blend with the sector beta; financials are not re-levered, no cash adjustment)")
    line("beta_reg", "Regression beta", f"={A['beta']}", "num3", "x", "Assumptions link")
    line("beta_ov", "Beta override (0 = not used)", f"={A['beta_override']}", "beta_ov", "x", "Assumptions link")
    line("bu_flag", "Bottom-up beta switch (1 = on)", f"={A['use_bottom_up_beta']}", "int", "toggle", "Assumptions link")
    line("beta_u", "Sector beta (bottom-up, not re-levered)", f"={A['bottom_up_unlevered_beta']}", "num3", "x",
         "Assumptions link; financials are not re-levered")
    line("is_reg", "Regression beta source? (1 = nse_regression_2y)", f"={A['beta_is_regression']}", "int", "flag", "Assumptions link")
    line("low_prec", "Regression imprecise?  (R2 < floor or SE > ceiling)",
         f'=IF(AND({loc["is_reg"]}=1,OR(AND(ISNUMBER({A["beta_r2"]}),{A["beta_r2"]}<{A["beta_low_r2"]}),'
         f'AND(ISNUMBER({A["beta_se"]}),{A["beta_se"]}>{A["beta_low_se"]}))),1,0)', "int", "flag", "R2 / SE from the ingest diagnostics")
    line("blend_on", "50 / 50 blend with the sector beta applied? (1 = yes)",
         f"=IF(AND({loc['low_prec']}=1,{loc['beta_ov']}<=0,{loc['bu_flag']}<>1),1,0)", "int", "flag",
         "Only on the regression path (no override, bottom-up switch off)", bold=True)
    line("beta_bl", "Beta after precision blend",
         f"=IF({loc['blend_on']}=1,{A['beta_blend_w']}*{loc['beta_reg']}+(1-{A['beta_blend_w']})*{loc['beta_u']},{loc['beta_reg']})",
         "num3", "x", "w x regression beta + (1 - w) x sector beta")
    line("beta", "Beta used",
         f"=IF({loc['beta_ov']}>0,{loc['beta_ov']},IF({loc['bu_flag']}=1,{loc['beta_u']},{loc['beta_bl']}))", "num3", "x",
         "Priority: override > bottom-up sector beta > regression (precision-blended)", bold=True)
    line("beta_src", "Beta source",
         f'=IF({loc["beta_ov"]}>0,"user override",IF({loc["bu_flag"]}=1,"bottom-up sector beta (not re-levered)",'
         f'"regression beta (ingest)"&IF({loc["blend_on"]}=1," blended 50/50 with bottom-up sector beta","")))', None, "text",
         "Selector outcome", align="left")
    line("ci_f", "Beta CI defined? (regression path only)", f"=IF(OR({loc['beta_ov']}>0,{loc['bu_flag']}=1),0,1)", "int", "flag", "")
    for key, lab, src in (("ci_lo", "Beta 95 % CI low", A["beta_ci_lo"]), ("ci_hi", "Beta 95 % CI high", A["beta_ci_hi"])):
        line(key, lab, f'=IF(AND({loc["ci_f"]}=1,ISNUMBER({src})),IF({loc["blend_on"]}=1,{A["beta_blend_w"]}*{src}'
                       f'+(1-{A["beta_blend_w"]})*{loc["beta_u"]},{src}),"n/a")', "num3", "x", "Blume 95 % CI, blended like the beta",
             align="right")

    sect("3.  CAPM COST OF EQUITY  (+ ESG / exclusion premium)")
    line("esg_bps", "ESG / exclusion premium (bps)", f"={A['esg_exclusion_premium_bps']}", "num1", "bps", "Assumptions link")
    line("esg", "ESG / exclusion premium (decimal)", f"={loc['esg_bps']}/10000", "pct2", "%", "bps / 10,000")
    line("ke_pre", "CAPM cost of equity before ESG premium", f"={loc['rf']}+{loc['beta']}*{loc['erp']}", "pct2", "%",
         "Formula: Rf + Beta x Total ERP")
    line("ke", "Cost of equity (Ke) incl. ESG premium", f"={loc['ke_pre']}+{loc['esg']}", "pct2", "%",
         "Formula: Rf + Beta x Total ERP + ESG premium  (the discount rate for every cash flow)", bold=True, bg_color=CARD_BG,
         top=2, bottom=2)
    line("ke_prem", "Equity premium over the risk-free rate", f"={loc['ke']}-{loc['rf']}", "pct2", "%", "Ke - Rf")

    sect("4.  Ke SENSITIVITY TO BETA  (live)")
    for k in (-2, -1, 0, 1, 2):
        shift = k * 0.1
        line(f"ke_b{k}", f"Beta {shift:+.1f} versus the beta used",
             f"={loc['rf']}+({loc['beta']}+({shift}))*{loc['erp']}+{loc['esg']}", "pct2", "%",
             "Formula: Rf + (Beta + shift) x Total ERP + ESG premium", bold=(k == 0))
    bk.attrib(ws, row[0] + 1, 1, 4)
    return refs


# --------------------------------------------------------------------------- #
# ER Tab 5: Excess Return & Projections
# --------------------------------------------------------------------------- #
def _er_projections(bk: _Book, res: DCFResult, ASM: dict[str, str], H: _Hist, C: dict[str, str]) -> dict[str, Any]:
    """Book Value roll-forward, equity charge, excess returns, terminal value and per-share bridge."""
    ws = bk.ws[S_ERP]
    a = res.assumptions
    NMAX = 10                                   # the sheet always carries 10 year columns; the horizon masks them
    last_year = res.company.historical_years[-1]
    base_fy = int(last_year[2:])
    cY = lambda t: 2 + t                        # noqa: E731  (t = 0 -> base column C)
    cT, cN = 3 + NMAX, 4 + NMAX
    ws.set_column(0, 0, 2)
    ws.set_column(1, 1, 50)
    ws.set_column(2, cT, 12.5)
    ws.set_column(cN, cN, 70)
    bk.title(ws, 0, 1, cN, "EXCESS RETURN & PROJECTIONS  |  BOOK VALUE ROLL-FORWARD  |  RESIDUAL INCOME VALUATION")
    bk.merge(ws, 1, 1, 1, cN,
             f"{res.company.company_name}  |  INR Crore  |  Every row is a live formula driven by Assumptions & Drivers, "
             "Historical Data and Cost of Equity.  Years beyond the forecast horizon are masked to zero.",
             "muted", italic=True, font_size=9)

    # ---- resolved drivers panel -------------------------------------------- #
    bk.section(ws, 3, 1, cN, "RESOLVED DRIVERS  (live links used by every formula below)")
    loc: dict[str, str] = {}
    refs: dict[str, str] = {}
    prow = [4]

    def panel(key: str, label: str, formula: str, nf: str | None, note: str, **kw: Any) -> None:
        r = prow[0]
        bk.put(ws, r, 1, label, "label", indent=1, bold=kw.get("bold", False))
        bk.put(ws, r, 2, formula, None, nf, align="right", **kw)
        bk.merge(ws, r, 3, r, cN, note, "muted", font_size=8)
        loc[key] = _a(r, 2)
        refs[key] = _ref(S_ERP, r, 2)
        prow[0] += 1

    panel("ke", "Cost of equity (Ke)", f"={C['ke']}", "pct2", "Cost of Equity tab (CAPM + any ESG premium)")
    panel("g", "Terminal growth (g)", f"={ASM['terminal_growth']}", "pct2", "Assumptions")
    panel("n", "Forecast horizon (N)", f"={ASM['forecast_years']}", "int", "Assumptions (5 or 10)")
    panel("roe0", "Initial ROE (Year 1)", f"={ASM['initial_roe']}", "pct2", "Assumptions")
    panel("roet", "Terminal ROE",
          f"=IF({ASM['terminal_roe_mode']}=1,{loc['ke']}+{ASM['terminal_roe_spread']},{ASM['terminal_roe_fixed']})", "pct2",
          "Ke + moat spread (mode 1) or the fixed input (mode 0)", bold=True)
    panel("pt", "Sustainable terminal payout  = 1 - g / terminal ROE",
          f"=IF({loc['roet']}>0,MAX(0,MIN(1,1-{loc['g']}/{loc['roet']})),0)", "pct2",
          "Growth must be financed by retained earnings: g = retention x ROE", bold=True)
    panel("p0", "Year-1 payout ratio",
          f"=IF({ASM['payout_link']}=1,{loc['pt']},{ASM['initial_payout']})", "pct2",
          "Sustainable terminal payout (link = 1) or the Assumptions input; fades linearly to the terminal payout")
    bv0_ref = _ref(S_HIS, H.rows["vbs_eq"], H.c0 + H.n - 1) if "vbs_eq" in H.rows else H.last("eq")
    panel("bv0", "Starting book equity (BV0)", f"={bv0_ref}", "cr",
          "Historical Data: valuation-date book equity (interim when ingested, else latest FY)")
    panel("shares", "Basic shares (Cr)", f"={ASM['diluted_shares_cr']}", "num2", "Assumptions (pre ESOP dilution)")
    panel("options", "Employee option value (INR Cr)", f"={ASM['employee_option_value_cr']}", "cr", "Assumptions")
    panel("esop_n", "ESOP options outstanding (Cr)", f"={ASM['esop_options_cr']}", "num3", "Assumptions (Treasury Stock Method)")
    panel("esop_k", "ESOP weighted-average strike (INR)", f"={ASM['esop_strike_price']}", "price", "Assumptions")
    panel("warr", "Warrants & convertibles (Cr)", f"={ASM['sb_warrants_convertibles_cr']}", "num3", "Assumptions (share bridge)")
    panel("price", "Current share price (INR)", f"={ASM['current_price']}", "price", "Assumptions")
    panel("use", "Stub-period discounting (1 = on)", f"={ASM['use_stub_period']}", "int", "Assumptions")
    panel("mid", "Mid-year convention (1 = yes)", f"={ASM['mid_year_convention']}", "int", "Assumptions")
    panel("stub", "Stub fraction applied", f"={ASM['stub_fraction']}", "num4", "Assumptions (1.0 when stubbing is off)", bold=True)

    # ---- projection table ---------------------------------------------------- #
    s0 = prow[0] + 1
    bk.section(ws, s0, 1, cN, f"RESIDUAL INCOME PROJECTION  (Years 1-{NMAX}, masked beyond the horizon)  +  NORMALISED TERMINAL YEAR")
    keys = ["hdr", "fy", "t", "act", "roe", "ke", "pay", "bvs", "ni", "chg", "er", "frac", "tim", "df", "pv", "div", "ret", "bve", "bg"]
    R = {k: s0 + 1 + i for i, k in enumerate(keys)}
    L = lambda key, col: _a(R[key], col, False, False)   # noqa: E731
    Nref = loc["n"]

    bk.put(ws, R["hdr"], 1, "INR Crore unless stated", "hdr")
    bk.put(ws, R["hdr"], 2, f"Base ({last_year}A)", "hdr", align="center")
    for t in range(1, NMAX + 1):
        bk.put(ws, R["hdr"], cY(t), f"Year {t}", "hdr", align="center")
    bk.put(ws, R["hdr"], cT, "Terminal (N+1)", "hdr", align="center")
    bk.put(ws, R["hdr"], cN, "Method / formula  (glass-box)", "hdr")

    labels = {
        "fy": ("Fiscal year", None, "Base year + t (blank outside the horizon)"),
        "t": ("Forecast year index (t)", "int", "Year counter"),
        "act": ("In forecast horizon? (1 = yes)", "int", "1 if t <= N else 0"),
        "roe": ("Return on equity (ROE) %", "pct", "ROE_t = ROE_1 + (ROE_T - ROE_1) x (t - 1)/(N - 1)   [linear fade]"),
        "ke": ("Cost of equity (Ke) %", "pct", "Constant discount rate / equity charge rate"),
        "pay": ("Dividend payout ratio %", "pct", "Payout_t = Payout_1 + (Payout_T - Payout_1) x (t - 1)/(N - 1)"),
        "bvs": ("Book equity, start of year", "cr", "BV_start_1 = BV0;  BV_start_t = BV_end_(t-1);  Terminal = BV_end_N"),
        "ni": ("Net income", "cr", "NI_t = BV_start_t x ROE_t"),
        "chg": ("Equity charge  (BV x Ke)", "cr", "Charge_t = BV_start_t x Ke"),
        "er": ("Excess return", "cr", "ER_t = NI_t - Charge_t"),
        "frac": ("Cash-flow fraction (stub)", "num4", "Year 1 = stub fraction of the fiscal year remaining; every later year = 1.0"),
        "tim": ("Discount period (years)", "period",
                "Stub on, mid-year: stub/2, stub + t - 1.5.  Stub on, year-end: stub, stub + t - 1.  Stub off: t (v1 year-end)"),
        "df": ("Discount factor", "df", "1 / (1 + Ke) ^ timing"),
        "pv": ("PV of excess return", "cr", "PV_t = ER_t x cash-flow fraction x DF_t"),
        "div": ("Dividends", "cr", "Dividends_t = NI_t x payout_t"),
        "ret": ("Retained earnings", "cr", "Retained_t = NI_t - Dividends_t"),
        "bve": ("Book equity, end of year", "cr", "BV_end_t = BV_start_t + Retained_t"),
        "bg": ("Book equity growth %", "pct", "BV_end_t / BV_start_t - 1;  Terminal = g"),
    }
    bold_rows = {"roe", "ni", "er", "pv", "bve"}
    for key, (lab, nf, note) in labels.items():
        bk.put(ws, R[key], 1, lab, "label", indent=1, bold=key in bold_rows, italic=key in ("fy", "t", "act"))
        bk.put(ws, R[key], cN, note, "muted", font_size=8)

    def w(key: str, col: int, formula: str, **kw: Any) -> None:
        nf = labels[key][1]
        extra = {"bold": key in bold_rows, "align": "right"}
        extra.update(kw)
        bk.put(ws, R[key], col, formula, None, nf, **extra)

    # base column (actuals for context)
    bk.put(ws, R["fy"], 2, base_fy, "muted", '"FY"00"A"', align="center")
    bk.put(ws, R["t"], 2, 0, "muted", "int", align="center")
    w("roe", 2, f"={H.last('roe_avg')}")
    w("pay", 2, f"={H.last('payout')}")
    w("ni", 2, f"={H.last('ni')}")
    w("div", 2, f"={H.last('div')}")
    w("bve", 2, f"={loc['bv0']}")
    fy0 = _a(R["fy"], 2)
    # explicit years
    for t in range(1, NMAX + 1):
        c, p = cY(t), cY(t) - 1
        bk.put(ws, R["t"], c, t, "hdr", "int", align="center")
        tc = _a(R["t"], c, False, False)
        act = L("act", c)
        w("act", c, f"=IF({tc}<={Nref},1,0)")
        w("fy", c, f'=IF({act}=1,"FY"&({fy0}+{tc}),"")', align="center", italic=True)
        w("roe", c, f"=IF({act}=1,{loc['roe0']}+({loc['roet']}-{loc['roe0']})*({tc}-1)/MAX({Nref}-1,1),0)")
        w("ke", c, f"=IF({act}=1,{loc['ke']},0)")
        w("pay", c, f"=IF({act}=1,{loc['p0']}+({loc['pt']}-{loc['p0']})*({tc}-1)/MAX({Nref}-1,1),0)")
        w("bvs", c, f"={loc['bv0']}" if t == 1 else f"=IF({act}=1,{L('bve', p)},0)")
        w("ni", c, f"={L('bvs', c)}*{L('roe', c)}")
        w("chg", c, f"={L('bvs', c)}*{L('ke', c)}")
        w("er", c, f"={L('ni', c)}-{L('chg', c)}")
        w("frac", c, f"=IF({tc}=1,{loc['stub']},1)")
        w("tim", c, "=" + _stub_timing(tc, loc["use"], loc["stub"], loc["mid"], v1_year_end=False))
        w("df", c, f"=IF({act}=1,1/(1+{loc['ke']})^{L('tim', c)},0)")
        w("pv", c, f"={L('er', c)}*{L('frac', c)}*{L('df', c)}")
        w("div", c, f"={L('ni', c)}*{L('pay', c)}")
        w("ret", c, f"={L('ni', c)}-{L('div', c)}")
        w("bve", c, f"={L('bvs', c)}+{L('ret', c)}")
        w("bg", c, f"=IF({L('bvs', c)}>0,{L('bve', c)}/{L('bvs', c)}-1,0)")
    # terminal column
    bve_rng = _lrng(R["bve"], cY(1), R["bve"], cY(NMAX))
    bk.put(ws, R["t"], cT, "TV", "hdr", align="center")
    bk.put(ws, R["act"], cT, None, "calc")
    w("fy", cT, f'="FY"&({fy0}+{Nref}+1)&" (norm.)"', align="center", italic=True)
    w("roe", cT, f"={loc['roet']}")
    w("ke", cT, f"={loc['ke']}")
    w("pay", cT, f"={loc['pt']}")
    w("bvs", cT, f"=INDEX({bve_rng},{Nref})")
    w("ni", cT, f"={L('bvs', cT)}*{L('roe', cT)}")
    w("chg", cT, f"={L('bvs', cT)}*{L('ke', cT)}")
    w("er", cT, f"={L('ni', cT)}-{L('chg', cT)}")
    w("frac", cT, "=1")
    w("tim", cT, f"=IF({loc['mid']}=1,{loc['stub']}+{Nref}-1.5,{loc['stub']}+{Nref}-1)")
    w("df", cT, f"=1/(1+{loc['ke']})^{L('tim', cT)}")
    bk.put(ws, R["pv"], cT, "n/a (see TV)", "muted", align="right", font_size=8)
    w("div", cT, f"={L('ni', cT)}*{L('pay', cT)}")
    w("ret", cT, f"={L('ni', cT)}-{L('div', cT)}")
    w("bve", cT, f"={L('bvs', cT)}*(1+{loc['g']})")
    w("bg", cT, f"={loc['g']}")
    for key in ("er", "pv", "bve"):
        ws.set_row(R[key], 18)

    # ---- terminal excess return value ----------------------------------------- #
    t0 = R["bg"] + 2
    bk.section(ws, t0, 1, cN, "TERMINAL EXCESS RETURN VALUE  (Gordon growth on residual income)")
    TK = ["bvn", "roet", "ke", "g", "spread", "xs", "ner", "tv", "df", "pv", "feas"]
    T = {k: t0 + 1 + i for i, k in enumerate(TK)}

    def tv_line(key: str, label: str, formula: str, nf: str | None, note: str, bold: bool = False, **kw: Any) -> None:
        r = T[key]
        bk.put(ws, r, 1, label, "label", indent=1, bold=bold)
        extra = {"bold": bold, "align": "right"}
        extra.update(kw)
        bk.put(ws, r, 2, formula, None, nf, **extra)
        bk.merge(ws, r, 3, r, cN, note, "muted", font_size=8)

    tt = lambda k: _a(T[k], 2)   # noqa: E731
    tv_line("bvn", "Book equity at end of Year N  (BV_end_N)", f"={L('bvs', cT)}", "cr", "From the Terminal column (= BV_end of the last horizon year)")
    tv_line("roet", "Terminal ROE", f"={loc['roet']}", "pct2", "Resolved driver")
    tv_line("ke", "Cost of equity (Ke)", f"={loc['ke']}", "pct2", "Resolved driver")
    tv_line("g", "Terminal growth (g)", f"={loc['g']}", "pct2", "Resolved driver")
    tv_line("spread", "Ke - g", f"={tt('ke')}-{tt('g')}", "pct2", "Must be > 0 for the terminal value to exist")
    tv_line("xs", "Excess ROE spread  (ROE_T - Ke)", f"={tt('roet')}-{tt('ke')}", "pct2", "Value created per rupee of book equity in perpetuity")
    tv_line("ner", "Terminal excess return, Year N+1  = BV_end_N x (ROE_T - Ke)", f"={tt('bvn')}*{tt('xs')}", "cr", "")
    tv_line("tv", "Terminal excess return value (at Year N)", f"=IF({tt('spread')}>0,{tt('ner')}/{tt('spread')},0)", "cr",
            "TV_ER = BV_end_N x (ROE_T - Ke) / (Ke - g)", bold=True)
    tv_line("df", "Discount factor  1 / (1 + Ke)^timing", f"={L('df', cT)}", "df",
            "Timing of the terminal block: stub + N - 1.5 (mid-year) or stub + N - 1 (year-end); stub = 1.0 when stubbing is off")
    tv_line("pv", "PV of terminal excess return", f"={tt('tv')}*{tt('df')}", "cr", "", bold=True, bg_color=CARD_BG)
    tv_line("feas", "Terminal value defined?", f'=IF({tt("spread")}>0,"YES","NO: Ke <= g")', None, "", align="right")

    # ---- equity valuation bridge -------------------------------------------- #
    b0 = T["feas"] + 2
    bk.section(ws, b0, 1, cN, "BOOK VALUE + PV OF EXCESS RETURNS  ->  INTRINSIC VALUE PER SHARE")
    BK = ["bv0", "pvx", "pvt", "opt", "eqfy", "accf", "idiv", "eq", "shb", "tsm", "war", "sh", "px", "cur", "up", "pb", "cpb", "jpb", "tvpct"]
    B = {k: b0 + 1 + i for i, k in enumerate(BK)}
    fw0 = B["tvpct"] + 2
    FWK = ["ke", "dps", "fwd", "fwdup"]
    FW = {k: fw0 + 1 + i for i, k in enumerate(FWK)}
    pvx_f = f"=SUM({_lrng(R['pv'], cY(1), R['pv'], cY(NMAX))})"
    items = [
        ("bv0", "Book value of equity  (BV0)", f"={loc['bv0']}", "cr", "Starting book equity"),
        ("pvx", "Plus: PV of explicit excess returns", pvx_f, "cr", "Sum of the PV row over the horizon"),
        ("pvt", "Plus: PV of terminal excess return", f"={tt('pv')}", "cr", "Terminal block above"),
        ("opt", "Less: employee options", f"=-{loc['options']}", "cr", "Assumptions"),
        ("eqfy", _bs_label(ASM, "Equity value at balance-sheet date", "Equity value at fiscal year-end"), f"=SUM({_a(B['bv0'], 2)}:{_a(B['opt'], 2)})", "cr",
         "No enterprise value, no debt deduction, no working capital"),
        ("accf", _bs_label(ASM, "Balance-sheet accretion factor", "Accretion factor  (1 + Ke)^(1 - stub)"), f"=IF({ASM['accr_on']}=1,(1+{loc['ke']})^{ASM['accr_years']},1)", "num4",
         "Annual-only balance sheet with stubbing off: FY-end value rolled forward at Ke (1.0 otherwise)"),
        ("idiv", "Less: interim dividends (actual or pro-rata)",
         f"=IF({ASM['accr_on']}=1,IF({ASM['actual_interim_on']}=1,MAX({ASM['actual_interim_dividends_cr']},0),MAX({H.last('div')},0)*{ASM['accr_years']}),0)",
         "cr", "ACTUAL interim dividends when switched on, else latest annual dividends x elapsed share (0 when accretion is inactive)"),
        ("eq", "Equity value (at valuation date)", f"={_a(B['eqfy'], 2)}*{_a(B['accf'], 2)}-{_a(B['idiv'], 2)}", "cr",
         "FY-end equity x accretion factor - interim dividends"),
        ("shb", "Basic shares (Cr)", f"={loc['shares']}", "num2", ""),
        ("tsm", "Plus: ESOP dilution, Treasury Stock Method (Cr)",
         (f"=IF(AND({loc['esop_n']}>0,{_a(B['shb'], 2)}>0,{_a(B['eq'], 2)}>0,{_a(B['eq'], 2)}/{_a(B['shb'], 2)}>{loc['esop_k']}),"
          f"({_a(B['shb'], 2)}+{loc['esop_n']})*{_a(B['eq'], 2)}/({_a(B['eq'], 2)}+{loc['esop_n']}*{loc['esop_k']})-{_a(B['shb'], 2)},0)"),
         "num3", "N x (1 - K / diluted price); zero when the pre-dilution value per share is at or below the strike"),
        ("war", "Plus: warrants & convertibles (Cr)", f"={ASM['sb_warrants_convertibles_cr']}", "num3",
         "result.share_bridge warrants & convertibles, added after the Treasury Stock Method"),
        ("sh", "Diluted shares (Cr)", f"={_a(B['shb'], 2)}+{_a(B['tsm'], 2)}+{_a(B['war'], 2)}", "num2", "Basic + TSM dilution + warrants"),
        ("px", "Intrinsic value per share", f"=IF({_a(B['sh'], 2)}>0,{_a(B['eq'], 2)}/{_a(B['sh'], 2)},0)", "price",
         "Equity value / diluted shares (post Treasury Stock Method)"),
        ("cur", "Current share price", f"={loc['price']}", "price", ""),
        ("up", "% upside / (downside)", f"=IF({_a(B['cur'], 2)}>0,{_a(B['px'], 2)}/{_a(B['cur'], 2)}-1,0)", "pct", ""),
        ("pb", "Implied price-to-book  (equity value / BV0)", f"=IF({_a(B['bv0'], 2)}>0,{_a(B['eq'], 2)}/{_a(B['bv0'], 2)},0)", "x2", "Intrinsic P/B"),
        ("cpb", "Current price-to-book  (price x shares / BV0)",
         f"=IF({_a(B['bv0'], 2)}>0,{_a(B['cur'], 2)}*{_a(B['shb'], 2)}/{_a(B['bv0'], 2)},0)", "x2", "Market P/B"),
        ("jpb", "Cross-check: stable-growth P/B  = (ROE_T - g) / (Ke - g)",
         f'=IF({tt("spread")}>0,({loc["roet"]}-{loc["g"]})/{tt("spread")},"n/a")', "x2", "Closed-form P/B if ROE_T applied from today"),
        ("tvpct", "Terminal excess return as % of equity value",
         f"=IF({_a(B['eq'], 2)}>0,{_a(B['pvt'], 2)}/{_a(B['eq'], 2)},0)", "pct", "> 80 % signals over-reliance on the terminal value"),
    ]
    for key, label, f, nf, note in items:
        bold = key in ("eq", "px", "up")
        bk.put(ws, B[key], 1, label, "label", indent=1, bold=bold)
        extra: dict[str, Any] = {"bold": bold, "align": "right"}
        if key in ("eqfy", "eq"):
            extra.update(top=1)
        if key in ("px", "up"):
            extra.update(bg_color=CARD_BG)
        bk.put(ws, B[key], 2, f, None, nf, **extra)
        bk.merge(ws, B[key], 3, B[key], cN, note, "muted", font_size=8)
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    ws.conditional_format(B["up"], 2, B["up"], 2, {"type": "cell", "criteria": ">", "value": 0, "format": good})
    ws.conditional_format(B["up"], 2, B["up"], 2, {"type": "cell", "criteria": "<", "value": 0, "format": bad})

    # ---- 12-month forward target price ---------------------------------------------------------
    bk.section(ws, fw0, 1, cN, "INTRINSIC VALUE IN 12M  (TIME-VALUE ACCRETED at Ke, less expected dividends)")
    fwl = {"ke": ("Cost of equity (Ke)", "pct2", f"={loc['ke']}", "Resolved driver"),
           "dps": ("Expected dividends per share, next 12 months (INR)", "price",
                   f"=IF({_a(B['sh'], 2)}>0,MAX({L('div', cY(1))}/{_a(B['sh'], 2)},0),0)",
                   "Year-1 projected dividends / diluted shares; never negative"),
           "fwd": ("Intrinsic value in 12M (time-value accreted, INR)", "price", f"={_a(B['px'], 2)}*(1+{_a(FW['ke'], 2)})-{_a(FW['dps'], 2)}",
                   "Intrinsic value x (1 + Ke) - expected DPS: a time-value roll-forward, NOT a market price target"),
           "fwdup": ("12M intrinsic value vs current price", "pct", f"=IF({_a(B['cur'], 2)}>0,{_a(FW['fwd'], 2)}/{_a(B['cur'], 2)}-1,0)",
                     "% difference of the accreted value against today's market price")}
    for key, (label, nf, formula, note) in fwl.items():
        bold = key in ("fwd", "fwdup")
        bk.put(ws, FW[key], 1, label, "label", indent=1, bold=bold)
        extra2: dict[str, Any] = {"bold": bold, "align": "right"}
        if bold:
            extra2["bg_color"] = CARD_BG
        bk.put(ws, FW[key], 2, formula, None, nf, **extra2)
        bk.merge(ws, FW[key], 3, FW[key], cN, note, "muted", font_size=8)
    ws.conditional_format(FW["fwdup"], 2, FW["fwdup"], 2, {"type": "cell", "criteria": ">", "value": 0, "format": good})
    ws.conditional_format(FW["fwdup"], 2, FW["fwdup"], 2, {"type": "cell", "criteria": "<", "value": 0, "format": bad})
    bk.attrib(ws, FW["fwdup"] + 2, 1, cN)
    ws.freeze_panes(R["t"] + 1, 2)

    X: dict[str, Any] = {"R": R, "T": T, "B": B, "FW": FW, "cY": cY, "cT": cT, "NMAX": NMAX, "p": refs}
    X["row"] = lambda key: _rng(S_ERP, R[key], cY(1), R[key], cY(NMAX))
    X["cell"] = lambda key, col: _ref(S_ERP, R[key], col)
    for key in BK:
        X[key] = _ref(S_ERP, B[key], 2)
    for key in TK:
        X[f"t_{key}"] = _ref(S_ERP, T[key], 2)
    for key in FWK:
        X[f"fw_{key}"] = _ref(S_ERP, FW[key], 2)
    X["fy_row"] = [S_ERP, R["fy"], cY(1), R["fy"], cY(NMAX)]
    return X


# --------------------------------------------------------------------------- #
# ER Tab 6: Sensitivity & Scenarios
# --------------------------------------------------------------------------- #
def _er_sensitivity(bk: _Book, res: DCFResult, ASM: dict[str, str], C: dict[str, str], X: dict[str, Any],
                    H: "_Hist") -> dict[str, Any]:
    """Two live 5x5 grids (Ke x g, terminal ROE x initial ROE) and Bear / Base / Bull scenarios.

    Every grid / scenario cell is driven by one row of the *calculation engine* block at the foot
    of the tab: a live Book Value roll-forward for that parameter set (BV_t -> excess return ->
    terminal value -> price).  No Data Tables, no macros: ordinary formulas that recalculate in
    Excel, Google Sheets and LibreOffice.
    """
    ws = bk.ws[S_SEN]
    NMAX = X["NMAX"]
    last_c = 24                                    # engine columns B..Y
    ws.set_column(0, 0, 2)
    ws.set_column(1, 1, 46)
    ws.set_column(2, last_c, 13)
    bk.title(ws, 0, 1, last_c, "SENSITIVITY & SCENARIOS  |  LIVE ROLL-FORWARD GRIDS  |  BEAR / BASE / BULL")
    bk.merge(ws, 1, 1, 1, last_c,
             "No Data Tables: every grid cell reads one row of the calculation engine below, which re-runs the Book Value "
             "roll-forward, the excess-return PVs and the terminal value for that parameter set.", "muted", italic=True, font_size=9)

    # ---- linked drivers panel ------------------------------------------------ #
    bk.section(ws, 3, 1, last_c, "LINKED DRIVERS  (live links used by the grids)")
    P: dict[str, str] = {}
    prow = [4]

    def panel(key: str, label: str, formula: str, nf: str | None, note: str) -> None:
        r = prow[0]
        bk.put(ws, r, 1, label, "label", indent=1)
        bk.put(ws, r, 2, formula, None, nf, align="right")
        bk.merge(ws, r, 3, r, last_c, note, "muted", font_size=8)
        P[key] = _a(r, 2)
        prow[0] += 1

    xp = X["p"]
    panel("ke", "Base cost of equity (Ke)", f"={xp['ke']}", "pct2", "Excess Return & Projections")
    panel("g", "Base terminal growth (g)", f"={xp['g']}", "pct2", "Excess Return & Projections")
    panel("roe0", "Base initial ROE", f"={xp['roe0']}", "pct2", "Excess Return & Projections")
    panel("roet", "Base terminal ROE", f"={xp['roet']}", "pct2", "Held fixed across the Ke grid (as in the engine)")
    panel("p0in", "Year-1 payout input", f"={ASM['initial_payout']}", "pct2", "Assumptions")
    panel("link", "Year-1 payout linked to terminal payout? (1 = yes)", f"={ASM['payout_link']}", "int", "Assumptions")
    panel("n", "Forecast horizon (N)", f"={xp['n']}", "int", "Assumptions")
    panel("bv0", "Starting book equity (INR Cr)", f"={xp['bv0']}", "cr", "Excess Return & Projections")
    panel("opt", "Employee option value (INR Cr)", f"={xp['options']}", "cr", "Assumptions")
    panel("acc_on", _bs_label(ASM, "Balance-sheet accretion active? (1 = yes)", "FY-end accretion active? (1 = yes)"), f"={ASM['accr_on']}", "int", "Assumptions (annual-only, stub off)")
    panel("acc_years", "Accretion years", f"={ASM['accr_years']}", "num4", "Assumptions: 1 - calendar stub")
    panel("idiv", "Interim dividends deducted (INR Cr)", f"={X['idiv']}", "cr", "Excess Return & Projections bridge")
    panel("shares", "Basic shares (Cr)", f"={xp['shares']}", "num2", "Assumptions (pre ESOP dilution)")
    panel("esop_n", "ESOP options outstanding (Cr)", f"={xp['esop_n']}", "num3", "Assumptions (Treasury Stock Method)")
    panel("esop_k", "ESOP weighted-average strike (INR)", f"={xp['esop_k']}", "price", "Assumptions")
    panel("warr", "Warrants & convertibles (Cr)", f"={xp['warr']}", "num3", "Assumptions (share bridge)")
    panel("price", "Current share price (INR)", f"={xp['price']}", "price", "Assumptions")
    panel("rf", "Clean risk-free rate (cap on scenario terminal growth)", f"={C['rf']}", "pct2", "Cost of Equity")
    panel("erp", "Total India equity risk premium", f"={C['erp']}", "pct2", "Cost of Equity (beta tornado: Ke moves by beta delta x ERP)")
    panel("use", "Stub-period discounting (1 = on)", f"={xp['use']}", "int", "Assumptions")
    panel("mid", "Mid-year convention (1 = yes)", f"={xp['mid']}", "int", "Assumptions")
    panel("stub", "Stub fraction applied", f"={xp['stub']}", "num4", "Assumptions (1.0 when stubbing is off)")
    panel("tim_T", "Terminal block discount timing (years)",
          f"=IF({P['mid']}=1,{P['stub']}+{P['n']}-1.5,{P['stub']}+{P['n']}-1)", "period",
          "Stub + N - 1.5 (mid-year) or stub + N - 1 (year-end); stub = 1.0 when stubbing is off")

    scale = {"type": "3_color_scale", "min_color": "#F8696B", "mid_color": "#FFEB84", "max_color": "#63BE7B"}
    ks = (-2, -1, 0, 1, 2)

    # ---- layout --------------------------------------------------------------- #
    g1 = prow[0] + 1                       # grid 1 section row
    h1 = g1 + 2
    g2 = h1 + 7
    h2 = g2 + 2
    s0 = h2 + 8                            # scenario summary
    SC = [("Bear", "Bear"), ("Base", "Base"), ("Bull", "Bull"), ("Shock", "Regulatory/Macro Shock")]
    sum_keys = [("roe0", "Initial ROE", "pct2"), ("roet", "Terminal ROE", "pct2"), ("g", "Terminal growth", "pct2"),
                ("ke", "Cost of equity (Ke)", "pct2"), ("eq", "Equity value (INR Cr)", "cr"),
                ("px", "Implied share price (INR)", "price"), ("cur", "Current share price (INR)", "price"),
                ("up", "% upside / (downside)", "pct"), ("pb", "Implied price-to-book", "x2"),
                ("prob", "Scenario probability", "pct"), ("feas", "Valid scenario? (1 = yes)", "int")]
    sum_row = {k: s0 + 2 + i for i, (k, _, _) in enumerate(sum_keys)}
    pw_row = s0 + 2 + len(sum_keys)
    t0 = pw_row + 3
    TOR = ["ke", "beta", "roet", "roe0", "g"]
    trow = {k: t0 + 2 + i for i, k in enumerate(TOR)}
    ip = _er_inputs(res)
    guards = [("Terminal ROE", ip["roet"], P["roet"], "pct2"), ("Initial ROE", ip["roe0"], P["roe0"], "pct2"),
              ("Terminal growth (g)", ip["g"], P["g"], "pct2"), ("Cost of equity (Ke)", ip["ke"], P["ke"], "pct2"),
              ("Levered beta used", ip["beta"], C["beta"], "num3"), ("Clean risk-free rate (Rf)", ip["rf"], C["rf"], "pct2"),
              ("Starting book equity (INR Cr)", ip["bv0"], P["bv0"], "cr")]
    rd_rows = [("implied_terminal_roe", "Terminal ROE", P["roet"], "pct2"),
               ("implied_equity_irr", "Implied equity IRR at the market price  (vs model Ke)", P["ke"], "pct2")]
    snap_info = _write_v2_block(bk, ws, res, trow["g"] + 3, last_c,
                                {"model_value": P["roet"], "model_nf": "pct2", "price": P["price"], "px": X["px"], "guards": guards,
                                 "rd_rows": rd_rows, "latest_growth": H.last("latgr")})
    mc_end = snap_info["end"]
    g1e, g2e = h1 + 1, h2 + 1
    rl = _write_live_reverse(
        bk, ws, mc_end, last_c, P["price"],
        [{"key": "implied_equity_irr", "label": "Implied equity IRR  (cost of equity that equates the model to the price)",
          "x": _lrng(g1e, 1, g1e + 4, 1), "y": _lrng(g1e, 4, g1e + 4, 4), "n": 5, "up": False, "nf": "pct2"},
         {"key": "implied_terminal_roe", "label": "Terminal ROE the price implies", "x": _lrng(g2e, 1, g2e + 4, 1),
          "y": _lrng(g2e, 4, g2e + 4, 4), "n": 5, "up": True, "nf": "pct2"}])
    mc_end = rl["end"]
    e0 = mc_end + 2                        # engine section
    hp = e0 + 1                            # engine header row
    t_row, w_row, tim_row, fr_row = hp + 1, hp + 2, hp + 3, hp + 4
    case0 = hp + 5
    n_cases = 25 + 25 + 4 + 10
    case_row = lambda k: case0 + k         # noqa: E731

    # engine column map
    cC, cD, cE, cF, cG, cH = 2, 3, 4, 5, 6, 7          # ke, g, roe0, roet, pT, p0
    cB1 = 8                                            # BV_start t=1 ... t=11 in 8..18
    cPV, cBN, cTV, cPT, cEQ, cPX = 19, 20, 21, 22, 23, 24

    # ---- engine header rows ----------------------------------------------------- #
    bk.section(ws, e0, 1, last_c, "CALCULATION ENGINE  -  one live Book Value roll-forward per grid cell and scenario  |  grouped and collapsed: unprotect the sheet (blank password) and click + to expand; every cell stays live")
    bk.header_cells(ws, hp, 1, ["Parameter set", "Ke", "g", "Initial ROE", "Terminal ROE", "Terminal payout", "Year-1 payout"])
    for t in range(1, NMAX + 2):
        bk.put(ws, hp, cB1 + t - 1, f"BV start t={t}", "hdr", align="center")
    bk.header_cells(ws, hp, cPV, ["PV explicit ER", "BV end N", "TV (excess ret.)", "PV of TV", "Equity value", "Price (INR)"])
    bk.put(ws, t_row, 1, "Year index (t)", "label", indent=1, italic=True)
    bk.put(ws, w_row, 1, "Fade weight  w_t = (t - 1)/(N - 1), capped at 1 beyond N", "label", indent=1, italic=True)
    for t in range(1, NMAX + 2):
        bk.put(ws, t_row, cB1 + t - 1, t, "muted", "int", align="center")
    Nn = P["n"]
    bk.put(ws, tim_row, 1, "Discount period (years): mid-year / year-end timing (stub = 1.0 when stubbing is off)", "label", indent=1, italic=True)
    bk.put(ws, fr_row, 1, "Cash-flow fraction: stub in Year 1, 1.0 afterwards", "label", indent=1, italic=True)
    for t in range(1, NMAX + 1):
        c = cB1 + t - 1
        tc = _a(t_row, c, True, False)
        bk.put(ws, w_row, c, f"=IF({tc}<={Nn},({tc}-1)/MAX({Nn}-1,1),1)", None, "num3", align="center")
        bk.put(ws, tim_row, c, "=" + _stub_timing(tc, P["use"], P["stub"], P["mid"], v1_year_end=False), None, "period",
               align="center")
        bk.put(ws, fr_row, c, f"=IF({tc}=1,{P['stub']},1)", None, "num4", align="center")
    t_rng = _lrng(t_row, cB1, t_row, cB1 + NMAX - 1)
    w_rng = _lrng(w_row, cB1, w_row, cB1 + NMAX - 1)
    tim_rng = _lrng(tim_row, cB1, tim_row, cB1 + NMAX - 1)
    fr_rng = _lrng(fr_row, cB1, fr_row, cB1 + NMAX - 1)

    def engine_row(k: int, label: str, ke: str, g: str, roe0: str, roet: str) -> int:
        """Write one engine row (parameters given as formulas); return its row index."""
        r = case_row(k)
        bk.put(ws, r, 1, label, "label", indent=1, font_size=9)
        bk.put(ws, r, cC, f"={ke}", None, "pct2", align="right")
        bk.put(ws, r, cD, f"={g}", None, "pct2", align="right")
        bk.put(ws, r, cE, f"={roe0}", None, "pct2", align="right")
        bk.put(ws, r, cF, f"={roet}", None, "pct2", align="right")
        a_ = lambda c: _a(r, c, False, True)      # noqa: E731  (absolute column, relative row)
        ke_, g_, r0_, rt_, pt_, p0_ = (a_(cC), a_(cD), a_(cE), a_(cF), a_(cG), a_(cH))
        bk.put(ws, r, cG, f"=IF({rt_}>0,MAX(0,MIN(1,1-{g_}/{rt_})),0)", None, "pct2", align="right")
        bk.put(ws, r, cH, f"=IF({P['link']}=1,{pt_},{P['p0in']})", None, "pct2", align="right")
        bk.put(ws, r, cB1, f"={P['bv0']}", None, "cr", align="right")
        for t in range(2, NMAX + 2):
            c, pc = cB1 + t - 1, cB1 + t - 2
            wp = _a(w_row, pc, True, False)
            bk.put(ws, r, c,
                   f"={_a(r, pc, False, False)}*(1+({r0_}+({rt_}-{r0_})*{wp})*(1-({p0_}+({pt_}-{p0_})*{wp})))",
                   None, "cr", align="right")
        bv1_10 = _lrng(r, cB1, r, cB1 + NMAX - 1)
        bv1_11 = _lrng(r, cB1, r, cB1 + NMAX)
        bk.put(ws, r, cPV,
               f"=SUMPRODUCT({bv1_10}*({r0_}+({rt_}-{r0_})*{w_rng}-{ke_})*{fr_rng}/(1+{ke_})^{tim_rng}*({t_rng}<={Nn}))",
               None, "cr", align="right")
        bk.put(ws, r, cBN, f"=INDEX({bv1_11},{Nn}+1)", None, "cr", align="right")
        bk.put(ws, r, cTV, f"=IF({ke_}>{g_},{_a(r, cBN, False, False)}*({rt_}-{ke_})/({ke_}-{g_}),0)", None, "cr", align="right")
        bk.put(ws, r, cPT, f"={_a(r, cTV, False, False)}/(1+{ke_})^{P['tim_T']}", None, "cr", align="right")
        bk.put(ws, r, cEQ,
               f"=({P['bv0']}+{_a(r, cPV, False, False)}+{_a(r, cPT, False, False)}-{P['opt']})"
               f"*IF({P['acc_on']}=1,(1+{ke_})^{P['acc_years']},1)-{P['idiv']}", None, "cr", align="right")
        pre_px = f"{_a(r, cEQ, False, False)}/{P['shares']}"
        bk.put(ws, r, cPX, f'=IF({ke_}<={g_},"n/a",IF({P["shares"]}>0,{_tsm_px(pre_px, P["shares"], P["esop_n"], P["esop_k"], P["warr"])},0))',
               None, "price", align="right", bold=True)
        return r

    # ---- Grid 1: Ke x g -------------------------------------------------------- #
    bk.section(ws, g1, 1, last_c, "GRID 1  -  INTRINSIC VALUE PER SHARE (INR):  COST OF EQUITY  vs.  TERMINAL GROWTH")
    bk.merge(ws, g1 + 1, 1, g1 + 1, last_c,
             "Each cell re-runs the full residual-income valuation at that Ke and g (terminal ROE held at the base value; terminal "
             "payout re-derived from g).  Centre cell = base case.  'n/a' where Ke <= g.", "muted", italic=True, font_size=8)
    bk.put(ws, h1, 1, "Ke (down)  /  Terminal growth (across)", "hdr")
    for j, k in enumerate(ks):
        bk.put(ws, h1, 2 + j, f"={P['g']}+({k})*{ASM['g_step']}", None, "pct2", bold=True, align="center",
               bg_color="#E9E9ED", bottom=1)
    for i, k in enumerate(ks):
        r = h1 + 1 + i
        bk.put(ws, r, 1, f"={P['ke']}+({k})*{ASM['ke_step']}", None, "pct2", bold=True, align="right",
               bg_color="#E9E9ED", right=1)
        for j in range(5):
            k_ = i * 5 + j
            er = engine_row(k_, f"Grid 1 [Ke row {i + 1}, g column {j + 1}]",
                            ke=_a(r, 1, False, True), g=_a(h1, 2 + j, True, False), roe0=P["roe0"], roet=P["roet"])
            extra = {"align": "center"}
            if i == 2 and j == 2:
                extra = {"align": "center", "bold": True, "border": 2, "border_color": OBSIDIAN}
            bk.put(ws, r, 2 + j, f"={_a(er, cPX)}", None, "price", **extra)
    ws.conditional_format(h1 + 1, 2, h1 + 5, 6, scale)
    G1 = (h1 + 1, 2, h1 + 5, 6)

    # ---- Grid 2: terminal ROE x initial ROE -------------------------------------- #
    bk.section(ws, g2, 1, last_c, "GRID 2  -  INTRINSIC VALUE PER SHARE (INR):  TERMINAL ROE  vs.  INITIAL ROE")
    bk.merge(ws, g2 + 1, 1, g2 + 1, last_c,
             "Each cell re-runs the full residual-income valuation with that terminal ROE (rows) and Year-1 ROE (columns); "
             "terminal payout is re-derived from the terminal ROE.  Centre cell = base case.", "muted", italic=True, font_size=8)
    bk.put(ws, h2, 1, "Terminal ROE (down)  /  Initial ROE (across)", "hdr")
    for j, k in enumerate(ks):
        bk.put(ws, h2, 2 + j, f"={P['roe0']}+({k})*{ASM['roe_step']}", None, "pct2", bold=True, align="center",
               bg_color="#E9E9ED", bottom=1)
    for i, k in enumerate(ks):
        r = h2 + 1 + i
        bk.put(ws, r, 1, f"={P['roet']}+({k})*{ASM['roe_step']}", None, "pct2", bold=True, align="right",
               bg_color="#E9E9ED", right=1)
        for j in range(5):
            k_ = 25 + i * 5 + j
            er = engine_row(k_, f"Grid 2 [terminal ROE row {i + 1}, initial ROE column {j + 1}]",
                            ke=P["ke"], g=P["g"], roe0=_a(h2, 2 + j, True, False), roet=_a(r, 1, False, True))
            extra = {"align": "center"}
            if i == 2 and j == 2:
                extra = {"align": "center", "bold": True, "border": 2, "border_color": OBSIDIAN}
            bk.put(ws, r, 2 + j, f"={_a(er, cPX)}", None, "price", **extra)
    ws.conditional_format(h2 + 1, 2, h2 + 5, 6, scale)
    G2 = (h2 + 1, 2, h2 + 5, 6)

    # ---- scenarios --------------------------------------------------------------- #
    bk.section(ws, s0, 1, last_c, "BEAR / BASE / BULL / REGULATORY-MACRO SHOCK  +  PROBABILITY-WEIGHTED VALUE  (live; shocks and weights on Assumptions)")
    bk.header_cells(ws, s0 + 1, 1, ["Metric", "Bear", "Base", "Bull", "Reg./Macro Shock"])
    scen_er: dict[str, int] = {}
    for si, (sk, name) in enumerate(SC):
        sh = (lambda key, sk=sk: ASM[f"{sk}_{key}"]) if sk != "Base" else None
        add = (lambda base, key, sh=sh: f"{base}+{sh(key)}" if sh else base)
        g_expr = f"MIN({add(P['g'], 'terminal_growth')},{P['rf']})"
        scen_er[sk] = engine_row(50 + si, f"Scenario engine - {name}", ke=add(P["ke"], "ke"), g=g_expr,
                                 roe0=add(P["roe0"], "initial_roe"), roet=add(P["roet"], "terminal_roe"))
    refs: dict[str, dict[str, str]] = {}
    for ci, (sk, name) in enumerate(SC):
        er = scen_er[sk]
        src = {"roe0": _a(er, cE), "roet": _a(er, cF), "g": _a(er, cD), "ke": _a(er, cC), "eq": _a(er, cEQ),
               "px": _a(er, cPX), "cur": P["price"], "prob": ASM[f"prob_{sk}"]}
        refs[name] = {}
        for key, label, nf in sum_keys:
            pxc = _a(sum_row["px"], 2 + ci, False, False)
            if key == "up":
                f = f'=IF(ISNUMBER({pxc}),IF({P["price"]}>0,{pxc}/{P["price"]}-1,0),"n/a")'
            elif key == "pb":
                f = f"=IF({P['bv0']}>0,{_a(sum_row['eq'], 2 + ci, False, False)}/{P['bv0']},0)"
            elif key == "feas":
                f = f"=IF(ISNUMBER({pxc}),1,0)"
            else:
                f = f"={src[key]}"
            bold = key in ("px", "up", "eq")
            extra = {"bold": bold, "align": "right"}
            if key in ("px", "up"):
                extra["bg_color"] = CARD_BG
            bk.put(ws, sum_row[key], 2 + ci, f, None, nf, **extra)
            refs[name][key] = _ref(S_SEN, sum_row[key], 2 + ci)
    for key, label, nf in sum_keys:
        bk.put(ws, sum_row[key], 1, label, "label", indent=1, bold=key in ("px", "up", "eq"))
    pxn = lambda c: _a(sum_row["px"], 2 + c)            # noqa: E731
    num = "+".join(f"{_a(sum_row['prob'], 2 + c)}*{_a(sum_row['feas'], 2 + c)}*IF(ISNUMBER({pxn(c)}),{pxn(c)},0)" for c in range(4))
    den = "+".join(f"{_a(sum_row['prob'], 2 + c)}*{_a(sum_row['feas'], 2 + c)}" for c in range(4))
    bk.put(ws, pw_row, 1, "PROBABILITY-WEIGHTED INTRINSIC VALUE (INR / share)", "label", indent=1, bold=True)
    bk.put(ws, pw_row, 2, f'=IF(({den})>0,({num})/({den}),"n/a")', None, "price", bold=True, align="right", bg_color=CARD_BG)
    bk.put(ws, pw_row + 1, 1, "Probability-weighted value vs current price", "label", indent=1)
    bk.put(ws, pw_row + 1, 2, f'=IF(AND(ISNUMBER({_a(pw_row, 2)}),{P["price"]}>0),{_a(pw_row, 2)}/{P["price"]}-1,"n/a")', None, "pct",
           align="right")
    bk.merge(ws, sum_row["roe0"], 7, sum_row["pb"], last_c,
             "Bear / Bull / Shock apply the shocks on Assumptions & Drivers to initial ROE, terminal ROE, terminal growth (capped at the "
             "clean Rf) and the cost of equity; weights are renormalised over valid scenarios.  The Base column ties to the Excess "
             "Return & Projections tab.", "muted", italic=True, font_size=8, text_wrap=True, valign="top")
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    ws.conditional_format(sum_row["up"], 2, sum_row["up"], 5, {"type": "cell", "criteria": ">", "value": 0, "format": good})
    ws.conditional_format(sum_row["up"], 2, sum_row["up"], 5, {"type": "cell", "criteria": "<", "value": 0, "format": bad})

    # ---- tornado (10 engine rows; ranges on Assumptions) ------------------------------------------ #
    bk.section(ws, t0, 1, last_c, "TORNADO  -  ONE-WAY SENSITIVITY OF INTRINSIC VALUE PER SHARE (INR; ranges set on Assumptions)")
    bk.header_cells(ws, t0 + 1, 1, ["Driver", "Low input", "High input", "Price @ low", "Price @ high", "Downside vs base",
                                    "Upside vs base", "Swing", "Rank"])
    tk, tbeta = ASM["tor_ke"], ASM["tor_beta"]
    tcase = {
        "ke": ("Cost of equity +/-", f"={P['ke']}-{tk}", f"={P['ke']}+{tk}", "pct2",
               dict(ke=f"{P['ke']}-{tk}"), dict(ke=f"{P['ke']}+{tk}")),
        "beta": ("Beta +/-", f"={C['beta']}-{tbeta}", f"={C['beta']}+{tbeta}", "num3",
                 dict(ke=f"{P['ke']}-{tbeta}*{P['erp']}"), dict(ke=f"{P['ke']}+{tbeta}*{P['erp']}")),
        "roet": ("Terminal ROE +/-", f"={P['roet']}-{ASM['tor_roet']}", f"={P['roet']}+{ASM['tor_roet']}", "pct2",
                 dict(roet=f"{P['roet']}-{ASM['tor_roet']}"), dict(roet=f"{P['roet']}+{ASM['tor_roet']}")),
        "roe0": ("Initial ROE +/-", f"={P['roe0']}-{ASM['tor_roe0']}", f"={P['roe0']}+{ASM['tor_roe0']}", "pct2",
                 dict(roe0=f"{P['roe0']}-{ASM['tor_roe0']}"), dict(roe0=f"{P['roe0']}+{ASM['tor_roe0']}")),
        "g": ("Terminal g +/-", f"={P['g']}-{ASM['tor_g']}", f"=MIN({P['g']}+{ASM['tor_g']},{P['rf']})", "pct2",
              dict(g=f"{P['g']}-{ASM['tor_g']}"), dict(g=f"MIN({P['g']}+{ASM['tor_g']},{P['rf']})")),
    }
    base_kw = dict(ke=P["ke"], g=P["g"], roe0=P["roe0"], roet=P["roet"])
    for ti, key in enumerate(TOR):
        lab, lo_f, hi_f, nf, lo_kw, hi_kw = tcase[key]
        r = trow[key]
        bk.put(ws, r, 1, lab, "label", indent=1, bold=True)
        bk.put(ws, r, 2, lo_f, None, nf, align="right")
        bk.put(ws, r, 3, hi_f, None, nf, align="right")
        for side, kw_, col in (("low", lo_kw, 4), ("high", hi_kw, 5)):
            er = engine_row(54 + 2 * ti + (0 if side == "low" else 1), f"Tornado engine - {lab} ({side})", **{**base_kw, **kw_})
            bk.put(ws, r, col, f"={_a(er, cPX)}", None, "price", align="right")
        lo_c, hi_c = _a(r, 4), _a(r, 5)
        bk.put(ws, r, 6, f"=MIN({lo_c},{hi_c})-{X['px']}", None, '#,##0.00;(#,##0.00);"-"', align="right")
        bk.put(ws, r, 7, f"=MAX({lo_c},{hi_c})-{X['px']}", None, '#,##0.00;(#,##0.00);"-"', align="right")
        bk.put(ws, r, 8, f"={_a(r, 7)}-{_a(r, 6)}", None, "price", align="right", bold=True)
    swing_rng = _lrng(trow["ke"], 8, trow["g"], 8)
    for key in TOR:
        r = trow[key]
        bk.put(ws, r, 9, f"=SUMPRODUCT(({swing_rng}>{_a(r, 8)})*1)+1", None, "int", align="center")
    for r in range(e0 + 1, case_row(n_cases) + 1):
        ws.set_row(r, None, None, {"level": 1, "hidden": True})
    ws.set_row(e0, None, None, {"collapsed": True})
    ws.outline_settings(True, False, True, False)
    bk.attrib(ws, case_row(n_cases) + 1, 1, last_c)
    ws.freeze_panes(3, 2)
    return {"refs": refs, "G1": G1, "G2": G2, "P": P, "t_row": trow, "pw": _ref(S_SEN, pw_row, 2), "snap": snap_info, "rd_live": rl["refs"],
            "scen_names": [name for _, name in SC]}


# --------------------------------------------------------------------------- #
# ER Tab 7: Model Governance & Audit
# --------------------------------------------------------------------------- #
def _er_audit(bk: _Book, res: DCFResult, ASM: dict[str, str], H: _Hist, C: dict[str, str], X: dict[str, Any]) -> dict[str, str]:
    """Live IF() governance checks tailored to financial services + the Layer-2 pre-flight log."""
    ws = bk.ws[S_AUD]
    co = res.company
    for c, w in ((0, 2), (1, 5), (2, 48), (3, 17), (4, 17), (5, 12), (6, 104)):
        ws.set_column(c, c, w)
    bk.title(ws, 0, 1, 6, "MODEL GOVERNANCE & AUDIT  |  FINANCIAL SERVICES VALUATION GOVERNANCE")
    bk.merge(ws, 1, 1, 1, 6,
             "Every status is a live IF() formula on the model's current outputs; thresholds are editable (blue) in the parameter "
             "table below.  PASS = consistent with the valuation framework, WARN = review, FAIL = invalid.",
             "muted", italic=True, font_size=9)
    bk.header_cells(ws, 3, 1, ["#", "Check", "Live value", "Key threshold", "Status", "Rule / explanation"])
    ws.freeze_panes(4, 0)

    checks = _gov_checks(res, bk.truth)                #: every engine governance check is exported 1-to-1, in the engine's order
    n_checks = len(checks)
    first = 4
    ov = first + n_checks + 1                           # overall block
    rt0 = ov + 12                                       # routing block (after the PDF-sync rows)
    fl0 = rt0 + 6                                       # pre-flight log
    flags = list(co.preflight_flags)
    prm0 = fl0 + 3 + max(len(flags), 1) + 4             # parameter table
    keys = ["tv_cap", "roe_warn", "roe_fail", "roe_lo", "ke_g_min", "roe0_hi", "pb_lo", "pb_hi", "hist_gap",
            "peer_pe_lo", "peer_pe_hi", "peer_pb_lo", "peer_pb_hi", "macro_days", "beta_se", "beta_r2", "mkt_gap"]
    PR = {k: _a(prm0 + 2 + i, 3) for i, k in enumerate(keys)}
    bands = get_sector_multiples(_sector_label(co))

    xp = X["p"]
    ke, g, roe0, roet, p0, rf = xp["ke"], xp["g"], xp["roe0"], xp["roet"], xp["p0"], C["rf"]
    shares_ = ASM["diluted_shares_cr"]
    peer_rule = ("Relative-valuation cross-check: an intrinsic value far outside the sector's normal trading band needs an explicit, "
                 "defensible reason.  WARN when outside the band (parameter table) or not meaningful.")

    def row(i: int, name: str, desc: str, val: str | None, vnf: str | None, thr: str | None, tnf: str | None,
            status: str, rule: str) -> None:
        r = first + i
        bk.put(ws, r, 1, i + 1, "label", "int", align="center")
        bk.put(ws, r, 2, name, "label", bold=True)
        if val is not None:
            bk.put(ws, r, 3, val, None, vnf, align="right")
        if thr is not None:
            bk.put(ws, r, 4, thr, None, tnf, align="right")
        if status.startswith("="):
            bk.put(ws, r, 5, status.replace("{v}", _a(r, 3, False, False)).replace("{t}", _a(r, 4, False, False)),
                   None, None, bold=True, align="center")
        else:
            bk.put(ws, r, 5, status, "input", None, bold=True, align="center")
        bk.put(ws, r, 6, (f"Live value: {desc}.  " if desc else "") + rule, "muted", font_size=9, text_wrap=True)
        ws.set_row(r, 30)

    hist_roe = H.last("roe_avg")
    ni_l, eq_l = H.last("ni"), H.last("eq")
    px_ = X["px"]
    specs: dict[str, tuple] = {
        "Terminal growth <= clean risk-free rate": (
            "terminal growth g vs clean INR risk-free rate", f"={g}", "pct2", f"={rf}", "pct2",
            '=IF({v}<={t}+0.000000001,"PASS","FAIL")',
            "A stable-growth rate cannot exceed the risk-free rate (the economy-wide growth cap).  PASS if g <= clean Rf, otherwise FAIL."),
        "Cost of equity exceeds terminal growth (Ke > g)": (
            "Ke - g", f"={ke}-{g}", "pct2", f"={PR['ke_g_min']}", "pct2", '=IF({v}<=0,"FAIL",IF({v}<{t},"WARN","PASS"))',
            "The terminal excess-return perpetuity is undefined when Ke <= g and explodes when the spread is thin.  FAIL if Ke <= g."),
        "Book value of equity positive": (
            "starting book equity (INR Cr)", f"={X['bv0']}", "cr", "=0", "cr", '=IF({v}>{t},"PASS","FAIL")',
            "Residual income is anchored on book equity; a non-positive base invalidates the model."),
        "Terminal ROE realistic vs Ke": (
            "ROE_T - Ke", f"={roet}-{ke}", "pct2", f"={PR['roe_warn']}", "pct2",
            f'=IF({roet}<=0,"FAIL",IF({{v}}>{PR["roe_fail"]},"FAIL",IF({{v}}>{PR["roe_warn"]},"WARN",IF({{v}}<{PR["roe_lo"]},"WARN","PASS"))))',
            "In stable growth ROE converges toward the cost of equity.  WARN if ROE_T exceeds Ke by more than the warn spread or sits "
            "below Ke; FAIL beyond the fail spread or if non-positive."),
        "Terminal payout feasible": (
            "sustainable terminal payout  (1 - g / ROE_T)", f"=IF({roet}>0,1-{g}/{roet},-1)", "pct", "=0", "pct",
            '=IF({v}<{t},"FAIL","PASS")',
            "Growth must be financed by retained earnings: g = retention x ROE.  FAIL if g exceeds the terminal ROE (negative payout)."),
        "Initial ROE plausibility": (
            "initial ROE", f"={roe0}", "pct2", f"={PR['roe0_hi']}", "pct2", '=IF(OR({v}<0,{v}>{t}),"WARN","PASS")',
            "Current ROE is a starting point, not a perpetuity.  WARN if negative or above the plausibility ceiling."),
        "Terminal excess return share of equity value": (
            "PV(terminal excess return) / equity value", f"={X['tvpct']}", "pct", f"={PR['tv_cap']}", "pct",
            f'=IF({X["eq"]}<=0,"FAIL",IF({{v}}>{{t}},"WARN","PASS"))',
            "Over-reliance on the terminal assumptions signals fragile value.  WARN above the cap, FAIL if equity value is not positive."),
        "Equity value positive": (
            "equity value (INR Cr)", f"={X['eq']}", "cr", "=0", "cr", '=IF({v}>{t},"PASS","FAIL")',
            "Limited liability: equity cannot be worth less than zero."),
        "Implied price-to-book": (
            "implied price-to-book", f"={X['pb']}", "x2", f"={PR['pb_hi']}", "x2",
            f'=IF(NOT(ISNUMBER({{v}})),"FAIL",IF(AND({{v}}>={PR["pb_lo"]},{{v}}<={PR["pb_hi"]}),"PASS","WARN"))',
            "Cross-check: P/B = (ROE - g) / (Ke - g) for a stable-growth financial.  PASS inside the band (bounds in the parameter table)."),
        "Peer check: implied P/E": (
            "intrinsic price / latest EPS", f"=IF(AND({shares_}>0,{ni_l}>0),{px_}/({ni_l}/{shares_}),0)", "mult", f"={PR['peer_pe_hi']}", "mult",
            f'=IF(OR({shares_}<=0,{ni_l}<=0),"WARN",IF(OR({{v}}<{PR["peer_pe_lo"]},{{v}}>{PR["peer_pe_hi"]}),"WARN","PASS"))', peer_rule),
        "Peer check: implied P/B": (
            "intrinsic price / latest book value per share", f"=IF(AND({shares_}>0,{eq_l}>0),{px_}/({eq_l}/{shares_}),0)", "mult",
            f"={PR['peer_pb_hi']}", "mult",
            f'=IF(OR({shares_}<=0,{eq_l}<=0),"WARN",IF(OR({{v}}<{PR["peer_pb_lo"]},{{v}}>{PR["peer_pb_hi"]}),"WARN","PASS"))', peer_rule),
        "ESOP dilution counted once": (
            "ESOP options outstanding (Cr)", f"={ASM['esop_options_cr']}", "num3", "=0", "num3",
            f'=IF(AND({ASM["esop_options_cr"]}>0,{ASM["employee_option_value_cr"]}>0),"WARN","PASS")',
            "Count each option once: dilute the share count (TSM) OR deduct an option value, not both."),
        "Macro Input Freshness": (
            "macro table age at the valuation date (days)", f"={ASM['macro_age_days']}", "num1", f"={PR['macro_days']}", "int",
            f'=IF(AND({{v}}>{{t}},{ASM["gsec_overridden"]}=0),"WARN","PASS")',
            "WARN when the macro table is older than the limit AND the 10Y G-Sec yield was not analyst-overridden."),
        "Beta Precision (SE / R\u00b2)": (
            "regression standard error of beta (threshold = SE ceiling)", f"={ASM['beta_se']}", "num3", f"={PR['beta_se']}", "num3",
            f'=IF({ASM["beta_is_regression"]}=0,"PASS",IF(OR(AND(ISNUMBER({ASM["beta_se"]}),{ASM["beta_se"]}>{PR["beta_se"]}),'
            f'AND(ISNUMBER({ASM["beta_r2"]}),{ASM["beta_r2"]}<{PR["beta_r2"]})),"WARN","PASS"))',
            "A regression beta with SE > 0.12 or R-squared < 0.20 is mostly noise; not applicable to override / bottom-up betas."),
        "Subsidiary / NCI SOTP review": (
            "subsidiary / minority-interest exposure (INR Cr)", f"={ASM['er_nci_cr']}", "cr", "=0", "cr",
            '=IF({v}>{t},"WARN","PASS")',
            "Consolidated book equity carries listed subsidiaries at historical book cost; WARN when material NCI requires Bank + Subsidiaries SOTP."),
        "Market price divergence": (
            "absolute gap between intrinsic value and market price", f"=ABS({X['up']})", "pct", f"={PR['mkt_gap']}", "pct",
            '=IF(NOT(ISNUMBER({v})),"PASS",IF({v}>{t},"WARN","PASS"))',
            "WARN when intrinsic value diverges more than 25% from market price: review Ke, ROE recovery, terminal g, or uncaptured subsidiary SOTP."),
        "Share Count Bridge Integrity": (
            "live basic + TSM + warrants - engine fully diluted shares (Cr)",
            f"={X['shb']}+{X['tsm']}+{X['war']}-{ASM['sb_fully_diluted_shares_cr']}", "num4", "=0.001", "num4",
            f'=IF(ABS({{v}})>{{t}},"FAIL",IF(AND({X["shb"]}>0,({X["sh"]}/{X["shb"]}-1)*100>{getattr(__import__("dcf_engine"), "SHARE_DILUTION_WARN_PCT", 10.0)}),"WARN","PASS"))',
            "PASS when basic + ESOP TSM + warrants tie to fully diluted shares within tolerance and dilution is within limit."),
        "Valuation Balance Sheet Anchor": (
            "elapsed days from balance-sheet anchor date to valuation date",
            f"={ASM['valuation_date']}-{ASM['rf_anchor_date']}", "num1", "=0", "num1",
            f'=IF(AND({ASM["rf_interim"]}=1,{{v}}<{{t}}),"WARN",IF({X["bv0"]}>0,"PASS","FAIL"))',
            "PASS when valuation-date book equity is positive and the balance-sheet anchor does not post-date the valuation date."),
    }
    for i, chk in enumerate(checks):
        name = str(chk["check_name"])
        if name in specs:
            row(i, name, *specs[name])
        else:
            row(i, name, "", None, None, None, None, str(chk["status"]), str(chk.get("detail", "")))
    xv = {"hist_gap_unused": hist_roe}

    last = first + n_checks - 1
    rng_status = _lrng(first, 5, last, 5)
    bk.section(ws, ov, 1, 6, "OVERALL VALUATION GOVERNANCE STATUS")
    bk.put(ws, ov + 1, 2, "Overall status", "label", bold=True, indent=1)
    bk.put(ws, ov + 1, 5, f'=IF(COUNTIF({rng_status},"FAIL")>0,"FAIL",IF(COUNTIF({rng_status},"WARN")>0,"WARN","PASS"))',
           None, None, bold=True, align="center")
    for k, name in enumerate(("PASS", "WARN", "FAIL")):
        bk.put(ws, ov + 2 + k, 2, f"Checks with status {name}", "label", indent=1)
        bk.put(ws, ov + 2 + k, 5, f'=COUNTIF({rng_status},"{name}")', None, "int", align="center")
    bk.merge(ws, ov + 1, 6, ov + 4, 6,
             "FAIL = at least one check is invalid (valuation should not be relied on); WARN = review the flagged assumption; "
             "PASS = all checks consistent with the valuation framework.", "muted", italic=True, font_size=9,
             text_wrap=True, valign="top")
    snap_pass = sum(1 for c in checks if c["status"] == "PASS")
    bk.put(ws, ov + 5, 2, "PDF tear sheet (engine snapshot): pass count / overall status", "label", bold=True, indent=1)
    bk.put(ws, ov + 5, 4, snap_pass, "input", "int", align="center", locked=True)
    bk.put(ws, ov + 5, 5, _snapshot_status(res, checks), "input", None, bold=True, align="center", locked=True)
    snap_vals = (("PDF / engine snapshot: intrinsic value per share (INR)", _fnum(res.equity_bridge["intrinsic_price"]), "price", X["px"], 0.005),
                 ("PDF / engine snapshot: equity value (INR Cr)", _fnum(res.equity_bridge["equity_value"]), "cr", X["eq"], 0.5),
                 ("PDF / engine snapshot: cost of equity", _fnum(res.wacc_breakdown["cost_of_equity"]), "pct2", ke, 0.000001))
    for k, (label, snap, nf, live_ref, tol) in enumerate(snap_vals):
        r = ov + 6 + k
        bk.put(ws, r, 2, label, "label", indent=1)
        bk.put(ws, r, 3, snap, "input", nf, align="right", locked=True)
        bk.put(ws, r, 4, f"={live_ref}", None, nf, align="right")
        bk.put(ws, r, 5, f'=IF(ABS({_a(r, 4, False, False)}-{_a(r, 3, False, False)})<={tol},"MATCH","DIFF")', None, None,
               bold=True, align="center")
    r_sync = ov + 9
    bk.put(ws, r_sync, 2, f"Workbook vs PDF in sync  ({n_checks} checks exported; pass counts + exact values)", "label", bold=True, indent=1)
    bk.put(ws, r_sync, 5,
           f'=IF(AND({_a(ov + 1, 5, False, False)}={_a(ov + 5, 5, False, False)},{_a(ov + 2, 5, False, False)}={_a(ov + 5, 4, False, False)},'
           f'{_a(ov + 6, 5, False, False)}="MATCH",{_a(ov + 7, 5, False, False)}="MATCH",{_a(ov + 8, 5, False, False)}="MATCH"),'
           f'"SYNCED","DIVERGED: re-run engine")', None, None, bold=True, align="center")
    ws.conditional_format(r_sync, 5, r_sync, 5, {"type": "text", "criteria": "begins with", "value": "DIVERGED",
                                                 "format": bk.fmt(bg_color=AMBER_BG, font_color=AMBER_TX, bold=True)})

    # ---- routing block ---------------------------------------------------------- #
    bk.section(ws, rt0, 1, 6, "VALUATION ROUTING  (Layer 1)")
    for k, (lab, val) in enumerate((("Pre-flight archetype", co.archetype), ("Model selected", MODEL_LABELS["excess_return"]),
                                    ("Routing reason", res.routing_reason))):
        bk.put(ws, rt0 + 1 + k, 2, lab, "label", bold=True, indent=1)
        bk.merge(ws, rt0 + 1 + k, 3, rt0 + 1 + k, 6, val, "label", text_wrap=True)
        ws.set_row(rt0 + 1 + k, 30 if k == 2 else 18)

    # ---- pre-flight guardrail log ------------------------------------------------ #
    bk.section(ws, fl0, 1, 6, "PRE-FLIGHT DATA GUARDRAIL LOG  (Layer 2: ingestion checks on the source data)")
    bk.put(ws, fl0 + 1, 1, "#", "hdr", align="center")
    bk.put(ws, fl0 + 1, 2, "Flag code", "hdr")
    bk.merge(ws, fl0 + 1, 3, fl0 + 1, 5, "Severity", "hdr", align="center", bold=True)
    bk.put(ws, fl0 + 1, 6, "Finding  ->  action taken", "hdr")
    fl_first = fl0 + 2
    if flags:
        for i, f in enumerate(flags):
            r = fl_first + i
            bk.put(ws, r, 1, i + 1, "label", "int", align="center")
            bk.put(ws, r, 2, str(f.get("code", "")), "label", bold=True)
            bk.merge(ws, r, 3, r, 5, str(f.get("severity", "")), "label", bold=True, align="center")
            bk.put(ws, r, 6, f"{f.get('message', '')}  ->  {f.get('action_taken', '')}", "muted", font_size=9, text_wrap=True)
            ws.set_row(r, 44)
        fl_last = fl_first + len(flags) - 1
    else:
        bk.put(ws, fl_first, 2, "No pre-flight flags recorded", "muted", italic=True)
        fl_last = fl_first
    sev_rng = _lrng(fl_first, 3, fl_last, 3)
    cnt = fl_last + 1
    bk.put(ws, cnt, 2, "Flags by severity  (INFO / WARN / CRITICAL)", "label", bold=True, indent=1)
    for k, name in enumerate(("INFO", "WARN", "CRITICAL")):
        bk.put(ws, cnt, 3 + k, f'=COUNTIF({sev_rng},"{name}")', None, "int", align="center")

    # ---- parameter table ---------------------------------------------------------- #
    bk.section(ws, prm0, 1, 6, "GOVERNANCE PARAMETERS  (editable thresholds used by the formulas above)")
    bk.header_cells(ws, prm0 + 1, 2, ["Parameter", "Value", "", "", "Lineage / note"])
    tag = f"{TAG_ENGINE} dcf_engine.run_excess_return_audit_checks"
    params = [("tv_cap", "Terminal excess return share of equity: WARN above", 0.80, "pct"),
              ("roe_warn", "Terminal ROE - Ke: WARN above", 0.05, "pct2"),
              ("roe_fail", "Terminal ROE - Ke: FAIL above", 0.10, "pct2"),
              ("roe_lo", "Terminal ROE - Ke: WARN below", -0.005, "pct2"),
              ("ke_g_min", "Ke - g: WARN below", 0.015, "pct2"),
              ("roe0_hi", "Initial ROE plausibility ceiling", 0.35, "pct2"),
              ("pb_lo", "Implied P/B: lower bound", 0.5, "x2"),
              ("pb_hi", "Implied P/B: upper bound", 6.0, "x2"),
              ("hist_gap", "Initial ROE over latest historical ROE: tolerance", 0.05, "pct2"),
              ("peer_pe_lo", "Peer P/E band: lower", float(bands["pe_range"][0]), "mult"),
              ("peer_pe_hi", "Peer P/E band: upper", float(bands["pe_range"][1]), "mult"),
              ("peer_pb_lo", "Peer P/B band: lower", float(bands["pb_range"][0]), "mult"),
              ("peer_pb_hi", "Peer P/B band: upper", float(bands["pb_range"][1]), "mult"),
              ("macro_days", "Macro table age: WARN beyond (days)", float(GOV_MACRO_STALE_DAYS), "int"),
              ("beta_se", "Beta precision: standard-error ceiling", float(GOV_BETA_SE), "num2"),
              ("beta_r2", "Beta precision: R-squared floor", float(GOV_BETA_R2), "num2"),
              ("mkt_gap", "Market price divergence: WARN above", 0.25, "pct")]
    for i, (k, label, value, nf) in enumerate(params):
        r = prm0 + 2 + i
        bk.put(ws, r, 2, label, "label", indent=1)
        bk.put(ws, r, 3, value, "input", nf, align="right")
        bk.merge(ws, r, 4, r, 6, tag, "muted", font_size=8)
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    warn = bk.fmt(bg_color="#FFEB9C", font_color="#9C5700", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    for target in ((first, 5, last, 5), (ov + 1, 5, ov + 1, 5), (ov + 6, 5, ov + 8, 5)):
        for text, f in (("PASS", good), ("WARN", warn), ("FAIL", bad), ("MATCH", good), ("DIFF", bad)):
            ws.conditional_format(*target, {"type": "cell", "criteria": "==", "value": f'"{text}"', "format": f})
    for text, f in (("INFO", good), ("WARN", warn), ("CRITICAL", bad)):
        ws.conditional_format(fl_first, 3, fl_last, 5, {"type": "cell", "criteria": "==", "value": f'"{text}"', "format": f})
    bk.merge(ws, prm0 + 2 + len(params) + 1, 1, prm0 + 2 + len(params) + 1, 6, _disclaimer(bk.ai_active), "muted", italic=True,
             font_size=8, text_wrap=True, valign="top")
    ws.set_row(prm0 + 2 + len(params) + 1, 36)
    bk.attrib(ws, prm0 + 2 + len(params) + 3, 1, 6)
    return {"overall": _ref(S_AUD, ov + 1, 5), "first_row": first, "n_checks": n_checks,
            "names": [str(c["check_name"]) for c in checks], "sync": _ref(S_AUD, r_sync, 5), "pass_count": _ref(S_AUD, ov + 2, 5)}


# --------------------------------------------------------------------------- #
# ER Tab 1: Executive Dashboard
# --------------------------------------------------------------------------- #
def _er_dashboard(bk: _Book, res: DCFResult, ASM: dict[str, str], C: dict[str, str], X: dict[str, Any],
                  S: dict[str, Any], AUD: dict[str, str], H: "_Hist") -> dict[str, Any]:
    ws = bk.ws[S_DASH]
    wb = bk.wb
    NMAX, cY, R = X["NMAX"], X["cY"], X["R"]
    ws.set_column(0, 0, 2)
    ws.set_column(1, 12, 13)
    ws.set_column(13, 13, 2)
    ai_n = len(bk.ai["applied"]) if bk.ai else 0
    out: dict[str, Any] = {}
    good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True)
    bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    snap = {"bg_color": "#FFFFFF", "border": 0, "align": "right", "locked": True}

    def val(x: Any) -> Any:
        try:
            v = float(x)
        except (TypeError, ValueError):
            return "n/a"
        return v if math.isfinite(v) else "n/a"

    # ---- masthead + version stamp ------------------------------------------------- #
    ws.set_row(0, 38)
    bk.merge(ws, 0, 1, 0, 12, f"MANTIS  |  INSTITUTIONAL INTRINSIC VALUATION TERMINAL  |  ENGINEERED BY DINU DENNY CULAS",
             "hdr", bold=True, font_size=15, bg_color=OBSIDIAN, align="center", bottom=5, bottom_color=NOTHING_RED)
    ws.set_row(1, 22)
    bk.merge(ws, 1, 1, 1, 8,
             f'={ASM["company_name"]}&"  ("&{ASM["ticker"]}&")   |   "&{ASM["sector"]}&"   |   Source: "&{ASM["data_source"]}',
             None, bold=True, font_size=10, indent=1)
    bk.merge(ws, 1, 9, 1, 12, f'="Model audit status:  "&{AUD["overall"]}', None, bold=True, align="right")
    ws.set_row(2, 34)
    bk.merge(ws, 2, 1, 2, 7, f"MODEL:  {MODEL_LABELS['excess_return']}   |   {res.routing_reason}", "muted", italic=True,
             font_size=8, indent=1, text_wrap=True, valign="top")
    _write_stamp(bk, ws, 2, 8, 12)
    ws.set_row(3, 22)
    stamp = dict(bold=True, font_size=9, bg_color=CARD_BG, align="center", valign="vcenter")
    bk.merge(ws, 3, 1, 3, 2, f"MANTIS", None, **stamp)
    bk.put(ws, 3, 3, "VALUATION AS-OF", "muted", bold=True, font_size=8, bg_color=CARD_BG, align="right")
    bk.put(ws, 3, 4, f"={ASM['valuation_date']}", None, "date", **stamp)
    bk.put(ws, 3, 5, "MACRO DATA AS-OF", "muted", bold=True, font_size=8, bg_color=CARD_BG, align="right")
    bk.put(ws, 3, 6, f"={ASM['macro_as_of']}", None, "date", **stamp)
    bk.put(ws, 3, 7, f'="age "&TEXT({ASM["macro_age_days"]},"0")&" d"', None, **stamp)
    badge = (f"ENGINE: AI-AUGMENTED ({ai_n} OVERRIDES APPLIED)" if bk.ai_active else "ENGINE: DETERMINISTIC (NO AI OVERRIDES)")
    bk.merge(ws, 3, 8, 3, 12, badge, None, bold=True, font_size=9, align="center", valign="vcenter",
             bg_color=("#FFE8B3" if bk.ai_active else CARD_BG), font_color=("#7A3E00" if bk.ai_active else "#047857"))

    # ---- KPI cards ------------------------------------------------------------------- #
    bk.section(ws, 4, 1, 12, "EXECUTIVE KPI SUMMARY  (live cross-sheet links)")

    def card(r: int, c1: int, c2: int, label: str, formula: str, nf: str, size: int = 18) -> None:
        ws.set_row(r, 18)
        ws.set_row(r + 1, 36)
        bk.merge(ws, r, c1, r, c2, label, "muted", bold=True, font_size=8, bg_color=CARD_BG, align="center",
                 top=5, top_color=NOTHING_RED)
        bk.merge(ws, r + 1, c1, r + 1, c2, formula, None, nf, bold=True, font_size=size, bg_color=CARD_BG,
                 align="center", bottom=1, bottom_color=GRID_LINE)

    card(5, 1, 2, "CURRENT SHARE PRICE", f"={ASM['current_price']}", "price", 16)
    card(5, 3, 5, "INTRINSIC VALUE / SHARE  (EXCESS RETURN)", f"={X['px']}", "price")
    card(5, 6, 8, "INTRINSIC VALUE IN 12M (TIME-VALUE ACCRETED)", f"={X['fw_fwd']}", "price")
    card(5, 9, 10, "% UPSIDE / (DOWNSIDE)", f"={X['up']}", "pct", 16)
    card(5, 11, 12, "IMPLIED EQUITY VALUE  (INR CR)", f"={X['eq']}", "cr", 16)
    ws.set_row(7, 6)
    card(8, 1, 2, "IMPLIED P/B", f"={X['pb']}", "x2", 16)
    card(8, 3, 4, "CURRENT P/B", f"={X['cpb']}", "x2", 16)
    card(8, 5, 6, "COST OF EQUITY (Ke)", f"={C['ke']}", "pct2", 16)
    card(8, 7, 8, "STARTING BOOK EQUITY (INR CR)", f"={X['bv0']}", "cr", 16)
    card(8, 9, 10, "PV OF EXCESS RETURNS (INR CR)", f"={X['pvx']}+{X['pvt']}", "cr", 16)
    card(8, 11, 12, "TERMINAL ROE", f"={X['p']['roet']}", "pct2", 16)
    big_good = bk.fmt(bg_color="#C6EFCE", font_color="#006100", bold=True, font_size=18)
    big_bad = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True, font_size=18)
    ws.conditional_format(6, 9, 6, 10, {"type": "cell", "criteria": ">", "value": 0, "format": big_good})
    ws.conditional_format(6, 9, 6, 10, {"type": "cell", "criteria": "<", "value": 0, "format": big_bad})
    ws.set_row(10, 26)
    bk.merge(ws, 10, 1, 10, 12,
             '="Intrinsic value in 12M = intrinsic value x (1 + cost of equity) - expected dividends per share over the next 12 months '
             '(a time-value roll-forward of the model value, not a market price target).  "&"Valuation is struck at the valuation date on '
             f'the Assumptions tab "&IF({ASM["use_stub_period"]}=1,"(stub-period discounting)",IF({ASM["rf_basis"]}="interim_bs_date","(interim balance sheet - BS-date accreted)",'
             '"(annual balance sheet - FY-end accreted)"))',
             "muted", italic=True, font_size=8, indent=1, text_wrap=True, valign="top")
    ws.set_row(11, 30)
    bk.merge(ws, 11, 1, 11, 12,
             "ACTIVE PRIMARY METHOD:  RESIDUAL-INCOME EXCESS RETURN  -  because a financial's debt is operating raw material, so enterprise "
             "value and WACC are not meaningful; the DDM and the peer P/B band below are cross-checks (no exit-multiple method applies).",
             None, bold=True, font_size=9, indent=1, text_wrap=True, valign="top", bg_color=CARD_BG)
    ws.set_row(12, 6)

    # ---- scenario table ---------------------------------------------------------------- #
    bk.section(ws, 13, 1, 12, "BEAR / BASE / BULL / REGULATORY-MACRO SHOCK  +  PROBABILITY-WEIGHTED VALUE  (linked to Sensitivity & Scenarios)")
    ws.set_row(14, 32)
    bk.header_cells(ws, 14, 1, ["Scenario", "Probability", "Initial ROE", "Terminal ROE", "Terminal Growth", "Cost of Equity",
                                "Equity Value", "Intrinsic Price", "Upside / (Downside)", "Value Gap (INR/sh)", "Implied P/B", "Current P/B"])
    cols = (("prob", "pct"), ("roe0", "pct2"), ("roet", "pct2"), ("g", "pct2"), ("ke", "pct2"), ("eq", "cr"), ("px", "price"), ("up", "pct"))
    for k, scen in enumerate(S["scen_names"]):
        r = 15 + k
        refs = S["refs"][scen]
        bk.put(ws, r, 1, {"Regulatory/Macro Shock": "Reg./Macro Shock"}.get(scen, scen), "label", bold=True, indent=1, font_size=9)
        for j, (key, nf) in enumerate(cols):
            bk.put(ws, r, 2 + j, f"={refs[key]}", None, nf, align="right", bold=key in ("px", "up"))
        bk.put(ws, r, 10, f'=IF(ISNUMBER({refs["px"]}),{refs["px"]}-{refs["cur"]},"n/a")', None, "price", align="right")
        bk.put(ws, r, 11, f"={refs['pb']}", None, "x2", align="right")
        bk.put(ws, r, 12, f"={X['cpb']}", None, "x2", align="right")
        ws.set_row(r, 20)
    pwr = 19
    bk.put(ws, pwr, 1, "Prob.-weighted", "label", bold=True, indent=1, bg_color=CARD_BG)
    bk.put(ws, pwr, 2, f"=SUM({_lrng(15, 2, 18, 2)})", None, "pct", align="right", bg_color=CARD_BG)
    for c in range(3, 8):
        bk.put(ws, pwr, c, None, "calc", bg_color=CARD_BG)
    bk.put(ws, pwr, 8, f"={S['pw']}", None, "price", bold=True, align="right", bg_color=CARD_BG)
    bk.put(ws, pwr, 9, f'=IF(AND(ISNUMBER({_a(pwr, 8, False, False)}),{ASM["current_price"]}>0),{_a(pwr, 8, False, False)}/{ASM["current_price"]}-1,"n/a")',
           None, "pct", bold=True, align="right", bg_color=CARD_BG)
    bk.put(ws, pwr, 10, f'=IF(ISNUMBER({_a(pwr, 8, False, False)}),{_a(pwr, 8, False, False)}-{ASM["current_price"]},"n/a")', None, "price",
           align="right", bg_color=CARD_BG)
    for c in (11, 12):
        bk.put(ws, pwr, c, None, "calc", bg_color=CARD_BG)
    ws.conditional_format(15, 9, pwr, 9, {"type": "cell", "criteria": ">", "value": 0, "format": good})
    ws.conditional_format(15, 9, pwr, 9, {"type": "cell", "criteria": "<", "value": 0, "format": bad})
    out["pw_cell"] = _ref(S_DASH, pwr, 8)
    ws.set_row(20, 6)

    # ---- IRR / reverse DCF / DDM ------------------------------------------------------------------------- #
    cnt = bk.snap["count_cell"]
    stale_f = bk.fmt(bg_color="#FFC7CE", font_color="#9C0006", bold=True)
    synced_f = bk.fmt(font_color="#047857", italic=True)

    def banner(r: int) -> None:
        bk.staleness_banners.append((S_DASH, r, 1))
        bk.merge(ws, r, 1, r, 12,
                 f'=IF({cnt}>0,"STALE SNAPSHOT ("&TEXT({cnt},"0")&" key input(s) differ from export): the blocks below are engine '
                 f'snapshots - re-run the MANTIS Python engine","SYNCED WITH LIVE MODEL")', None, bold=True, align="left", indent=1)
        ws.conditional_format(r, 1, r, 12, {"type": "text", "criteria": "begins with", "value": "STALE", "format": stale_f})
        ws.conditional_format(r, 1, r, 12, {"type": "text", "criteria": "begins with", "value": "SYNCED", "format": synced_f})

    bk.section(ws, 21, 1, 12, "IMPLIED EQUITY IRR  |  EXPANDED REVERSE DCF  |  DDM CROSS-CHECK  (engine snapshot vs live model)")
    banner(22)
    rd = res.reverse_dcf or {}
    ddm = res.ddm_crosscheck
    bk.merge(ws, 23, 1, 23, 3, "Reverse DCF (market-implied)", "hdr")
    bk.header_cells(ws, 23, 4, ["Implied (live)", "Model (live)", "Spread (bps)"])
    rows_l = [("Implied equity IRR  (vs model Ke)", "implied_equity_irr", C["ke"], "pct2"),
              ("Terminal ROE the price implies", "implied_terminal_roe", X["p"]["roet"], "pct2")]
    for k, (lab, key, live_ref, nf) in enumerate(rows_l):
        r = 24 + k
        bk.merge(ws, r, 1, r, 3, lab, "label", indent=1, bold=(k == 0), font_size=9)
        if key in S.get("rd_live", {}):
            bk.put(ws, r, 4, _rd_fallback(bk, rd, key, S["rd_live"][key]), None, nf, align="right")
        else:
            bk.put(ws, r, 4, val(rd.get(key)), "input", nf, **snap)
        bk.put(ws, r, 5, f"={live_ref}", None, nf, align="right")
        bk.put(ws, r, 6, _rd_spread(_a(r, 4, False, False), _a(r, 5, False, False)), None,
               '#,##0;(#,##0);"-"', align="right")
    bk.merge(ws, 26, 1, 26, 3, "Latest actual revenue growth", "label", indent=1, font_size=9)
    bk.put(ws, 26, 4, f"={H.last('latgr')}", None, "pct2", align="right")
    bk.put(ws, 26, 5, f"={H.last('latgr')}", None, "pct2", align="right")
    bk.merge(ws, 23, 7, 23, 9, "Probability-weighted & DDM", "hdr")
    bk.header_cells(ws, 23, 10, ["Value"])
    items = [("Probability-weighted intrinsic value (INR)", f"={S['pw']}", "price"),
             ("  vs current price", f'=IF(AND(ISNUMBER({S["pw"]}),{ASM["current_price"]}>0),{S["pw"]}/{ASM["current_price"]}-1,"n/a")', "pct")]
    for k, (lab, f, nf) in enumerate(items):
        bk.merge(ws, 24 + k, 7, 24 + k, 9, lab, "label", indent=1, bold=(k == 0), font_size=9)
        bk.put(ws, 24 + k, 10, f, None, nf, align="right", bold=(k == 0))
    if ddm:
        dr = 26
        ni1 = _ref(S_ERP, R["ni"], cY(1))
        _ddm_div = X["row"]("div")
        _ddm_fr = X["row"]("frac")
        _ddm_df = X["row"]("df")
        _ddm_tdiv = X["cell"]("div", X["cT"])
        _ddm_tdf = X["cell"]("df", X["cT"])
        _ddm_f = (f'=IF(AND({C["ke"]}>{ASM["terminal_growth"]},{X["sh"]}>0),'
                  f'((SUMPRODUCT({_ddm_div}*{_ddm_fr}*{_ddm_df})+{_ddm_tdiv}/({C["ke"]}-{ASM["terminal_growth"]})*{_ddm_tdf}+{X["opt"]})'
                  f'*{X["accf"]}-{X["idiv"]})/{X["sh"]},"n/a")')
        rows_d = [
            ("2-Stage DDM value / share  (explicit + terminal)", _ddm_f, "price"),
            ("  Dividends / Year-1 net income", f'=IF({ni1}>0,{H.last("div")}/{ni1},"n/a")', "pct"),
            ("  DDM premium vs intrinsic value", f'=IF(AND(ISNUMBER({_a(dr, 10)}),{X["px"]}>0),{_a(dr, 10)}/{X["px"]}-1,"n/a")', "pct"),
            ("  Payout flag", f'=IF({ni1}<=0,"FLAG: payout not covered",IF({_a(dr + 1, 10)}>={DDM_PAYOUT_FLAG},"FLAG: payout not covered","OK"))', None),
        ]
        for k, (lab, f, nf) in enumerate(rows_d):
            bk.merge(ws, dr + k, 7, dr + k, 9, lab, "label", indent=1, bold=(k == 0), font_size=9)
            bk.put(ws, dr + k, 10, f, None, nf, align="right", bold=(k == 0))
        out["ddm_cell"], out["ddm_ratio_cell"] = _ref(S_DASH, dr, 10), _ref(S_DASH, dr + 1, 10)
    else:
        bk.merge(ws, 26, 7, 26, 12, "DDM cross-check not applicable (the company pays no dividends).", "muted", italic=True, font_size=9)
    ws.set_row(30, 36)
    bk.merge(ws, 30, 1, 30, 12, "Reverse-DCF reading:  " + str(rd.get("interpretation", "Reverse DCF not computed for this run.")), "muted",
             font_size=8, text_wrap=True, valign="top", italic=True, indent=1)
    ws.set_row(31, 6)

    # ---- tornado -------------------------------------------------------------------------------------------- #
    TR = 32
    bk.section(ws, TR, 1, 12, "TORNADO SENSITIVITY  (one-way, INR per share vs base; live links to Sensitivity & Scenarios)")
    bk.header_cells(ws, TR + 1, 1, ["Driver", "", "", "Downside", "Upside", "Swing"])
    keymap = (("Cost of equity", "ke"), ("Beta", "beta"), ("Terminal ROE", "roet"), ("Initial ROE", "roe0"), ("Terminal g", "g"))
    order: list[str] = []
    for rec in (res.tornado_sensitivity or []):
        for kw_, key in keymap:
            if kw_.lower() in str(rec["driver"]).lower() and key not in order:
                order.append(key)
                break
    for key in ("ke", "beta", "roet", "roe0", "g"):
        if key not in order:
            order.append(key)
    tn = len(order)
    for k, key in enumerate(order):
        r = TR + 2 + k
        src = S["t_row"][key]
        bk.merge(ws, r, 1, r, 3, f"={_ref(S_SEN, src, 1)}", None, indent=1, font_size=9)
        bk.put(ws, r, 4, f"={_ref(S_SEN, src, 6)}", None, '#,##0.00;(#,##0.00);"-"', align="right")
        bk.put(ws, r, 5, f"={_ref(S_SEN, src, 7)}", None, '#,##0.00;(#,##0.00);"-"', align="right")
        bk.put(ws, r, 6, f"={_ref(S_SEN, src, 8)}", None, "price", align="right", bold=True)
    tor_first, tor_last = TR + 2, TR + 1 + tn
    bk.merge(ws, tor_last + 1, 1, tor_last + 1, 6, "Sorted by swing at export; ranks stay live on the Sensitivity tab.", "muted",
             italic=True, font_size=8)
    tch = wb.add_chart({"type": "bar"})
    tch.add_series({"name": "Downside vs base", "categories": [S_DASH, tor_first, 1, tor_last, 1], "values": [S_DASH, tor_first, 4, tor_last, 4],
                    "fill": {"color": NOTHING_RED}, "gap": 40, "overlap": 100})
    tch.add_series({"name": "Upside vs base", "categories": [S_DASH, tor_first, 1, tor_last, 1], "values": [S_DASH, tor_first, 5, tor_last, 5],
                    "fill": {"color": "#2E7D32"}})
    _style_chart(tch, "Tornado: change in value per share vs base (INR)")
    tch.set_x_axis(_axis("#,##0", None))
    tch.set_y_axis({**_axis(grid=False), "reverse": True, "label_position": "low"})
    tch.set_size({"width": 560, "height": 250})
    ws.insert_chart(TR + 2, 7, tch, {"x_offset": 4, "y_offset": 4})
    ff0 = TR + 2 + 15

    # ---- football field ----------------------------------------------------------------------------------------- #
    bk.section(ws, ff0, 1, 12, "VALUATION FOOTBALL FIELD  (INR per share; excess-return DCF, peer P/B band, DDM, 52-week range)")
    banner(ff0 + 1)
    bk.header_cells(ws, ff0 + 2, 1, ["Method", "", "", "Low", "Point", "High"])
    names = {"52_week_range": "52-week trading range", "gordon_dcf": "Excess-return DCF (Ke / g band)",
             "exit_multiple_dcf": "Exit-multiple DCF", "peer_comps_band": "Peer comps (P/B band)",
             "ddm_value": "DDM (Ke +/-100 bp)", "sotp_range": "Sum-of-the-parts"}
    ffr = res.football_field_ranges or {}
    ff_live = _ff_live_map(bk, res, "er", {"ASM": ASM, "S": S, "H": H, "X": X, "price": ASM["current_price"], "point_gordon": X["px"],
                                            "ddm_cell": out.get("ddm_cell"), "dps": X["fw_dps"], "ke": C["ke"],
                                            "g": ASM["terminal_growth"]})
    ff_rows = []
    for k, key in enumerate(FOOTBALL_FIELD_KEYS):
        r = ff0 + 3 + k
        rec = ffr.get(key)
        bk.merge(ws, r, 1, r, 3, names.get(key, key) + ("" if rec else "  (not available)"), "label", indent=1, font_size=9)
        if rec:
            lv = ff_live.get(key) or (None, None, None)
            for j, kk in enumerate(("low", "point", "high")):
                if lv[j]:
                    bk.put(ws, r, 4 + j, lv[j], None, "price", align="right", bold=(j == 1))
                else:
                    bk.put(ws, r, 4 + j, _fnum(rec[kk]), "input", "price", **snap)
        else:
            for j in range(3):
                bk.put(ws, r, 4 + j, "n/a", "muted", align="right")
        ff_rows.append((names.get(key, key) if rec else f"{names.get(key, key)} (n/a)", rec))
    rp = ff0 + 3 + len(FOOTBALL_FIELD_KEYS)
    bk.merge(ws, rp, 1, rp, 3, "Current market price  (live; drawn as a tick)", "label", indent=1, bold=True, font_size=9)
    bk.put(ws, rp, 5, f"={ASM['current_price']}", None, "price", bold=True, align="right")
    XH = SOTP_XCHECK_ROWS if bk.sotp_refs else 0
    if bk.sotp_refs:
        _write_sotp_xcheck(bk, ws, ff0 + 2 + 15, ASM, X["px"])
        out["sotp_xcheck_row"] = ff0 + 2 + 15
    CH0 = ff0 + 2 + 15 + 1 + XH
    CH1 = CH0 + 16
    bk.section(ws, CH0 - 1, 1, 12, "VALUATION CHARTS  (native Excel charts, driven by live cells)")
    cd = CH1 + 17
    bk.section(ws, cd, 1, 12, "CHART DATA  (live links feeding the charts above)")
    fh = cd + 1
    bk.header_cells(ws, fh, 1, ["Football field", "Base (hidden)", "Point - low", "High - point", "Engine low", "Engine point", "Engine high", "Max gap (live vs engine)"])
    for k, (label, rec) in enumerate(ff_rows):
        r = fh + 1 + k
        lo_c, pt_c, hi_c = (_a(ff0 + 3 + k, c) for c in (4, 5, 6))
        bk.put(ws, r, 1, label, "label", text_wrap=True, font_size=9)
        if rec:
            bk.put(ws, r, 2, f"=IF(ISNUMBER({lo_c}),{lo_c},0)", None, "price", align="right")
            bk.put(ws, r, 3, f"=IFERROR(MAX({pt_c}-{lo_c},0),0)", None, "price", align="right")
            bk.put(ws, r, 4, f"=IFERROR(MAX({hi_c}-{pt_c},0),0)", None, "price", align="right")
            _ff_engine_cols(bk, ws, r, rec, bool(ff_live.get(FOOTBALL_FIELD_KEYS[k])), snap)
        else:
            for c in (2, 3, 4):
                bk.put(ws, r, c, 0, None, "price", align="right")
    r = fh + 1 + len(ff_rows)
    pr_ = ASM["current_price"]
    bk.put(ws, r, 1, "Current price", "label", font_size=9)
    bk.put(ws, r, 2, f"={pr_}*0.995", None, "price", align="right")
    bk.put(ws, r, 3, f"={pr_}*0.01", None, "price", align="right")
    bk.put(ws, r, 4, 0, None, "price", align="right")
    ffc = wb.add_chart({"type": "bar", "subtype": "stacked"})
    cats = [S_DASH, fh + 1, 1, r, 1]
    ffc.add_series({"name": "Base", "categories": cats, "values": [S_DASH, fh + 1, 2, r, 2], "fill": {"none": True},
                    "border": {"none": True}, "gap": 50})
    ffc.add_series({"name": "Low to point", "categories": cats, "values": [S_DASH, fh + 1, 3, r, 3],
                    "points": [{"fill": {"color": OBSIDIAN}} for _ in ff_rows] + [{"fill": {"color": NOTHING_RED}}]})
    ffc.add_series({"name": "Point to high", "categories": cats, "values": [S_DASH, fh + 1, 4, r, 4],
                    "points": [{"fill": {"color": "#8E8E93"}} for _ in ff_rows] + [{"fill": {"color": NOTHING_RED}}]})
    _style_chart(ffc, "Valuation Football Field (INR / share; red tick = current price)", legend=None)
    floor = [float(v["low"]) for v in ffr.values() if v] + [float(res.company.current_price)]
    ffc.set_x_axis({**_axis('#,##0', None), "min": max(0.0, float(int(min(floor) * 0.8 / 10) * 10))})
    ffc.set_y_axis({**_axis(grid=False), "reverse": True})
    ffc.set_size({"width": 560, "height": 290})
    ws.insert_chart(ff0 + 2, 7, ffc, {"x_offset": 4, "y_offset": 2})

    # ---- bridge / scenario / value-split chart data -------------------------------------------------------------- #
    cd2 = fh + 2 + len(ff_rows) + 2
    bk.header_cells(ws, cd2, 1, ["Equity valuation bridge", "Base (hidden)", "Increase", "Decrease", "Total"])
    bv0, pvx, pvt, opt, eq = X["bv0"], X["pvx"], X["pvt"], X["opt"], X["eq"]
    wf = [
        ("Book Equity (BV0)", None, None, None, f"={bv0}"),
        ("PV Explicit Excess Returns", f"=MAX(0,MIN({bv0},{bv0}+{pvx}))", f"=MAX({pvx},0)", f"=MAX(-{pvx},0)", None),
        ("PV Terminal Excess Return", f"=MAX(0,MIN({bv0}+{pvx},{bv0}+{pvx}+{pvt}))", f"=MAX({pvt},0)", f"=MAX(-{pvt},0)", None),
        ("Less: Employee Options", f"=MAX(0,MIN({bv0}+{pvx}+{pvt},{bv0}+{pvx}+{pvt}+{opt}))", f"=MAX({opt},0)", f"=MAX(-{opt},0)", None),
        ("FY-End Accretion, net", f"=MAX(0,MIN({bv0}+{pvx}+{pvt}+{opt},{eq}))", f"=MAX({eq}-({bv0}+{pvx}+{pvt}+{opt}),0)",
         f"=MAX(({bv0}+{pvx}+{pvt}+{opt})-{eq},0)", None),
        ("Equity Value", None, None, None, f"={eq}"),
    ]
    for i, (label, base, inc, dec, tot) in enumerate(wf):
        r = cd2 + 1 + i
        bk.put(ws, r, 1, label, "label", text_wrap=True)
        ws.set_row(r, 28)
        for j, x in enumerate((base, inc, dec, tot)):
            if x is None:
                bk.put(ws, r, 2 + j, None, "calc", "cr")
            else:
                bk.put(ws, r, 2 + j, x, None, "cr", align="right")
    bk.header_cells(ws, cd2, 7, ["Scenario valuation", "INR / share"])
    scen_rows = [(nm, f"={S['refs'][nm]['px']}") for nm in S["scen_names"]] + [("Current Market Price", f"={ASM['current_price']}")]
    for i, (label, x) in enumerate(scen_rows):
        bk.put(ws, cd2 + 1 + i, 7, label, "label", text_wrap=True)
        bk.put(ws, cd2 + 1 + i, 8, x, None, "price", align="right")
    dr_ = _write_provenance(bk, ws, cd2 + 1 + len(wf) + 1, ASM, res) + 0
    ws.set_row(dr_, 46)
    bk.merge(ws, dr_, 1, dr_, 12, _disclaimer(bk.ai_active), "muted", italic=True, font_size=8, text_wrap=True, valign="top", indent=1)
    bk.attrib(ws, dr_ + 2, 1, 12)

    sd = S_DASH
    cats_f = X["fy_row"]
    c1_, cN_ = cY(1), cY(NMAX)
    col = wb.add_chart({"type": "column"})
    col.add_series({"name": "Book equity, end of year", "categories": cats_f,
                    "values": [S_ERP, R["bve"], c1_, R["bve"], cN_], "fill": {"color": OBSIDIAN}, "gap": 60})
    line = wb.add_chart({"type": "line"})
    line.add_series({"name": "Excess return (right axis)", "categories": cats_f,
                     "values": [S_ERP, R["er"], c1_, R["er"], cN_], "y2_axis": True,
                     "line": {"color": NOTHING_RED, "width": 2.5},
                     "marker": {"type": "circle", "size": 6, "fill": {"color": NOTHING_RED}, "border": {"color": NOTHING_RED}}})
    col.combine(line)
    _style_chart(col, "Book Equity & Excess Return Projection  (INR Cr)")
    col.set_x_axis(_axis(grid=False))
    col.set_y_axis(_axis("#,##0", "Book equity"))
    line.set_y2_axis({"name": "Excess return", "num_format": "#,##0", "num_font": {"name": "Arial", "size": 8, "color": "#555555"},
                      "name_font": {"name": "Arial", "size": 8, "bold": False, "color": "#555555"}})
    ws.insert_chart(CH0, 1, col, {"x_offset": 4, "y_offset": 4})
    wfc = wb.add_chart({"type": "column", "subtype": "stacked"})
    r1, r2 = cd2 + 1, cd2 + 6
    names_ = ("Base", "Increase", "Decrease", "Total")
    colors = (None, "#8FD19E", "#F4949A", "#B5B5BC")
    for j in range(4):
        spec: dict[str, Any] = {"name": names_[j], "categories": [sd, r1, 1, r2, 1], "values": [sd, r1, 2 + j, r2, 2 + j], "gap": 40}
        if j == 0:
            spec.update({"fill": {"none": True}, "border": {"none": True}})
        else:
            spec.update({"fill": {"color": colors[j]}, "border": {"none": True},
                         "data_labels": {"value": True, "num_format": "#,##0;;;",
                                         "font": {"name": "Arial", "size": 7, "bold": True, "color": "#111111"}}})
        wfc.add_series(spec)
    _style_chart(wfc, "Equity Valuation Bridge  (INR Cr)", legend=None)
    wfc.set_x_axis({**_axis(grid=False), "num_font": {"name": "Arial", "size": 7, "color": "#555555"}})
    wfc.set_y_axis(_axis("#,##0"))
    ws.insert_chart(CH0, 7, wfc, {"x_offset": 4, "y_offset": 4})
    rl = wb.add_chart({"type": "line"})
    rl.add_series({"name": "ROE", "categories": cats_f, "values": [S_ERP, R["roe"], c1_, R["roe"], cN_],
                   "line": {"color": OBSIDIAN, "width": 2.5},
                   "marker": {"type": "circle", "size": 6, "fill": {"color": OBSIDIAN}, "border": {"color": OBSIDIAN}}})
    rl.add_series({"name": "Cost of equity (Ke)", "categories": cats_f, "values": [S_ERP, R["ke"], c1_, R["ke"], cN_],
                   "line": {"color": NOTHING_RED, "width": 2.0, "dash_type": "dash"}})
    _style_chart(rl, "ROE Fade vs Cost of Equity")
    rl.set_x_axis(_axis(grid=False))
    rl.set_y_axis(_axis("0%", "% of book equity"))
    ws.insert_chart(CH1, 1, rl, {"x_offset": 4, "y_offset": 4})
    sc = wb.add_chart({"type": "column"})
    ns = len(scen_rows)
    sc.add_series({"name": "Value per share (INR)", "categories": [sd, cd2 + 1, 7, cd2 + ns, 7],
                   "values": [sd, cd2 + 1, 8, cd2 + ns, 8], "gap": 70,
                   "points": [{"fill": {"color": NOTHING_RED}}, {"fill": {"color": OBSIDIAN}}, {"fill": {"color": "#2E7D32"}},
                              {"fill": {"color": "#B26A00"}}, {"fill": {"color": "#8E8E93"}}],
                   "data_labels": {"value": True, "num_format": '"₹"#,##0', "font": {"name": "Arial", "size": 9, "bold": True}}})
    _style_chart(sc, "Scenario Valuation vs Current Market Price  (INR / share)", legend=None)
    sc.set_x_axis(_axis(grid=False))
    sc.set_y_axis(_axis('"₹"#,##0'))
    ws.insert_chart(CH1, 7, sc, {"x_offset": 4, "y_offset": 4})
    ws.set_first_sheet()
    ws.activate()
    return out


# --------------------------------------------------------------------------- #
# Excess Return workbook assembly
# --------------------------------------------------------------------------- #
def _build_excess_return(result: DCFResult, strict: bool = False, ai_audit_log: Any = None, *, truth_obj: Any = None,
                         verification: dict | None = None, sotp_result: dict | None = None,
                         research_ledger: Any = None) -> tuple[bytes, _Book, dict[str, Any]]:
    """Build the 7-tab Excess Return workbook; return ``(bytes, book, key refs)``."""
    buf = io.BytesIO()
    ai = _ai_norm(ai_audit_log)
    has_ai_log = bool(ai) or bool(research_ledger)
    bk = _Book(buf, result.company.company_name, ER_SHEET_ORDER + ((S_AIL,) if has_ai_log else ()),
               ER_EVAL_ORDER + ((S_AIL,) if has_ai_log else ()))
    bk.ai = ai
    bk.ai_active = bool((ai and (ai["rows"] or ai["applied"])) or
                        any(t == TAG_AI_OVERRIDE for t in (result.assumptions.assumption_lineage or {}).values()))
    name = result.company.company_name
    bk.wb.set_properties({
        "title": f"{name} - MANTIS Excess Return Valuation Model",
        "subject": f"MANTIS Excess Return (residual income) valuation: {result.company.ticker}",
        "author": "Dinu Denny Culas",
        "manager": "Dinu Denny Culas",
        "company": "MANTIS - Engineered by Dinu Denny Culas",
        "category": "Equity Valuation",
        "keywords": "MANTIS, Excess Return, residual income, cost of equity, book value, banks, NBFC, India, valuation",
        "comments": "MANTIS - Institutional Intrinsic Valuation Terminal. Engineered by Dinu Denny Culas. "
                    "100% live-formula, glass-box Excess Return workbook for financial services.",
    })
    colors = {S_DASH: OBSIDIAN, S_ASM: BLUE, S_HIS: "#5E5E63", S_COE: "#5E5E63", S_ERP: NOTHING_RED, S_SEN: "#5E5E63", S_AUD: GREEN}
    if has_ai_log:
        colors[S_AIL] = "#B26A00"
    bk.add_sheets(colors)
    _v4_attach(bk, result, truth_obj, verification, sotp_result, research_ledger)
    ASM = _er_assumptions(bk, result)
    H = _er_historical(bk, result, ASM)
    C = _er_coe(bk, result, ASM)
    X = _er_projections(bk, result, ASM, H, C)
    S = _er_sensitivity(bk, result, ASM, C, X, H)
    AUD = _er_audit(bk, result, ASM, H, C, X)
    DSH = _er_dashboard(bk, result, ASM, C, X, S, AUD, H)
    if has_ai_log:
        _build_ai_log(bk, result, ASM, X["px"], ASM["current_price"])
    bk.protect_all()
    bk.flush(strict=strict)
    bk.wb.close()
    return buf.getvalue(), bk, {"ASM": ASM, "H": H, "C": C, "X": X, "S": S, "AUD": AUD, "DSH": DSH}


# --------------------------------------------------------------------------- #
# Public API
# --------------------------------------------------------------------------- #
def _build(result: DCFResult, strict: bool = False, ai_audit_log: Any = None, *, truth_obj: Any = None,
           verification: dict | None = None, sotp_result: dict | None = None,
           research_ledger: Any = None) -> tuple[bytes, _Book, dict[str, Any]]:
    """Build the workbook for ``result.model_type``; return ``(bytes, book, key refs)``.

    ``"excess_return"`` -> the Excess Return workbook; every FCFF-based route
    (``"fcff"``, ``"normalized_fcff"``, ``"convergence_fcff"``) -> the FCFF workbook.
    """
    if not isinstance(result, DCFResult):
        raise TypeError("result must be a dcf_engine.DCFResult")
    if int(result.assumptions.forecast_years) not in (5, 10):
        raise ValueError("forecast_years must be 5 or 10.")
    if result.model_type == "excess_return":
        return _build_excess_return(result, strict=strict, ai_audit_log=ai_audit_log, truth_obj=truth_obj,
                                    verification=verification, sotp_result=sotp_result, research_ledger=research_ledger)
    return _build_fcff(result, strict=strict, ai_audit_log=ai_audit_log, truth_obj=truth_obj, verification=verification,
                       sotp_result=sotp_result, research_ledger=research_ledger)


def _write_research_block(bk: "_Book", ws, r0: int) -> int:
    """Research Mode Provenance summary below the override table; returns the next free row."""
    led = bk.research
    if hasattr(led, "model_dump"):
        led = led.model_dump()
    bk.section(ws, r0, 1, 8, "RESEARCH MODE PROVENANCE  (summary of the research ledger supplied with this export)")
    r = r0 + 1
    if not isinstance(led, dict):
        bk.merge(ws, r, 1, r, 8, str(led), "muted", font_size=9, text_wrap=True, valign="top", indent=1)
        return r + 2
    scalars = [(k, v) for k, v in led.items() if isinstance(v, (str, int, float, bool)) and v != ""]
    lists = [(k, v) for k, v in led.items() if isinstance(v, (list, tuple)) and v]
    for k, v in scalars[:14]:
        bk.put(ws, r, 1, str(k).replace("_", " ").title(), "label", bold=True, indent=1)
        bk.merge(ws, r, 2, r, 8, _noemdash(str(v)), "muted", font_size=9, text_wrap=True, valign="top")
        r += 1
    for k, items in lists[:6]:
        bk.put(ws, r, 1, f"{str(k).replace('_', ' ').title()}  ({len(items)})", "label", bold=True, indent=1)
        r += 1
        for it in list(items)[:12]:
            if hasattr(it, "model_dump"):
                it = it.model_dump()
            if isinstance(it, dict):
                text = "  |  ".join(f"{kk}: {vv}" for kk, vv in list(it.items())[:5] if vv not in (None, ""))
            else:
                text = str(it)
            ws.set_row(r, max(15, _wrap_height(text, 140)))
            bk.merge(ws, r, 1, r, 8, _noemdash(text), "muted", font_size=8, text_wrap=True, valign="top", indent=2)
            r += 1
        if len(items) > 12:
            bk.merge(ws, r, 1, r, 8, f"... {len(items) - 12} more entries not shown", "muted", italic=True, font_size=8, indent=2)
            r += 1
    return r + 1



def _build_ai_log(bk: _Book, res: DCFResult, ASM: dict[str, str], px_ref: str, cur_ref: str) -> None:
    """8th tab: ``AI Audit & Override Log`` (only built when an ``ai_audit_log`` is supplied)."""
    ws = bk.ws[S_AIL]
    ai = bk.ai or {"model_used": "n/a", "mode_label": "n/a", "timestamp": "", "price_without": None, "price_with": None,
                   "rows": [], "applied": [], "bs_fields": [], "briefing": [], "rejected": [], "role_banner": "",
                   "rejected_claims_count": None}
    for c, w in ((0, 2), (1, 40), (2, 16), (3, 16), (4, 14), (5, 22), (6, 13), (7, 16), (8, 92)):
        ws.set_column(c, c, w)
    bk.title(ws, 0, 1, 8, "AI AUDIT & OVERRIDE LOG  |  PROBABILISTIC LLM OVERRIDES  |  USER-APPROVED, ENGINE-REVALUED")
    ws.set_row(1, 40)
    bk.merge(ws, 1, 1, 1, 8, AI_WARNING_BANNER, None, bold=True, font_size=9, bg_color="#FFE8B3", font_color="#7A3E00",
             text_wrap=True, valign="vcenter", indent=1, border=1, border_color="#E0A030")
    st = {"bg_color": "#FFFFFF", "border": 0, "locked": True}
    bk.section(ws, 3, 1, 8, "RUN METADATA")
    rej_n = ai.get("rejected_claims_count")
    if rej_n is None:
        rej_n = len(ai.get("rejected") or [])
    vdate = _iso_day(getattr(res, "valuation_date_used", None))
    mdate = _iso_day(getattr(res, "macro_as_of", None))
    badge_txt = _verif_state(bk)[0]
    meta = (("Model used", ai["model_used"]), ("Mode label", ai["mode_label"]), ("Timestamp", ai["timestamp"] or "n/a"),
            ("Overrides applied (user-approved)", f"{len(ai['applied'])}"),
            ("AI-tagged cells in this workbook", f"{len(bk.ai_cells)}  (amber, tagged {TAG_AI_OVERRIDE})"),
            ("AI role", ai.get("role_banner") or "n/a"),
            ("Rejected claims (not applied)", f"{rej_n}"),
            ("Engine / truth stamp", f"MANTIS  |  {_truth_hash_text(bk)}"),
            ("Verification badge", badge_txt),
            ("Valuation date used  |  macro data as-of",
             f"{vdate.isoformat() if vdate else 'n/a'}  |  {mdate.isoformat() if mdate else 'n/a'}"))
    for k, (lab, v) in enumerate(meta):
        bk.put(ws, 4 + k, 1, lab, "label", bold=True, indent=1)
        bk.merge(ws, 4 + k, 2, 4 + k, 5, str(v), "input", None, align="left", **st)
    r0 = 4 + len(meta) + 1
    bk.section(ws, r0, 1, 8, "WITHOUT AI  vs  WITH AI  vs  NET IMPACT  (intrinsic value per share)")
    bk.header_cells(ws, r0 + 1, 1, ["Measure", "Without AI", "With AI", "Net impact (INR)", "Net impact %"])
    pw = ai["price_without"]
    bk.put(ws, r0 + 2, 1, "Intrinsic value per share (INR)", "label", bold=True, indent=1)
    bk.put(ws, r0 + 2, 2, _fnum(pw) if pw is not None else "n/a", "input", "price", align="right", locked=True)
    bk.put(ws, r0 + 2, 3, f"={px_ref}", None, "price", align="right", bold=True)
    bk.put(ws, r0 + 2, 4, f'=IF(ISNUMBER({_a(r0 + 2, 2)}),{_a(r0 + 2, 3)}-{_a(r0 + 2, 2)},"n/a")', None,
           '#,##0.00;(#,##0.00);"-"', align="right", bold=True)
    bk.put(ws, r0 + 2, 5, f'=IF(AND(ISNUMBER({_a(r0 + 2, 2)}),{_a(r0 + 2, 2)}<>0),{_a(r0 + 2, 3)}/{_a(r0 + 2, 2)}-1,"n/a")', None, "pct",
           align="right", bold=True)
    bk.put(ws, r0 + 3, 1, "Upside / (downside) vs current price", "label", indent=1)
    bk.put(ws, r0 + 3, 2, f'=IF(AND(ISNUMBER({_a(r0 + 2, 2)}),{cur_ref}>0),{_a(r0 + 2, 2)}/{cur_ref}-1,"n/a")', None, "pct", align="right")
    bk.put(ws, r0 + 3, 3, f"=IF({cur_ref}>0,{_a(r0 + 2, 3)}/{cur_ref}-1,0)", None, "pct", align="right")
    bk.put(ws, r0 + 3, 4, f'=IF(ISNUMBER({_a(r0 + 3, 2)}),{_a(r0 + 3, 3)}-{_a(r0 + 3, 2)},"n/a")', None, "pct", align="right")
    bk.merge(ws, r0 + 2, 6, r0 + 3, 8, "'With AI' is the live value of this workbook (all approved overrides applied); 'Without AI' is the "
             "deterministic engine value captured before the overrides.  The two do not sum from the stand-alone impacts below "
             "(overrides interact).", "muted", font_size=8, italic=True, text_wrap=True, valign="top")
    t0 = r0 + 5
    bk.section(ws, t0, 1, 8, "OVERRIDE TABLE  (every AI-proposed value that was applied; stand-alone impact = that override alone vs the deterministic base)")
    bk.header_cells(ws, t0 + 1, 1, ["Parameter", "Without AI", "With AI", "Delta", "Stand-Alone \u20b9/Share Impact", "Confidence",
                                    "Citation Check", "Source Page & Verbatim Quote"])
    ws.set_row(t0 + 1, 30)

    def nf_for(unit: str) -> str:
        u = unit.strip()
        if u == "%":
            return '0.00" %"'
        if u == "x":
            return '0.00"x"'
        if "Cr" in u:
            return '#,##0.0'
        return "0.00"

    rows = ai["rows"]
    if not rows:
        bk.put(ws, t0 + 2, 1, "No overrides recorded in the supplied log.", "muted", italic=True)
    for k, ov in enumerate(rows):
        r = t0 + 2 + k
        nf = nf_for(ov["unit"])
        bk.put(ws, r, 1, f"{ov['label']}  [{ov['unit']}]" if ov["unit"] else ov["label"], "label", bold=True, indent=1, text_wrap=True, valign="top")
        for c, key in ((2, "without"), (3, "with")):
            v = ov[key]
            bk.put(ws, r, c, _fnum(v) if v is not None else "n/a", "input", nf, align="right", locked=True, valign="top",
                   **({"bg_color": "#FFE8B3", "font_color": "#7A3E00", "bold": True} if key == "with" else {}))
        bk.put(ws, r, 4, f'=IF(AND(ISNUMBER({_a(r, 2, False, False)}),ISNUMBER({_a(r, 3, False, False)})),{_a(r, 3, False, False)}-{_a(r, 2, False, False)},"n/a")',
               None, nf, align="right", valign="top")
        imp = ov["impact"]
        bk.put(ws, r, 5, _fnum(imp) if isinstance(imp, (int, float)) else "n/a", "input", '#,##0.00;(#,##0.00);"-"', align="right",
               locked=True, valign="top")
        bk.put(ws, r, 6, ov["confidence"], "input", None, align="center", locked=True, valign="top")
        bk.put(ws, r, 7, ov["citation"], "input", None, align="center", locked=True, valign="top")
        text = (ov["reference"] + ("  |  \u201c" + ov["quote"] + "\u201d" if ov["quote"] else "") +
                (f"  |  Reason: {ov['reason']}" if ov["reason"] else ""))
        bk.put(ws, r, 8, text, "muted", font_size=8, text_wrap=True, valign="top")
        ws.set_row(r, max(30, _wrap_height(text, 100)))
    e0 = t0 + 2 + max(len(rows), 1) + 1
    if bk.research:
        e0 = _write_research_block(bk, ws, e0)
    bk.section(ws, e0, 1, 8, "CELL-TAGGING REGISTER  (every AI-overridden cell is amber and tagged [AI OVERRIDE - USER APPROVED])")
    bk.header_cells(ws, e0 + 1, 1, ["Parameter / column", "Sheet", "Cell"])
    for k, (sheet, r, c, key) in enumerate(bk.ai_cells):
        bk.put(ws, e0 + 2 + k, 1, key, "label", indent=1)
        bk.put(ws, e0 + 2 + k, 2, sheet, "muted", font_size=9)
        bk.put(ws, e0 + 2 + k, 3, _a(r, c, False, False), "muted", font_size=9)
    end = e0 + 2 + max(len(bk.ai_cells), 1)
    if ai["briefing"]:
        bk.section(ws, end, 1, 8, "AI EXECUTIVE BRIEFING  (verbatim; non-deterministic)")
        for k, line_ in enumerate(ai["briefing"]):
            ws.set_row(end + 1 + k, 30)
            bk.merge(ws, end + 1 + k, 1, end + 1 + k, 8, str(line_), "muted", font_size=9, text_wrap=True, valign="top", indent=1)
        end += 1 + len(ai["briefing"])
    ws.set_row(end + 1, 36)
    bk.merge(ws, end + 1, 1, end + 1, 8, _disclaimer(True), "muted", italic=True, font_size=8, text_wrap=True, valign="top")
    bk.attrib(ws, end + 3, 1, 8)
    ws.freeze_panes(3, 0)


def _v4_attach(bk: _Book, result: DCFResult, truth_obj: Any, verification: dict | None, sotp_result: dict | None,
               research_ledger: Any) -> None:
    """Resolve the optional inputs, stamp them on the book and write the live SOTP tab when supplied."""
    if truth_obj is not None and verification is None:
        import truth_object as _truth_object
        verification = _truth_object.verify_report_accuracy(truth_obj)
    if sotp_result is None and truth_obj is not None:
        sotp_result = _lget(truth_obj, "sotp", None)
    bk.truth, bk.verif, bk.research = truth_obj, canonical_verification(verification, truth_obj), research_ledger
    if not sotp_result:
        return
    import excel_sotp
    co = result.company
    dcf_px = _opt_float((result.equity_bridge or {}).get("intrinsic_price"))
    vday = _iso_day(getattr(result, "valuation_date_used", None)) or _valuation_day(result)
    refs = excel_sotp.write_sotp_sheet(
        bk.wb, sotp_result, company_name=co.company_name, ticker=co.ticker,
        truth_hash=(_truth_hash_text(bk) if truth_obj is not None else ""), valuation_date=vday.isoformat(),
        current_price=_opt_float(co.current_price), dcf_intrinsic_price=dcf_px,
        triangulation=_lget(truth_obj, "triangulation", None))
    bk.sotp_refs = refs
    _register_sotp_cells(bk, refs, sotp_result, dcf_px)



def _build_fcff(result: DCFResult, strict: bool = False, ai_audit_log: Any = None, *, truth_obj: Any = None,
                verification: dict | None = None, sotp_result: dict | None = None,
                research_ledger: Any = None) -> tuple[bytes, _Book, dict[str, Any]]:
    """Build the 7-tab FCFF + WACC workbook (8 tabs with an AI audit log); return ``(bytes, book, key refs)``."""
    if not isinstance(result, DCFResult):
        raise TypeError("result must be a dcf_engine.DCFResult")
    if int(result.assumptions.forecast_years) not in (5, 10):
        raise ValueError("forecast_years must be 5 or 10.")
    ai = _ai_norm(ai_audit_log)
    has_ai_log = bool(ai) or bool(research_ledger)
    buf = io.BytesIO()
    order = SHEET_ORDER + ((S_AIL,) if has_ai_log else ())
    eorder = EVAL_ORDER + ((S_AIL,) if has_ai_log else ())
    bk = _Book(buf, result.company.company_name, order, eorder)
    bk.ai = ai
    lineage_ai = any(t == TAG_AI_OVERRIDE for t in (result.assumptions.assumption_lineage or {}).values()) or \
        any(t == TAG_AI_OVERRIDE for t in (result.company.lineage or {}).values())
    bk.ai_active = bool((ai and (ai["rows"] or ai["applied"])) or lineage_ai)
    name = result.company.company_name
    bk.wb.set_properties({
        "title": f"{name} - MANTIS Intrinsic Valuation Model",
        "subject": f"MANTIS FCFF valuation: {result.company.ticker}",
        "author": "Dinu Denny Culas",
        "manager": "Dinu Denny Culas",
        "company": "MANTIS - Engineered by Dinu Denny Culas",
        "category": "Equity Valuation",
        "keywords": "MANTIS, DCF, FCFF, WACC, India, valuation, intrinsic value",
        "comments": f"MANTIS - Institutional Intrinsic Valuation Terminal. Engineered by Dinu Denny Culas. "
                    "100% live-formula, glass-box DCF workbook.",
    })
    colors = {S_DASH: OBSIDIAN, S_ASM: BLUE, S_HIS: "#5E5E63", S_WAC: "#5E5E63", S_DCF: NOTHING_RED, S_SEN: "#5E5E63", S_AUD: GREEN}
    if has_ai_log:
        colors[S_AIL] = "#B26A00"
    bk.add_sheets(colors)
    _v4_attach(bk, result, truth_obj, verification, sotp_result, research_ledger)
    ASM = _build_assumptions(bk, result)
    H = _build_historical(bk, result, ASM)
    W = _build_wacc(bk, result, ASM, H)
    D = _build_dcf(bk, result, ASM, H, W)
    S = _build_sensitivity(bk, result, ASM, W, D, H)
    AUD = _build_audit(bk, result, ASM, H, W, D)
    DSH = _build_dashboard(bk, result, ASM, W, D, S, AUD, H)
    if has_ai_log:
        _build_ai_log(bk, result, ASM, D["px_a"], ASM["current_price"])
    bk.protect_all()
    bk.flush(strict=strict)
    bk.wb.close()
    return buf.getvalue(), bk, {"ASM": ASM, "H": H, "W": W, "D": D, "S": S, "AUD": AUD, "DSH": DSH}


def build_dcf_excel(result: DCFResult, output: str | io.BytesIO | None = None, ai_audit_log: dict | None = None, *,
                    truth_obj: Any = None, verification: dict | None = None, sotp_result: dict | None = None,
                    research_ledger: dict | None = None) -> bytes:
    """Build the 7-tab (8 with an AI audit log, +1 with a SOTP tab), live-formula MANTIS valuation workbook.

    The workbook family follows ``result.model_type``: Excess Return (Residual Income) for
    ``"excess_return"`` (Banks / NBFCs / Insurance), the FCFF + WACC workbook for
    ``"fcff"``, ``"normalized_fcff"`` and ``"convergence_fcff"``.

    Args:
        result: Output of ``dcf_engine.run_dcf_valuation``.
        output: ``str`` / ``os.PathLike`` path -> the file is written to disk;
            ``io.BytesIO`` -> bytes are written into it (and it is rewound);
            ``None`` -> in-memory only.
        ai_audit_log: optional AI-override audit log (``AIValuationOverlay.model_dump()`` shape or a plain dict with
            ``model_used``, ``mode_label``, ``timestamp``, ``price_without_ai`` and ``overrides``).  When given, every
            AI-overridden input cell is tagged ``[AI OVERRIDE - USER APPROVED]`` (amber) and an 8th worksheet,
            ``AI Audit & Override Log``, is appended.  ``None`` (default) leaves the 7-tab deterministic workbook.

        truth_obj: optional ``truth_object.TruthObject``; stamps the truth hash and verification badge.  When given and
            ``verification`` is ``None``, ``truth_object.verify_report_accuracy`` is called.  Without either, the badge reads
            ``VERIFICATION NOT RUN``.
        verification: optional ``verify_report_accuracy`` dict (``badge``, ``verified``, ``checks_run``, ...).
        sotp_result: optional ``compute_sotp_valuation`` dict (defaults to ``truth_obj.sotp``); adds the live ``SOTP Valuation``
            tab and the Dashboard SOTP Cross-Check & Triangulation block.
        research_ledger: optional Research Mode ledger; adds a provenance summary to the AI Audit & Override Log tab.

    Returns:
        The raw ``.xlsx`` bytes (suitable for ``st.download_button``).

    Raises:
        TypeError: ``result`` is not a ``DCFResult`` or ``output`` has an
            unsupported type.
        ValueError: unsupported ``forecast_years``.
    """
    data, _, _ = _build(result, strict=False, ai_audit_log=ai_audit_log, truth_obj=truth_obj, verification=verification,
                        sotp_result=sotp_result, research_ledger=research_ledger)
    if output is None:
        return data
    if isinstance(output, (str, os.PathLike)):
        with open(output, "wb") as fh:
            fh.write(data)
    elif isinstance(output, io.BytesIO):
        output.seek(0)
        output.truncate()
        output.write(data)
        output.seek(0)
    else:
        raise TypeError("output must be a str path, an io.BytesIO or None")
    return data


__all__ = ["build_dcf_excel"]


# --------------------------------------------------------------------------- #
# Verification
# --------------------------------------------------------------------------- #
def _eval_ref(bk: _Book, ref: str) -> Any:
    """Evaluate a sheet-qualified single-cell reference with the built-in evaluator."""
    m = _REF_RE.match(ref)
    assert m is not None, ref
    return bk.evaluator.value(m.group(1) or m.group(2), int(m.group(4)) - 1, _col_index(m.group(3)))


def _tie_out(result: DCFResult, bk: _Book, refs: dict[str, Any]) -> list[str]:
    """Compare workbook formula results with the Python engine; return summary lines."""
    D, S, W = refs["D"], refs["S"], refs["W"]
    br, wb_ = result.equity_bridge, result.wacc_breakdown
    tv = result.terminal_value_breakdown
    checks = [
        ("WACC", _eval_ref(bk, W["wacc"]), wb_["wacc"]),
        ("Cost of equity", _eval_ref(bk, W["ke"]), wb_["cost_of_equity"]),
        ("Levered beta", _eval_ref(bk, W["beta"]), wb_["levered_beta"]),
        ("Pre-tax Kd", _eval_ref(bk, W["kd_pre"]), wb_["pretax_cost_of_debt"]),
        ("PV explicit FCFF", _eval_ref(bk, D["pvx_a"]), br["pv_explicit_fcff"]),
        ("PV terminal value", _eval_ref(bk, D["pvtv_a"]), br["pv_terminal_value"]),
        ("Enterprise value", _eval_ref(bk, D["ev_a"]), br["enterprise_value"]),
        ("Equity value", _eval_ref(bk, D["eq_a"]), br["equity_value"]),
        ("Intrinsic price", _eval_ref(bk, D["px_a"]), br["intrinsic_price"]),
        ("Upside", _eval_ref(bk, D["up_a"]), br["upside_pct"]),
        ("Stub fraction", _eval_ref(bk, refs["ASM"]["stub_fraction"]), result.stub_fraction),
        ("Diluted shares (TSM)", _eval_ref(bk, D["sh_a"]), br["diluted_shares_cr"]),
        ("Expected DPS (12M)", _eval_ref(bk, D["dps"]), result.expected_dps_next_12m),
        ("12M forward target", _eval_ref(bk, D["fwd"]), result.forward_target_price_12m),
        ("Gordon TV", _eval_ref(bk, D["tv_g"]), tv["gordon_tv"]),
        ("Exit TV", _eval_ref(bk, D["tv_e"]), tv["exit_multiple_tv"]),
    ]
    if not math.isnan(tv["implied_exit_ev_ebitda"]):
        checks.append(("Implied exit multiple", _eval_ref(bk, D["impl"]), tv["implied_exit_ev_ebitda"]))
    for scen in S["scen_names"]:
        checks.append((f"{scen} price", _eval_ref(bk, S["refs"][scen]["px"]), result.scenarios[scen]["intrinsic_price"]))
        checks.append((f"{scen} EV", _eval_ref(bk, S["refs"][scen]["ev"]), result.scenarios[scen]["enterprise_value"]))
        checks.append((f"{scen} probability", _eval_ref(bk, S["refs"][scen]["prob"]), result.scenarios[scen]["probability"]))
    checks.append(("Probability-weighted price", _eval_ref(bk, S["pw"]), result.probability_weighted_price))
    # Grid 2 (full tie-out) and Grid 1 (centre tie-out) through the evaluator
    r0, c0, _, _ = S["G2"]
    ws_name = S_SEN
    for i in range(5):
        for j in range(5):
            checks.append((f"Grid2[{i},{j}]", bk.evaluator.value(ws_name, r0 + i, c0 + j),
                           float(result.sensitivity_margin_vs_growth.iloc[i, j])))
    r0, c0, _, _ = S["G1"]
    for i in range(5):
        for j in range(5):
            checks.append((f"Grid1[{i},{j}]", bk.evaluator.value(ws_name, r0 + i, c0 + j),
                           float(result.sensitivity_wacc_vs_g.iloc[i, j])))
    # v3.0 Grid 3 (WACC vs terminal ROIC), the terminal-ROIC strip and the tornado
    if result.sensitivity_wacc_vs_roic is not None:
        r0, c0, _, _ = S["G3"]
        for i in range(5):
            for j in range(5):
                checks.append((f"Grid3[{i},{j}]", bk.evaluator.value(ws_name, r0 + i, c0 + j),
                               float(result.sensitivity_wacc_vs_roic.iloc[i, j])))
    for lab, ref in S["strip"].items():
        checks.append((f"ROIC strip {lab}", _eval_ref(bk, ref), result.terminal_roic_sensitivity[lab]))
    tkeys = (("WACC", "wacc"), ("Beta", "beta"), ("ROIC", "roic"), ("Growth", "growth"), ("Margin", "margin"), ("Terminal g", "g"),
             ("Haircut", "haircut"))
    for rec in result.tornado_sensitivity:
        key = next(k for kw, k in tkeys if kw.lower() in str(rec["driver"]).lower())
        tr = S["t_row"][key]
        checks.append((f"Tornado {key} price@low", bk.evaluator.value(S_SEN, tr, 4), rec["price_at_low_input"]))
        checks.append((f"Tornado {key} price@high", bk.evaluator.value(S_SEN, tr, 5), rec["price_at_high_input"]))
        checks.append((f"Tornado {key} swing", bk.evaluator.value(S_SEN, tr, 8), rec["swing"]))
    sf = tv.get("s2c_fade") or {}
    if sf:
        checks.append(("S2C fade target", _eval_ref(bk, D["s2c_tgt_eff"]) if sf.get("applied") else _eval_ref(bk, D["s2c_tgt_eff"]),
                       sf["s2c_target"] if sf.get("applied") else float(result.assumptions.sales_to_capital_ratio)))
        if sf.get("applied"):
            checks.append(("S2C fade passes", _eval_ref(bk, D["s2c_passes"]), sf["passes"]))
    if not math.isnan(float(tv.get("terminal_fcff_cliff_pct", float("nan")))):
        checks.append(("Terminal FCFF cliff", _eval_ref(bk, D["cliff"]), tv["terminal_fcff_cliff_pct"]))
    checks.append(("Operating beta", _eval_ref(bk, W["beta_op"]), wb_["operating_beta_adjustment"]["operating_beta"]))
    checks.append(("Ke pre-ESG", _eval_ref(bk, W["ke_pre"]), wb_["cost_of_equity_pre_esg"]))
    ddm = result.ddm_crosscheck
    DSH = refs.get("DSH", {})
    if ddm and "ddm_cell" in DSH and not math.isnan(ddm["ddm_value"]):
        checks.append(("DDM value", _eval_ref(bk, DSH["ddm_cell"]), ddm["ddm_value"]))
        checks.append(("DDM payout vs FCFF", _eval_ref(bk, DSH["ddm_ratio_cell"]), ddm["payout_vs_fcff_ratio"]))
    if result.sotp_summary and "sotp_cell" in DSH:
        checks.append(("SOTP price", _eval_ref(bk, DSH["sotp_cell"]), result.sotp_summary["sotp_price"]))
    # v2.1 mechanics: faded terminal ROIC, accretion, NOL schedule, minority override
    checks += [
        ("Terminal ROIC used", _eval_ref(bk, D["roic_used"]), tv["terminal_roic_used"]),
        ("Year-N ROIC", _eval_ref(bk, D["roicn"]), tv["roic_year_n"]),
        ("Accretion factor", _eval_ref(bk, D["accf_a"]), br["accretion_factor"]),
        ("Interim dividends", -_eval_ref(bk, D["idiv_a"]), br["interim_dividends_deducted"]),
        ("Equity value FY-end", _eval_ref(bk, D["eqfy_a"]), br["equity_value_fy_end"]),
        ("Minority interest", -_eval_ref(bk, D["mi_a"]), br["less_minority_interest"]),
        ("Non-op haircut", _eval_ref(bk, D["nohair_a"]), br["non_op_haircut_cr"]),
        ("Non-op gross", _eval_ref(bk, D["nogross_a"]), br["non_op_investments_gross"]),
    ]
    if result.nol_schedule is not None:
        proj, nol = result.projection_df, result.nol_schedule
        for t in range(1, D["n"] + 1):
            cell = lambda key, t=t: bk.evaluator.value(S_DCF, D["R"][key], D["cY"](t))   # noqa: E731
            checks.append((f"NOPAT Year {t}", cell("nopat"), float(proj["nopat"].iloc[t - 1])))
            # v2.2: the Excel NOL helper rows tie to dcf_engine's nol_schedule column by column
            for key, col in (("nols", "nol_balance_start"), ("nolu", "nol_utilised"), ("txe", "taxable_ebit"),
                             ("nole", "nol_balance")):
                checks.append((f"NOL schedule {col} Year {t}", cell(key), float(nol[col].iloc[t - 1])))
            checks.append((f"NOL schedule nol_added Year {t}", cell("nole") - cell("nols") + cell("nolu"),
                           float(nol["nol_added"].iloc[t - 1])))
            checks.append((f"Reinvestment Year {t}", bk.evaluator.value(S_DCF, D["R"]["reinv"], D["cY"](t)),
                           float(proj["reinvestment"].iloc[t - 1])))
    lines, worst = [], 0.0
    for name, got, want in checks:
        if want is None or (isinstance(want, float) and math.isnan(want)):
            assert isinstance(got, str) or got == 0, f"{name}: engine NaN but workbook {got!r}"
            continue
        assert not isinstance(got, str), f"{name}: workbook returned text {got!r} but engine {want}"
        err = abs(float(got) - float(want)) / max(1.0, abs(float(want)))
        worst = max(worst, err)
        assert err < TIE_TOL, f"Tie-out failed for {name}: workbook {got} vs engine {want}"
    lines.append(f"Tie-out vs dcf_engine: {len(checks)} figures checked, worst relative error {worst:.2e}")
    lines.append(_governance_sync(result, bk, refs))
    lines.append(_tie_out_v4(result, bk, refs))
    return lines


def _tie_out_v4(result: DCFResult, bk: _Book, refs: dict[str, Any]) -> str:
    """reconciliation: Ind AS 116 identity, roll-forward switch, live football field / reverse DCF, SOTP links, stamps."""
    ASM, H, S = refs["ASM"], refs["H"], refs["S"]
    msgs: list[str] = []
    vbs = _vbs(result)
    if vbs is not None and "vbs_recon" in H.rows:
        cL = H.c0 + H.n - 1
        assert _eval_ref(bk, _ref(S_HIS, H.rows["vbs_recon"], cL)) == "RECONCILED", "Ind AS 116 identity broken on Historical Data"
        incl = vbs.get("total_borrowings_incl_leases_cr")
        if incl is not None:
            gap = abs(float(vbs["total_debt_cr"]) + float(vbs["lease_liabilities_cr"]) - float(incl))
            assert gap <= 1e-6 * max(1.0, abs(float(incl))), f"debt + leases != total borrowings (gap {gap})"
        msgs.append("Ind AS 116 identity (debt + leases = total borrowings) RECONCILED")
    act, yrs = getattr(result, "roll_forward_active", None), _opt_float(getattr(result, "roll_forward_years", None))
    if act is not None:
        got_on = int(round(float(_eval_ref(bk, ASM["accr_on"]))))
        assert got_on == int(bool(act)), f"roll-forward switch: workbook {got_on} vs engine {act}"
        if act and yrs is not None:
            got_y = float(_eval_ref(bk, ASM["accr_years"]))
            assert abs(got_y - yrs) <= TIE_TOL * max(1.0, abs(yrs)), f"roll-forward years: workbook {got_y} vs engine {yrs}"
        msgs.append(f"roll-forward {getattr(result, 'roll_forward_basis', 'fy_end')} (active={bool(act)}) tied")
    # live reverse DCF on Sensitivity: every row evaluates to a number or "n/a"
    live = S.get("rd_live", {})
    for key, ref in live.items():
        v = _eval_ref(bk, ref)
        assert isinstance(v, str) and v == "n/a" or isinstance(v, (int, float)), f"live reverse DCF {key}: {v!r}"
    msgs.append(f"{len(live)} live reverse-DCF rows")
    # SOTP links
    if bk.sotp_refs:
        for key, val in bk.sotp_cached.items():
            got = _eval_ref(bk, bk.sotp_refs[key])
            if isinstance(val, (int, float)):
                assert abs(float(got) - float(val)) <= TIE_TOL * max(1.0, abs(float(val))), f"SOTP link {key}"
        assert bk.sotp_cached.get("tieout_status_cell", "PASS") == "PASS", "SOTP tab Python tie-out FAILED"
        msgs.append("SOTP cross-check linked")
    # stamps
    if bk.truth is not None:
        stamp = bk.evaluator.value(S_DASH, 2, 8)
        assert _truth_hash_text(bk) in str(stamp), f"truth hash not stamped on the dashboard: {stamp!r}"
        msgs.append(f"stamped {_truth_hash_text(bk)} | {_verif_state(bk)[0]}")
    else:
        assert "VERIFICATION NOT RUN" in str(bk.evaluator.value(S_DASH, 2, 8)), "badge should read VERIFICATION NOT RUN"
    for n in bk.notes:
        msgs.append("note: " + n)
    return "checks: " + "; ".join(msgs)



def _governance_sync(result: DCFResult, bk: _Book, refs: dict[str, Any]) -> str:
    """v2.2: every ``result.audit_checks`` entry is exported 1-to-1 and the live statuses equal the engine's.

    Asserts name, status, overall status, PASS count (exactly what the PDF tear sheet prints) and the workbook's own
    ``SYNCED`` cell, plus that every staleness banner reads ``SYNCED WITH LIVE MODEL`` on an unedited export.
    """
    AUD = refs["AUD"]
    checks = _gov_checks(result, bk.truth)
    assert AUD["n_checks"] == len(checks), (AUD["n_checks"], len(checks))
    for i, chk in enumerate(checks):
        name = bk.evaluator.value(S_AUD, AUD["first_row"] + i, 2)
        status = bk.evaluator.value(S_AUD, AUD["first_row"] + i, 5)
        assert name == chk["check_name"], f"governance row {i + 1}: {name!r} != {chk['check_name']!r}"
        assert status == chk["status"], f"governance '{name}': workbook {status} vs engine {chk['status']}"
    overall = _eval_ref(bk, AUD["overall"])
    n_pass = _eval_ref(bk, AUD["pass_count"])
    assert overall == _snapshot_status(result, checks), f"overall status: workbook {overall} vs PDF {result.audit_status}"
    assert int(n_pass) == sum(1 for c in checks if c["status"] == "PASS"), "PASS count differs from the PDF"
    assert _eval_ref(bk, AUD["sync"]) == "SYNCED", "workbook/PDF sync cell is not SYNCED"
    for sheet, r, c in bk.staleness_banners:
        banner = bk.evaluator.value(sheet, r, c)
        assert banner == "SYNCED WITH LIVE MODEL", f"staleness banner at {sheet}!R{r + 1}: {banner!r}"
    n_ok = sum(1 for c in checks if c["status"] == "PASS")
    return (f"Governance sync: {len(checks)} of {len(checks)} engine checks exported 1-to-1, overall {overall}, "
            f"{n_ok} PASS (matches the PDF tear sheet); {len(bk.staleness_banners)} staleness banners SYNCED")


def _tie_out_er(result: DCFResult, bk: _Book, refs: dict[str, Any]) -> list[str]:
    """Compare Excess Return workbook formula results with the Python engine (all 50 grid cells included)."""
    X, S, C = refs["X"], refs["S"], refs["C"]
    br, wb_ = result.equity_bridge, result.wacc_breakdown
    checks = [
        ("Clean Rf", _eval_ref(bk, C["rf"]), wb_["rf"]),
        ("Cost of equity", _eval_ref(bk, C["ke"]), wb_["cost_of_equity"]),
        ("Beta", _eval_ref(bk, C["beta"]), wb_["levered_beta"]),
        ("BV0", _eval_ref(bk, X["bv0"]), br["book_value_equity"]),
        ("PV explicit excess returns", _eval_ref(bk, X["pvx"]), br["pv_excess_returns"]),
        ("PV terminal excess return", _eval_ref(bk, X["pvt"]), br["pv_terminal_excess_return"]),
        ("Equity value", _eval_ref(bk, X["eq"]), br["equity_value"]),
        ("Intrinsic price", _eval_ref(bk, X["px"]), br["intrinsic_price"]),
        ("Upside", _eval_ref(bk, X["up"]), br["upside_pct"]),
        ("Implied P/B", _eval_ref(bk, X["pb"]), br["price_to_book"]),
        ("Stub fraction", _eval_ref(bk, refs["ASM"]["stub_fraction"]), result.stub_fraction),
        ("Diluted shares (TSM)", _eval_ref(bk, X["sh"]), br["diluted_shares_cr"]),
        ("Expected DPS (12M)", _eval_ref(bk, X["fw_dps"]), result.expected_dps_next_12m),
        ("12M forward target", _eval_ref(bk, X["fw_fwd"]), result.forward_target_price_12m),
    ]
    n = int(result.assumptions.forecast_years)
    proj = result.projection_df
    for t in range(n):
        for key, col in (("roe", "roe"), ("pay", "payout_ratio"), ("bvs", "bv_start"), ("ni", "net_income"),
                         ("er", "excess_return"), ("pv", "pv_excess_return"), ("bve", "bv_end")):
            checks.append((f"{key} Year {t + 1}", _eval_ref(bk, X["cell"](key, X["cY"](t + 1))), float(proj[col].iloc[t])))
    for scen in S["scen_names"]:
        checks.append((f"{scen} price", _eval_ref(bk, S["refs"][scen]["px"]), result.scenarios[scen]["intrinsic_price"]))
        checks.append((f"{scen} equity", _eval_ref(bk, S["refs"][scen]["eq"]), result.scenarios[scen]["equity_value"]))
        checks.append((f"{scen} probability", _eval_ref(bk, S["refs"][scen]["prob"]), result.scenarios[scen]["probability"]))
    checks.append(("Probability-weighted price", _eval_ref(bk, S["pw"]), result.probability_weighted_price))
    tkeys = (("Cost of equity", "ke"), ("Beta", "beta"), ("Terminal ROE", "roet"), ("Initial ROE", "roe0"), ("Terminal g", "g"))
    for rec in result.tornado_sensitivity:
        key = next(k for kw, k in tkeys if kw.lower() in str(rec["driver"]).lower())
        tr = S["t_row"][key]
        checks.append((f"Tornado {key} price@low", bk.evaluator.value(S_SEN, tr, 4), rec["price_at_low_input"]))
        checks.append((f"Tornado {key} price@high", bk.evaluator.value(S_SEN, tr, 5), rec["price_at_high_input"]))
        checks.append((f"Tornado {key} swing", bk.evaluator.value(S_SEN, tr, 8), rec["swing"]))
    checks.append(("Ke pre-ESG", _eval_ref(bk, C["ke_pre"]), wb_["cost_of_equity_pre_esg"]))
    ddm, DSH = result.ddm_crosscheck, refs.get("DSH", {})
    if ddm and "ddm_cell" in DSH and not math.isnan(ddm["ddm_value"]):
        checks.append(("DDM value", _eval_ref(bk, DSH["ddm_cell"]), ddm["ddm_value"]))
        checks.append(("DDM payout vs net income", _eval_ref(bk, DSH["ddm_ratio_cell"]), ddm["payout_vs_fcff_ratio"]))
    for name, key, grid in (("Grid1", "G1", result.sensitivity_wacc_vs_g), ("Grid2", "G2", result.sensitivity_margin_vs_growth)):
        r0, c0, _, _ = S[key]
        for i in range(5):
            for j in range(5):
                checks.append((f"{name}[{i},{j}]", bk.evaluator.value(S_SEN, r0 + i, c0 + j), float(grid.iloc[i, j])))
    worst, used = 0.0, 0
    for name, got, want in checks:
        if want is None or (isinstance(want, float) and math.isnan(want)):
            assert isinstance(got, str), f"{name}: engine NaN but workbook {got!r}"
            continue
        err = abs(float(got) - float(want)) / max(1.0, abs(float(want)))
        worst = max(worst, err)
        used += 1
        assert err < TIE_TOL, f"Tie-out failed for {name}: workbook {got} vs engine {want}"
    return [f"Tie-out vs dcf_engine (excess return): {used} figures checked, worst relative error {worst:.2e}",
            _governance_sync(result, bk, refs), _tie_out_v4(result, bk, refs)]


def _synthetic_company(kind: str = "fcff") -> Any:
    """Self-contained test fixture (no network, no demo loader).

    ``"fcff"`` corporate, ``"er"`` lender, plus v2.2 variants built on the corporate: ``"loss"`` (loss-making turnaround,
    NOL carry-forward), ``"nci"`` (balance-sheet NCI 0.0 with profit leakage -> estimated NCI), ``"conglomerate"``
    (sector Diversified, non-operating investments > 10 % of EV) and ``"shrinking"`` (declining revenue).
    """
    import pandas as pd
    from ingest import ALL_COLUMNS, SCALAR_LINEAGE_FIELDS, CompanyFinancials

    if kind in ("loss", "nci", "conglomerate", "shrinking", "cyclical", "lease_heavy", "v3stack"):
        return _synthetic_variant(kind)

    years = ["FY22", "FY23", "FY24", "FY25", "FY26"]
    if kind == "fcff":
        rev = [60000, 66000, 72000, 78500, 85000]
        margin = [0.33, 0.34, 0.345, 0.35, 0.355]
        dep, capex = [1500, 1600, 1700, 1800, 1900], [2100, 2300, 2400, 2600, 2800]
        debt, lease, cash = [500, 450, 400, 350, 300], [200, 210, 220, 230, 240], [9000, 10500, 12000, 13500, 15000]
        equity, nwc, div = [52000, 56000, 61000, 66500, 72000], [300, 250, 400, 350, 380], [9000, 10000, 11000, 12000, 13500]
        interest, net_margin, sector = [300, 280, 260, 240, 220], 0.26, "FMCG"
        price, shares, mcap = 420.0, 1250.0, 525000.0
    else:
        rev = [20000, 23000, 26500, 30500, 35000]
        margin = [0.50, 0.50, 0.51, 0.51, 0.52]
        dep, capex = [300, 320, 350, 380, 400], [400, 420, 450, 480, 520]
        debt, lease, cash = [90000, 105000, 120000, 138000, 158000], [100, 110, 120, 130, 140], [3000, 3500, 4000, 4500, 5000]
        equity, nwc, div = [16000, 19000, 22500, 26500, 31000], [0] * 5, [600, 720, 850, 1000, 1200]
        interest, net_margin, sector = [7000, 8200, 9500, 11000, 12800], 0.33, "Banking/NBFC"
        price, shares, mcap = 1250.0, 100.0, 125000.0
    df = pd.DataFrame(index=years)
    df["revenue"] = rev
    df["ebit"] = [r * m for r, m in zip(rev, margin)]
    df["depreciation"] = dep
    df["ebitda"] = df["ebit"] + df["depreciation"]
    df["interest_expense"] = interest
    df["ebt"] = df["ebit"] - df["interest_expense"] + 500
    df["tax_expense"] = df["ebt"] * 0.25
    df["net_income"] = [r * net_margin for r in rev]
    df["total_debt"], df["lease_liabilities"], df["cash_and_equivalents"] = debt, lease, cash
    df["minority_interest"] = [60, 62, 65, 68, 70] if kind == "fcff" else [0] * 5
    df["total_equity"], df["capex"], df["change_in_nwc"], df["dividends_paid"] = equity, capex, nwc, div
    lineage = {k: "[SYNTHETIC TEST FIXTURE]" for k in [*SCALAR_LINEAGE_FIELDS, *ALL_COLUMNS]}
    return CompanyFinancials(
        ticker="TEST.NS", company_name="Synthetic Test Co" if kind == "fcff" else "Synthetic Test Lender",
        sector=sector, data_source="Yahoo Finance", current_price=price, diluted_shares_cr=shares, market_cap_cr=mcap,
        beta=0.9, historical_years=years, historical_df=df.astype(float), lineage=lineage)


def _synthetic_variant(kind: str) -> Any:
    """v2.2 fixture variants of the synthetic corporate (see :func:`_synthetic_company`)."""
    from dataclasses import replace

    base = _synthetic_company("fcff")
    df = base.historical_df.copy()
    if kind == "loss":
        rev = [500.0, 700.0, 950.0, 1200.0, 1500.0]
        ebit = [-250.0, -200.0, -140.0, -90.0, -40.0]
        df["revenue"], df["ebit"], df["depreciation"] = rev, ebit, [20.0, 25.0, 30.0, 35.0, 40.0]
        df["ebitda"] = df["ebit"] + df["depreciation"]
        df["interest_expense"] = 10.0
        df["ebt"] = df["ebit"] - 10.0
        df["tax_expense"], df["net_income"] = 0.0, df["ebt"]
        df["total_debt"], df["lease_liabilities"] = 100.0, 30.0
        df["cash_and_equivalents"] = [400.0, 350.0, 300.0, 250.0, 250.0]
        df["minority_interest"], df["total_equity"] = 0.0, [900.0, 800.0, 700.0, 650.0, 620.0]
        df["capex"], df["change_in_nwc"] = [120.0, 100.0, 90.0, 80.0, 80.0], [30.0, 35.0, 40.0, 45.0, 50.0]
        df["dividends_paid"] = 0.0
        return replace(base, ticker="LOSS.NS", company_name="Synthetic Loss-Making Co", sector="Consumer Cyclical",
                       historical_df=df.astype(float), current_price=150.0, diluted_shares_cr=20.0,
                       market_cap_cr=3000.0, beta=1.3)
    if kind == "nci":
        df["minority_interest"] = 0.0
        df["net_income"] = (df["ebt"] - df["tax_expense"]) * 0.90          # 10 % of post-tax profit leaks to minorities
        return replace(base, ticker="NCI.NS", company_name="Synthetic NCI Co", historical_df=df.astype(float),
                       estimated_minority_interest_cr=3000.0, nci_leakage_years=list(base.historical_years[-4:]))
    if kind == "conglomerate":
        return replace(base, ticker="CONG.NS", company_name="Synthetic Conglomerate Co", sector="Diversified",
                       non_operating_investments_cr=60000.0)
    if kind == "shrinking":
        df["revenue"] = [85000.0, 82000.0, 79000.0, 76000.0, 73000.0]
        df["ebit"] = df["revenue"] * 0.30
        df["ebitda"] = df["ebit"] + df["depreciation"]
        df["ebt"] = df["ebit"] - df["interest_expense"] + 500.0
        df["tax_expense"] = df["ebt"] * 0.25
        df["net_income"] = df["ebt"] - df["tax_expense"]
        return replace(base, ticker="SHRINK.NS", company_name="Synthetic Shrinking Co", historical_df=df.astype(float))
    if kind == "cyclical":
        rev = [70000.0, 62000.0, 81000.0, 90000.0, 74000.0]
        margin = [0.22, 0.12, 0.27, 0.31, 0.16]
        df["revenue"] = rev
        df["ebit"] = [r * m for r, m in zip(rev, margin)]
        df["ebitda"] = df["ebit"] + df["depreciation"]
        df["ebt"] = df["ebit"] - df["interest_expense"] + 500.0
        df["tax_expense"] = df["ebt"] * 0.25
        df["net_income"] = df["ebt"] - df["tax_expense"]
        return replace(base, ticker="CYC.NS", company_name="Synthetic Cyclical Co", sector="Metals & Mining",
                       archetype="cyclical", historical_df=df.astype(float), beta=1.2)
    if kind == "lease_heavy":
        df["lease_liabilities"] = [9000.0, 9500.0, 10000.0, 10500.0, 11000.0]
        df["total_debt"] = [500.0, 450.0, 400.0, 350.0, 6000.0]            # borrowings jump AND leases reported -> double-count WARN
        return replace(base, ticker="LEASE.NS", company_name="Synthetic Lease-Heavy Co", historical_df=df.astype(float))
    if kind == "v3stack":
        df["minority_interest"] = 0.0
        df["net_income"] = (df["ebt"] - df["tax_expense"]) * 0.88           # 12 % NCI leakage
        return replace(base, ticker="V3.NS", company_name="Synthetic v3.0 Stack Co", historical_df=df.astype(float),
                       market_cap_cr=130000.0, current_price=104.0, beta=0.9, beta_source="nse_regression_2y",
                       beta_diagnostics={"r_squared": 0.12, "std_error": 0.15, "ci_95_low_blume": 0.62, "ci_95_high_blume": 1.18,
                                         "n_obs": 104, "benchmark_ticker": "^NSEI"},
                       ttm_revenue_cr=88500.0, ttm_ebit_cr=30800.0, ttm_available=True, ttm_period_end="2026-09-30",
                       week_52_low=88.0, week_52_high=131.0, non_operating_investments_cr=3000.0,
                       estimated_minority_interest_cr=2500.0, nci_leakage_years=list(base.historical_years[-4:]))
    raise ValueError(kind)


def _smoke(company: Any, out_path: str, expect_model: str, expect_checks: tuple[str, ...] = (),
           ai_audit_log: dict | None = None, result: Any = None, *, v4: dict | None = None, **assumption_overrides: Any) -> Any:
    """Build one workbook for ``company``, validate the file and tie it out to the engine."""
    from dataclasses import replace

    from dcf_engine import build_default_assumptions, run_dcf_valuation

    if result is None:
        assumptions = replace(build_default_assumptions(company), **assumption_overrides)
        result = run_dcf_valuation(company, assumptions, include_simulations=True)
    assert result.model_type == expect_model, (company.ticker, result.model_type)
    v4 = v4 or {}
    payload = build_dcf_excel(result, out_path, ai_audit_log=ai_audit_log, **v4)
    assert os.path.exists(out_path), "workbook file was not created"
    size = os.path.getsize(out_path)
    assert size > 20 * 1024, f"workbook unexpectedly small ({size} bytes)"
    assert size == len(payload), "returned bytes differ from the file on disk"
    assert payload[:2] == b"PK", "output is not a valid .xlsx (zip) container"
    mem = io.BytesIO()
    assert build_dcf_excel(result, mem, ai_audit_log=ai_audit_log, **v4) == mem.getvalue(), "BytesIO output mismatch"
    _, book, key_refs = _build(result, strict=True, ai_audit_log=ai_audit_log, **v4)    # any uncomputable formula raises
    assert not book.errors, book.errors[:5]
    lines = _tie_out_er(result, book, key_refs) if expect_model == "excess_return" else _tie_out(result, book, key_refs)
    names = {str(c["check_name"]) for c in _gov_checks(result)}
    for needed in expect_checks:
        assert needed in names, f"expected governance check {needed!r} missing from {sorted(names)}"
    has_sotp = bool(v4.get("sotp_result") or (getattr(v4.get("truth_obj"), "sotp", None) if v4.get("truth_obj") else None))
    _validate_file(out_path, bool(ai_audit_log) or bool(v4.get("research_ledger")), expect_model, has_sotp)
    for line_ in lines:
        print(line_)
    print(f"Excel workbook created: {os.path.abspath(out_path)}  ({size:,} bytes, {len(book.pending):,} live formulas, "
          f"model={result.model_type})")
    return result


def _validate_file(path: str, ai_expected: bool, model: str, sotp_expected: bool = False) -> None:
    """Structural checks on the written .xlsx (openpyxl): tab count, sheet protection, dropdown validations, unlocked inputs."""
    import openpyxl

    wb = openpyxl.load_workbook(path)
    names = wb.sheetnames
    want = (8 if ai_expected else 7) + (1 if sotp_expected else 0)
    assert len(names) == want, f"expected {want} tabs, found {len(names)}: {names}"
    assert (SOTP_SHEET_NAME in names) == sotp_expected, f"SOTP tab presence mismatch: {names}"
    assert (S_AIL in names) == ai_expected, f"AI Audit & Override Log tab presence mismatch: {names}"
    for ws in wb.worksheets:
        if ws.title == SOTP_SHEET_NAME:
            continue
        assert ws.protection.sheet, f"sheet {ws.title!r} is not protected"
    #: sensitivity helper blocks are outline-grouped and collapsed; lineage tags are never nested
    sen = wb[S_SEN]
    hidden = sum(1 for d in sen.row_dimensions.values() if d.outlineLevel == 1 and d.hidden)
    assert hidden > 50, f"Sensitivity helper rows are not collapsed ({hidden} grouped rows)"
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    assert c.value.count("[AI OVERRIDE") <= 1, f"nested AI lineage tag at {ws.title}!{c.coordinate}: {c.value[:120]}"
                    assert "\u2014" not in c.value, f"em dash in {ws.title}!{c.coordinate}"
    asm = wb[S_ASM]
    assert len(asm.data_validations.dataValidation) >= 8, "Assumptions & Drivers is missing dropdown validations"
    n_unlocked = sum(1 for row in asm.iter_rows() for c in row if c.value is not None and not c.protection.locked)
    assert n_unlocked >= 20, f"too few unlocked input cells on Assumptions ({n_unlocked})"
    # a formula cell on a calculation sheet must be locked
    calc = wb[S_DCF if model != "excess_return" else S_ERP]
    locked_formulas = [c for row in calc.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")]
    assert locked_formulas and all(c.protection.locked for c in locked_formulas[:200]), "formula cells must be locked"
    if ai_expected or S_AIL in names:
        ail = wb[S_AIL]
        text = " ".join(str(c.value) for row in ail.iter_rows() for c in row if c.value)
        assert "NON-DETERMINISTIC" in text.upper() and "Without AI" in text and "Source Page & Verbatim Quote" in text
        assert "MANTIS" in text, "AI log is missing the stamp"


def _ai_fixture(company: Any, kind: str = "fcff") -> tuple[Any, dict]:
    """AI-overlay fixture: ``(AI-augmented result, audit log)``.

    Uses the real ``ai_analyst.apply_overrides`` when ``ai_analyst`` can be imported (needs pydantic); otherwise applies the
    SAME lineage tagging by hand (``TAG_AI_OVERRIDE`` on the assumption fields / balance-sheet column), which is all that the
    workbook builder consumes.
    """
    from dataclasses import replace

    from dcf_engine import build_default_assumptions, run_dcf_valuation

    a = build_default_assumptions(company)
    base = run_dcf_valuation(company, a, include_simulations=False)
    spec = [("initial_rev_growth", "Year-1 Revenue Growth", 8.3, 9.0, "%", "MEDIUM", "VERIFIED",
             "p.42: \u201cwe expect revenue growth of 9% in FY27\u201d", "Management guidance"),
            ("target_ebit_margin", "Target EBIT Margin", 35.5, 34.0, "%", "LOW", "GENERAL", "Sector report", "Margin compression"),
            ("non_operating_investments_cr", "Non-Operating Investments", 0.0, 2500.0, "\u20b9 Cr", "HIGH", "VERIFIED",
             "p.118: \u201cquoted investments of Rs 2,500 crore\u201d", "Treasury book"),
            ("lease_liabilities_cr", "Ind AS 116 Lease Liabilities", 240.0, 1800.0, "\u20b9 Cr", "MEDIUM", "VERIFIED",
             "p.131: \u201clease liabilities 1,800\u201d", "Leases omitted by the data feed")]
    try:
        import ai_analyst as aia
        ovs = [aia.ProposedOverride(field=f, label=lb, deterministic_value=d, ai_value=v, unit=u, reason=rs, reference=ref,
                                    confidence=cf, citation_check=cc) for f, lb, d, v, u, cf, cc, ref, rs in spec]
        applied = aia.apply_overrides(company, a, ovs, base.model_type)
        new_company, new_a = applied.company, applied.assumptions
        impacts = aia.compute_override_impacts(company, a, ovs, base)
        applied_fields, bs_fields = applied.applied_fields, applied.ai_balance_sheet_fields
        dumps = [o.model_dump() for o in ovs]
    except ImportError:
        lin = dict(a.assumption_lineage or {})
        for f in ("initial_rev_growth", "target_ebit_margin", "non_operating_investments_cr"):
            lin[f] = TAG_AI_OVERRIDE
        new_a = replace(a, initial_rev_growth=0.09, target_ebit_margin=0.34, non_operating_investments_cr=2500.0, assumption_lineage=lin)
        df = company.historical_df.copy()
        df.loc[df.index[-1], "lease_liabilities"] = 1800.0
        new_company = replace(company, historical_df=df, lineage={**company.lineage, "lease_liabilities": TAG_AI_OVERRIDE})
        impacts = {f: round(float(i) * 3.5 - 4.0, 2) for i, (f, *_rest) in enumerate(spec)}
        applied_fields = [f for f, *_r in spec]
        bs_fields = ["lease_liabilities_cr"]
        dumps = [{"field": f, "label": lb, "deterministic_value": d, "ai_value": v, "unit": u, "reason": rs, "reference": ref,
                  "confidence": cf, "citation_check": cc} for f, lb, d, v, u, cf, cc, ref, rs in spec]
    res = run_dcf_valuation(new_company, new_a, include_simulations=True)
    log = {"model_used": "gemini-test-flash", "mode_label": "AI-Augmented (grounded, PDF-cited)", "timestamp": "2026-12-08T09:30:00Z",
           "price_without_ai": float(base.equity_bridge["intrinsic_price"]), "proposed_overrides": dumps, "impacts": impacts,
           "applied_fields": applied_fields, "ai_balance_sheet_fields": bs_fields,
           "executive_briefing": ["Growth guidance supports a slightly higher Year-1 print.", "Leases are under-reported in the feed."]}
    return res, log


_FIXTURE_CANDIDATES: dict[str, tuple[str, ...]] = {
    "corporate": ("sample_corporate", "sample_fcff", "sample_fmcg", "sample_company", "sample_corp"),
    "lender": ("sample_bank", "sample_lender", "sample_financial", "sample_nbfc", "sample_financials"),
    "conglomerate": ("sample_conglomerate",),
}


def _load_fixture(kind: str) -> tuple[Any, str]:
    """Resolve one ``ingest.load_sample_company`` fixture; fall back to the synthetic twin with a loud warning."""
    import ingest

    last: Exception | None = None
    for name in _FIXTURE_CANDIDATES[kind]:
        try:
            return ingest.load_sample_company(name), name
        except Exception as exc:  # noqa: BLE001 - unknown fixture name: try the next candidate
            last = exc
    twin = {"corporate": "fcff", "lender": "er", "conglomerate": "conglomerate"}[kind]
    print(f"WARNING: ingest.load_sample_company has no {kind} fixture among {_FIXTURE_CANDIDATES[kind]} ({last!r}); "
          f"using the synthetic '{twin}' twin")
    return _synthetic_company(twin), f"synthetic_{twin}"


def _call_matching(fn: Any, available: dict[str, Any]) -> Any:
    """Call ``fn`` binding its parameters by name from ``available`` (defaults are kept)."""
    import inspect

    kwargs = {}
    for pname, p in inspect.signature(fn).parameters.items():
        if pname in available:
            kwargs[pname] = available[pname]
        elif p.default is inspect.Parameter.empty and p.kind in (p.POSITIONAL_OR_KEYWORD, p.KEYWORD_ONLY):
            raise TypeError(f"cannot bind required parameter {pname!r} of {fn.__name__}{inspect.signature(fn)}")
    return fn(**kwargs)


def _conglomerate_sotp(company: Any, assumptions: Any, result: Any) -> tuple[dict, str]:
    """``compute_sotp_valuation`` on the conglomerate fixture (signature-matched); else a labelled synthetic dict."""
    import dcf_engine

    segs = [{"name": "Cigarettes", "revenue_cr": 45000.0, "ebit_cr": 20000.0, "sector": "FMCG", "ev_ebitda_multiple": 16.0},
            {"name": "Hotels", "revenue_cr": 10000.0, "ebit_cr": 2500.0, "sector": "Hospitality"},
            {"name": "Agri & Paperboards", "revenue_cr": 30000.0, "ebit_cr": 6000.0, "sector": "FMCG"}]
    segs = getattr(company, "segment_inputs", None) or getattr(company, "segments", None) or segs
    avail = {"company": company, "assumptions": assumptions, "a": assumptions, "result": result, "dcf_result": result, "res": result,
             "segments": segs, "segment_inputs": segs, "segs": segs, "shares_cr": company.diluted_shares_cr,
             "diluted_shares_cr": company.diluted_shares_cr, "current_price": company.current_price}
    try:
        out = _call_matching(dcf_engine.compute_sotp_valuation, avail)
        assert isinstance(out, dict) and "sotp_value_per_share" in out, "unexpected compute_sotp_valuation output"
        return out, "dcf_engine.compute_sotp_valuation"
    except Exception as exc:  # noqa: BLE001 - keep the Excel wiring under test even if the call shape differs
        print(f"WARNING: compute_sotp_valuation could not be called ({exc!r}); using a labelled synthetic SOTP dict")
        shares = float(company.diluted_shares_cr)
        ev = [31000.0, 14000.0, 9000.0]
        op = sum(ev)
        eq = op + 4000.0 - 1200.0
        return {"segments": [{"name": n["name"], "ev_cr": e, "ev_low_cr": e * 0.85, "ev_high_cr": e * 1.15, "method": "ev_ebitda",
                              "metric_cr": e / 10.0, "multiple": 10.0, "weight": 1.0 / 3.0} for n, e in zip(segs, ev)],
                "associates": [], "operating_ev_cr": op, "associates_value_cr": 0.0, "treasury_cash_and_investments_cr": 4000.0,
                "gross_debt_ex_leases_cr": 1000.0, "lease_liabilities_cr": 200.0, "nci_market_value_cr": 0.0, "preferred_stock_cr": 0.0,
                "unfunded_pension_cr": 0.0, "employee_options_cr": 0.0, "equity_value_cr": eq, "sotp_value_per_share": eq / shares,
                "price_low": (op * 0.85 + 2800.0) / shares, "price_high": (op * 1.15 + 2800.0) / shares,
                "premium_to_market_pct": 0.0, "line_items": [], "shares_cr": shares}, "synthetic"


def _v4_suite() -> None:
    """MANTIS offline suite: the three ``ingest.load_sample_company`` fixtures, truth hash, verification and SOTP."""
    from dataclasses import replace

    from dcf_engine import build_default_assumptions, run_dcf_valuation
    import truth_object

    for kind, model in (("corporate", None), ("lender", "excess_return"), ("conglomerate", None)):
        company, fixture = _load_fixture(kind)
        a = build_default_assumptions(company)
        result = run_dcf_valuation(company, a, include_simulations=True)
        if model is not None:
            assert result.model_type == model, (fixture, result.model_type)
        sotp, sotp_src = (None, "")
        if kind == "conglomerate":
            sotp, sotp_src = _conglomerate_sotp(company, a, result)
        truth = truth_object.build_truth_object(company, result.assumptions, result, sotp_result=sotp)
        verification = truth_object.verify_report_accuracy(truth)
        print(f"\n=== fixture '{fixture}' ({result.model_type}) | {truth.truth_hash} | {verification['badge']} "
              f"| sotp: {sotp_src or 'none'} ===")
        _smoke(company, f"V4_{kind.upper()}_MANTIS_Test.xlsx", result.model_type, result=result,
               v4={"truth_obj": truth, "verification": verification, "sotp_result": sotp,
                   "research_ledger": {"mode": "research", "claims": [{"claim": "Revenue guidance", "status": "verified"}]}
                   if kind == "corporate" else None})
        if kind == "lender":
            # lender route: EV / FCFF truth fields are None; the workbook must still build with no truth-object crash
            assert truth.valuation.get("enterprise_value_cr") is None and truth.valuation.get("pv_fcff_cr") is None
        if kind == "corporate":
            # no truth object at all: the badge must read VERIFICATION NOT RUN and the workbook must still tie out
            _smoke(company, "V4_CORPORATE_NO_TRUTH_MANTIS_Test.xlsx", result.model_type, result=result)
            # interim balance-sheet anchor, when the engine supports it for this fixture
            if getattr(result, "roll_forward_basis", "fy_end") == "interim_bs_date":
                print("  (fixture already runs on an interim anchor)")



def _self_test(argv: list[str]) -> None:
    """Synthetic fixtures by default (offline); ``--live TICKER.NS`` ties out a live Yahoo Finance pull as well."""
    _v4_suite()
    fcff, lender = _synthetic_company("fcff"), _synthetic_company("er")
    _smoke(fcff, "SYNTH_FCFF_MANTIS_Test.xlsx", "fcff")                                  # annual accretion, faded ROIC, S2C fade
    # exercise every input: stub off, ESOP in the money, institutional bridge lines, IB bottom-up mode, MI override
    _smoke(fcff, "SYNTH_FCFF_V2_MANTIS_Test.xlsx", "fcff", use_stub_period=False, esop_options_cr=25.0, esop_strike_price=150.0,
           non_operating_investments_cr=4000.0, preferred_stock_cr=500.0, unfunded_pension_cr=300.0,
           operating_mode="bottom_up_ib", minority_interest_override_cr=900.0)
    _smoke(fcff, "SYNTH_FCFF_STUB_MANTIS_Test.xlsx", "fcff", use_stub_period=True, terminal_method="exit_multiple")
    # v3.0 stack: regression beta (cash-adjusted + precision-blended), ESG premium, haircut, market-value NCI, actual interim
    # dividends, TTM anchor, user terminal ROIC, S2C fade off
    v3 = _smoke(_synthetic_company("v3stack"), "SYNTH_FCFF_V3_STACK_MANTIS_Test.xlsx", "fcff", esg_exclusion_premium_bps=150.0,
                non_op_investments_haircut_pct=0.2, nci_valuation_basis="market_value", use_ttm_anchor=True,
                actual_interim_dividends_cr=4000.0, use_stub_period=False)
    assert v3.wacc_breakdown["operating_beta_adjustment"]["applied"] and v3.wacc_breakdown["beta_blend"]["applied"]
    _smoke(_synthetic_company("v3stack"), "SYNTH_FCFF_V3_ROIC_MANTIS_Test.xlsx", "fcff", terminal_roic=0.18,
           fade_s2c_to_terminal=False, use_cash_adjusted_beta=False, use_stub_period=True)
    # v2.2 fixtures: loss-making NOL tie-out, auto-estimated NCI, conglomerate SOTP flag, unfloored dNWC on shrinking revenue
    loss = _smoke(_synthetic_company("loss"), "SYNTH_FCFF_LOSS_NOL_MANTIS_Test.xlsx", "fcff")
    assert float(loss.nol_schedule["nol_utilised"].sum()) > 0.0 or float(loss.nol_schedule["nol_balance"].max()) > 0.0
    nci = _smoke(_synthetic_company("nci"), "SYNTH_FCFF_NCI_MANTIS_Test.xlsx", "fcff")
    assert nci.equity_bridge["minority_interest_source"] == "estimated_nci" and nci.equity_bridge["less_minority_interest"] > 0
    _smoke(_synthetic_company("nci"), "SYNTH_FCFF_NCI_OFF_MANTIS_Test.xlsx", "fcff", auto_estimate_nci=False)
    segs = [{"name": "Cigarettes", "revenue_cr": 45000.0, "ebit_cr": 20000.0, "sector": "FMCG", "ev_ebitda_multiple": 16.0},
            {"name": "Hotels", "revenue_cr": 10000.0, "ebit_cr": 2500.0, "sector": "Hospitality"},
            {"name": "Agri & Paperboards", "revenue_cr": 30000.0, "ebit_cr": 6000.0, "sector": "FMCG"}]
    _smoke(_synthetic_company("conglomerate"), "SYNTH_FCFF_CONGLOMERATE_MANTIS_Test.xlsx", "fcff",
           expect_checks=("Conglomerate SOTP Recommended",))
    sotp = _smoke(_synthetic_company("conglomerate"), "SYNTH_FCFF_SOTP_MANTIS_Test.xlsx", "fcff", segment_inputs=segs)
    assert sotp.sotp_summary is not None
    _smoke(_synthetic_company("shrinking"), "SYNTH_FCFF_SHRINK_MANTIS_Test.xlsx", "fcff", operating_mode="bottom_up_ib",
           initial_rev_growth=-0.04)
    _smoke(_synthetic_company("cyclical"), "SYNTH_FCFF_CYCLICAL_MANTIS_Test.xlsx", "normalized_fcff")
    lease = _smoke(_synthetic_company("lease_heavy"), "SYNTH_FCFF_LEASE_HEAVY_MANTIS_Test.xlsx", "fcff",
                   expect_checks=("Lease Double-Count Check",))
    assert next(c for c in lease.audit_checks if c["check_name"] == "Lease Double-Count Check")["status"] == "WARN"
    # AI overlay: real ai_analyst overrides -> 8-tab workbook with amber-tagged cells and the audit log
    ai_res, ai_log = _ai_fixture(fcff)
    _smoke(fcff, "SYNTH_FCFF_AI_OVERLAY_MANTIS_Test.xlsx", "fcff", ai_audit_log=ai_log, result=ai_res)
    _smoke(lender, "SYNTH_ER_MANTIS_Test.xlsx", "excess_return")
    _smoke(lender, "SYNTH_ER_V2_MANTIS_Test.xlsx", "excess_return", use_stub_period=False, esop_options_cr=2.0,
           esop_strike_price=300.0, mid_year_convention=False, esg_exclusion_premium_bps=100.0)
    if "--live" in argv:
        from ingest import fetch_from_yfinance

        symbol = argv[argv.index("--live") + 1] if len(argv) > argv.index("--live") + 1 else "ITC.NS"
        live = fetch_from_yfinance(symbol)
        from dcf_engine import run_dcf_valuation
        expect = run_dcf_valuation(live, include_simulations=False).model_type
        _smoke(live, f"{symbol.replace('.', '_')}_MANTIS_Test.xlsx", expect)
    print("\nALL MANTIS WORKBOOKS TIED OUT (< 1e-9) WITH ZERO FORMULA ERRORS")


if __name__ == "__main__":
    import sys

    _self_test(sys.argv[1:])


# --------------------------------------------------------------------------- #
# Interface Contract Summary (Phase 11B export_pack.py, Phase 16 app.py)
# --------------------------------------------------------------------------- #
# 1. Primary builder: build_dcf_excel(result, output=None, ai_audit_log=None, *, truth_obj=None, verification=None,
#    sotp_result=None, research_ledger=None) -> bytes   (positional signature unchanged; arguments are keyword-only).
# 2. Resolution: truth_obj without verification -> truth_object.verify_report_accuracy(truth_obj); neither -> badge
#    "VERIFICATION NOT RUN"; sotp_result None with truth_obj -> truth_obj.sotp; research_ledger adds a provenance block to the AI log tab.
# 3. Tabs: Executive Dashboard, Assumptions & Drivers, Historical Data, WACC & Cost of Capital | Cost of Equity,
#    DCF & 10Y Projections | Excess Return & Projections, Sensitivity & Scenarios, Model Governance & Audit, plus "AI Audit & Override Log" (ai_audit_log or research_ledger) and
#    "SOTP Valuation" (sotp_result) appended last.
# 4. Dashboard stamps: truth hash + verification badge (masthead, cols I:M of row 3), Provenance & Verification block, live football
#    field, live reverse DCF, SOTP Cross-Check & Triangulation block linked to excel_sotp refs.
# 5. Internal hooks used by tests: _build(result, strict, ai_audit_log, *, truth_obj, verification, sotp_result, research_ledger)
#    -> (bytes, book, refs); python excel_builder.py runs the offline self-test (add --live TICKER.NS for a live pull).
