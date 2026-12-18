"""
forensic patch (summary)
-----------------------------
* TTM consistency: ``compute_anchor_figures`` feeds base / peer-comps EBITDA, governance EV/EBITDA and P/E and the WACC
  ICR from ONE window (TTM when the anchor is on, else the fiscal year).
* Accretion clock = ``balance_sheet_date -> valuation_date`` (interim balance sheet when ingested).
* ``compute_latest_actual_growth`` is a true YoY (TTM / prior TTM, else latest quarter YoY).
* Bottom-up IB: DIO / DPO apply to delta COGS; maintenance capex glides to D&A %.
* Governance: #17 reports the effective WACC beta next to the raw regression beta; #28 is always
  FY actual dividends / Year-1 FCFF (``compute_dividend_coverage``).


dcf_engine.py
=============
Engineered by Dinu Denny Culas

Pure Python / NumPy / pandas implementation of Aswath Damodaran's valuation
framework for Indian companies (INR Crores): FCFF + WACC for operating
companies, an Excess Return (Residual Income) model for financial services,
cycle-normalised FCFF for cyclicals and sector-convergence FCFF (with NOL
carry-forwards) for loss-making / high-growth companies.  100 % glass-box: every
calculation stage is a standalone top-level pure function, so downstream
consumers can call ``inspect.getsource(func)`` on it, and every stage is
described in ``DCFResult.glass_box_audit`` (LaTeX + numerically substituted
math + function name + lineage tags).

v3.0 (Institutional Release) - what changed
-------------------------------------------
* Beta: cash-adjusted OPERATING beta ``beta / (1 - (Cash + NonOpInv) / (MktCap + Debt))`` (floor 0.40) on FCFF
  routes; a regression beta with R^2 < 0.25 or SE > 0.10 is blended 50/50 with the bottom-up (or EBIT-weighted segment)
  beta; ``beta_ci_95`` / ``operating_beta_adjustment`` / ``beta_blend`` / ``low_debt_weight_note`` in ``wacc_breakdown``;
  optional ESG surcharge ``esg_exclusion_premium_bps`` on Ke.
* Defaults: Year-1 growth = min(latest actual, trimmed 5Y CAGR); target margin = cleaned 3Y median; ONE cleaned
  median sales-to-capital shared by Historical Data and Assumptions (``DCFResult.historical_summary``).
* Smooth S2C fade over the second half of the forecast to the terminal-implied ratio (kills the Year-N -> terminal
  FCFF cliff, ``terminal_fcff_cliff_pct``); Terminal-ROIC 12/15/20/25/WACC prices and a 5x5 WACC x ROIC grid.
* Every sensitivity grid / scenario flexes Ke with the WACC shift inside the FY-end accretion factor (the "Ke freeze"
  fix); tornado data; NCI basis + adequacy, non-operating investments haircut, actual interim dividends, TTM anchor.
* Reverse DCF solves growth, WACC, equity IRR (Ke) and terminal ROIC (neutral wording); DDM cross-check;
  probability-weighted Bear / Base / Bull / Regulatory-Macro scenarios; Cholesky-correlated Monte Carlo with beta-SE /
  Rf uncertainty and 8 % jump risk; generic SOTP cross-check; football-field ranges.
* Six new governance checks, tighter margin (250 bps) / S2C (2.0x) tolerances, ``signoff_status`` on every audit
  note, and ``apply_user_overrides(..., lineage_tag=...)``.

MANTIS valuation-date balance sheet - what changed
--------------------------------------------------
* Valuation-date balance sheet: cash, debt ex-leases, leases, investments and NCI come from
  ``company.valuation_balance_sheet()``; ``debt + leases`` (= reported combined borrowings) is deducted once in the
  EV-to-equity bridge AND used once in the WACC capital structure (no Ind AS 116 double count).  With an interim
  balance sheet the equity roll-forward clock starts at ``bs_date`` (``compute_roll_forward``), recorded on the result
  as ``roll_forward_anchor_date``; the Excess Return route keeps the FY-end clock because it starts from FY-end book value.
* TTM regime shift: ``build_default_assumptions`` switches ``use_ttm_anchor`` on (``ttm_shock_auto_triggered``) when
  ``abs(TTM EBIT margin - latest FY EBIT margin) > 200 bps`` and anchors the default target margin near the post-shock run-rate.
* Fully diluted share bridge built strictly from ``basic_shares_cr`` (``DCFResult.share_bridge``); per-share value =
  equity / fully diluted shares.
* Archetype metrics on the result: ``ev_to_sales``, ``rule_of_40_pct``, ``cash_runway_months``, ``dcf_confidence``,
  ``ev_to_invested_capital``, ``dividend_to_y1_fcff_pct``; ``compute_sotp_valuation`` conglomerate calculator.
* Macro: ``DEFAULT_INDIA_10Y_GSEC`` / ``MACRO_DATA_AS_OF`` read from ``damodaran_data``; ``apply_live_macro`` accepts the
  dict of ``sync_live_macro_and_damodaran()`` (no network call inside this module).
* Reproducibility: ``valuation_date`` (date or ISO string) pins the clock; an unpinned run freezes today once.
* Four appended governance checks (after the v3.0 set, so earlier check positions are unchanged).

Downstream consumers
--------------------
* ``excel_builder.py`` (Session 3)  -> reads ``DCFResult`` / ``DCFAssumptions``.
* ``app.py`` (Session 4)            -> reads ``DCFResult`` and calls
                                        ``inspect.getsource`` on the functions
                                        named in ``glass_box_audit``.

v2 (investment-bank grade) mechanics -- all deterministic, zero LLM calls
---------------------------------------------------------------------------
1. Stub-period discounting (``use_stub_period``, ``valuation_date``) and a 12-month
   forward target price: ``intrinsic x (1 + Ke) - expected DPS``.
2. Treasury Stock Method dilution for ESOPs (``esop_options_cr``,
   ``esop_strike_price``); stock-based compensation stays INSIDE EBIT / FCFF and is
   never added back.
3. Complete EV-to-equity bridge (non-operating investments, preferred stock,
   unfunded pension).  Every new input defaults to ``0.0`` and reproduces the v1
   numbers exactly.
4. Optional IB bottom-up operating mode (``operating_mode="bottom_up_ib"``): NWC from
   DSO / DIO / DPO and capex from maintenance + growth capex (FCFF routes only).
5. Reverse DCF (``compute_reverse_dcf``): bisection for the market-implied initial
   revenue growth (FCFF) or terminal ROE (Excess Return).
6. Vectorised Monte Carlo (``run_monte_carlo``): 5,000 triangular trials in
   well under a second with a seeded ``numpy`` generator.
7. Peer relative-valuation sanity check (implied EV/EBITDA, P/E, P/B vs the sector
   band in ``damodaran_data.SECTOR_TRADING_MULTIPLES``) inside the governance checks.
``DCFResult`` additionally carries ``reverse_dcf``, ``monte_carlo``,
``forward_target_price_12m`` and ``stub_fraction``.

Backward compatibility: with ``use_stub_period=False`` and the new bridge / ESOP /
operating-mode inputs left at their defaults, every v1 valuation (all four
archetypes) is reproduced bit-for-bit.  ``use_stub_period`` defaults to ``True``
(valuation as of today), so default v2 prices differ from v1 by the time value of
the stub period.

v2.1 mechanics (see the per-function docstrings) -- still deterministic, zero LLM calls
---------------------------------------------------------------------------------------
1. Faded terminal ROIC: ``min(25 %, max(WACC, 0.5 WACC + 0.5 ROIC_N))`` replaces ``terminal_roic = WACC``
   (user value > 0 is honoured; ``None`` / ``0.0`` -> faded).  Applies to the projection, terminal value,
   sensitivity grids, scenarios, reverse DCF and (as a triangular draw) the Monte Carlo.
2. Temporal alignment: annual-only balance sheets (Screener, or no quarterly data) default to
   ``use_stub_period=False`` and the FY-end equity value is accreted to ``valuation_date`` at
   ``(1 + Ke)^(1 - stub_fraction)`` less pro-rata interim dividends (``accretion_factor`` /
   ``interim_dividends_deducted`` on ``DCFResult``).
3. Working-capital release is unfloored in ``bottom_up_ib`` mode; the NOL schedule is explicit on every FCFF
   route; default terminal growth is ``clean_rf - 50 bp``; the Monte Carlo WACC / Ke band is +/-125 bp with a
   simulated terminal ROIC and a degenerate-bound guard.
4. Five new governance checks and ``build_assumption_audit_notes`` (number-backed analyst judgment queue).
5. Backward compatibility: to reproduce a v2 valuation exactly pass ``use_stub_period=False``,
   ``terminal_growth=clean_rf`` and ``terminal_roic=WACC``; every other v2.1 change is inert on a
   profitable, quarter-aligned company without non-operating investments or capex anomalies.

Public API
----------
Dataclasses
    DCFAssumptions, DCFResult, TerminalValueError
Builders
    build_default_assumptions(company)             -> DCFAssumptions
    apply_user_overrides(assumptions, **changes)   -> DCFAssumptions (re-tags lineage)
Pure calculation functions (one per Damodaran step)
    compute_clean_risk_free_rate(gsec_10y, sovereign_spread)
    compute_cost_of_equity(clean_rf, beta, total_india_erp)
    compute_relevered_beta(unlevered_beta, debt_cr, equity_cr, tax_rate)
    compute_synthetic_cost_of_debt(clean_rf, sovereign_spread, icr, market_cap_cr, marginal_tax_rate)
    compute_wacc(cost_of_equity, aftertax_cost_of_debt, market_cap_cr, total_debt_cr)
    compute_reinvestment(delta_revenue, sales_to_capital_ratio)
    compute_terminal_reinvestment_rate(terminal_growth, terminal_roic)
    project_explicit_fcff(company, assumptions, wacc)
    compute_terminal_value(projection_df, assumptions, wacc, last_ebitda_margin)
    compute_equity_bridge(pv_explicit_fcff, pv_terminal_value, company, assumptions)
    compute_tsm_diluted_shares(basic_shares_cr, options_cr, strike_price, implied_price)
    compute_stub_fraction(valuation_date)
    compute_forward_target_price(intrinsic_price, cost_of_equity, expected_dps_next_12m)
    compute_reverse_dcf(company, assumptions, base_result)
    run_monte_carlo(company, assumptions, base_result, n_trials, seed)
    run_damodaran_audit_checks(result_parts)
Excess Return (Residual Income) functions - Route A, financial services
    compute_terminal_payout_ratio(terminal_growth, terminal_roe)
    compute_excess_return_projections(bv0, ke, initial_roe, terminal_roe, initial_payout, terminal_payout, forecast_years)
    compute_excess_return_terminal(bv_end_n, terminal_roe, ke, terminal_growth, forecast_years)
    run_excess_return_valuation(bv0, shares_cr, ke, terminal_growth, initial_roe, terminal_roe, ...)
    run_excess_return_audit_checks(result_parts)
Routing / helpers
    resolve_valuation_model(company, assumptions) -> (model_type, routing_reason)
    compute_opening_nol(historical_df)             -> opening NOL balance (INR Cr)
    summarize_audit_status(audit_checks)           -> "PASS" | "WARN" | "FAIL"
Orchestrator
    run_dcf_valuation(company, assumptions=None, *, include_simulations=True, valuation_date=None, live_macro=None)
                                                   -> DCFResult (routes on company.archetype)
helpers
    resolve_valuation_balance_sheet(company), compute_roll_forward(company, assumptions), resolve_share_base(...),
    build_share_bridge(...), compute_margin_regime(company), apply_live_macro(assumptions, live_macro),
    compute_archetype_metrics(...), compute_dcf_confidence(result), compute_sotp_valuation(...), sotp_bridge_inputs(result)

Valuation router (``DCFResult.model_type``)
-------------------------------------------
    archetype                 model_type          engine
    ------------------------  ------------------  ----------------------------------------
    financial_services        excess_return       Residual Income: equity valued directly, NO WACC / EV / debt / NWC
    cyclical                  normalized_fcff     FCFF with cycle-averaged margin and sales-to-capital
    high_growth_loss_making   convergence_fcff    FCFF with sector-benchmark margin + NOL tax shelter
    standard_corporate        fcff                the original FCFF + WACC engine (unchanged)
``DCFAssumptions.model_override`` forces any model.  For ``excess_return`` the
``DCFResult`` keeps the same keys as FCFF (``wacc_breakdown``, ``equity_bridge``,
``terminal_value_breakdown``, the two sensitivity grids, ``scenarios``,
``glass_box_audit`` stages) so downstream code never hits a ``KeyError``;
FCFF-only quantities that do not exist (enterprise value, debt deduction, ICR)
are ``0.0`` / ``NaN`` and ``equity_bridge["bridge_type"] == "equity_direct"``.
Conventions (inherited from ``damodaran_data`` / ``ingest``)
-----------------------------------------------------------
* Rates, spreads, margins, growth, upside are DECIMALS (0.0721 == 7.21 %).
* Money is INR Crores; shares are Crores of shares; prices are INR / share
  (INR Cr / Cr shares = INR per share).
* ``ICR`` may be ``float('inf')`` (zero interest expense).  Writers to Excel /
  JSON must special-case it.
* Years in ``projection_df`` are labelled ``"Year 1" .. "Year N"`` plus
  ``"Terminal"``.

Modelling decisions (all documented, all deterministic)
-------------------------------------------------------
* Cost of equity   : Ke = clean_rf + beta x (mature ERP + India CRP).
* Cost of debt     : clean_rf + sovereign default spread + synthetic company
                     spread (ICR -> rating table in ``damodaran_data``).
* Debt for WACC    : ``total_debt + lease_liabilities`` (ingest contract:
                     ``total_debt`` EXCLUDES leases).  Book value is used as the
                     market-value proxy.
* Reinvestment     : max(delta revenue, 0) / sales-to-capital.
* Invested capital : book equity + debt + leases - cash (Damodaran).
* Mid-year         : operating cash flows discounted at t - 0.5.  A Gordon TV is
                     then discounted at N - 0.5 (its first cash flow arrives at
                     N + 0.5); an exit-multiple TV is discounted at N.
* Stub period      : with ``use_stub_period`` the first (partial) fiscal year carries
                     only ``stub_fraction`` of its cash flow and is discounted at
                     ``stub_fraction / 2``; Year t >= 2 sits at ``stub + t - 1.5``
                     (mid-year) or ``stub + t - 1`` (end-year).  ``stub_fraction`` = share
                     of the Indian FY (ends 31-Mar) remaining after ``valuation_date``.
                     Net debt is read from the latest reported balance sheet.
* Tax              : tax = max(EBIT, 0) x rate.  NOL carry-forwards are tracked ONLY
                     on the ``convergence_fcff`` route (``use_nol_carryforward``).
* WACC             : held constant across the forecast horizon.
"""

from __future__ import annotations

import datetime as dt
import math
import re
import time
from dataclasses import dataclass, field, fields, replace
from typing import Any

import numpy as np
import pandas as pd

from damodaran_data import (
    DEFAULT_INDIA_10Y_GSEC,
    INDIA_MACRO_DEFAULTS,
    MACRO_DATA_AS_OF,
    MANTIS_VERSION,
    compute_icr,
    get_sector_benchmarks,
    get_sector_multiples,
    get_synthetic_credit_spread,
    macro_data_age_days,
    resolve_sector_label,
)
from ingest import (
    DEBT_JUMP_MIN_DELTA_CR,
    DEBT_JUMP_MULTIPLE,
    TAG_ESTIMATED_NCI,
    CompanyFinancials,
    compute_dual_invested_capital,
    compute_invested_capital_series,
)

# --------------------------------------------------------------------------- #
# Lineage tags
# --------------------------------------------------------------------------- #
TAG_MACRO: str = "[DAMODARAN DEC 2026 TABLE]"
TAG_HISTORICAL: str = "[HISTORICAL DERIVED]"
TAG_SECTOR: str = "[SECTOR BENCHMARK]"
TAG_USER: str = "[USER OVERRIDE]"
TAG_ENGINE: str = "[ENGINE DEFAULT]"  # structural modelling choices with no data source
TAG_CYCLE_NORM: str = "[CYCLE-NORMALIZED HISTORICAL]"
TAG_CONVERGENCE: str = "[SECTOR CONVERGENCE]"
SOTP_NON_OP_PCT_OF_EV_THRESHOLD: float = 0.10   # v2.2: conglomerate with non-op investments > 10 % of EV -> SOTP
TAG_FADED: str = "[FADED COMPETITIVE ADVANTAGE]"   # v2.1: terminal ROIC = min(cap, max(WACC, 0.5 WACC + 0.5 ROIC_N))
TAG_AI_OVERRIDE: str = "[AI OVERRIDE \u2014 USER APPROVED]"   # v3.0: AI-proposed value the analyst explicitly approved
TAG_NCI_MARKET: str = "[NCI AT MARKET VALUE \u2014 P/E BASIS]"   # v3.0: nci_valuation_basis == "market_value"
TAG_LIVE_MACRO: str = "[LIVE MACRO SYNC]"                         #: value taken from sync_live_macro_and_damodaran()
TAG_TTM_SHOCK: str = "[TTM REGIME SHIFT ANCHOR]"                  #: auto-anchored after a > 200 bps margin shift
TAG_VALUATION_BS: str = "[VALUATION-DATE BALANCE SHEET]"          #: value read from company.valuation_balance_sheet()
VALID_LINEAGE_TAGS: tuple[str, ...] = (TAG_MACRO, TAG_HISTORICAL, TAG_SECTOR, TAG_USER, TAG_ENGINE,
                                       TAG_CYCLE_NORM, TAG_CONVERGENCE, TAG_FADED, TAG_AI_OVERRIDE,
                                       TAG_LIVE_MACRO, TAG_TTM_SHOCK, TAG_VALUATION_BS)
OVERRIDE_TAGS: tuple[str, ...] = (TAG_USER, TAG_AI_OVERRIDE)   # lineage values that mean "a human-approved value"

MODEL_TYPES: tuple[str, ...] = ("fcff", "excess_return", "normalized_fcff", "convergence_fcff")
ARCHETYPE_TO_MODEL: dict[str, str] = {
    "standard_corporate": "fcff",
    "financial_services": "excess_return",
    "cyclical": "normalized_fcff",
    "high_growth_loss_making": "convergence_fcff",
}

# Scenario shocks (additive for rates/margins, multiplicative for sales-to-capital).
SCENARIO_SHOCKS: dict[str, dict[str, float]] = {
    "Bear": {"initial_rev_growth": -0.03, "target_ebit_margin": -0.02,
             "sales_to_capital_mult": 0.85, "terminal_growth": -0.005, "wacc": +0.005},
    "Base": {"initial_rev_growth": 0.0, "target_ebit_margin": 0.0,
             "sales_to_capital_mult": 1.0, "terminal_growth": 0.0, "wacc": 0.0},
    "Bull": {"initial_rev_growth": +0.03, "target_ebit_margin": +0.02,
             "sales_to_capital_mult": 1.15, "terminal_growth": +0.005, "wacc": -0.005},
    # v3.0 discrete tail scenario (regulation / macro shock): growth, margin, capital efficiency and the discount rate
    # all deteriorate at once.
    "Regulatory/Macro Shock": {"initial_rev_growth": -0.05, "target_ebit_margin": -0.04,
                               "sales_to_capital_mult": 0.80, "terminal_growth": -0.010, "wacc": +0.010},
}
SCENARIO_NAMES: tuple[str, ...] = tuple(SCENARIO_SHOCKS)
DEFAULT_SCENARIO_PROBABILITIES: dict[str, float] = {
    "Bear": 0.20, "Base": 0.50, "Bull": 0.20, "Regulatory/Macro Shock": 0.10}

# Excess Return scenarios: additive shocks to ROE / growth / cost of equity.
ER_SCENARIO_SHOCKS: dict[str, dict[str, float]] = {
    "Bear": {"initial_roe": -0.03, "terminal_roe": -0.010, "terminal_growth": -0.005, "ke": +0.005},
    "Base": {"initial_roe": 0.0, "terminal_roe": 0.0, "terminal_growth": 0.0, "ke": 0.0},
    "Bull": {"initial_roe": +0.03, "terminal_roe": +0.010, "terminal_growth": +0.005, "ke": -0.005},
    "Regulatory/Macro Shock": {"initial_roe": -0.05, "terminal_roe": -0.020, "terminal_growth": -0.010, "ke": +0.010},
}
SENSITIVITY_ROE_STEPS: tuple[float, ...] = (-0.02, -0.01, 0.0, 0.01, 0.02)

OPERATING_MODES: tuple[str, ...] = ("sales_to_capital", "bottom_up_ib")
MIN_STUB_FRACTION: float = 0.05
MC_DEFAULT_TRIALS: int = 5000
MC_DEFAULT_SEED: int = 42
MC_WACC_SPREAD_FLOOR: float = 0.0025     # trials keep WACC / Ke at least 25 bp above terminal g
MC_WACC_HALF_RANGE: float = 0.0125       # v2.1: WACC / Ke uncertainty widened to +/-125 bp
MC_TRIANGULAR_MIN_WIDTH: float = 1e-9    # v2.1: below this a triangular bound is degenerate -> constant = mode
TERMINAL_ROIC_CAP: float = 0.25          # v2.1: hard cap of the faded terminal ROIC
TERMINAL_ROIC_FADE_WEIGHT: float = 0.5   # v2.1: weight on WACC (1 - weight on the Year-N ROIC)
TERMINAL_GROWTH_HEADROOM: float = 0.005  # v2.1: default g sits 50 bp below clean Rf (Bull +50 bp stays unclipped)
DEFAULT_TERMINAL_GROWTH: float = (float(INDIA_MACRO_DEFAULTS["clean_inr_risk_free_rate"])
                                  - TERMINAL_GROWTH_HEADROOM)
TV_DOMINANCE_HIGH_REVIEW: float = 0.75   # v2.1: terminal value > 75 % of EV -> HIGH review priority
DUAL_TV_DIVERGENCE_THRESHOLD: float = 0.25
OTHER_INCOME_OMISSION_THRESHOLD: float = 0.05
MINORITY_OMISSION_THRESHOLD: float = 0.01
REVIEW_LEVELS: tuple[str, ...] = ("HIGH", "MEDIUM", "LOW")
MC_PAYOUT_HALF_RANGE: float = 0.10       # Excess Return Monte Carlo: +/- 10 pts on Year-1 payout
REVERSE_DCF_GROWTH_BOUNDS: tuple[float, float] = (-0.20, 0.80)
REVERSE_DCF_ROE_BOUNDS: tuple[float, float] = (0.005, 0.80)
REVERSE_DCF_MAX_ITER: int = 200
REVERSE_DCF_PRICE_TOL: float = 1e-9      # relative price tolerance for the bisection

SENSITIVITY_WACC_STEPS: tuple[float, ...] = (-0.010, -0.005, 0.0, 0.005, 0.010)
SENSITIVITY_G_STEPS: tuple[float, ...] = (-0.010, -0.005, 0.0, 0.005, 0.010)
SENSITIVITY_MARGIN_STEPS: tuple[float, ...] = (-0.02, -0.01, 0.0, 0.01, 0.02)
SENSITIVITY_GROWTH_STEPS: tuple[float, ...] = (-0.02, -0.01, 0.0, 0.01, 0.02)

# --- v3.0 constants -------------------------------------------------------------------------------- #
CASH_ADJ_BETA_THRESHOLD: float = 0.05        # (cash + non-op) / (market cap + debt) above which the beta is cash-adjusted
CASH_ADJ_MIN_DENOMINATOR: float = 0.40       # 1 - ratio is never allowed below 0.40
BETA_LOW_R2: float = 0.25                    # regression precision floor for the 50/50 blend with the bottom-up beta
BETA_LOW_SE: float = 0.10
BETA_BLEND_WEIGHT: float = 0.50
LOW_DEBT_WEIGHT: float = 0.02                # debt weight below 2 % -> WACC ~ Ke note
LOW_DEBT_WEIGHT_NOTE: str = "WACC \u2248 Ke (debt weight < 2%; synthetic rating immaterial)"
GOV_BETA_SE: float = 0.12                    # governance: Beta Precision (SE / R^2)
GOV_BETA_R2: float = 0.20
GOV_MACRO_STALE_DAYS: int = 60
GOV_GROWTH_TOLERANCE: float = 0.015
GOV_TERMINAL_CLIFF: float = 0.05
GOV_MARGIN_TOLERANCE: float = 0.025          # v3.0: tightened from 0.05
GOV_S2C_TOLERANCE: float = 2.0               # v3.0: tightened from 3.0
NCI_ADEQUACY_FRACTION: float = 0.50
DDM_PAYOUT_FLAG: float = 0.95
TERMINAL_ROIC_GRID: tuple[float, ...] = (0.12, 0.15, 0.20, 0.25)
TERMINAL_ROIC_GRID_LABELS: tuple[str, ...] = ("12%", "15%", "20%", "25%", "WACC")
S2C_TARGET_BOUNDS: tuple[float, float] = (0.10, 20.0)
S2C_FADE_MAX_ITER: int = 8
S2C_FADE_TOL: float = 1e-9
MC_JUMP_PROB: float = 0.08
MC_RF_SD: float = 0.0030                     # sd of the risk-free-rate uncertainty added to the WACC / Ke draw
MC_DEFAULT_BETA_SE: float = 0.10             # used when the regression did not record a standard error
MC_CORRELATION_ORDER: tuple[str, ...] = ("growth", "margin", "wacc", "terminal_roic")
MC_CORRELATION: tuple[tuple[float, ...], ...] = (
    (1.00, 0.35, -0.20, 0.25),
    (0.35, 1.00, -0.15, 0.50),
    (-0.20, -0.15, 1.00, -0.25),
    (0.25, 0.50, -0.25, 1.00),
)
MC_PCT_ABOVE_LABEL: str = "% of trials above price (model-conditional)"
FOOTBALL_FIELD_KEYS: tuple[str, ...] = ("52_week_range", "gordon_dcf", "exit_multiple_dcf", "peer_comps_band",
                                        "ddm_value", "sotp_range")
SIGNOFF_STATUSES: tuple[str, ...] = ("REQUIRED", "REVIEW", "VERIFIED")
SIGNOFF_BY_REVIEW: dict[str, str] = {"HIGH": "REQUIRED", "MEDIUM": "REVIEW", "LOW": "VERIFIED"}
NCI_BASES: tuple[str, ...] = ("book", "market_value")
TORNADO_WACC_BPS: float = 0.0100
TORNADO_BETA: float = 0.15
TORNADO_GROWTH: float = 0.02
TORNADO_MARGIN: float = 0.02
TORNADO_G: float = 0.005
TORNADO_ROIC: tuple[float, float] = (0.15, 0.25)
TORNADO_HAIRCUT: tuple[float, float] = (0.0, 0.20)

# --- ----------------------------------------------------------------------------------------------------- #
TTM_SHOCK_THRESHOLD: float = 0.02            # |TTM EBIT margin - latest FY EBIT margin| above 200 bps = regime shift
TTM_SHOCK_TARGET_FLOOR: float = 0.02         # a post-shock target margin is never anchored below 2 %
TTM_SHOCK_TARGET_CAP: float = 0.60           # ... or above 60 % (same band as the historical default)
TTM_SHOCK_UPWARD_RETENTION: float = 0.50     # upward shift: only half of the jump is retained in the default target
MACRO_SOURCES: tuple[str, ...] = ("pinned", "partial_live", "live")
ROLL_FORWARD_BASES: tuple[str, ...] = ("fy_end", "interim_bs_date")
SHARE_BRIDGE_KEYS: tuple[str, ...] = ("basic_shares_cr", "esop_tsm_net_shares_cr", "warrants_convertibles_cr",
                                      "fully_diluted_shares_cr", "dilution_pct")
SHARE_GAP_TOL_REL: float = 0.05              # esop net within 5 % of (diluted - basic) = it already is the whole gap
SHARE_GAP_TOL_ABS_CR: float = 1e-4           # ... or within 10,000 shares
SHARE_RECONCILE_TOL: float = 1e-9            # relative tolerance of equity / fully diluted shares vs the reported price
LEASE_RECONCILE_TOL_CR: float = 0.5          # INR Cr tolerance of (debt + leases) vs the reported combined borrowings
DIVIDEND_COVERAGE_FLAG_PCT: float = 90.0     # annual dividends above 90 % of Year-1 FCFF are flagged (percent points)
SHARE_DILUTION_WARN_PCT: float = 5.0         # fully diluted count more than 5 % above basic is flagged (percent points)
DCF_CONFIDENCE_LEVELS: tuple[str, ...] = ("HIGH", "MEDIUM", "LOW")
DCF_CONF_MAX_PENALTY_HIGH: int = 1           # penalty points <= 1 -> HIGH
DCF_CONF_MAX_PENALTY_MEDIUM: int = 3         # penalty points <= 3 -> MEDIUM, otherwise LOW
DCF_CONF_MC_CV: float = 0.60                 # Monte Carlo std / |mean| above this costs one point
TV_SHARE_CONF_HIGH: float = 0.80             # terminal value above 80 % of EV costs two confidence points
TV_SHARE_CONF_MEDIUM: float = 0.70           # ... above 70 % one point
LIVE_GSEC_BOUNDS: tuple[float, float] = (0.03, 0.15)
LIVE_ERP_BOUNDS: tuple[float, float] = (0.02, 0.10)
LIVE_CRP_BOUNDS: tuple[float, float] = (0.0, 0.08)
LIVE_SPREAD_BOUNDS: tuple[float, float] = (0.0, 0.06)

_NAN: float = float("nan")


class TerminalValueError(ValueError):
    """Raised when a terminal value is mathematically undefined (e.g. WACC <= g)."""


# --------------------------------------------------------------------------- #
# Data contracts
# --------------------------------------------------------------------------- #
@dataclass
class DCFAssumptions:
    """All editable valuation inputs.  Rates are decimals; money is INR Cr.

    Build sensible, data-backed defaults with :func:`build_default_assumptions`;
    apply user edits with :func:`apply_user_overrides` so lineage is re-tagged
    ``"[USER OVERRIDE]"``.  Every field except ``assumption_lineage`` itself has
    a key in ``assumption_lineage`` (value is one of ``VALID_LINEAGE_TAGS``).

    Attributes:
        forecast_years: 5 or 10.
        india_10y_gsec: Indian 10Y G-Sec yield (includes sovereign default risk).
        sovereign_default_spread: India default spread (stripped to get clean Rf).
        mature_market_erp: Mature-market implied ERP.
        india_crp: India country risk premium.
        marginal_tax_rate: Marginal / terminal tax rate.
        beta_override: Levered beta override (highest priority) when > 0.  v2.2: ``0.0`` (the default; ``None`` is
            accepted as an alias) means AUTO / disabled, so it never hijacks the regression or bottom-up beta.
        use_bottom_up_beta: If True (and no override) re-lever the sector beta.
        bottom_up_unlevered_beta: Sector unlevered beta for the bottom-up path.
        initial_rev_growth: Year-1 revenue growth; fades linearly to
            ``terminal_growth`` in Year N.
        terminal_growth: Perpetual growth; must be <= clean risk-free rate.
        target_ebit_margin: Pre-tax operating margin reached at
            ``margin_convergence_year`` (linear path from last historical margin).
        margin_convergence_year: Year (1..N) by which the target margin is hit.
        sales_to_capital_ratio: Marginal revenue per rupee of reinvestment.
        terminal_roic: Return on NEW capital in perpetuity.  v2.1: ``None`` or ``0.0`` -> the faded
            competitive-advantage ROIC ``min(0.25, max(WACC, 0.5 WACC + 0.5 ROIC_N))`` where ``ROIC_N`` is the
            Year-N (explicit-period) ROIC; a value ``> 0`` is honoured as a user override.
        initial_tax_rate: Starting effective tax rate; converges linearly to
            ``marginal_tax_rate`` by Year N.
        mid_year_convention: Discount at t - 0.5 when True.
        terminal_method: ``"gordon"`` or ``"exit_multiple"`` (the *active* TV).
        exit_ev_ebitda_multiple: Exit EV/EBITDA used by the exit-multiple TV.
        employee_option_value_cr: Value of employee options deducted (INR Cr).
        model_override: ``None`` (route on ``company.archetype``) or one of
            ``"fcff" | "excess_return" | "normalized_fcff" | "convergence_fcff"``.
        terminal_roe: Excess Return terminal ROE; ``None`` -> Ke + ``terminal_roe_spread``.
        terminal_roe_spread: Moat spread over Ke used when ``terminal_roe`` is None.
        initial_roe: Excess Return Year-1 ROE; ``None`` -> terminal ROE.
        initial_payout_ratio: Year-1 dividend payout; ``None`` -> sustainable terminal payout.
        nol_opening_balance_cr: Opening net-operating-loss pool (INR Cr).
        use_nol_carryforward: v2.1 default True on every FCFF route: negative EBIT feeds an explicit NOL
            schedule and later positive EBIT is sheltered by it before the marginal rate applies.  ``False``
            restores the naive ``max(EBIT, 0) x tax`` of v1 / v2 (non-convergence routes).
        built_for_model: Model the model-specific defaults were initialised for.
        use_stub_period: Stub-period discounting from ``valuation_date``.  v2.1: the dataclass default is
            ``False``; :func:`build_default_assumptions` sets it ``True`` only when the company has
            quarter-aligned balance sheets (``not company.annual_only_balance_sheet``).  ``False`` reproduces
            the v1 whole-year timing exactly (plus FY-end -> valuation-date accretion for annual-only data).
        valuation_date: ISO date ``"YYYY-MM-DD"``; ``None`` -> today.
        esop_options_cr: ESOP options outstanding (Crores of options); diluted with the
            Treasury Stock Method.  Do not also deduct them via ``employee_option_value_cr``.
        esop_strike_price: Weighted-average ESOP strike (INR / share).
        non_operating_investments_cr: Non-operating investments ADDED to EV (INR Cr).
        preferred_stock_cr: Preferred stock SUBTRACTED in the bridge (INR Cr).
        unfunded_pension_cr: Unfunded pension liability SUBTRACTED in the bridge (INR Cr).
        operating_mode: ``"sales_to_capital"`` (default) or ``"bottom_up_ib"`` (FCFF routes).
        dso_days, dio_days, dpo_days: Working-capital days for ``bottom_up_ib``; ``None`` -> the company's
            measured historical days, else the sector benchmark (see ``_resolve_bottom_up_inputs``).
        minority_interest_override_cr: ``None`` -> the balance-sheet minority interest; a value (>= 0) replaces
            it in the EV-to-equity bridge (e.g. to adopt ``company.estimated_minority_interest_cr``).
        auto_estimate_nci: v2.2 (default True): when the balance-sheet minority interest is 0.0, no manual
            ``minority_interest_override_cr`` is set and ``company.estimated_minority_interest_cr > 0``, the estimate is
            deducted in the EV-to-equity bridge and tagged ``TAG_ESTIMATED_NCI``.  ``False`` skips it.
        accrete_fy_end_value: v2.1: when the balance sheet is annual-only and stubbing is off, accrete the
            FY-end equity value to ``valuation_date`` at ``(1 + Ke)^(1 - stub_fraction)`` less interim
            dividends.  ``False`` disables the accretion (pure FY-end value).
        maint_capex_pct_rev: Maintenance capex as a share of revenue; ``None`` -> history.
        growth_capex_pct_inc_rev: Growth capex per rupee of incremental revenue; ``None`` -> history.
        use_cash_adjusted_beta: v3.0 (default True): on FCFF routes, when (cash + non-operating investments) /
            (market cap + debt) > 5 %, the regression equity beta is converted to an operating beta
            ``beta / (1 - ratio)`` (denominator floored at 0.40) because cash / investments carry ~zero beta.
        esg_exclusion_premium_bps: v3.0 visible cost-of-equity surcharge (basis points, default 0) for excluded /
            sin sectors; reported in ``wacc_breakdown`` and added to Ke on every route.
        fade_s2c_to_terminal: v3.0 (default True): on FCFF routes ``sales_to_capital_ratio`` fades linearly over the
            second half of the explicit period to the terminal-implied ratio
            ``terminal_roic / max(target_ebit_margin x (1 - marginal_tax_rate), 1e-6)`` so Year N flows into the
            terminal value without a reinvestment cliff.
        nci_valuation_basis: ``"book"`` (default) or ``"market_value"`` (NCI = max(book, NCI profit x sector P/E)).
        non_op_investments_haircut_pct: Fraction (0-1) knocked off non-operating investments in the equity bridge.
        actual_interim_dividends_cr: Actual dividends paid between FY-end and the valuation date (INR Cr); replaces
            the pro-rata estimate in the accretion roll-forward when set.
        use_ttm_anchor: Project from trailing-twelve-month revenue / EBIT margin (when the company provides them)
            instead of the last fiscal year.
        segment_inputs: Optional ``[{name, revenue_cr, ebit_cr, sector, ev_ebitda_multiple}, ...]`` driving the SOTP
            cross-check and the EBIT-weighted bottom-up beta / ROIC.
        scenario_probabilities: ``None`` -> Bear 20 % / Base 50 % / Bull 20 % / Regulatory-Macro Shock 10 %.
        live_peer_multiples: Optional output of ``ingest.fetch_live_peer_multiples`` used for the football-field band.
        assumption_lineage: field name -> origin tag.
        ttm_shock_auto_triggered: True when :func:`build_default_assumptions` found
            ``abs(TTM EBIT margin - latest FY EBIT margin) > 0.02`` and switched ``use_ttm_anchor`` on by itself.
            Passing ``use_ttm_anchor`` through :func:`apply_user_overrides` clears it (the analyst owns the choice).
        ttm_shock_bps: signed margin shift in basis points (TTM minus latest FY) measured at build time.
        macro_as_of: ISO date of the macro snapshot behind the Rf / ERP inputs; ``None`` means the pinned
            ``damodaran_data.MACRO_DATA_AS_OF``.  Set by :func:`apply_live_macro` (never by a network call here).
        macro_source: ``"pinned"`` | ``"partial_live"`` | ``"live"``.
        warrants_convertibles_override_cr: analyst count of warrants / convertibles (Cr shares).  ``None`` uses
            ``company.warrants_convertibles_cr`` after the double-count guard of :func:`resolve_share_base`; a value
            is applied as given and never suppressed.
        lineage_notes: field name -> one-line human note (for example the TTM auto-trigger message).

    ``valuation_date`` accepts an ISO string or a ``datetime.date`` (pin it for deterministic golden tests); a date is
    stored as its ISO string so every downstream consumer keeps seeing a string.

    Stock-based compensation is a real cost: it stays inside EBIT / FCFF and is never
    added back; dilution from vested / outstanding options is handled once, via the
    Treasury Stock Method.
    """

    forecast_years: int = 10
    india_10y_gsec: float = float(DEFAULT_INDIA_10Y_GSEC)
    sovereign_default_spread: float = float(INDIA_MACRO_DEFAULTS["india_sovereign_default_spread"])
    mature_market_erp: float = float(INDIA_MACRO_DEFAULTS["mature_market_erp"])
    india_crp: float = float(INDIA_MACRO_DEFAULTS["india_country_risk_premium"])
    marginal_tax_rate: float = float(INDIA_MACRO_DEFAULTS["marginal_corporate_tax_rate"])
    beta_override: float = 0.0
    use_bottom_up_beta: bool = False
    bottom_up_unlevered_beta: float = 0.85
    initial_rev_growth: float = 0.10
    terminal_growth: float = DEFAULT_TERMINAL_GROWTH
    target_ebit_margin: float = 0.15
    margin_convergence_year: int = 5
    sales_to_capital_ratio: float = 1.5
    terminal_roic: float | None = None
    initial_tax_rate: float = float(INDIA_MACRO_DEFAULTS["marginal_corporate_tax_rate"])
    mid_year_convention: bool = True
    terminal_method: str = "gordon"
    exit_ev_ebitda_multiple: float = 12.0
    employee_option_value_cr: float = 0.0
    model_override: str | None = None
    terminal_roe: float | None = None
    terminal_roe_spread: float = 0.03
    initial_roe: float | None = None
    initial_payout_ratio: float | None = None
    nol_opening_balance_cr: float = 0.0
    use_nol_carryforward: bool = True
    built_for_model: str = "fcff"
    use_stub_period: bool = False
    valuation_date: str | dt.date | None = None
    esop_options_cr: float = 0.0
    esop_strike_price: float = 0.0
    non_operating_investments_cr: float = 0.0
    preferred_stock_cr: float = 0.0
    unfunded_pension_cr: float = 0.0
    operating_mode: str = "sales_to_capital"
    dso_days: float | None = None
    dio_days: float | None = None
    dpo_days: float | None = None
    maint_capex_pct_rev: float | None = None
    growth_capex_pct_inc_rev: float | None = None
    minority_interest_override_cr: float | None = None
    auto_estimate_nci: bool = True
    accrete_fy_end_value: bool = True
    # --- v3.0 ----------------------------------------------------------------------------------- #
    use_cash_adjusted_beta: bool = True
    esg_exclusion_premium_bps: float = 0.0
    fade_s2c_to_terminal: bool = True
    nci_valuation_basis: str = "book"
    non_op_investments_haircut_pct: float = 0.0
    actual_interim_dividends_cr: float | None = None
    use_ttm_anchor: bool = False
    segment_inputs: list[dict] | None = None
    scenario_probabilities: dict[str, float] | None = None
    live_peer_multiples: dict | None = None
    assumption_lineage: dict[str, str] = field(default_factory=dict)
    # --- ---------------------------------------------------------------------------------- #
    ttm_shock_auto_triggered: bool = False
    ttm_shock_bps: float = 0.0
    macro_as_of: str | dt.date | None = None
    macro_source: str = "pinned"
    warrants_convertibles_override_cr: float | None = None
    lineage_notes: dict[str, str] = field(default_factory=dict)

    def __post_init__(self) -> None:
        """v2.2: ``beta_override`` of ``None`` / NaN is normalised to ``0.0`` (= auto).

: ``valuation_date`` / ``macro_as_of`` given as a ``date`` or ``datetime`` become ISO strings.
        """
        value = self.beta_override
        if value is None or (isinstance(value, float) and math.isnan(value)):
            self.beta_override = 0.0
        if isinstance(self.valuation_date, dt.datetime):
            self.valuation_date = self.valuation_date.date().isoformat()
        elif isinstance(self.valuation_date, dt.date):
            self.valuation_date = self.valuation_date.isoformat()
        if isinstance(self.macro_as_of, dt.datetime):
            self.macro_as_of = self.macro_as_of.date().isoformat()
        elif isinstance(self.macro_as_of, dt.date):
            self.macro_as_of = self.macro_as_of.isoformat()

    @property
    def beta_override_active(self) -> bool:
        """True only for an explicit analyst beta (> 0); ``0.0`` means auto (regression / bottom-up)."""
        return float(self.beta_override) > 0.0

    @property
    def macro_as_of_date(self) -> dt.date:
        """Date of the macro snapshot in force: ``macro_as_of`` when set, else ``MACRO_DATA_AS_OF``."""
        return _parse_valuation_date(self.macro_as_of) if self.macro_as_of else MACRO_DATA_AS_OF

    @property
    def effective_stub_fraction(self) -> float:
        """Stub fraction actually applied: the FY remainder, or ``1.0`` when stubbing is off."""
        return compute_stub_fraction(self.valuation_date) if self.use_stub_period else 1.0

    @property
    def clean_rf(self) -> float:
        """Clean INR risk-free rate = G-Sec yield - sovereign default spread."""
        return compute_clean_risk_free_rate(self.india_10y_gsec, self.sovereign_default_spread)

    @property
    def total_india_erp(self) -> float:
        """Total equity risk premium = mature ERP + India CRP."""
        return self.mature_market_erp + self.india_crp

    def validate(self) -> None:
        """Raise ``ValueError`` on structurally invalid inputs."""
        if self.forecast_years not in (5, 10):
            raise ValueError("forecast_years must be 5 or 10.")
        if not 1 <= int(self.margin_convergence_year) <= self.forecast_years:
            raise ValueError("margin_convergence_year must be within 1..forecast_years.")
        if self.terminal_method not in ("gordon", "exit_multiple"):
            raise ValueError("terminal_method must be 'gordon' or 'exit_multiple'.")
        if self.sales_to_capital_ratio <= 0:
            raise ValueError("sales_to_capital_ratio must be > 0.")
        if self.exit_ev_ebitda_multiple <= 0:
            raise ValueError("exit_ev_ebitda_multiple must be > 0.")
        if self.beta_override < 0:
            raise ValueError("beta_override must be >= 0 (0.0 = auto / disabled; > 0 = analyst override).")
        if not 0.0 <= self.marginal_tax_rate < 1.0 or not 0.0 <= self.initial_tax_rate < 1.0:
            raise ValueError("tax rates must lie in [0, 1).")
        if self.terminal_roic is not None and self.terminal_roic < 0:
            raise ValueError("terminal_roic must be >= 0 when provided (None / 0.0 -> faded ROIC).")
        if self.minority_interest_override_cr is not None and self.minority_interest_override_cr < 0:
            raise ValueError("minority_interest_override_cr must be >= 0 when provided.")
        if self.employee_option_value_cr < 0:
            raise ValueError("employee_option_value_cr must be >= 0.")
        if self.model_override is not None and self.model_override not in MODEL_TYPES:
            raise ValueError(f"model_override must be None or one of {MODEL_TYPES}.")
        if self.built_for_model not in MODEL_TYPES:
            raise ValueError(f"built_for_model must be one of {MODEL_TYPES}.")
        if self.terminal_roe is not None and self.terminal_roe <= 0:
            raise ValueError("terminal_roe must be > 0 when provided.")
        if self.initial_payout_ratio is not None and not 0.0 <= self.initial_payout_ratio <= 1.0:
            raise ValueError("initial_payout_ratio must lie in [0, 1].")
        if self.nol_opening_balance_cr < 0:
            raise ValueError("nol_opening_balance_cr must be >= 0.")
        if self.valuation_date is not None:
            _parse_valuation_date(self.valuation_date)      # raises ValueError when malformed
        for name in ("esop_options_cr", "esop_strike_price", "non_operating_investments_cr",
                     "preferred_stock_cr", "unfunded_pension_cr"):
            if getattr(self, name) < 0:
                raise ValueError(f"{name} must be >= 0.")
        if self.operating_mode not in OPERATING_MODES:
            raise ValueError(f"operating_mode must be one of {OPERATING_MODES}.")
        for name in ("dso_days", "dio_days", "dpo_days", "maint_capex_pct_rev",
                     "growth_capex_pct_inc_rev"):
            value = getattr(self, name)
            if value is not None and value < 0:
                raise ValueError(f"{name} must be >= 0 when provided.")
        if self.nci_valuation_basis not in NCI_BASES:
            raise ValueError(f"nci_valuation_basis must be one of {NCI_BASES}.")
        if not 0.0 <= float(self.non_op_investments_haircut_pct) < 1.0:
            raise ValueError("non_op_investments_haircut_pct must lie in [0, 1).")
        if float(self.esg_exclusion_premium_bps) < 0.0 or not math.isfinite(float(self.esg_exclusion_premium_bps)):
            raise ValueError("esg_exclusion_premium_bps must be a finite number >= 0.")
        if self.actual_interim_dividends_cr is not None and float(self.actual_interim_dividends_cr) < 0:
            raise ValueError("actual_interim_dividends_cr must be >= 0 when provided.")
        if self.segment_inputs is not None:
            _validate_segment_inputs(self.segment_inputs)
        if self.scenario_probabilities is not None:
            probs = self.scenario_probabilities
            if set(probs) != set(SCENARIO_NAMES) or any(float(v) < 0.0 for v in probs.values()) \
                    or abs(sum(float(v) for v in probs.values()) - 1.0) > 1e-6:
                raise ValueError(f"scenario_probabilities must name exactly {SCENARIO_NAMES}, be >= 0 and sum to 1.")
        if self.macro_as_of is not None:
            _parse_valuation_date(self.macro_as_of)          # raises ValueError when malformed
        if self.macro_source not in MACRO_SOURCES:
            raise ValueError(f"macro_source must be one of {MACRO_SOURCES}.")
        if self.warrants_convertibles_override_cr is not None and (
                not math.isfinite(float(self.warrants_convertibles_override_cr))
                or float(self.warrants_convertibles_override_cr) < 0.0):
            raise ValueError("warrants_convertibles_override_cr must be a finite number >= 0 when provided.")
        if not math.isfinite(float(self.ttm_shock_bps)):
            raise ValueError("ttm_shock_bps must be finite.")


_SEGMENT_KEYS: tuple[str, ...] = ("name", "revenue_cr", "ebit_cr", "sector", "ev_ebitda_multiple")


def _validate_segment_inputs(segments: list[dict]) -> None:
    """Raise ``ValueError`` unless ``segments`` is a non-empty list of well-formed segment dicts."""
    if not isinstance(segments, (list, tuple)) or not segments:
        raise ValueError("segment_inputs must be a non-empty list of dicts (or None).")
    for i, seg in enumerate(segments):
        if not isinstance(seg, dict):
            raise ValueError(f"segment_inputs[{i}] must be a dict.")
        missing = [k for k in ("name", "revenue_cr", "ebit_cr", "sector") if k not in seg]
        if missing:
            raise ValueError(f"segment_inputs[{i}] is missing {missing}; expected keys {_SEGMENT_KEYS}.")
        for key in ("revenue_cr", "ebit_cr"):
            if not math.isfinite(float(seg[key])):
                raise ValueError(f"segment_inputs[{i}]['{key}'] must be finite.")
        mult = seg.get("ev_ebitda_multiple")
        if mult is not None and (not math.isfinite(float(mult)) or float(mult) <= 0.0):
            raise ValueError(f"segment_inputs[{i}]['ev_ebitda_multiple'] must be > 0 when provided.")


@dataclass
class DCFResult:
    """Complete structured output of :func:`run_dcf_valuation`.

    Attributes:
        company: Input ``CompanyFinancials``.
        assumptions: Assumptions actually used.
        wacc_breakdown: dict with keys ``rf, erp_india, levered_beta,
            cost_of_equity, icr, synthetic_rating, company_default_spread,
            pretax_cost_of_debt, aftertax_cost_of_debt, market_value_debt_cr,
            market_value_equity_cr, weight_equity, weight_debt, wacc`` plus
            extras ``sovereign_default_spread, beta_source, unlevered_beta,
            rating_tier, icr_used, tax_rate, beta_source_code`` (v2.1 strict enum:
            ``user_override`` | ``bottom_up_fallback`` | ``nse_regression_2y``).
        projection_df: index ``"Year 1".."Year N"`` + ``"Terminal"``; columns
            ``rev_growth, revenue, ebit_margin, ebit, tax_rate, nopat,
            reinvestment, fcff, discount_factor, pv_fcff, invested_capital,
            roic``.  ``roic`` = NOPAT / beginning invested capital (average
            return on existing capital).  The ``"Terminal"`` row is the
            normalised Year N+1 cash flow; its ``pv_fcff`` is NaN (the PV of the
            terminal value lives in ``terminal_value_breakdown``) and its
            ``discount_factor`` is the factor applied to the Gordon TV.
            ``df.attrs`` holds ``base_revenue, base_ebit_margin,
            base_invested_capital, base_tax_rate, wacc``.
        terminal_value_breakdown: see :func:`compute_terminal_value`.
        equity_bridge: see :func:`compute_equity_bridge`.
        sensitivity_wacc_vs_g: 5x5 INR/share grid; index = WACC, columns =
            terminal growth (decimals).  Undefined cells (WACC <= g) are NaN.
        sensitivity_margin_vs_growth: 5x5 INR/share grid; index = target EBIT
            margin, columns = initial revenue growth (decimals).
        scenarios: ``{"Bear"|"Base"|"Bull": {intrinsic_price, enterprise_value,
            equity_value, upside_pct, wacc, drivers, deltas}}``.
        audit_checks: list of ``{check_name, status, detail, rule_reference}``.
        glass_box_audit: stage -> ``{title, latex, substituted_math,
            function_name, lineage_tags}`` (+ extra ``function_names`` list)
            for stages ``wacc, reinvestment, explicit_fcff, terminal_value,
            equity_bridge``.
        notes: Engine notes (non-fatal modelling remarks).
        model_type: ``"fcff" | "excess_return" | "normalized_fcff" | "convergence_fcff"``.
        routing_reason: Why that model was chosen (archetype evidence or manual override).
        reverse_dcf: Market-implied expectations (see :func:`compute_reverse_dcf`) or ``None``.
        monte_carlo: Monte Carlo distribution (see :func:`run_monte_carlo`) or ``None``.
        forward_target_price_12m: ``intrinsic x (1 + Ke) - expected_dps_next_12m`` (INR / share).
        expected_dps_next_12m: Dividend per share expected over the next 12 months (INR).
        stub_fraction: Stub fraction applied to Year 1 (``1.0`` when stubbing is off).
        accretion_factor: ``(1 + Ke)^(1 - stub_fraction)`` applied to the FY-end equity value (``1.0`` unless
            the balance sheet is annual-only and stubbing is off).
        interim_dividends_deducted: Pro-rata dividends (INR Cr) paid between FY-end and ``valuation_date`` that
            are deducted after accretion.
        temporal_alignment: ``"stub_period"`` | ``"annual_accreted"`` | ``"whole_year"``.
        nol_schedule: Year-by-year ``nol_balance_start, nol_added, nol_utilised, taxable_ebit, nol_balance``
            (FCFF routes; ``None`` for Excess Return).
        assumption_audit_notes: Number-backed analyst judgment queue from
            :func:`build_assumption_audit_notes` (HIGH -> MEDIUM -> LOW); v3.0 adds ``signoff_status``
            (``REQUIRED`` | ``REVIEW`` | ``VERIFIED``) to EVERY row.
        terminal_roic_sensitivity: v3.0 intrinsic price at terminal ROIC 12 % / 15 % / 20 % / 25 % / WACC
            (keys ``"12%", "15%", "20%", "25%", "WACC"``; FCFF routes, empty on Excess Return).
        sensitivity_wacc_vs_roic: v3.0 5x5 INR/share grid, index = WACC, columns = terminal ROIC (same five labels);
            Ke flexes with the WACC shift.
        tornado_sensitivity: v3.0 one-way low / high impact per driver (see :func:`compute_tornado_sensitivity`).
        probability_weighted_price: v3.0 sum of probability x scenario price (Bear / Base / Bull / Regulatory-Macro).
        ddm_crosscheck: v3.0 Gordon DDM cross-check (``None`` when no dividends are paid).
        sotp_summary: v3.0 generic SOTP cross-check (``None`` without ``segment_inputs``).
        football_field_ranges: v3.0 per-share valuation ranges keyed by ``FOOTBALL_FIELD_KEYS``.
        historical_summary: v3.0 cleaned historical medians and the single sales-to-capital lineage shared by
            Historical Data and Assumptions & Drivers (see :func:`compute_cleaned_history_stats`).
        latest_actual_growth: v3.0 latest actual revenue growth (FY YoY, or the true year-on-year TTM growth when
            ``use_ttm_anchor``) used by the growth governance check and the reverse-DCF wording.

 additions (all deterministic, all with safe defaults):
        valuation_date_used: ISO date the run actually used (a pinned date, or today frozen at the start of the run).
        valuation_balance_sheet: snapshot of ``company.valuation_balance_sheet()`` plus ``debt_incl_leases_cr``,
            ``net_debt_ex_leases_cr`` and reconciliation flags (see :func:`resolve_valuation_balance_sheet`).
        roll_forward_anchor_date: ISO date the equity roll-forward clock starts from: the interim balance-sheet date
            when ``valuation_balance_sheet["anchor"] == "interim"``, else the fiscal year-end.
        roll_forward_basis: ``"interim_bs_date"`` | ``"fy_end"``;  roll_forward_years / roll_forward_active: the
            accretion exponent actually applied and whether the roll-forward ran at all.
        ttm_shock_auto_triggered / ttm_shock_bps: copied from the assumptions.
        share_bridge: ``{basic_shares_cr, esop_tsm_net_shares_cr, warrants_convertibles_cr, fully_diluted_shares_cr,
            dilution_pct}`` (dilution_pct in percent points); ``share_bridge_detail`` explains the sources.
        ev_to_sales, rule_of_40_pct, cash_runway_months, dcf_confidence, ev_to_invested_capital,
        dividend_to_y1_fcff_pct (percent points), dividend_coverage_flag, archetype_metrics: see
            :func:`compute_archetype_metrics`.
        macro_as_of / macro_source: macro snapshot date and provenance behind Rf / ERP.
        ttm_rev_growth_yoy: true year-on-year TTM revenue growth as a decimal (``TTM / prior-year TTM - 1``, else latest
            quarter versus the same quarter a year earlier; ``None`` when neither pair exists).  Never an annualised
            6-month figure.  ttm_interest_cr: TTM finance cost in INR Cr (the interest figure the TTM anchor feeds to
            the WACC interest-coverage ratio when active; the company's TTM interest otherwise; ``None`` if unavailable).

    Excess Return results (``model_type == "excess_return"``) reuse the same
    fields: ``projection_df`` holds the residual-income schedule (columns
    ``roe, payout_ratio, bv_start, net_income, equity_charge, excess_return,
    discount_factor, pv_excess_return, dividends, retained_earnings, bv_end,
    book_growth`` + ``"Terminal"`` row), ``sensitivity_wacc_vs_g`` is the
    Ke-vs-terminal-growth grid, ``sensitivity_margin_vs_growth`` is the
    terminal-ROE-vs-initial-ROE grid, and ``equity_bridge`` has
    ``bridge_type == "equity_direct"`` with ``book_value_equity``,
    ``pv_excess_returns`` and ``pv_terminal_excess_return`` next to the
    FCFF-compatible keys (``enterprise_value`` and the ``less_*`` / ``plus_cash``
    entries are ``0.0``: nothing is deducted).
    """

    company: CompanyFinancials
    assumptions: DCFAssumptions
    wacc_breakdown: dict
    projection_df: pd.DataFrame
    terminal_value_breakdown: dict
    equity_bridge: dict
    sensitivity_wacc_vs_g: pd.DataFrame
    sensitivity_margin_vs_growth: pd.DataFrame
    scenarios: dict
    audit_checks: list[dict]
    glass_box_audit: dict[str, dict]
    notes: list[str] = field(default_factory=list)
    model_type: str = "fcff"
    routing_reason: str = ""
    reverse_dcf: dict | None = None
    monte_carlo: dict | None = None
    forward_target_price_12m: float = _NAN
    expected_dps_next_12m: float = 0.0
    stub_fraction: float = 1.0
    # --- v2.1 ----------------------------------------------------------------------------------- #
    accretion_factor: float = 1.0
    interim_dividends_deducted: float = 0.0
    temporal_alignment: str = "whole_year"
    nol_schedule: pd.DataFrame | None = None
    assumption_audit_notes: list[dict] = field(default_factory=list)
    # --- v3.0 ----------------------------------------------------------------------------------- #
    terminal_roic_sensitivity: dict[str, float] = field(default_factory=dict)
    sensitivity_wacc_vs_roic: pd.DataFrame | None = None
    tornado_sensitivity: list[dict] = field(default_factory=list)
    probability_weighted_price: float = _NAN
    ddm_crosscheck: dict | None = None
    sotp_summary: dict | None = None
    football_field_ranges: dict = field(default_factory=dict)
    historical_summary: dict = field(default_factory=dict)
    latest_actual_growth: float = _NAN
    # --- ---------------------------------------------------------------------------------- #
    valuation_date_used: str = ""
    valuation_balance_sheet: dict = field(default_factory=dict)
    roll_forward_anchor_date: str | None = None
    roll_forward_basis: str = "fy_end"
    roll_forward_years: float = 0.0
    roll_forward_active: bool = False
    ttm_shock_auto_triggered: bool = False
    ttm_shock_bps: float = 0.0
    share_bridge: dict[str, float] = field(default_factory=dict)
    share_bridge_detail: dict = field(default_factory=dict)
    ev_to_sales: float | None = None
    rule_of_40_pct: float | None = None
    cash_runway_months: float | None = None
    dcf_confidence: str = "LOW"
    ev_to_invested_capital: float | None = None
    dividend_to_y1_fcff_pct: float | None = None
    dividend_coverage_flag: bool = False
    archetype_metrics: dict = field(default_factory=dict)
    macro_as_of: str = ""
    macro_source: str = "pinned"
    # --- ---------------------------------------------------------------------------------- #
    anchor_figures: dict = field(default_factory=dict)      # compute_anchor_figures: TTM-or-FY EBITDA / EBIT / EPS / interest
    # Excel-sync inputs, stored explicitly so spreadsheet formulas reproduce the Python figures to the second decimal
    ttm_rev_growth_yoy: float | None = None   # TRUE YoY TTM revenue growth (decimal); never an annualised partial period
    ttm_interest_cr: float | None = None      # TTM finance cost / interest (INR Cr) behind the WACC interest-coverage ratio

    @property
    def audit_status(self) -> str:
        """Overall audit status: ``FAIL`` if any check fails, ``WARN`` if any warns, else ``PASS``."""
        return summarize_audit_status(self.audit_checks)


# --------------------------------------------------------------------------- #
# v2.1 pure helpers: sector label, faded terminal ROIC, temporal alignment
# --------------------------------------------------------------------------- #
def _sector_label(company: CompanyFinancials) -> str:
    """Canonical sector key for benchmarks: the industry when it resolves granularly, else the sector."""
    return resolve_sector_label(str(company.sector), str(getattr(company, "industry", "") or ""))


def compute_faded_terminal_roic(wacc: float, roic_year_n: float, cap: float = TERMINAL_ROIC_CAP,
                                fade_weight: float = TERMINAL_ROIC_FADE_WEIGHT) -> float:
    """Faded competitive-advantage terminal ROIC (kills the ``terminal_roic = WACC`` cliff).

        terminal_roic = min(cap, max(WACC, w x WACC + (1 - w) x ROIC_N)),   w = 0.5, cap = 25 %

    ``ROIC_N`` is the Year-N ROIC of the explicit period.  A non-finite ``ROIC_N`` (capital <= 0) falls back
    to WACC.  Because ``terminal_roic > WACC`` whenever ``ROIC_N > WACC``, the ``(WACC - g)`` term no longer
    cancels algebraically out of the Gordon terminal value.
    """
    base = wacc if not np.isfinite(roic_year_n) else fade_weight * wacc + (1.0 - fade_weight) * float(roic_year_n)
    return float(min(cap, max(wacc, base)))


def resolve_terminal_roic(user_value: float | None, wacc: float, roic_year_n: float) -> tuple[float, str]:
    """``(terminal_roic, source)``: a user value ``> 0`` wins; ``None`` / ``0.0`` -> the faded formula."""
    if user_value is not None and float(user_value) > 0.0:
        return float(user_value), "user_override"
    return compute_faded_terminal_roic(wacc, roic_year_n), "faded_competitive_advantage"


def _safe_date(value: Any) -> dt.date | None:
    """Parse an ISO date (or date / datetime); ``None`` for blank or unreadable input (never raises)."""
    if value is None or value == "":
        return None
    try:
        return _parse_valuation_date(value)
    except (ValueError, TypeError):
        return None


def _fy_end_date(company: CompanyFinancials) -> dt.date | None:
    """31 March that closes the latest fiscal year label (``"FY26"`` or ``"FY2026"`` -> 2026-03-31); ``None`` if unreadable."""
    try:
        digits = re.findall(r"\d+", str(company.historical_years[-1]))
        if not digits:
            return None
        number = int(digits[-1])
        return dt.date(number if number >= 1000 else 2000 + number, 3, 31)
    except (ValueError, IndexError, TypeError):
        return None


def _fy_balance_sheet_labels(company: CompanyFinancials) -> tuple[str | None, str]:
    """``(ISO date, "FY Annual (31 Mar 2026)")`` of the fiscal year-end balance sheet (display label, never an enum)."""
    end = _fy_end_date(company)
    if end is None:
        return None, "FY Annual"
    return end.isoformat(), f"FY Annual ({end.day} {end.strftime('%b %Y')})"


def resolve_valuation_balance_sheet(company: CompanyFinancials) -> dict:
    """Valuation-date balances (INR Cr) read from ``company.valuation_balance_sheet()`` (single source of truth).

    Keys returned by ingest: ``anchor`` (``"interim"`` | ``"fy_annual"``), ``bs_date``, ``fiscal_year``,
    ``total_debt_cr`` (ex-leases), ``lease_liabilities_cr``, ``total_borrowings_incl_leases_cr``, ``cash_cr``,
    ``investments_cr``, ``equity_cr``, ``minority_interest_cr``.  This function adds ``debt_incl_leases_cr`` (debt +
    leases, the ONE figure used for the EV-to-equity bridge and the WACC capital structure, so Ind AS 116 leases are
    deducted exactly once), ``net_debt_ex_leases_cr`` (debt - cash), ``net_debt_incl_leases_cr``,
    ``borrowings_reconcile_gap_cr`` / ``borrowings_reconcile`` (debt + leases versus the reported combined
    borrowings), ``is_interim`` and the two ingest lease flags.  A duck-typed company without the ingest helper falls
    back to the latest fiscal-year balances.  Pure, offline, never mutates ``historical_df``.
    """
    method = getattr(company, "valuation_balance_sheet", None)
    if callable(method):
        raw = dict(method())
    else:
        last = company.historical_df.iloc[-1]
        debt, lease = float(last["total_debt"]), float(last["lease_liabilities"])
        raw = {"anchor": "fy_annual", "bs_date": None, "fiscal_year": str(company.historical_years[-1]),
               "balance_sheet_date": _fy_balance_sheet_labels(company)[0],
               "balance_sheet_basis": _fy_balance_sheet_labels(company)[1],
               "total_debt_cr": debt, "lease_liabilities_cr": lease, "total_borrowings_incl_leases_cr": debt + lease,
               "cash_cr": float(last["cash_and_equivalents"]),
               "investments_cr": float(getattr(company, "non_operating_investments_cr", 0.0) or 0.0),
               "equity_cr": float(last["total_equity"]), "minority_interest_cr": float(last["minority_interest"])}
    out: dict[str, Any] = dict(raw)
    for key in ("total_debt_cr", "lease_liabilities_cr", "total_borrowings_incl_leases_cr", "cash_cr",
                "investments_cr", "equity_cr", "minority_interest_cr"):
        out[key] = float(raw[key])
    out["anchor"] = str(raw.get("anchor", "fy_annual"))
    out["is_interim"] = out["anchor"] == "interim"
    out["debt_incl_leases_cr"] = out["total_debt_cr"] + out["lease_liabilities_cr"]
    out["net_debt_ex_leases_cr"] = out["total_debt_cr"] - out["cash_cr"]
    out["net_debt_incl_leases_cr"] = out["debt_incl_leases_cr"] - out["cash_cr"]
    gap = out["debt_incl_leases_cr"] - out["total_borrowings_incl_leases_cr"]
    out["borrowings_reconcile_gap_cr"] = float(gap)
    out["borrowings_reconcile"] = bool(abs(gap) <= LEASE_RECONCILE_TOL_CR)
    out["lease_deducted_from_borrowings"] = bool(getattr(company, "lease_deducted_from_borrowings", False))
    out["lease_exceeds_borrowings"] = bool(getattr(company, "lease_exceeds_borrowings", False))
    return out


def compute_roll_forward(company: CompanyFinancials, assumptions: DCFAssumptions, *,
                         fy_clock: bool = False) -> dict:
    """Equity roll-forward clock from the balance-sheet anchor to ``valuation_date`` (interim-safe).

    The anchor is ``vbs["bs_date"]`` when :func:`resolve_valuation_balance_sheet` reports ``anchor == "interim"``,
    so the months between the fiscal year-end and the interim balance-sheet date, which the interim cash and debt
    already reflect, are never accreted a second time.  Otherwise it is the fiscal year-end (31 March) and the v3.0
    exponent ``1 - stub_fraction`` applies unchanged.  ``fy_clock=True`` forces the fiscal year-end anchor (the Excess
    Return route starts from FY-end book value, so an interim clock there would double-count H1 earnings).

    The roll-forward only runs when the balance sheet is annual-only, stubbing is off and
    ``accrete_fy_end_value`` is True (v2.1 rule); with stub-period discounting the valuation date itself is the clock.

    Returns:
        ``{anchor_date (ISO | None), basis ("interim_bs_date" | "fy_end"), years, interim_dividends_cr, active,
        rule_active, valuation_date, bs_anchor, interim_dividends_basis}``.  ``interim_dividends_cr`` is the analyst's
        actual dividends (``actual_interim_dividends_cr``, covering the period since the anchor date; an explicit ``0.0``
        is honoured when no ex-dividend date fell in the window) or, when it is ``None``, the latest annual dividends
        pro-rated over ``years``.  ``interim_dividends_basis`` is ``"actual_override"`` | ``"pro_rata"`` | ``"none"``.
    """
    vbs = resolve_valuation_balance_sheet(company)
    val_date = _parse_valuation_date(assumptions.valuation_date)
    bs_date = _safe_date(vbs.get("bs_date")) if vbs["anchor"] == "interim" else None
    use_interim = bs_date is not None and not fy_clock
    anchor_date = bs_date if use_interim else _fy_end_date(company)
    rule_active = ((not assumptions.use_stub_period) and bool(assumptions.accrete_fy_end_value)
                   and bool(company.annual_only_balance_sheet))
    years, dividends = 0.0, 0.0
    dividends_basis = "none"
    if rule_active:
        if use_interim:
            years = float(min(max((val_date - bs_date).days / 365.0, 0.0), 1.0))
        else:
            years = float(1.0 - compute_stub_fraction(assumptions.valuation_date))     # the v3.0 FY-end clock
        if assumptions.actual_interim_dividends_cr is not None:      # v3.0: ACTUAL dividends beat the pro-rata estimate
            dividends = float(max(float(assumptions.actual_interim_dividends_cr), 0.0))
            dividends_basis = "actual_override"       # 0.0 is honoured: no ex-dividend date fell in the window
        else:
            dividends = float(max(float(company.historical_df["dividends_paid"].iloc[-1]), 0.0) * years)
            dividends_basis = "pro_rata"
    ttm_on = ttm_anchor_active(company, assumptions)
    ttm_end = _safe_date(getattr(company, "ttm_period_end", None)) if ttm_on else None
    #: the clock is ALWAYS balance_sheet_date -> valuation_date (e.g. 30 Sep -> 16 Dec = 0.211 y, not 31 Mar = 0.712 y)
    # when an interim balance sheet is ingested; ``ttm_bs_aligned`` flags a TTM P&L paired with a stale FY balance sheet.
    ttm_bs_aligned = bool(use_interim and ttm_end is not None and abs((ttm_end - bs_date).days) <= 45)
    return {"anchor_date": anchor_date.isoformat() if anchor_date else None,
            "basis": "interim_bs_date" if use_interim else "fy_end", "years": years,
            "interim_dividends_cr": dividends, "interim_dividends_basis": dividends_basis,
            "active": bool(rule_active and years > 0.0),
            "rule_active": bool(rule_active), "valuation_date": val_date.isoformat(), "bs_anchor": vbs["anchor"],
            "balance_sheet_date": vbs.get("balance_sheet_date") or (anchor_date.isoformat() if anchor_date else None),
            "balance_sheet_basis": str(vbs.get("balance_sheet_basis") or ""),
            "ttm_anchor_active": bool(ttm_on), "ttm_bs_aligned": ttm_bs_aligned,
            "clock_label": (f"{anchor_date.isoformat()} -> {val_date.isoformat()}" if anchor_date else "")}


def compute_accretion_params(company: CompanyFinancials, assumptions: DCFAssumptions, *,
                             fy_clock: bool = False) -> tuple[float, float]:
    """``(accretion_years, interim_dividends_cr)`` for the balance-sheet-date -> valuation-date roll-forward.

    Active only when the balance sheet is annual-only (``company.annual_only_balance_sheet``), stubbing is off and
    ``assumptions.accrete_fy_end_value`` is True; ``(0.0, 0.0)`` otherwise.: the clock starts at the interim
    balance-sheet date when ``company.valuation_balance_sheet()`` is interim-anchored (see :func:`compute_roll_forward`),
    else at the fiscal year-end with ``accretion_years = 1 - stub_fraction`` exactly as in v3.0.  Interim dividends are
    the analyst's actual figure or the latest annual dividends x the elapsed share.
    """
    rf = compute_roll_forward(company, assumptions, fy_clock=fy_clock)
    return float(rf["years"]), float(rf["interim_dividends_cr"])


def resolve_share_base(company: CompanyFinancials, assumptions: DCFAssumptions) -> dict:
    """Pre-TSM share base built strictly from ``basic_shares_cr`` (denominator audit; no double dilution).

    * ``basic_shares_cr``: ``company.basic_shares_cr`` (falls back to ``diluted_shares_cr`` when absent).
    * ESOP: when the analyst entered ``esop_options_cr`` the engine's own Treasury Stock Method owns the dilution and
      the ingest estimate (``company.esop_tsm_net_shares_cr``) is dropped; otherwise the ingest net shares are used.
    * Warrants / convertibles: ``warrants_convertibles_override_cr`` when set; else the larger of
      ``company.warrants_convertibles_cr`` and the residual ``diluted - basic - esop_net`` that the diluted count
      already embeds.  When ``esop_tsm_net_shares_cr`` already equals ``diluted - basic`` (within 5 %) the diluted
      count has no further dilution and a company warrants figure is suppressed rather than added twice.
    The pre-TSM base is ``basic + ingest ESOP applied + warrants applied``; the engine TSM then runs on top of it.
    With ``diluted == basic`` and no dilution inputs this equals ``company.diluted_shares_cr`` exactly (v3.0).
    """
    diluted = float(company.diluted_shares_cr or 0.0)
    basic = float(getattr(company, "basic_shares_cr", 0.0) or 0.0)
    if basic <= 0.0:
        basic = diluted
    ingest_esop = max(float(getattr(company, "esop_tsm_net_shares_cr", 0.0) or 0.0), 0.0)
    warrants_in = max(float(getattr(company, "warrants_convertibles_cr", 0.0) or 0.0), 0.0)
    gap = max(diluted - basic, 0.0)
    engine_tsm = float(assumptions.esop_options_cr) > 0.0
    if engine_tsm:
        esop_source, ingest_applied = "assumptions_tsm", 0.0
    elif ingest_esop > 0.0:
        esop_source, ingest_applied = "ingest_diluted_minus_basic", ingest_esop
    else:
        esop_source, ingest_applied = "none", 0.0
    tol = max(SHARE_GAP_TOL_ABS_CR, SHARE_GAP_TOL_REL * max(gap, ingest_esop))
    gap_is_esop = ingest_applied > 0.0 and gap > 0.0 and abs(ingest_applied - gap) <= tol
    residual = 0.0 if (engine_tsm or gap_is_esop) else max(gap - ingest_applied, 0.0)
    suppressed = False
    override = assumptions.warrants_convertibles_override_cr
    if override is not None:
        warrants_applied, warrants_source = float(override), "analyst_override"
    elif gap_is_esop:
        warrants_applied = 0.0
        suppressed = warrants_in > 0.0
        warrants_source = "suppressed_already_in_diluted_count" if suppressed else "none"
    else:
        warrants_applied = max(warrants_in, residual)
        warrants_source = ("company_input" if warrants_in >= residual and warrants_in > 0.0
                           else ("residual_of_diluted_count" if residual > 0.0 else "none"))
    return {"basic_shares_cr": basic, "diluted_input_cr": diluted, "gap_cr": gap, "engine_tsm": bool(engine_tsm),
            "esop_source": esop_source, "ingest_esop_cr": ingest_esop, "ingest_esop_applied_cr": ingest_applied,
            "ingest_esop_replaced_cr": ingest_esop if engine_tsm else 0.0, "warrants_input_cr": warrants_in,
            "warrants_applied_cr": float(warrants_applied), "warrants_source": warrants_source,
            "warrants_suppressed_double_count": bool(suppressed), "residual_dilution_cr": float(residual),
            "pre_tsm_shares_cr": float(basic + ingest_applied + warrants_applied)}


def build_share_bridge(company: CompanyFinancials, assumptions: DCFAssumptions,
                       equity_value_cr: float) -> tuple[dict[str, float], dict]:
    """Fully diluted share bridge at an equity value (INR Cr): ``(share_bridge, detail)``.

    ``share_bridge`` has exactly the keys :data:`SHARE_BRIDGE_KEYS`: ``basic_shares_cr``, ``esop_tsm_net_shares_cr``
    (ingest net shares OR the engine's Treasury Stock Method shares at this equity value, never both),
    ``warrants_convertibles_cr``, ``fully_diluted_shares_cr`` (= basic + esop + warrants) and ``dilution_pct``
    (``(fully diluted / basic - 1) x 100``, percent points).  ``detail`` carries the provenance from
    :func:`resolve_share_base` plus ``tsm_net_shares_cr``, ``equity_value_cr`` and the reconciled ``implied_price``.
    """
    base = resolve_share_base(company, assumptions)
    pre, basic = float(base["pre_tsm_shares_cr"]), float(base["basic_shares_cr"])
    equity = float(equity_value_cr)
    pre_price = equity / pre if pre > 0.0 and math.isfinite(equity) else _NAN
    fully_diluted = (compute_tsm_diluted_shares(pre, assumptions.esop_options_cr, assumptions.esop_strike_price,
                                                pre_price) if pre > 0.0 else pre)
    tsm_net = float(fully_diluted - pre)
    esop_net = tsm_net + float(base["ingest_esop_applied_cr"])
    bridge = {"basic_shares_cr": basic, "esop_tsm_net_shares_cr": float(esop_net),
              "warrants_convertibles_cr": float(base["warrants_applied_cr"]),
              "fully_diluted_shares_cr": float(fully_diluted),
              "dilution_pct": float((fully_diluted / basic - 1.0) * 100.0) if basic > 0.0 else 0.0}
    detail = dict(base)
    detail.update({"tsm_net_shares_cr": tsm_net, "equity_value_cr": equity,
                   "implied_price": equity / fully_diluted if fully_diluted > 0.0 else _NAN})
    return bridge, detail


def compute_margin_regime(company: CompanyFinancials) -> dict:
    """TTM versus latest-FY EBIT margin (regime-shift detector).

    ``fy_margin`` is ``company.latest_fy_ebit_margin`` when the company carries it, else latest FY EBIT / revenue;
    ``ttm_margin`` is ``company.ttm_ebit_margin`` when present, else ``ttm_ebit_cr / ttm_revenue_cr``.  ``shift`` is
    TTM minus FY (decimal) and ``bps`` the same in basis points; ``triggered`` is True only when
    ``company.ttm_available`` and ``abs(shift) > TTM_SHOCK_THRESHOLD`` (0.02).  Everything is NaN / False when the TTM
    run-rate is not available.
    """
    def _finite(value: Any) -> float | None:
        try:
            number = float(value)
        except (TypeError, ValueError):
            return None
        return number if math.isfinite(number) else None

    hist = company.historical_df
    revenue, ebit = float(hist["revenue"].iloc[-1]), float(hist["ebit"].iloc[-1])
    fy_margin = _finite(getattr(company, "latest_fy_ebit_margin", None))
    if fy_margin is None:
        fy_margin = ebit / revenue if revenue > 0.0 else _NAN
    ttm_margin = _finite(getattr(company, "ttm_ebit_margin", None))
    if ttm_margin is None:
        t_rev, t_ebit = _finite(getattr(company, "ttm_revenue_cr", None)), _finite(getattr(company, "ttm_ebit_cr", None))
        ttm_margin = t_ebit / t_rev if (t_rev is not None and t_ebit is not None and t_rev > 0.0) else _NAN
    available = bool(getattr(company, "ttm_available", False)) and math.isfinite(fy_margin) and math.isfinite(ttm_margin)
    shift = float(ttm_margin - fy_margin) if available else _NAN
    return {"available": bool(available), "fy_margin": float(fy_margin), "ttm_margin": float(ttm_margin),
            "shift": shift, "bps": shift * 1e4 if available else _NAN,
            "triggered": bool(available and abs(shift) > TTM_SHOCK_THRESHOLD),
            "period_end": getattr(company, "ttm_period_end", None)}


def apply_live_macro(assumptions: DCFAssumptions, live_macro: dict | None) -> DCFAssumptions:
    """Apply an OPTIONAL live macro snapshot (the dict from ``damodaran_data.sync_live_macro_and_damodaran``).

    This function performs no network call: the caller runs the sync (opt-in) and hands the dict in.  A field is
    replaced only when its source is live (not a ``pinned_*`` label), the value is finite and inside sane bounds, and the
    analyst has not overridden it.  Replaced fields are tagged :data:`TAG_LIVE_MACRO`; ``terminal_growth`` follows the new
    clean risk-free rate (default ``clean_rf - 50 bp``) while it still carries the macro default tag.  ``macro_as_of``
    becomes the sync date (``synced_at``, falling back to the G-Sec observation date) and ``macro_source`` is ``"live"``
    (both blocks live) or ``"partial_live"``.  Returns the input unchanged when nothing live applies.
    """
    if not isinstance(live_macro, dict) or not live_macro:
        return assumptions
    sources = live_macro.get("sources") if isinstance(live_macro.get("sources"), dict) else {}

    def is_live(key: str) -> bool:
        label = str(sources.get(key, ""))
        return bool(label) and not label.startswith("pinned")

    def pick(key: str, bounds: tuple[float, float]) -> float | None:
        try:
            value = float(live_macro.get(key))
        except (TypeError, ValueError):
            return None
        return value if (math.isfinite(value) and bounds[0] <= value <= bounds[1]) else None

    changes: dict[str, float] = {}
    notes: dict[str, str] = {}
    gsec_applied = crp_applied = False
    if is_live("gsec") and not _is_overridden(assumptions, "india_10y_gsec"):
        value = pick("india_10y_gsec", LIVE_GSEC_BOUNDS)
        if value is not None:
            changes["india_10y_gsec"], gsec_applied = value, True
            notes["india_10y_gsec"] = (f"Live 10Y G-Sec {value:.2%} (source {sources.get('gsec')}, observation "
                                       f"{live_macro.get('gsec_obs_date', 'n/a')}).")
    if is_live("damodaran_crp"):
        for key, name, bounds in (("india_default_spread", "sovereign_default_spread", LIVE_SPREAD_BOUNDS),
                                  ("mature_erp", "mature_market_erp", LIVE_ERP_BOUNDS),
                                  ("india_crp", "india_crp", LIVE_CRP_BOUNDS)):
            value = pick(key, bounds)
            if value is not None and not _is_overridden(assumptions, name):
                changes[name], crp_applied = value, True
                notes[name] = f"Live {name} {value:.2%} (source {sources.get('damodaran_crp')})."
    if not changes:
        return assumptions
    lineage = dict(assumptions.assumption_lineage)
    for name in changes:
        lineage[name] = TAG_LIVE_MACRO
    probe = replace(assumptions, **changes)
    if lineage.get("terminal_growth") == TAG_MACRO:
        changes["terminal_growth"] = float(probe.clean_rf - TERMINAL_GROWTH_HEADROOM)
        lineage["terminal_growth"] = TAG_LIVE_MACRO
        notes["terminal_growth"] = f"Follows the live clean Rf {probe.clean_rf:.2%} less {TERMINAL_GROWTH_HEADROOM:.2%}."
    stamp = _safe_date(str(live_macro.get("synced_at", ""))[:10]) or _safe_date(live_macro.get("gsec_obs_date"))
    return replace(assumptions, **changes,
                   macro_as_of=stamp.isoformat() if stamp else assumptions.macro_as_of,
                   macro_source="live" if (gsec_applied and crp_applied) else "partial_live",
                   assumption_lineage=lineage, lineage_notes={**assumptions.lineage_notes, **notes})


def _temporal_alignment(company: CompanyFinancials, assumptions: DCFAssumptions) -> str:
    """``"stub_period"`` | ``"annual_accreted"`` | ``"whole_year"``."""
    if assumptions.use_stub_period:
        return "stub_period"
    return "annual_accreted" if compute_accretion_params(company, assumptions)[0] > 0.0 else "whole_year"


# --------------------------------------------------------------------------- #
# Default-assumption builder
# --------------------------------------------------------------------------- #
def compute_opening_nol(historical_df: pd.DataFrame) -> float:
    """Opening NOL pool (INR Cr) from the EBIT history, oldest -> newest.

    Each loss year adds ``-EBIT`` to the pool; each profit year consumes
    ``min(pool, EBIT)``.  (No expiry window is applied; Indian 8-year limits are
    ignored, which is mildly generous.)

    Args:
        historical_df: Needs an ``ebit`` column (INR Cr).

    Returns:
        Remaining pool after the latest historical year (>= 0).
    """
    pool = 0.0
    for ebit in historical_df["ebit"].astype(float):
        if ebit < 0.0:
            pool += -ebit
        else:
            pool = max(pool - ebit, 0.0)
    return float(pool)


def capex_anomaly_years(company: CompanyFinancials) -> list[str]:
    """Years with revenue > 0 and capex <= 0 (demerger / disposal artifacts) plus the ingest-flagged years."""
    df = company.historical_df
    flagged = {str(y) for y in df.index[(df["revenue"] > 0.0) & (df["capex"] <= 0.0)]}
    flagged |= {str(y) for y in getattr(company, "capex_anomaly_years", [])}
    return [str(y) for y in df.index if str(y) in flagged]


def _historical_incremental_s2c(df: pd.DataFrame, sector: dict,
                                anomaly_years: Any = ()) -> tuple[float, str]:
    """Incremental sales-to-capital (delta revenue / net reinvestment), clamped to [0.2, 8].

    v2.1: years listed in ``anomaly_years`` (capex <= 0 while revenue > 0, e.g. a demerger) are excluded from
    BOTH the reinvestment denominator and the matching revenue increment, so a year whose capital outlay is
    unobservable cannot inflate the ratio.  With no anomalies this is exactly ``(last - first revenue) /
    sum(net reinvestment of years 2..N)``.
    """
    excluded = {str(y) for y in anomaly_years}
    reinvest_by_year = (df["capex"] - df["depreciation"] + df["change_in_nwc"]).iloc[1:]
    keep = pd.Series([str(y) not in excluded for y in reinvest_by_year.index], index=reinvest_by_year.index)
    if keep.all():
        first_rev, last_rev = float(df["revenue"].iloc[0]), float(df["revenue"].iloc[-1])
        delta_rev = last_rev - first_rev
        net_reinvest = float(reinvest_by_year.sum()) if len(df) > 1 else 0.0
    else:
        increments = df["revenue"].astype(float).diff().iloc[1:]
        delta_rev = float(increments[keep].sum())
        net_reinvest = float(reinvest_by_year[keep].sum())
    if delta_rev > 0 and net_reinvest > 0:
        return float(np.clip(delta_rev / net_reinvest, 0.2, 8.0)), TAG_HISTORICAL
    return float(sector["avg_sales_to_capital"]), TAG_SECTOR


S2C_FORMULA: str = ("median over non-anomalous years of  \u0394Revenue_t / (CapEx_t - D&A_t + \u0394NWC_t),  "
                    "years with \u0394Revenue <= 0 or net reinvestment <= 0 skipped, clamped to [0.2, 8.0]")


def _dedupe_reason_strings(items: Any) -> list[str]:
    """Order-preserving de-duplication of anomaly reasons; amounts in parentheses, case and punctuation are ignored, so
    ``"CapEx <= 0 (0 Cr) while revenue > 0"`` and ``"CapEx <= 0 while revenue > 0"`` collapse to the more informative one."""
    best: dict[str, str] = {}
    order: list[str] = []
    for item in items or []:
        text = str(item).strip()
        if not text:
            continue
        key = re.sub(r"[^a-z0-9<>=]+", " ", re.sub(r"\([^)]*\)", " ", text.replace("\u2264", "<=")).lower()).strip()
        if key not in best:
            best[key] = text
            order.append(key)
        elif len(text) > len(best[key]):
            best[key] = text
    return [best[k] for k in order]


def _anomalous_set(company: CompanyFinancials) -> set[str]:
    """Years excluded from cleaned medians: ingest-detected anomalies + capex <= 0 years."""
    return ({str(y) for y in getattr(company, "anomalous_history_years", [])}
            | {str(y) for y in capex_anomaly_years(company)})


def compute_cleaned_history_stats(company: CompanyFinancials) -> dict:
    """Cleaned historical statistics with ONE shared lineage for every consumer (v3.0).

    Anomalous years (demergers, one-off gains, capex <= 0, ...) are excluded from the medians.  The returned dict is
    the single source for ``build_default_assumptions`` (Assumptions & Drivers) and for ``DCFResult.historical_summary``
    (Historical Data), so both cite the identical figure and formula:

    * ``ebit_margin_median_3y``      median EBIT margin of the latest <= 3 clean years (default target margin);
    * ``ebit_margin_median_clean``   median over ALL clean years; ``ebit_margin_mean_clean`` (cycle average);
    * ``ebit_margin_latest``         latest reported margin; ``ebit_margin_best_clean`` best clean-year margin;
    * ``roic_operating_median`` / ``roic_total_median``  median NOPAT / opening capital for the two invested-capital
      definitions (operating = ex cash and ex non-operating investments; total = Debt + Leases + Equity);
    * ``sales_to_capital``           incremental sales-to-capital (:data:`S2C_FORMULA`), ``sales_to_capital_source``
      (``"[HISTORICAL DERIVED]"`` or the sector fallback tag), ``s2c_yearly``, ``s2c_years_used`` / ``_excluded``;
    * ``anomalous_years`` + ``anomaly_reasons``; ``capital_by_year`` (both invested-capital series).
    """
    df = company.historical_df
    bad = _anomalous_set(company)
    sector = get_sector_benchmarks(_sector_label(company))
    revenue = df["revenue"].astype(float)
    margin = (df["ebit"].astype(float) / revenue.where(revenue > 0.0))
    clean_idx = [y for y in df.index if str(y) not in bad]
    use_idx = clean_idx if clean_idx else list(df.index)       # never end with an empty sample
    m_clean = margin.reindex(use_idx).dropna()
    m3 = m_clean.iloc[-3:]
    cap = compute_dual_invested_capital(df, float(INDIA_MACRO_DEFAULTS["marginal_corporate_tax_rate"]))
    roic_op = cap["roic_operating"].reindex(use_idx).dropna()
    roic_tot = cap["roic_total"].reindex(use_idx).dropna()

    net_reinvest = (df["capex"] - df["depreciation"] + df["change_in_nwc"]).astype(float)
    d_rev = revenue.diff()
    yearly: dict[str, float] = {}
    excluded: list[str] = []
    for y in df.index[1:]:
        if str(y) in bad:
            excluded.append(str(y))
            continue
        if d_rev[y] > 0.0 and net_reinvest[y] > 0.0:
            yearly[str(y)] = float(np.clip(d_rev[y] / net_reinvest[y], 0.2, 8.0))
    if yearly:
        s2c, s2c_tag = float(np.median(list(yearly.values()))), TAG_HISTORICAL
    else:
        s2c, s2c_tag = float(sector["avg_sales_to_capital"]), TAG_SECTOR
    return {
        "ebit_margin_median_3y": float(m3.median()) if len(m3) else _NAN,
        "ebit_margin_median_clean": float(m_clean.median()) if len(m_clean) else _NAN,
        "ebit_margin_mean_clean": float(m_clean.mean()) if len(m_clean) else _NAN,
        "ebit_margin_latest": float(margin.iloc[-1]) if np.isfinite(margin.iloc[-1]) else _NAN,
        "ebit_margin_best_clean": float(m_clean.max()) if len(m_clean) else _NAN,
        "clean_years": [str(y) for y in use_idx],
        "roic_operating_median": float(roic_op.median()) if len(roic_op) else _NAN,
        "roic_total_median": float(roic_tot.median()) if len(roic_tot) else _NAN,
        "sales_to_capital": s2c, "sales_to_capital_source": s2c_tag, "s2c_formula": S2C_FORMULA,
        "s2c_yearly": yearly, "s2c_years_used": list(yearly), "s2c_years_excluded": excluded,
        "anomalous_years": [str(y) for y in df.index if str(y) in bad],
        "anomaly_reasons": {str(y): _dedupe_reason_strings(items)
                            for y, items in (getattr(company, "anomaly_reasons", {}) or {}).items()},
        "capital_by_year": cap.round(6).to_dict(orient="index"),
    }


def ttm_anchor_active(company: CompanyFinancials, assumptions: DCFAssumptions | None) -> bool:
    """True when the TTM anchor drives the run: ``use_ttm_anchor`` (analyst choice OR auto-triggered by the margin
    regime test) and the company carries a fresh TTM revenue / EBIT."""
    return bool(assumptions is not None and getattr(assumptions, "use_ttm_anchor", False)
                and getattr(company, "ttm_available", False)
                and (getattr(company, "ttm_revenue_cr", None) or 0.0) > 0.0
                and getattr(company, "ttm_ebit_cr", None) is not None)


def compute_anchor_figures(company: CompanyFinancials, assumptions: DCFAssumptions | None = None) -> dict:
    """The ONE set of earnings figures (INR Cr) every anchored metric must read.

    Fiscal-year figures by default; with :func:`ttm_anchor_active` the trailing-twelve-month revenue, EBIT, EBITDA
    (= TTM EBIT + TTM D&A), interest and net income, so base EBITDA, peer-comps EBITDA, the governance EV/EBITDA and P/E
    denominators and the WACC interest-coverage ratio all share the same window and never mix a pre-shock fiscal year
    with a post-shock run-rate.  Components the ingest could not supply fall back to the latest fiscal year and are
    listed in ``proxies`` (net income is scaled by TTM EBIT / FY EBIT; depreciation and interest are kept at FY).

    Returns ``{revenue, ebit, ebitda, depreciation, interest, net_income, ttm_active, basis, period_end, proxies}``.
    """
    last = company.historical_df.iloc[-1]
    fy = {"revenue": float(last["revenue"]), "ebit": float(last["ebit"]), "ebitda": float(last["ebitda"]),
          "depreciation": float(last["depreciation"]), "interest": float(last["interest_expense"]),
          "net_income": float(last["net_income"])}
    out: dict[str, Any] = {**fy, "ttm_active": False, "basis": f"{company.historical_years[-1]} fiscal year",
                           "period_end": None, "proxies": []}
    if not ttm_anchor_active(company, assumptions):
        return out
    proxies: list[str] = []
    ebit = float(company.ttm_ebit_cr)
    dep = getattr(company, "ttm_depreciation_cr", None)
    if dep is None:
        dep = fy["depreciation"]
        proxies.append("depreciation (latest FY)")
    ebitda = getattr(company, "ttm_ebitda_cr", None)
    ebitda = float(ebitda) if ebitda is not None else ebit + float(dep)
    interest = getattr(company, "ttm_interest_cr", None)
    if interest is None:
        interest = fy["interest"]
        proxies.append("interest (latest FY)")
    net_income = getattr(company, "ttm_net_income_cr", None)
    if net_income is None:
        net_income = fy["net_income"] * (ebit / fy["ebit"]) if fy["ebit"] > 0.0 else fy["net_income"]
        proxies.append("net income (FY scaled by TTM EBIT / FY EBIT)")
    out.update({"revenue": float(company.ttm_revenue_cr), "ebit": ebit, "ebitda": ebitda, "depreciation": float(dep),
                "interest": float(interest), "net_income": float(net_income), "ttm_active": True,
                "period_end": getattr(company, "ttm_period_end", None),
                "basis": f"TTM to {getattr(company, 'ttm_period_end', None) or 'latest quarter'}",
                "proxies": proxies})
    return out


def compute_ttm_rev_growth_yoy(company: CompanyFinancials) -> float | None:
    """TRUE year-on-year TTM revenue growth (decimal) for the Excel-sync input, else ``None``.

    ``TTM_now / TTM_prior - 1`` when the ingest holds the four quarters a year earlier; otherwise the latest quarter
    versus the same quarter a year before.  A partial period is never annualised (no ``(TTM / FY)^(12 / months)``).
    """
    ttm_now = getattr(company, "ttm_revenue_cr", None)
    if not getattr(company, "ttm_available", False) or ttm_now is None or float(ttm_now) <= 0.0:
        return None
    prior = getattr(company, "ttm_prior_revenue_cr", None)
    if prior is not None and float(prior) > 0.0:
        return float(float(ttm_now) / float(prior) - 1.0)
    quarter = getattr(company, "latest_quarter_revenue_cr", None)
    prior_quarter = getattr(company, "prior_year_quarter_revenue_cr", None)
    if quarter is not None and prior_quarter is not None and float(prior_quarter) > 0.0:
        return float(float(quarter) / float(prior_quarter) - 1.0)
    return None


def compute_ttm_interest_cr(company: CompanyFinancials, assumptions: DCFAssumptions | None = None) -> float | None:
    """TTM finance cost / interest (INR Cr) for the Excel-sync input, else ``None``.

    With the TTM anchor active it is exactly the interest :func:`compute_anchor_figures` feeds to the WACC
    interest-coverage ratio (TTM interest, or the fiscal-year figure when the ingest has no TTM interest); without the
    anchor it is the company's own TTM interest when the ingest carries one.
    """
    if ttm_anchor_active(company, assumptions):
        return float(compute_anchor_figures(company, assumptions)["interest"])
    interest = getattr(company, "ttm_interest_cr", None)
    return float(interest) if interest is not None else None


def compute_latest_actual_growth(company: CompanyFinancials, assumptions: DCFAssumptions | None = None) -> float:
    """Latest ACTUAL revenue growth (decimal; NaN when not computable).

    Fiscal-year YoY of the latest two years.  With ``assumptions.use_ttm_anchor`` and a fresh TTM it is a TRUE
    year-on-year rate, never an annualised blend of a partial period: ``TTM_now / TTM_prior - 1`` when the ingest holds
    the four quarters a year earlier, else the latest quarter versus the same quarter a year before.  When neither pair
    exists the fiscal-year YoY is returned (the old ``(TTM / Prior FY)^(12 / months)`` annualisation is gone).
    """
    rev = company.historical_df["revenue"].astype(float)
    yoy = float(rev.iloc[-1] / rev.iloc[-2] - 1.0) if len(rev) >= 2 and rev.iloc[-2] > 0 else _NAN
    if ttm_anchor_active(company, assumptions):
        ttm_now = float(company.ttm_revenue_cr)
        prior = getattr(company, "ttm_prior_revenue_cr", None)
        if prior is not None and float(prior) > 0.0:
            return float(ttm_now / float(prior) - 1.0)
        quarter = getattr(company, "latest_quarter_revenue_cr", None)
        prior_quarter = getattr(company, "prior_year_quarter_revenue_cr", None)
        if quarter is not None and prior_quarter is not None and float(prior_quarter) > 0.0:
            return float(float(quarter) / float(prior_quarter) - 1.0)
    return yoy


def compute_trimmed_cagr(company: CompanyFinancials, window: int = 5) -> float:
    """Trimmed multi-year revenue CAGR: geometric mean of the latest <= ``window`` clean YoY growth rates.

    Observations of anomalous years are dropped; with >= 4 left, the single best and worst years are trimmed too.
    Falls back to the plain endpoint CAGR when fewer than two clean observations exist (NaN if impossible).
    """
    df = company.historical_df
    bad = _anomalous_set(company)
    growth = df["revenue"].astype(float).pct_change().iloc[1:]
    obs = [float(g) for y, g in growth.items() if str(y) not in bad and np.isfinite(g) and g > -1.0][-window:]
    if len(obs) >= 4:
        obs = sorted(obs)[1:-1]
    if len(obs) >= 2:
        return float(np.exp(np.mean(np.log1p(obs))) - 1.0)
    n = len(df) - 1
    first, last = float(df["revenue"].iloc[0]), float(df["revenue"].iloc[-1])
    return float((last / first) ** (1.0 / n) - 1.0) if n >= 1 and first > 0 and last > 0 else _NAN


def _model_specific_defaults(company: CompanyFinancials, model: str) -> tuple[dict, dict]:
    """Default FCFF-style inputs for one model route.

    * ``fcff`` / ``excess_return``: average historical EBIT margin and incremental
      sales-to-capital (the original engine defaults, unchanged).
    * ``normalized_fcff`` (cyclicals): multi-year average margin and the
      multi-year average capital turnover (revenue / book invested capital);
      lineage ``"[CYCLE-NORMALIZED HISTORICAL]"``.
    * ``convergence_fcff`` (loss-making): target margin = sector benchmark
      (``"[SECTOR CONVERGENCE]"``), 7-year convergence, NOL pool from history.

    Returns:
        ``(values, lineage)`` dicts keyed by ``DCFAssumptions`` field names.
    """
    df = company.historical_df
    sector = get_sector_benchmarks(_sector_label(company))
    stats = compute_cleaned_history_stats(company)
    values: dict[str, Any] = {}
    lineage: dict[str, str] = {}

    # --- target margin: latest / 3Y CLEANED median (fcff), cleaned cycle average (cyclical) ----------- #
    anchor = stats["ebit_margin_mean_clean"] if model == "normalized_fcff" else stats["ebit_margin_median_3y"]
    hist_margin_ok = not (math.isnan(anchor) or anchor < 0.02)
    if model == "convergence_fcff":
        values["target_ebit_margin"] = float(sector["target_operating_margin"])
        lineage["target_ebit_margin"] = TAG_CONVERGENCE
    elif hist_margin_ok:
        values["target_ebit_margin"] = float(np.clip(anchor, 0.02, 0.60))
        lineage["target_ebit_margin"] = TAG_CYCLE_NORM if model == "normalized_fcff" else TAG_HISTORICAL
    else:
        values["target_ebit_margin"] = float(sector["target_operating_margin"])
        lineage["target_ebit_margin"] = TAG_SECTOR

    # --- sales-to-capital: ONE cleaned-median derivation shared with Historical Data ------------------- #
    if model == "normalized_fcff":
        capital = compute_invested_capital_series(df)       # ex non-operating investments
        bad = _anomalous_set(company)
        ok = (capital > 0) & (df["revenue"] > 0) & pd.Series([str(y) not in bad for y in df.index], index=df.index)
        if ok.any():
            values["sales_to_capital_ratio"] = float(np.clip((df.loc[ok, "revenue"] / capital[ok]).mean(), 0.2, 8.0))
            lineage["sales_to_capital_ratio"] = TAG_CYCLE_NORM
        else:
            values["sales_to_capital_ratio"], lineage["sales_to_capital_ratio"] = (
                stats["sales_to_capital"], stats["sales_to_capital_source"])
    else:
        values["sales_to_capital_ratio"], lineage["sales_to_capital_ratio"] = (
            stats["sales_to_capital"], stats["sales_to_capital_source"])

    # --- convergence horizon + NOL ---------------------------------------- #
    if model == "convergence_fcff":
        values["margin_convergence_year"] = 7
        values["use_nol_carryforward"] = True
        values["nol_opening_balance_cr"] = compute_opening_nol(df)
        lineage["margin_convergence_year"] = TAG_CONVERGENCE
        lineage["use_nol_carryforward"] = TAG_CONVERGENCE
        lineage["nol_opening_balance_cr"] = TAG_HISTORICAL
    else:
        values["margin_convergence_year"] = 5
        values["use_nol_carryforward"] = True        # v2.1: explicit NOL schedule on every FCFF route
        values["nol_opening_balance_cr"] = 0.0
        lineage["margin_convergence_year"] = TAG_ENGINE
        lineage["use_nol_carryforward"] = TAG_ENGINE
        lineage["nol_opening_balance_cr"] = TAG_ENGINE
    return values, lineage


def _historical_roe_and_payout(company: CompanyFinancials) -> tuple[float | None, float | None]:
    """Latest ROE (NI / average equity) and dividend payout (dividends / NI), or ``None``."""
    df = company.historical_df
    ni, eq = float(df["net_income"].iloc[-1]), df["total_equity"].astype(float)
    roe: float | None = None
    if ni > 0:
        base = float(eq.iloc[-2:].mean()) if len(eq) >= 2 and float(eq.iloc[-2]) > 0 else float(eq.iloc[-1])
        if base > 0:
            roe = float(np.clip(ni / base, 0.02, 0.40))
    payout: float | None = None
    if "dividends_paid" in df.columns and ni > 0:
        imputed = "IMPUTED ZERO" in company.lineage.get("dividends_paid", "")
        div = float(df["dividends_paid"].iloc[-1])
        if not (imputed and div == 0.0):
            payout = float(np.clip(div / ni, 0.0, 1.0))
    return roe, payout


def build_default_assumptions(company: CompanyFinancials, model: str | None = None, *,
                              valuation_date: dt.date | str | None = None,
                              live_macro: dict | None = None) -> DCFAssumptions:
    """Derive data-backed default assumptions from history + India macro tables.

: ``valuation_date`` pins the valuation clock (date or ISO string) for deterministic golden tests;
    ``live_macro`` (optional output of ``sync_live_macro_and_damodaran``) is applied through :func:`apply_live_macro`.
    When ``company.ttm_available`` and ``abs(TTM EBIT margin - latest FY EBIT margin) > 0.02`` the builder
    auto-switches ``use_ttm_anchor`` on, sets ``ttm_shock_auto_triggered`` and anchors the default
    ``target_ebit_margin`` to the post-shock run-rate (a downward shift caps the target at the TTM margin, an upward
    shift keeps only half of the jump) so the projection does not mean-revert to stale pre-shock margins.  The
    sector-convergence route keeps its sector target margin but still projects from the TTM base.  The
    Excess Return route skips the trigger (EBIT is not its driver).  The message is stored in ``lineage_notes``.

    * ``initial_rev_growth``      : historical revenue CAGR, clamped to [3 %, 25 %].
    * ``target_ebit_margin``      : model dependent (see :func:`_model_specific_defaults`):
      average historical margin (``fcff``), cycle-normalised average with
      lineage ``"[CYCLE-NORMALIZED HISTORICAL]"`` (``normalized_fcff``) or the
      sector benchmark with lineage ``"[SECTOR CONVERGENCE]"`` (``convergence_fcff``).
    * ``sales_to_capital_ratio``  : incremental delta-revenue / net reinvestment
      (capex - depreciation + change in NWC); cyclicals use the multi-year
      average capital turnover.  Falls back to the sector benchmark.
    * ``nol_opening_balance_cr``  : convergence route only, from the EBIT history.
    * ``initial_roe`` / ``initial_payout_ratio`` : Excess Return inputs (latest ROE on
      average equity, latest dividends / net income; ``None`` -> resolved at run time).
    * ``initial_tax_rate``        : latest effective tax rate, clamped to [0, 40 %].
    * ``terminal_growth``         : v2.1: clean risk-free rate - 50 bp (so the Bull +50 bp shock has full
      headroom below the Damodaran ceiling instead of clipping immediately).
    * ``terminal_roic``           : ``None`` -> faded competitive-advantage ROIC (v2.1).
    * ``non_operating_investments_cr`` : from ``company`` (Screener ``Investments``); added back in the bridge
      (0.0 on the Excess Return route: a lender's securities are operating assets and book equity already
      reflects them).
    * ``use_bottom_up_beta``      : True when ``company.beta_source == "bottom_up_fallback"``.
    * ``use_stub_period``         : True only when the company has quarter-aligned balance sheets.
    * Macro inputs                : ``INDIA_MACRO_DEFAULTS``.

    Args:
        company: Validated ``CompanyFinancials``.
        model: Model route to initialise for; ``None`` -> from ``company.archetype``.

    Returns:
        ``DCFAssumptions`` with a complete ``assumption_lineage``.
    """
    if model is None:
        model = ARCHETYPE_TO_MODEL.get(getattr(company, "archetype", "standard_corporate"), "fcff")
    if model not in MODEL_TYPES:
        raise ValueError(f"model must be one of {MODEL_TYPES}.")
    macro = INDIA_MACRO_DEFAULTS
    df = company.historical_df
    sector = get_sector_benchmarks(_sector_label(company))
    lineage: dict[str, str] = {}

    # --- revenue growth: damped RECENT run-rate = min(latest actual YoY, trimmed 5Y CAGR) ------------ #
    regime = compute_margin_regime(company)
    auto_ttm = bool(regime["triggered"]) and model != "excess_return"
    latest_actual = compute_latest_actual_growth(company, DCFAssumptions(use_ttm_anchor=True) if auto_ttm else None)
    trimmed = compute_trimmed_cagr(company)
    candidates = [g for g in (latest_actual, trimmed) if np.isfinite(g)]
    if candidates:
        initial_growth = float(np.clip(min(candidates), 0.03, 0.25))
        lineage["initial_rev_growth"] = TAG_HISTORICAL
    else:
        initial_growth = 0.08
        lineage["initial_rev_growth"] = TAG_ENGINE

    # --- model-specific margin / sales-to-capital / NOL --------------------- #
    spec_values, spec_lineage = _model_specific_defaults(company, model)
    lineage.update(spec_lineage)

    # --: TTM regime-shift auto-anchor ----------------------------------------------------------- #
    target_margin = float(spec_values["target_ebit_margin"])
    ttm_lineage: dict[str, str] = {}
    lineage_notes: dict[str, str] = {}
    if auto_ttm:
        shift, bps = float(regime["shift"]), float(regime["bps"])
        if model != "convergence_fcff":
            if shift < 0.0:
                anchored = min(target_margin, max(float(regime["ttm_margin"]), TTM_SHOCK_TARGET_FLOOR))
            else:
                anchored = max(target_margin, float(regime["fy_margin"]) + TTM_SHOCK_UPWARD_RETENTION * shift)
            anchored = float(np.clip(anchored, TTM_SHOCK_TARGET_FLOOR, TTM_SHOCK_TARGET_CAP))
            if abs(anchored - target_margin) > 1e-12:
                lineage_notes["target_ebit_margin"] = (
                    f"Target EBIT margin anchored to the post-shock run-rate {anchored:.2%} (TTM {regime['ttm_margin']:.2%}, "
                    f"latest FY {regime['fy_margin']:.2%}); the pre-shock default {target_margin:.2%} is not restored.")
                target_margin = anchored
                ttm_lineage["target_ebit_margin"] = TAG_TTM_SHOCK
        lineage_notes["use_ttm_anchor"] = (
            f"Auto-triggered TTM anchor: EBIT margin shifted {bps:+.0f} bps vs latest FY "
            f"(TTM {regime['ttm_margin']:.2%} vs FY {regime['fy_margin']:.2%}"
            + (f", period end {regime['period_end']}" if regime["period_end"] else "") + ").")
        ttm_lineage["use_ttm_anchor"] = TAG_TTM_SHOCK
        ttm_lineage["ttm_shock_auto_triggered"] = TAG_TTM_SHOCK
        ttm_lineage["ttm_shock_bps"] = TAG_TTM_SHOCK

    # --- effective tax ----------------------------------------------------- #
    marginal = float(macro["marginal_corporate_tax_rate"])
    ebt, tax = float(df["ebt"].iloc[-1]), float(df["tax_expense"].iloc[-1])
    if ebt > 0 and tax >= 0:
        initial_tax = float(np.clip(tax / ebt, 0.0, 0.40))
        lineage["initial_tax_rate"] = TAG_HISTORICAL
    else:
        initial_tax = marginal
        lineage["initial_tax_rate"] = TAG_MACRO

    # --- Excess Return inputs ---------------------------------------------- #
    hist_roe, hist_payout = _historical_roe_and_payout(company)
    lineage["initial_roe"] = TAG_HISTORICAL if hist_roe is not None else TAG_ENGINE
    lineage["initial_payout_ratio"] = TAG_HISTORICAL if hist_payout is not None else TAG_ENGINE
    lineage["terminal_roe"] = TAG_ENGINE
    lineage["terminal_roe_spread"] = TAG_ENGINE

    # --- macro table fields ------------------------------------------------ #
    for name in ("india_10y_gsec", "sovereign_default_spread", "mature_market_erp",
                 "india_crp", "marginal_tax_rate", "terminal_growth"):
        lineage[name] = TAG_MACRO
    fallback_beta = getattr(company, "beta_source", "user_override") == "bottom_up_fallback"
    lineage["use_bottom_up_beta"] = TAG_SECTOR if fallback_beta else TAG_ENGINE
    lineage["terminal_roic"] = TAG_FADED
    vbs = resolve_valuation_balance_sheet(company)       #: valuation-date investments (interim when available)
    non_op = 0.0 if model == "excess_return" else max(float(vbs["investments_cr"]), 0.0)
    lineage["non_operating_investments_cr"] = (
        (TAG_VALUATION_BS if vbs["is_interim"] else TAG_HISTORICAL) if non_op > 0.0 else TAG_ENGINE)
    annual_only = bool(company.annual_only_balance_sheet)
    lineage["beta_override"] = TAG_HISTORICAL          # 0.0 -> auto: regression / bottom-up beta from ingest
    lineage["bottom_up_unlevered_beta"] = TAG_SECTOR
    for name in ("forecast_years", "mid_year_convention", "terminal_method",
                 "exit_ev_ebitda_multiple", "employee_option_value_cr",
                 "model_override", "built_for_model",
                 "use_stub_period", "valuation_date", "esop_options_cr", "esop_strike_price",
                 "preferred_stock_cr", "unfunded_pension_cr",
                 "operating_mode", "dso_days", "dio_days", "dpo_days",
                 "maint_capex_pct_rev", "growth_capex_pct_inc_rev",
                 "minority_interest_override_cr", "auto_estimate_nci", "accrete_fy_end_value",
                 "use_cash_adjusted_beta", "esg_exclusion_premium_bps", "fade_s2c_to_terminal",
                 "nci_valuation_basis", "non_op_investments_haircut_pct", "actual_interim_dividends_cr",
                 "use_ttm_anchor", "segment_inputs", "scenario_probabilities", "live_peer_multiples",
                 "ttm_shock_auto_triggered", "ttm_shock_bps", "macro_as_of", "macro_source",
                 "warrants_convertibles_override_cr", "lineage_notes"):
        lineage[name] = TAG_ENGINE
    lineage.update(ttm_lineage)
    pinned = _parse_valuation_date(valuation_date).isoformat() if valuation_date is not None else None
    _sm = get_sector_multiples(_sector_label(company))
    _eb = _sm.get("ev_ebitda_range") if _sm.get("ev_ebitda_applicable", True) else None
    if _eb and len(_eb) == 2 and all(math.isfinite(float(x)) and float(x) > 0 for x in _eb):
        default_exit_mult = round(0.5 * (float(_eb[0]) + float(_eb[1])), 2)
    else:
        default_exit_mult = 12.0

    built = DCFAssumptions(
        forecast_years=10,
        india_10y_gsec=float(DEFAULT_INDIA_10Y_GSEC),
        sovereign_default_spread=float(macro["india_sovereign_default_spread"]),
        mature_market_erp=float(macro["mature_market_erp"]),
        india_crp=float(macro["india_country_risk_premium"]),
        marginal_tax_rate=marginal,
        beta_override=0.0,
        use_bottom_up_beta=fallback_beta,
        bottom_up_unlevered_beta=float(sector["unlevered_beta"]),
        initial_rev_growth=initial_growth,
        terminal_growth=float(macro["clean_inr_risk_free_rate"]) - TERMINAL_GROWTH_HEADROOM,
        target_ebit_margin=target_margin,
        margin_convergence_year=int(spec_values["margin_convergence_year"]),
        sales_to_capital_ratio=float(spec_values["sales_to_capital_ratio"]),
        terminal_roic=None,
        initial_tax_rate=initial_tax,
        mid_year_convention=True,
        terminal_method="gordon",
        exit_ev_ebitda_multiple=default_exit_mult,
        employee_option_value_cr=0.0,
        model_override=None,
        terminal_roe=None,
        terminal_roe_spread=0.03,
        initial_roe=hist_roe,
        initial_payout_ratio=hist_payout,
        nol_opening_balance_cr=float(spec_values["nol_opening_balance_cr"]),
        use_nol_carryforward=bool(spec_values["use_nol_carryforward"]),
        built_for_model=model,
        use_stub_period=not annual_only,
        non_operating_investments_cr=non_op,
        assumption_lineage=lineage,
        valuation_date=pinned,
        use_ttm_anchor=auto_ttm,
        ttm_shock_auto_triggered=auto_ttm,
        ttm_shock_bps=float(regime["bps"]) if (regime["available"] and math.isfinite(float(regime["bps"]))) else 0.0,
        lineage_notes=lineage_notes,
    )
    if pinned is not None:
        built.assumption_lineage["valuation_date"] = TAG_USER
    return apply_live_macro(built, live_macro) if live_macro is not None else built


def _adapt_assumptions_to_model(company: CompanyFinancials, a: DCFAssumptions, model: str) -> DCFAssumptions:
    """Re-initialise model-specific inputs when the routed model differs from the one
    the assumptions were built for (e.g. a manual ``model_override``).

    Only fields that carry a lineage entry other than ``"[USER OVERRIDE]"`` are
    replaced, so user edits (and hand-built assumption objects with no lineage)
    are never overwritten.
    """
    if a.built_for_model == model:
        return a
    values, lineage = _model_specific_defaults(company, model)
    new_lineage = dict(a.assumption_lineage)
    changes: dict[str, Any] = {"built_for_model": model}
    for key, value in values.items():
        current = a.assumption_lineage.get(key)
        if current is None or current in OVERRIDE_TAGS:
            continue
        if key == "target_ebit_margin" and current == TAG_TTM_SHOCK and model != "convergence_fcff":
            continue                                   #: keep the post-shock TTM anchor
        changes[key] = value
        new_lineage[key] = lineage[key]
    new_lineage["built_for_model"] = TAG_ENGINE
    return replace(a, **changes, assumption_lineage=new_lineage)


def apply_user_overrides(assumptions: DCFAssumptions, *, lineage_tag: str = TAG_USER,
                         **changes: Any) -> DCFAssumptions:
    """Return a copy of ``assumptions`` with ``changes`` applied and re-tagged.

    Every changed field's lineage becomes ``lineage_tag`` (default ``"[USER OVERRIDE]"``; the AI analyst passes
    ``TAG_AI_OVERRIDE`` for values it proposed and the analyst approved).  The input object is
    not mutated.

    Raises:
        KeyError: if a key is not a ``DCFAssumptions`` field (or is the lineage).
        ValueError: if ``lineage_tag`` is not one of ``OVERRIDE_TAGS``.
    """
    if lineage_tag not in OVERRIDE_TAGS:
        raise ValueError(f"lineage_tag must be one of {OVERRIDE_TAGS}, got {lineage_tag!r}.")
    valid = {f.name for f in fields(DCFAssumptions)} - {"assumption_lineage"}
    unknown = set(changes) - valid
    if unknown:
        raise KeyError(f"Unknown assumption field(s): {sorted(unknown)}")
    lineage = dict(assumptions.assumption_lineage)
    for key in changes:
        lineage[key] = lineage_tag
    if "beta_override" in changes and not (changes["beta_override"] or 0.0) > 0.0:
        lineage["beta_override"] = TAG_HISTORICAL      # 0.0 / None = back to auto, not an analyst override
    extra: dict[str, Any] = {}
    notes = {k: v for k, v in assumptions.lineage_notes.items() if k not in changes}
    if "use_ttm_anchor" in changes and "ttm_shock_auto_triggered" not in changes and assumptions.ttm_shock_auto_triggered:
        extra["ttm_shock_auto_triggered"] = False      #: the analyst now owns the TTM choice
        lineage["ttm_shock_auto_triggered"] = lineage_tag
        notes["use_ttm_anchor"] = (f"Analyst set use_ttm_anchor={bool(changes['use_ttm_anchor'])}; the TTM regime-shift "
                                   "auto-trigger no longer applies.")
    return replace(assumptions, **changes, **extra, assumption_lineage=lineage, lineage_notes=notes)


# --------------------------------------------------------------------------- #
# Pure calculation functions  (each is a standalone top-level function)
# --------------------------------------------------------------------------- #
def compute_clean_risk_free_rate(gsec_10y: float, sovereign_spread: float) -> float:
    """Clean INR risk-free rate = 10Y G-Sec yield - sovereign default spread.

    Damodaran: a government bond yield embeds default risk; strip it to obtain
    a (nearly) default-free rate, then add the country risk back via the ERP.

    Args:
        gsec_10y: Indian 10-year G-Sec yield (decimal).
        sovereign_spread: India sovereign default spread (decimal).

    Returns:
        Clean risk-free rate (decimal).
    """
    return gsec_10y - sovereign_spread


def compute_cost_of_equity(clean_rf: float, beta: float, total_india_erp: float) -> float:
    """CAPM cost of equity: Ke = Rf + beta x (mature ERP + India CRP).

    Args:
        clean_rf: Clean risk-free rate (decimal).
        beta: Levered equity beta.
        total_india_erp: Mature-market ERP + India country risk premium.

    Returns:
        Cost of equity (decimal).
    """
    return clean_rf + beta * total_india_erp


def compute_relevered_beta(unlevered_beta: float, debt_cr: float, equity_cr: float,
                           tax_rate: float) -> float:
    """Hamada re-levering: beta_L = beta_U x (1 + (1 - t) x D/E).

    Args:
        unlevered_beta: Business (ex-leverage) beta.
        debt_cr: Market value of debt incl. leases (INR Cr).
        equity_cr: Market value of equity (INR Cr).
        tax_rate: Marginal tax rate (decimal).

    Returns:
        Levered beta (equals ``unlevered_beta`` if equity <= 0).
    """
    if equity_cr <= 0:
        return unlevered_beta
    return unlevered_beta * (1.0 + (1.0 - tax_rate) * debt_cr / equity_cr)


def compute_synthetic_cost_of_debt(clean_rf: float, sovereign_spread: float, icr: float,
                                   market_cap_cr: float, marginal_tax_rate: float) -> dict:
    """Synthetic-rating cost of debt (Damodaran).

    Pre-tax Kd = clean Rf + sovereign default spread + company default spread,
    where the company spread comes from the ICR -> synthetic rating table
    (Large Cap table if market cap >= INR 40,000 Cr, else Small/Mid Cap).
    After-tax Kd = Kd x (1 - marginal tax rate).

    Args:
        clean_rf: Clean risk-free rate.
        sovereign_spread: India sovereign default spread.
        icr: Interest coverage ratio (EBIT / interest; may be inf or NaN).
        market_cap_cr: Market capitalisation (INR Cr), selects the rating table.
        marginal_tax_rate: Marginal tax rate.

    Returns:
        dict with ``icr_used, synthetic_rating, company_default_spread,
        rating_tier, pretax_cost_of_debt, aftertax_cost_of_debt, source_tag``.
    """
    rating = get_synthetic_credit_spread(icr, market_cap_cr)
    pretax = clean_rf + sovereign_spread + rating["default_spread"]
    return {
        "icr_used": rating["icr_used"],
        "synthetic_rating": rating["rating"],
        "company_default_spread": rating["default_spread"],
        "rating_tier": rating["tier"],
        "pretax_cost_of_debt": pretax,
        "aftertax_cost_of_debt": pretax * (1.0 - marginal_tax_rate),
        "source_tag": rating["source_tag"],
    }


def compute_wacc(cost_of_equity: float, aftertax_cost_of_debt: float,
                 market_cap_cr: float, total_debt_cr: float) -> dict:
    """WACC = E/(D+E) x Ke + D/(D+E) x Kd(1-t).

    Args:
        cost_of_equity: Ke (decimal).
        aftertax_cost_of_debt: Kd x (1 - t) (decimal).
        market_cap_cr: Market value of equity (INR Cr).
        total_debt_cr: Debt INCLUDING lease liabilities (INR Cr).

    Returns:
        dict ``{market_value_equity_cr, market_value_debt_cr, weight_equity,
        weight_debt, wacc}``.

    Raises:
        ValueError: if equity + debt is not positive.
    """
    equity = max(float(market_cap_cr), 0.0)
    debt = max(float(total_debt_cr), 0.0)
    total = equity + debt
    if total <= 0:
        raise ValueError("Market capitalisation plus debt must be positive to compute WACC.")
    w_e, w_d = equity / total, debt / total
    return {
        "market_value_equity_cr": equity,
        "market_value_debt_cr": debt,
        "weight_equity": w_e,
        "weight_debt": w_d,
        "wacc": w_e * cost_of_equity + w_d * aftertax_cost_of_debt,
    }


def compute_reinvestment(delta_revenue: float, sales_to_capital_ratio: float) -> float:
    """Reinvestment = max(delta revenue, 0) / sales-to-capital ratio.

    Damodaran links growth to reinvestment: each rupee of reinvestment supports
    ``sales_to_capital_ratio`` rupees of incremental revenue.  Reinvestment is
    floored at zero when revenue contracts (no capital is released).

    Args:
        delta_revenue: Revenue_t - Revenue_{t-1} (INR Cr).
        sales_to_capital_ratio: Incremental revenue per rupee of reinvestment.

    Returns:
        Reinvestment in INR Cr (>= 0).
    """
    return max(delta_revenue, 0.0) / sales_to_capital_ratio


def compute_terminal_reinvestment_rate(terminal_growth: float, terminal_roic: float) -> float:
    """Damodaran's fundamental law: reinvestment rate = g / ROIC.

    Args:
        terminal_growth: Perpetual growth rate (decimal).
        terminal_roic: Return on new capital in perpetuity (decimal, > 0).

    Returns:
        Terminal reinvestment rate (share of NOPAT reinvested).

    Raises:
        TerminalValueError: if ``terminal_roic <= 0``.
    """
    if terminal_roic <= 0:
        raise TerminalValueError(f"terminal ROIC must be > 0 (got {terminal_roic:.4f}).")
    return terminal_growth / terminal_roic


def _parse_valuation_date(valuation_date: str | dt.date | dt.datetime | None) -> dt.date:
    """Parse ``"YYYY-MM-DD"`` (or a date / datetime); ``None`` -> today.

    Raises:
        ValueError: on a malformed date string.
    """
    if valuation_date is None:
        return dt.date.today()
    if isinstance(valuation_date, dt.datetime):
        return valuation_date.date()
    if isinstance(valuation_date, dt.date):
        return valuation_date
    try:
        return dt.date.fromisoformat(str(valuation_date).strip()[:10])
    except ValueError as exc:
        raise ValueError(f"valuation_date must be an ISO date 'YYYY-MM-DD', got {valuation_date!r}.") from exc


def compute_stub_fraction(valuation_date: str | dt.date | None = None) -> float:
    """Remaining fraction of the current Indian fiscal year (ends 31 March).

        stub_fraction = (next 31-Mar - valuation_date) / 365,   clamped to [0.05, 1.0]

    A valuation date after 31 March rolls to the following 31 March; on 31 March the
    raw fraction is zero, so the clamp floor (5 %) keeps Year 1 from vanishing.

    Args:
        valuation_date: ISO date string / ``date``; ``None`` -> today.

    Returns:
        Fraction in ``[0.05, 1.0]``.
    """
    today = _parse_valuation_date(valuation_date)
    fy_end = dt.date(today.year, 3, 31)
    if today > fy_end:
        fy_end = dt.date(today.year + 1, 3, 31)
    raw = (fy_end - today).days / 365.0
    return float(min(max(raw, MIN_STUB_FRACTION), 1.0))


def compute_discount_timing(t: int, stub_fraction: float, mid_year: bool) -> float:
    """Discount timing (years from the valuation date) of the cash flow of forecast Year ``t``.

        mid-year :  Year 1 -> stub / 2          Year t >= 2 -> stub + t - 1.5
        year-end :  Year 1 -> stub              Year t >= 2 -> stub + t - 1

    With ``stub_fraction == 1.0`` this collapses exactly to the v1 timings
    (``t - 0.5`` / ``t``).
    """
    if t == 1:
        return stub_fraction / 2.0 if mid_year else float(stub_fraction)
    return stub_fraction + t - 1.5 if mid_year else stub_fraction + t - 1.0


def compute_tsm_diluted_shares(basic_shares_cr: float, options_cr: float, strike_price: float,
                               implied_price: float) -> float:
    """Treasury Stock Method diluted share count (Crores of shares).

    In-the-money options are exercised and the proceeds (options x strike) repurchase
    shares at the price the market would pay AFTER dilution, so equity value is
    unchanged and the count rises by ``options x (1 - strike / diluted_price)``.
    That price is circular (it depends on the diluted count); the fixed point has a
    closed form, which this function evaluates exactly:

        equity            = implied_price x basic_shares      (implied_price = pre-dilution value / basic share)
        diluted_price     = (equity + N x K) / (basic + N)      (valid iff implied_price > K)
        diluted_shares    = basic + N (1 - K / diluted_price) = (basic + N) x equity / (equity + N K)

    Out-of-the-money (``implied_price <= strike``), zero options or a non-positive
    price add no dilution.

    Args:
        basic_shares_cr: Shares before ESOP dilution (Cr).
        options_cr: Options outstanding (Cr).
        strike_price: Weighted-average exercise price (INR).
        implied_price: Pre-dilution intrinsic value per basic share (INR).

    Returns:
        Diluted share count (Cr) >= ``basic_shares_cr``.
    """
    basic = float(basic_shares_cr)
    options, strike, price = float(options_cr), float(strike_price), float(implied_price)
    if options <= 0.0 or basic <= 0.0 or not math.isfinite(price) or price <= strike or price <= 0.0:
        return basic
    equity = price * basic
    return (basic + options) * equity / (equity + options * strike)


def compute_forward_target_price(intrinsic_price: float, cost_of_equity: float,
                                 expected_dps_next_12m: float) -> float:
    """12-month forward target price = intrinsic x (1 + Ke) - expected DPS over the next 12 months.

    Equity value accretes at the cost of equity; cash paid out as dividends leaves the
    share price, so it is deducted.
    """
    return float(intrinsic_price) * (1.0 + float(cost_of_equity)) - float(expected_dps_next_12m)


def _is_bottom_up(assumptions: DCFAssumptions) -> bool:
    """True when the IB bottom-up operating mode is selected."""
    return assumptions.operating_mode == "bottom_up_ib"


def _resolve_bottom_up_inputs(company: CompanyFinancials, a: DCFAssumptions) -> dict:
    """Resolve the bottom-up operating inputs (user value, else history).

    * ``maint_capex_pct_rev``: mean over history of ``min(capex, depreciation) / revenue``.
    * ``growth_capex_pct_inc_rev``: ``sum(max(capex - depreciation, 0)) / sum(max(delta revenue, 0))``
      over the years that have a prior year (0.0 when revenue never grew).
    * working capital (v2.1 resolution order, never collapsed into DSO):
      (1) user ``dso / dio / dpo`` -- a missing one counts as 0 days -- when ANY is supplied;
      (2) the company's measured historical days (``company.dso_days`` / ``dio_days`` / ``dpo_days``, from the
          Receivables / Inventory / Accounts Payable rows), each missing one filled from the sector benchmark;
      (3) the sector benchmark DSO / DIO / DPO.
    * years with capex <= 0 while revenue > 0 (demerger artifacts) are excluded from the maintenance and
      growth capex ratios.

    Returns:
        dict ``{dso_days, dio_days, dpo_days, net_nwc_days, maint_capex_pct_rev,
        growth_capex_pct_inc_rev, sources}`` where ``sources`` maps each input to ``"user"``,
        ``"historical"``, ``"sector_benchmark"`` or ``"mixed"`` (``working_capital_days``) plus a per-metric
        ``dso_days`` / ``dio_days`` / ``dpo_days`` entry.
    """
    df = company.historical_df
    revenue = df["revenue"].astype(float)
    dep, capex = df["depreciation"].astype(float), df["capex"].astype(float)
    d_rev = revenue.diff().clip(lower=0.0).iloc[1:]
    anomalies = set(capex_anomaly_years(company))
    clean = pd.Series([str(y) not in anomalies for y in df.index], index=df.index)
    sources: dict[str, str] = {}

    if a.maint_capex_pct_rev is not None:
        maint, sources["maint_capex_pct_rev"] = float(a.maint_capex_pct_rev), "user"
    else:
        ok = (revenue > 0) & clean
        maint = float((np.minimum(capex, dep)[ok] / revenue[ok]).mean()) if ok.any() else 0.0
        sources["maint_capex_pct_rev"] = "historical"
    if a.growth_capex_pct_inc_rev is not None:
        growth, sources["growth_capex_pct_inc_rev"] = float(a.growth_capex_pct_inc_rev), "user"
    else:
        keep = clean.iloc[1:]
        excess = (capex - dep).clip(lower=0.0).iloc[1:][keep]
        d_rev_kept = d_rev[keep]
        growth = float(excess.sum() / d_rev_kept.sum()) if float(d_rev_kept.sum()) > 0 else 0.0
        sources["growth_capex_pct_inc_rev"] = "historical"

    days_given = [a.dso_days, a.dio_days, a.dpo_days]
    bench = get_sector_benchmarks(_sector_label(company))
    if any(v is not None for v in days_given):
        dso, dio, dpo = (float(v) if v is not None else 0.0 for v in days_given)
        sources["working_capital_days"] = "user"
        for key, given in zip(("dso_days", "dio_days", "dpo_days"), days_given):
            sources[key] = "user" if given is not None else "user_zero"
    else:
        resolved: dict[str, float] = {}
        for key in ("dso_days", "dio_days", "dpo_days"):
            measured = getattr(company, key, None)
            source_flag = getattr(company, "working_capital_days_source", {}).get(key, "historical")
            if measured is not None and source_flag == "historical":
                resolved[key], sources[key] = float(measured), "historical"
            elif measured is not None:
                resolved[key], sources[key] = float(measured), "sector_benchmark"
            else:
                resolved[key], sources[key] = float(bench[key]), "sector_benchmark"
        dso, dio, dpo = resolved["dso_days"], resolved["dio_days"], resolved["dpo_days"]
        kinds = {sources[k] for k in ("dso_days", "dio_days", "dpo_days")}
        sources["working_capital_days"] = kinds.pop() if len(kinds) == 1 else "mixed"
    #: DIO and DPO are measured on COGS, so they must be applied to the change in COGS, not the change in revenue.
    cogs_pct = getattr(company, "cogs_pct_revenue", None)
    if cogs_pct is not None and 0.0 < float(cogs_pct) <= 1.5:
        gross_margin, sources["gross_margin"] = float(min(1.0 - float(cogs_pct), 0.99)), "historical_cogs"
    else:
        ebitda_margin = float(df["ebitda"].astype(float).iloc[-1] / revenue.iloc[-1]) if revenue.iloc[-1] > 0 else 0.0
        gross_margin, sources["gross_margin"] = float(min(max(ebitda_margin, 0.0), 0.99)), "proxy_ebitda_margin"
    return {"dso_days": dso, "dio_days": dio, "dpo_days": dpo, "net_nwc_days": dso + dio - dpo,
            "maint_capex_pct_rev": maint, "growth_capex_pct_inc_rev": growth, "gross_margin": gross_margin,
            "effective_net_nwc_days": dso + (dio - dpo) * (1.0 - gross_margin), "sources": sources}


def _bu_maintenance_pct(bu: dict, da_pct: Any, t: int, n: int) -> Any:
    """Maintenance capex % of revenue in forecast year ``t`` of ``n``: linear glide from the resolved level to the
    D&A % of revenue, so steady-state maintenance capex equals D&A and never leaks above it."""
    start = float(bu["maint_capex_pct_rev"])
    return start + (da_pct - start) * min(t / float(max(n, 1)), 1.0)


def _bu_nwc_change(bu: dict, revenue: Any, revenue_prev: Any) -> Any:
    """Change in net working capital: DSO on the change in revenue, DIO and DPO on the change in COGS
    (``delta_COGS = delta_Rev x (1 - gross margin)``), all / 365 (; unfloored release)."""
    d_rev = revenue - revenue_prev
    if "gross_margin" not in bu:                                      # duck-typed legacy dict
        return bu["net_nwc_days"] / 365.0 * d_rev
    d_cogs = d_rev * (1.0 - float(bu["gross_margin"]))
    return (float(bu["dso_days"]) * d_rev + (float(bu["dio_days"]) - float(bu["dpo_days"])) * d_cogs) / 365.0


def _base_invested_capital(company: CompanyFinancials, sales_to_capital: float,
                           non_operating_cr: float | None = None) -> float:
    """Base operating book invested capital (INR Cr).

    * Interim-anchored balance sheet (``resolve_valuation_balance_sheet(company)["anchor"] == "interim"``): computed
      STRICTLY from the valuation-date block,
      ``Interim_Equity + Interim_Borrowings + Interim_Leases + Interim_Minority_Interest - Interim_Cash -
      Interim_NonOp_Investments``, the same definition as ``invested_capital_book_cr``.  The stale fiscal-year annual row is
      never mixed in (an FY cash balance netted against interim investments inflated the base by roughly half).
      ``non_operating_cr`` is ignored on this path, because the interim block carries its own investments figure.
    * Annual balance sheet: equity + debt + leases - cash from the latest fiscal year, less non-operating investments
      (``non_operating_cr`` defaults to the company's value; the projection passes
      ``assumptions.non_operating_investments_cr`` so the base excludes exactly what the bridge adds back).

    Fallback when the result is <= 0: revenue / sales-to-capital.
    """
    last = company.historical_df.iloc[-1]
    vbs = resolve_valuation_balance_sheet(company)
    if vbs["anchor"] == "interim":
        capital = float(vbs["equity_cr"] + vbs["total_debt_cr"] + vbs["lease_liabilities_cr"]
                        + vbs["minority_interest_cr"] - vbs["cash_cr"] - vbs["investments_cr"])
    else:
        non_op = float(company.non_operating_investments_cr if non_operating_cr is None else non_operating_cr)
        capital = float(last["total_equity"] + last["total_debt"] + last["lease_liabilities"]
                        - last["cash_and_equivalents"]) - non_op
    if capital <= 0:
        capital = float(last["revenue"]) / sales_to_capital
    return capital


def _projection_base(company: CompanyFinancials, assumptions: DCFAssumptions) -> tuple[float, float, bool]:
    """``(base_revenue, base_ebit_margin, ttm_used)``: last fiscal year, or the TTM run-rate with ``use_ttm_anchor``."""
    hist = company.historical_df
    if (assumptions.use_ttm_anchor and getattr(company, "ttm_available", False)
            and company.ttm_revenue_cr and company.ttm_ebit_cr is not None and float(company.ttm_revenue_cr) > 0.0):
        return float(company.ttm_revenue_cr), float(company.ttm_ebit_cr) / float(company.ttm_revenue_cr), True
    revenue = float(hist["revenue"].iloc[-1])
    return revenue, float(hist["ebit"].iloc[-1]) / revenue, False


def compute_s2c_path(s2c_start: float, s2c_target: float, n: int) -> list[float]:
    """Sales-to-capital by forecast year: flat through the first half, then a LINEAR fade to ``s2c_target`` in Year N.

    ``h = n // 2``; for ``t > h`` the ratio is ``start + (target - start) x (t - h) / (n - h)`` (Years 6-10 on a 10-year
    forecast, Years 3-5 on a 5-year forecast); Year N sits exactly at the target.
    """
    h = int(n) // 2
    return [float(s2c_start + (s2c_target - s2c_start) * ((t - h) / (n - h) if t > h else 0.0))
            for t in range(1, int(n) + 1)]


def compute_terminal_implied_s2c(terminal_roic: float, target_ebit_margin: float, marginal_tax_rate: float) -> float:
    """Terminal-implied sales-to-capital: ``ROIC_T / max(target_margin x (1 - t), 1e-6)`` (bounded to [0.1, 20])."""
    raw = float(terminal_roic) / max(float(target_ebit_margin) * (1.0 - float(marginal_tax_rate)), 1e-6)
    return float(min(max(raw, S2C_TARGET_BOUNDS[0]), S2C_TARGET_BOUNDS[1]))


def project_explicit_fcff(company: CompanyFinancials, assumptions: DCFAssumptions,
                          wacc: float) -> pd.DataFrame:
    """Project explicit-period FCFF plus the normalised terminal-year row (v3.0: smooth S2C fade).

    With ``assumptions.fade_s2c_to_terminal`` (default True, ``sales_to_capital`` mode) the sales-to-capital ratio fades
    linearly over the second half of the explicit period to the terminal-implied ratio
    ``terminal_roic / max(target_margin x (1 - marginal_tax), 1e-6)`` (:func:`compute_s2c_path`), so the Year-N cash
    flow already carries the terminal reinvestment intensity and the Year-N -> terminal FCFF cliff disappears.  The
    terminal ROIC itself is the faded competitive-advantage ROIC of the SAME projection, so the two are solved
    jointly by a short fixed-point iteration (``S2C_FADE_MAX_ITER``; typically 3-5 passes to ``1e-9``).  With the fade
    off, or in ``bottom_up_ib`` mode, this is the v2.2 projection exactly.  ``attrs["s2c_fade"]`` records the
    start / target ratios, the ROIC used and the passes needed.  With ``use_ttm_anchor`` the base revenue and margin
    are the company's TTM run-rate.  The mechanics below are those of :func:`_project_pass`.
    """
    fade = bool(assumptions.fade_s2c_to_terminal) and not _is_bottom_up(assumptions)
    base = _project_pass(company, assumptions, wacc, None)
    base.attrs["s2c_fade"] = {"applied": False, "s2c_start": float(assumptions.sales_to_capital_ratio),
                              "s2c_target": _NAN, "passes": 0, "terminal_roic": base.attrs["terminal_roic"]}
    if not fade:
        return base
    roic = float(base.attrs["terminal_roic"])
    out, passes = base, 0
    for passes in range(1, S2C_FADE_MAX_ITER + 1):
        target = compute_terminal_implied_s2c(roic, assumptions.target_ebit_margin, assumptions.marginal_tax_rate)
        out = _project_pass(company, assumptions, wacc, target)
        new = float(out.attrs["terminal_roic"])
        converged = abs(new - roic) < S2C_FADE_TOL
        roic = new
        if converged:
            break
    out.attrs["s2c_fade"] = {"applied": True, "s2c_start": float(assumptions.sales_to_capital_ratio),
                             "s2c_target": float(target), "passes": passes, "terminal_roic": roic}
    return out


def _project_pass(company: CompanyFinancials, assumptions: DCFAssumptions, wacc: float,
                  s2c_target: float | None) -> pd.DataFrame:
    """One projection pass (the v2.2 mechanics) with an optional sales-to-capital fade target.

    Mechanics (t = 1..N, N = ``forecast_years``):
        * s2c_t     = :func:`compute_s2c_path` when ``s2c_target`` is given, else the constant input ratio

    Mechanics (t = 1..N, N = ``forecast_years``):
        * growth_t  = g_initial + (g_terminal - g_initial) x (t-1)/(N-1)   (linear fade)
        * margin_t  = m_0 + (m_target - m_0) x min(t / convergence_year, 1)  (m_0 = last historical)
        * tax_t     = tax_0 + (marginal - tax_0) x t/N                       (smooth convergence)
        * NOPAT_t   = EBIT_t - taxable_EBIT_t x tax_t
          v2.1 explicit NOL schedule (``use_nol_carryforward``, default True): losses add to ``nol_balance``;
          taxable EBIT = max(EBIT, 0) - min(NOL available, max(EBIT, 0)), so later profits are sheltered by
          earlier losses before the marginal rate applies.  ``use_nol_carryforward=False`` restores the naive
          ``max(EBIT, 0) x tax``.
        * Reinv_t   = max(Rev_t - Rev_{t-1}, 0) / sales_to_capital                  (``sales_to_capital``)
                    = capex_t - D&A_t + dNWC_t                                       (``bottom_up_ib``)
            with capex_t = maint% x Rev_t + growth% x max(dRev_t, 0),  D&A_t = (D&A / Rev)_latest x Rev_t,
            dNWC_t = (DSO + DIO - DPO) / 365 x (Rev_t - Rev_{t-1})   -- v2.1: UNFLOORED, so a revenue
            contraction releases working-capital cash symmetrically
        * FCFF_t    = (NOPAT_t - Reinv_t) x fraction_t   (fraction_1 = stub_fraction, else 1.0)
          Stock-based compensation is never added back: it stays inside EBIT.
        * DF_t      = (1 + WACC)^-timing_t, timing from :func:`compute_discount_timing`
          (Year 1 at stub/2, Year t at stub + t - 1.5 with mid-year; exactly t - 0.5 / t when
          ``use_stub_period`` is False).
    The ``"Terminal"`` row is Year N+1: revenue grows at the terminal rate,
    margin = Year N margin, tax = marginal, reinvestment = NOPAT x g / ROIC where ROIC is the user
    ``terminal_roic`` (> 0) or, by default, the v2.1 faded ROIC
    ``min(25 %, max(WACC, 0.5 WACC + 0.5 ROIC_N))`` with ROIC_N the Year-N ROIC of this projection.

    Args:
        company: Company data (base revenue, margin, invested capital).
        assumptions: Valuation assumptions.
        wacc: Discount rate (decimal); also the floor of the faded terminal ROIC.

    Returns:
        DataFrame indexed ``"Year 1".."Year N","Terminal"`` with columns
        ``rev_growth, revenue, ebit_margin, ebit, tax_rate, nopat, reinvestment,
        fcff, discount_factor, pv_fcff, invested_capital, roic`` plus
        ``fcff_full_year, cash_flow_fraction, discount_timing`` (``fcff`` is the stub-scaled
        cash flow that is discounted), the NOL schedule ``nol_balance_start, nol_added, nol_utilised,
        taxable_ebit, nol_balance_end`` (+ ``nol_balance`` = the end-of-year balance; all zero except
        ``taxable_ebit`` when ``use_nol_carryforward`` is False) and, when applicable,
        ``capex, d_and_a, change_in_nwc`` (``bottom_up_ib``).  The terminal row is taxed at
        the marginal rate (NOL pool assumed exhausted / ignored beyond Year N).  ``df.attrs`` also holds
        ``roic_year_n``, ``terminal_roic`` and ``terminal_roic_source``.
    """
    n = int(assumptions.forecast_years)
    hist = company.historical_df
    base_revenue, base_margin, ttm_used = _projection_base(company, assumptions)
    s2c = assumptions.sales_to_capital_ratio
    s2c_path = (compute_s2c_path(s2c, float(s2c_target), n) if s2c_target is not None else [s2c] * n)
    base_capital = _base_invested_capital(company, s2c, assumptions.non_operating_investments_cr)
    g0, g_term = assumptions.initial_rev_growth, assumptions.terminal_growth
    conv = max(int(assumptions.margin_convergence_year), 1)
    tax0, tax_marg = assumptions.initial_tax_rate, assumptions.marginal_tax_rate
    stub = assumptions.effective_stub_fraction
    mid = bool(assumptions.mid_year_convention)

    bottom_up = _is_bottom_up(assumptions)
    bu = _resolve_bottom_up_inputs(company, assumptions) if bottom_up else {}
    da_pct = (float(hist["depreciation"].iloc[-1]) / float(hist["revenue"].iloc[-1])
              if float(hist["revenue"].iloc[-1]) > 0 else 0.0)

    use_nol = bool(assumptions.use_nol_carryforward)
    nol = float(assumptions.nol_opening_balance_cr) if use_nol else 0.0
    rows: list[dict] = []
    revenue_prev, capital = base_revenue, base_capital
    for t in range(1, n + 1):
        growth = g0 + (g_term - g0) * (t - 1) / (n - 1)
        revenue = revenue_prev * (1.0 + growth)
        margin = base_margin + (assumptions.target_ebit_margin - base_margin) * min(t / conv, 1.0)
        tax_rate = tax0 + (tax_marg - tax0) * t / n
        ebit = revenue * margin
        nol_cols: dict[str, float]
        if use_nol:
            nol_start = nol
            nol_added = max(-ebit, 0.0)
            nol_used = min(nol, max(ebit, 0.0))
            taxable_ebit = max(ebit, 0.0) - nol_used
            nol = nol - nol_used + nol_added
            nopat = ebit - taxable_ebit * tax_rate
            nol_cols = {"nol_balance_start": nol_start, "nol_added": nol_added,
                        "nol_utilised": nol_used, "taxable_ebit": taxable_ebit,
                        "nol_balance_end": nol, "nol_balance": nol}
        else:
            taxable_ebit = max(ebit, 0.0)
            nopat = ebit - taxable_ebit * tax_rate
            nol_cols = {"nol_balance_start": 0.0, "nol_added": 0.0, "nol_utilised": 0.0,
                        "taxable_ebit": taxable_ebit, "nol_balance_end": 0.0, "nol_balance": 0.0}
        bu_cols: dict[str, float] = {}
        if bottom_up:
            delta_rev = max(revenue - revenue_prev, 0.0)          # growth capex never goes negative
            capex_t = _bu_maintenance_pct(bu, da_pct, t, n) * revenue + bu["growth_capex_pct_inc_rev"] * delta_rev
            d_and_a = da_pct * revenue
            d_nwc = _bu_nwc_change(bu, revenue, revenue_prev)            #: COGS-based DIO / DPO on delta COGS
            reinvestment = capex_t - d_and_a + d_nwc
            bu_cols = {"capex": capex_t, "d_and_a": d_and_a, "change_in_nwc": d_nwc}
        else:
            reinvestment = compute_reinvestment(revenue - revenue_prev, s2c_path[t - 1])
        fcff_full = nopat - reinvestment
        fraction = stub if t == 1 else 1.0
        fcff = fcff_full * fraction
        timing = compute_discount_timing(t, stub, mid)
        discount_factor = (1.0 + wacc) ** (-timing)
        roic = nopat / capital if capital > 0 else _NAN
        capital_end = capital + reinvestment
        rows.append({
            "rev_growth": growth, "revenue": revenue, "ebit_margin": margin, "ebit": ebit,
            "tax_rate": tax_rate, "nopat": nopat, "reinvestment": reinvestment, "fcff": fcff,
            "discount_factor": discount_factor, "pv_fcff": fcff * discount_factor,
            "invested_capital": capital_end, "roic": roic,
            "fcff_full_year": fcff_full, "cash_flow_fraction": fraction, "discount_timing": timing,
            "sales_to_capital_used": s2c_path[t - 1],
            **nol_cols, **bu_cols,
        })
        revenue_prev, capital = revenue, capital_end

    # --- Terminal (Year N+1, normalised) ---------------------------------- #
    last = rows[-1]
    roic_year_n = float(last["roic"])
    terminal_roic, terminal_roic_source = resolve_terminal_roic(assumptions.terminal_roic, wacc, roic_year_n)
    reinvestment_rate = compute_terminal_reinvestment_rate(g_term, terminal_roic)
    t_revenue = last["revenue"] * (1.0 + g_term)
    t_ebit = t_revenue * last["ebit_margin"]
    t_nopat = t_ebit - max(t_ebit, 0.0) * tax_marg
    t_reinv = t_nopat * reinvestment_rate
    gordon_timing = compute_discount_timing(n, stub, mid) if mid else stub + n - 1.0
    terminal_row = {
        "rev_growth": g_term, "revenue": t_revenue, "ebit_margin": last["ebit_margin"],
        "ebit": t_ebit, "tax_rate": tax_marg, "nopat": t_nopat, "reinvestment": t_reinv,
        "fcff": t_nopat - t_reinv, "discount_factor": (1.0 + wacc) ** (-gordon_timing),
        "pv_fcff": _NAN, "invested_capital": last["invested_capital"] + t_reinv,
        "roic": t_nopat / last["invested_capital"] if last["invested_capital"] > 0 else _NAN,
        "fcff_full_year": t_nopat - t_reinv, "cash_flow_fraction": 1.0, "discount_timing": gordon_timing,
        "sales_to_capital_used": (t_revenue - last["revenue"]) / t_reinv if t_reinv > 0 else _NAN,
    }
    if bottom_up:
        terminal_row.update({"capex": _NAN, "d_and_a": _NAN, "change_in_nwc": _NAN})
    rows.append(terminal_row)

    out = pd.DataFrame(rows, index=[f"Year {t}" for t in range(1, n + 1)] + ["Terminal"])
    out.index.name = "year"
    out.attrs.update({
        "base_revenue": base_revenue, "base_ebit_margin": base_margin,
        "base_invested_capital": base_capital, "base_tax_rate": tax0, "wacc": wacc,
        "stub_fraction": stub, "operating_mode": assumptions.operating_mode,
        "roic_year_n": roic_year_n, "terminal_roic": terminal_roic,
        "terminal_roic_source": terminal_roic_source, "ttm_anchor_used": ttm_used,
    })
    return out


def compute_terminal_value(projection_df: pd.DataFrame, assumptions: DCFAssumptions,
                           wacc: float, last_ebitda_margin: float) -> dict:
    """Terminal value by BOTH Gordon growth and exit EV/EBITDA.

    Gordon (Damodaran fundamental law):
        reinvestment_rate = g / ROIC_terminal
        TV = NOPAT_{N+1} x (1 - g / ROIC) / (WACC - g)
    v2.1: ROIC_terminal = user ``terminal_roic`` (> 0) else the faded competitive-advantage ROIC
    ``min(25 %, max(WACC, 0.5 WACC + 0.5 ROIC_N))`` (ROIC_N = Year-N ROIC of ``projection_df``), so the
    ``(WACC - g)`` term no longer cancels algebraically.
    Discounting: with the mid-year convention the Gordon TV is discounted at the timing of
    the Year-N cash flow (``stub + N - 1.5`` == ``N - 0.5`` without a stub; its first cash
    flow lands half a year later), the exit-multiple TV at the end of Year N
    (``stub + N - 1`` == ``N``).
    Exit:  TV = EBITDA_N x multiple,  EBITDA_N = Revenue_N x ``last_ebitda_margin``.
    Implied exit multiple = Gordon TV (restated to time N) / EBITDA_N.

    Args:
        projection_df: Output of :func:`project_explicit_fcff`.
        assumptions: Valuation assumptions.
        wacc: Discount rate (decimal).
        last_ebitda_margin: EBITDA / revenue in Year N.

    Returns:
        dict ``{gordon_tv, pv_gordon_tv, terminal_reinvestment_rate,
        exit_multiple_tv, pv_exit_multiple_tv, implied_exit_ev_ebitda,
        active_tv, active_pv_tv, terminal_method, terminal_roic_used,
        terminal_roic_source, roic_year_n, terminal_roic_cap, terminal_nopat, terminal_fcff, fcff_year_n,
        terminal_fcff_cliff_pct, s2c_fade, wacc_minus_g, gordon_feasible,
        ebitda_terminal_year, gordon_discount_timing, exit_discount_timing}``.  v3.0 ``terminal_fcff_cliff_pct`` =
        ``terminal FCFF / (Year-N FCFF x (1 + g)) - 1``: the jump BEYOND ordinary growth when the cash flow is normalised
        to the terminal reinvestment rate (near zero once the S2C fade is on).

    Raises:
        TerminalValueError: if the Gordon method is active and ``wacc <= g``
            (or terminal ROIC <= 0).  When the exit method is active the
            Gordon fields are NaN instead.
    """
    n = len(projection_df) - 1
    g = assumptions.terminal_growth
    roic_year_n = float(projection_df.iloc[n - 1]["roic"])
    roic, roic_source = resolve_terminal_roic(assumptions.terminal_roic, wacc, roic_year_n)
    reinvestment_rate = compute_terminal_reinvestment_rate(g, roic)
    nopat_terminal = float(projection_df.loc["Terminal", "nopat"])
    fcff_terminal = nopat_terminal * (1.0 - reinvestment_rate)
    fcff_n_full = float(projection_df.iloc[n - 1]["fcff_full_year"])
    cliff = (fcff_terminal / (fcff_n_full * (1.0 + g)) - 1.0) if fcff_n_full > 0.0 else _NAN
    spread = wacc - g
    feasible = spread > 0

    if not feasible and assumptions.terminal_method == "gordon":
        raise TerminalValueError(
            f"Gordon Growth undefined: WACC ({wacc:.2%}) must exceed terminal growth ({g:.2%})."
        )

    mid = assumptions.mid_year_convention
    stub = assumptions.effective_stub_fraction
    gordon_timing = compute_discount_timing(n, stub, True) if mid else stub + n - 1.0
    exit_timing = stub + n - 1.0

    gordon_tv = fcff_terminal / spread if feasible else _NAN
    pv_gordon = gordon_tv / (1.0 + wacc) ** gordon_timing if feasible else _NAN

    ebitda_n = float(projection_df.iloc[n - 1]["revenue"]) * last_ebitda_margin
    exit_tv = ebitda_n * assumptions.exit_ev_ebitda_multiple
    pv_exit = exit_tv / (1.0 + wacc) ** exit_timing

    gordon_tv_at_n = gordon_tv * (1.0 + wacc) ** (0.5 if mid else 0.0) if feasible else _NAN
    implied_multiple = gordon_tv_at_n / ebitda_n if (feasible and ebitda_n > 0) else _NAN

    use_gordon = assumptions.terminal_method == "gordon"
    return {
        "gordon_tv": gordon_tv,
        "pv_gordon_tv": pv_gordon,
        "terminal_reinvestment_rate": reinvestment_rate,
        "exit_multiple_tv": exit_tv,
        "pv_exit_multiple_tv": pv_exit,
        "implied_exit_ev_ebitda": implied_multiple,
        "active_tv": gordon_tv if use_gordon else exit_tv,
        "active_pv_tv": pv_gordon if use_gordon else pv_exit,
        "terminal_method": assumptions.terminal_method,
        "terminal_roic_used": roic,
        "terminal_roic_source": roic_source,
        "roic_year_n": roic_year_n,
        "terminal_roic_cap": TERMINAL_ROIC_CAP,
        "terminal_nopat": nopat_terminal,
        "terminal_fcff": fcff_terminal,
        "fcff_year_n": fcff_n_full,
        "terminal_fcff_cliff_pct": cliff,
        "s2c_fade": dict(projection_df.attrs.get("s2c_fade", {})),
        "wacc_minus_g": spread,
        "gordon_feasible": feasible,
        "ebitda_terminal_year": ebitda_n,
        "gordon_discount_timing": gordon_timing,
        "exit_discount_timing": exit_timing,
    }


def _cost_of_equity_for(company: CompanyFinancials, assumptions: DCFAssumptions) -> float:
    """CAPM cost of equity with the same beta selection as :func:`_build_wacc_breakdown`."""
    debt_cr = float(resolve_valuation_balance_sheet(company)["debt_incl_leases_cr"])
    beta, _, _ = _levered_beta(company, assumptions, debt_cr)
    return _ke_for_beta(assumptions, beta)


def _sector_median_pe(company: CompanyFinancials) -> float:
    """Midpoint of the sector P/E band (the 'sector median P/E' used for NCI market values)."""
    low, high = get_sector_multiples(_sector_label(company))["pe_range"]
    return 0.5 * (float(low) + float(high))


def nci_leakage_metrics(company: CompanyFinancials) -> dict:
    """Latest-year NCI profit leakage: ``leakage_cr = EBT - Tax - Net income`` and its ratio to net income."""
    last = company.historical_df.iloc[-1]
    net_income = float(last["net_income"])
    leak = float(last["ebt"]) - float(last["tax_expense"]) - net_income
    ratio = leak / net_income if net_income > 0.0 else _NAN
    pe = _sector_median_pe(company)
    return {"leakage_cr": leak, "leakage_ratio": ratio, "sector_median_pe": pe, "required_cr": max(leak, 0.0) * pe}


def resolve_minority_interest(company: CompanyFinancials, assumptions: DCFAssumptions,
                              vbs: dict | None = None) -> dict:
    """Minority interest (INR Cr) deducted in the EV-to-equity bridge, with its provenance (single source of truth).

    Priority: (1) manual ``minority_interest_override_cr`` (``"user_override"``); (2) v3.0
    ``nci_valuation_basis == "market_value"``: ``max(book NCI, NCI profit x sector median P/E)`` (``"market_value_nci"``
    when the P/E value wins, tagged :data:`TAG_NCI_MARKET`); (3) the balance-sheet value when it is > 0
    (``"balance_sheet"``); (4) v2.2 ``auto_estimate_nci``: balance-sheet NCI is 0.0 AND
    ``company.estimated_minority_interest_cr > 0`` -> the estimate (``"estimated_nci"``, tagged
    ``TAG_ESTIMATED_NCI``); otherwise the balance sheet (0.0).

    Returns:
        ``{"value_cr", "source", "estimated", "tag", "book_value_cr", "basis"}``.
    """
    reported = float((vbs if vbs is not None else resolve_valuation_balance_sheet(company))["minority_interest_cr"])
    basis = str(assumptions.nci_valuation_basis)
    if assumptions.minority_interest_override_cr is not None:
        return {"value_cr": float(assumptions.minority_interest_override_cr), "source": "user_override",
                "estimated": False, "tag": "", "book_value_cr": reported, "basis": basis}
    if basis == "market_value":
        market = nci_leakage_metrics(company)["required_cr"]
        if market > reported:
            return {"value_cr": float(market), "source": "market_value_nci", "estimated": True,
                    "tag": TAG_NCI_MARKET, "book_value_cr": reported, "basis": basis}
    estimate = float(getattr(company, "estimated_minority_interest_cr", 0.0) or 0.0)
    if reported <= 0.0 and bool(assumptions.auto_estimate_nci) and estimate > 0.0:
        return {"value_cr": estimate, "source": "estimated_nci", "estimated": True, "tag": TAG_ESTIMATED_NCI,
                "book_value_cr": reported, "basis": basis}
    return {"value_cr": reported, "source": "balance_sheet", "estimated": False, "tag": "",
            "book_value_cr": reported, "basis": basis}


def net_non_operating_investments(assumptions: DCFAssumptions) -> tuple[float, float]:
    """``(net value added in the bridge, haircut amount)`` of the non-operating investments (v3.0 haircut)."""
    gross = float(assumptions.non_operating_investments_cr)
    haircut = gross * float(assumptions.non_op_investments_haircut_pct)
    return gross - haircut, haircut


def compute_equity_bridge(pv_explicit_fcff: float, pv_terminal_value: float,
                          company: CompanyFinancials, assumptions: DCFAssumptions,
                          cost_of_equity: float | None = None) -> dict:
    """Enterprise value -> equity value -> intrinsic price per share (institutional bridge).

    EV     = PV(explicit FCFF) + PV(terminal value)
    Equity = EV + non-operating investments
                - total debt - lease liabilities - minority interest - preferred stock
                - unfunded pension + cash - employee options
    Balances are the valuation-date balances of ``company.valuation_balance_sheet()`` (interim when available, else
    the latest fiscal year); ``total_debt`` is ex-leases, so ``debt + leases`` equals the reported combined
    borrowings and Ind AS 116 leases are deducted exactly once.
    Shares = fully diluted count built from ``basic_shares_cr`` (, :func:`build_share_bridge`): basic + ESOP
             (the engine's Treasury Stock Method on ``esop_options_cr`` at ``esop_strike_price``, OR the ingest net
             shares, never both) + warrants / convertibles; no dilution input -> ``company.diluted_shares_cr``
    Price  = Equity / diluted shares (Cr);  upside = price / current price - 1.
    The ``less_*`` entries are stored as POSITIVE magnitudes that are subtracted.  Every v2
    input (preferred, pension, ESOP) defaults to ``0.0``, which leaves the v1 numbers exactly unchanged.

    v2.1 temporal alignment: for an annual-only balance sheet with stubbing off (see
    :func:`compute_accretion_params`; anchors the clock to the interim balance-sheet date when there is one) the
    balance-sheet-date equity value is rolled forward to ``valuation_date``:
    ``equity = equity_fy_end x (1 + Ke)^(1 - stub_fraction) - interim_dividends`` (``accretion_factor`` and
    ``interim_dividends_deducted`` are returned; otherwise ``1.0`` / ``0.0`` and ``equity_value`` is untouched).
    ``minority_interest_override_cr`` (when set) replaces the balance-sheet minority interest; v2.2
    ``auto_estimate_nci`` deducts ``company.estimated_minority_interest_cr`` (tagged ``TAG_ESTIMATED_NCI``)
    when the balance sheet reports 0.0 and no override exists (see :func:`resolve_minority_interest`).

    Args:
        pv_explicit_fcff: Sum of discounted explicit-period FCFF (INR Cr).
        pv_terminal_value: Discounted active terminal value (INR Cr).
        company: Company data (latest balance sheet, shares, price).
        assumptions: Provides ``employee_option_value_cr``, ``non_operating_investments_cr``,
            ``preferred_stock_cr``, ``unfunded_pension_cr``, ``esop_options_cr``,
            ``esop_strike_price``.

    Returns:
        dict ``{pv_explicit_fcff, pv_terminal_value, enterprise_value,
        less_total_debt, less_lease_liabilities, less_minority_interest,
        plus_cash, less_options, plus_non_operating_investments, less_preferred_stock,
        less_unfunded_pension, equity_value, basic_shares_cr, tsm_dilution_shares_cr,
        esop_options_cr, esop_strike_price, diluted_shares_cr, intrinsic_price,
        current_price, upside_pct, equity_value_fy_end, accretion_factor, accretion_years,
        interim_dividends_deducted, minority_interest_source, minority_interest_estimated, minority_interest_tag}``.
    """
    vbs = resolve_valuation_balance_sheet(company)
    enterprise_value = pv_explicit_fcff + pv_terminal_value
    debt = float(vbs["total_debt_cr"])                     # ex-leases (ingest contract)
    leases = float(vbs["lease_liabilities_cr"])
    debt_incl_leases = debt + leases                       # equals total_borrowings_incl_leases_cr: deducted ONCE
    mi = resolve_minority_interest(company, assumptions, vbs)
    minority, minority_source = float(mi["value_cr"]), str(mi["source"])
    cash = float(vbs["cash_cr"])
    options = float(assumptions.employee_option_value_cr)
    non_op, non_op_haircut = net_non_operating_investments(assumptions)
    preferred = float(assumptions.preferred_stock_cr)
    pension = float(assumptions.unfunded_pension_cr)
    equity_value = enterprise_value - debt_incl_leases - minority + cash - options
    equity_value = equity_value + non_op - preferred - pension
    equity_value_fy_end = equity_value                     # balance-sheet-date value (FY-end, or interim when anchored)
    roll = compute_roll_forward(company, assumptions)
    accretion_years, interim_dividends = float(roll["years"]), float(roll["interim_dividends_cr"])
    accretion_factor = 1.0
    if accretion_years > 0.0:
        ke_used = _cost_of_equity_for(company, assumptions) if cost_of_equity is None else float(cost_of_equity)
        accretion_factor = (1.0 + ke_used) ** accretion_years
        equity_value = equity_value_fy_end * accretion_factor - interim_dividends
    share_bridge, share_detail = build_share_bridge(company, assumptions, equity_value)
    basic = float(share_bridge["basic_shares_cr"])
    shares = float(share_bridge["fully_diluted_shares_cr"])
    price = equity_value / shares if shares > 0 else _NAN
    current = float(company.current_price)
    return {
        "pv_explicit_fcff": pv_explicit_fcff,
        "pv_terminal_value": pv_terminal_value,
        "enterprise_value": enterprise_value,
        "less_total_debt": debt,
        "less_lease_liabilities": leases,
        "less_minority_interest": minority,
        "plus_cash": cash,
        "less_options": options,
        "plus_non_operating_investments": non_op,
        "non_op_investments_gross": float(assumptions.non_operating_investments_cr),
        "non_op_haircut_pct": float(assumptions.non_op_investments_haircut_pct),
        "non_op_haircut_cr": non_op_haircut,
        "less_preferred_stock": preferred,
        "less_unfunded_pension": pension,
        "equity_value": equity_value,
        "equity_value_fy_end": equity_value_fy_end,
        "accretion_factor": accretion_factor,
        "accretion_years": accretion_years,
        "interim_dividends_deducted": interim_dividends if accretion_years > 0.0 else 0.0,
        "minority_interest_source": minority_source,
        "minority_interest_estimated": bool(mi["estimated"]),
        "minority_interest_tag": str(mi["tag"]),
        "minority_interest_book_cr": float(mi["book_value_cr"]),
        "nci_valuation_basis": str(mi["basis"]),
        "basic_shares_cr": basic,
        "tsm_dilution_shares_cr": shares - basic,          #: ALL dilution above basic (ESOP + warrants)
        "esop_options_cr": float(assumptions.esop_options_cr),
        "esop_strike_price": float(assumptions.esop_strike_price),
        "diluted_shares_cr": shares,
        "fully_diluted_shares_cr": shares,
        "intrinsic_price": price,
        "current_price": current,
        "upside_pct": price / current - 1.0 if current > 0 else _NAN,
        # --- --
        "equity_value_cr": equity_value,
        "less_debt_incl_leases": debt_incl_leases,
        "valuation_anchor": str(vbs["anchor"]),
        "balance_sheet_date": vbs.get("balance_sheet_date") or vbs.get("bs_date"),
        "balance_sheet_basis": str(vbs.get("balance_sheet_basis") or ""),
        "roll_forward_anchor_date": roll["anchor_date"],
        "roll_forward_basis": str(roll["basis"]),
        "roll_forward_clock": str(roll.get("clock_label", "")),
        "ttm_bs_aligned": bool(roll.get("ttm_bs_aligned", False)),
        "share_bridge": share_bridge,
        "share_bridge_detail": share_detail,
    }


def _check(name: str, status: str, detail: str, rule: str) -> dict:
    """Build one audit-check record."""
    return {"check_name": name, "status": status, "detail": detail, "rule_reference": rule}


def _peer_multiple_checks(company: CompanyFinancials, price: float,
                          enterprise_value: float | None, shares_cr: float | None = None,
                          assumptions: DCFAssumptions | None = None) -> list[dict]:
    """Peer relative-valuation sanity check at the intrinsic price.

    Computes the multiples the intrinsic value implies on the latest fiscal year --
    EV / EBITDA (skipped when ``enterprise_value`` is ``None`` or the sector's EV/EBITDA is
    not meaningful, e.g. Banking/NBFC), P/E (price / EPS) and P/B (price / book value per
    share) -- and compares each with ``damodaran_data.get_sector_multiples(company.sector)``.
    ``WARN`` when a multiple is outside the sector band or not meaningful (non-positive
    denominator); otherwise ``PASS``.

    Returns:
        List of ``{check_name, status, detail, rule_reference}`` records.
    """
    bands = get_sector_multiples(_sector_label(company))
    sector = bands["sector"]
    last = company.historical_df.iloc[-1]
    anchor = compute_anchor_figures(company, assumptions)            #: TTM denominators when the anchor is on
    basis_label = "TTM" if anchor["ttm_active"] else "latest"
    shares = float(company.diluted_shares_cr if shares_cr is None else shares_cr)
    rule = ("Relative-valuation cross-check: an intrinsic value far outside the sector's normal trading "
            "band needs an explicit, defensible reason (MANTIS sector multiples table).")
    checks: list[dict] = []

    def _band(name: str, label: str, value: float, band: tuple[float, float], unit: str = "x") -> None:
        lo, hi = band
        if value < lo or value > hi:
            side = "below" if value < lo else "above"
            checks.append(_check(name, "WARN", f"Implied {label} {value:.1f}{unit} is {side} the {sector} band "
                                 f"{lo:.1f}-{hi:.1f}{unit}.", rule))
        else:
            checks.append(_check(name, "PASS", f"Implied {label} {value:.1f}{unit} within the {sector} band "
                                 f"{lo:.1f}-{hi:.1f}{unit}.", rule))

    if enterprise_value is not None and bands["ev_ebitda_applicable"]:
        ebitda = float(anchor["ebitda"])
        if ebitda <= 0 or not enterprise_value > 0:
            checks.append(_check("Peer check: implied EV/EBITDA", "WARN",
                                 f"EV/EBITDA not meaningful (EV INR {enterprise_value:,.0f} Cr, "
                                 f"{basis_label} EBITDA INR {ebitda:,.0f} Cr).", rule))
        else:
            _band("Peer check: implied EV/EBITDA", "EV/EBITDA", enterprise_value / ebitda, bands["ev_ebitda_range"])

    eps = float(anchor["net_income"]) / shares if shares > 0 else _NAN
    if not (eps > 0) or not math.isfinite(price):
        checks.append(_check("Peer check: implied P/E", "WARN",
                             f"P/E not meaningful ({basis_label} EPS INR {eps:,.2f}).", rule))
    else:
        _band("Peer check: implied P/E", "P/E", price / eps, bands["pe_range"])

    bvps = float(last["total_equity"]) / shares if shares > 0 else _NAN
    if not (bvps > 0) or not math.isfinite(price):
        checks.append(_check("Peer check: implied P/B", "WARN",
                             f"P/B not meaningful (latest book value per share INR {bvps:,.2f}).", rule))
    else:
        _band("Peer check: implied P/B", "P/B", price / bvps, bands["pb_range"])
    return checks


def _esop_double_count_check(a: DCFAssumptions) -> list[dict]:
    """``WARN`` when ESOPs are diluted via TSM AND an option value is also deducted."""
    if a.esop_options_cr > 0 and a.employee_option_value_cr > 0:
        return [_check(
            "ESOP dilution counted once", "WARN",
            f"esop_options_cr = {a.esop_options_cr:,.2f} Cr (Treasury Stock Method) and "
            f"employee_option_value_cr = INR {a.employee_option_value_cr:,.0f} Cr are both set: "
            "options may be double counted.",
            "Count each option once: dilute the share count (TSM) OR deduct an option value, not both.")]
    return []


def run_damodaran_audit_checks(result_parts: dict) -> list[dict]:
    """Run Damodaran sanity checks on a completed valuation.

    Args:
        result_parts: dict with keys ``company, assumptions, wacc_breakdown,
            projection_df, terminal_value_breakdown, equity_bridge``.

    Returns:
        list of ``{check_name, status ("PASS"|"WARN"|"FAIL"), detail,
        rule_reference}`` covering: terminal growth vs Rf, terminal ROIC vs
        WACC, TV share of EV, implied exit multiple, interest coverage /
        distress, WACC-g spread, equity value sign, margin vs history and
        sales-to-capital vs sector, plus the v2 governance checks: peer relative
        valuation (implied EV/EBITDA, P/E, P/B vs the sector band, ``WARN`` when outside)
        and ESOP double counting, plus the five v2.1 governance checks (always one row each, appended
        last): ``Historical CapEx Integrity``, ``Non-Op Investments Omission``, ``Minority Interest
        Omission``, ``Dual Terminal Value Divergence`` and ``Fallback Beta Alert``.

        v2.1 re-bases ``Terminal ROIC vs WACC`` for the faded design: a faded ROIC is ``PASS`` (it may
        exceed WACC by construction) unless pinned at the 25 % cap (``WARN``); any ROIC above the cap is a
        ``FAIL``; a user-overridden ROIC is ``WARN`` when it exceeds WACC by > 5 pts.
    """
    a: DCFAssumptions = result_parts["assumptions"]
    company: CompanyFinancials = result_parts["company"]
    w, tv, br = result_parts["wacc_breakdown"], result_parts["terminal_value_breakdown"], result_parts["equity_bridge"]
    wacc, rf, g = w["wacc"], w["rf"], a.terminal_growth
    model_type = result_parts.get("model_type", "fcff")
    checks: list[dict] = []

    # (a) terminal growth <= risk-free rate
    ok = g <= rf + 1e-9
    checks.append(_check(
        "Terminal growth <= clean risk-free rate", "PASS" if ok else "FAIL",
        f"g = {g:.2%} vs clean Rf = {rf:.2%}.",
        "Damodaran: a stable-growth rate cannot exceed the risk-free rate (economy-wide growth cap)."))

    # (b) terminal ROIC vs WACC
    roic = tv["terminal_roic_used"]
    roic_source = tv.get("terminal_roic_source", "user_override")
    roic_n = tv.get("roic_year_n", _NAN)
    if roic > TERMINAL_ROIC_CAP + 1e-9:
        s, d = "FAIL", f"ROIC {roic:.2%} exceeds the {TERMINAL_ROIC_CAP:.0%} hard cap: implausible perpetual excess return."
    elif roic < wacc - 0.005:
        s, d = "WARN", f"ROIC {roic:.2%} < WACC {wacc:.2%}: growth destroys value in perpetuity."
    elif roic_source == "faded_competitive_advantage":
        if roic >= TERMINAL_ROIC_CAP - 1e-9:
            s, d = "WARN", (f"Faded ROIC is pinned at the {TERMINAL_ROIC_CAP:.0%} cap (WACC {wacc:.2%}, Year-N ROIC "
                            f"{roic_n:.2%}): assumes a very durable moat.")
        else:
            s, d = "PASS", (f"Faded ROIC {roic:.2%} = 0.5 x WACC {wacc:.2%} + 0.5 x Year-N ROIC {roic_n:.2%} "
                            f"(floor WACC, cap {TERMINAL_ROIC_CAP:.0%}).")
    elif roic > wacc + 0.05:
        s, d = "WARN", f"User ROIC {roic:.2%} exceeds WACC by > 5 pts: requires a durable moat."
    else:
        s, d = "PASS", f"User ROIC {roic:.2%} vs WACC {wacc:.2%}: consistent with competitive convergence."
    checks.append(_check("Terminal ROIC vs WACC", s, d,
                         "Damodaran: excess returns fade toward WACC; v2.1 fades half-way from the Year-N ROIC "
                         "and caps at 25 %."))

    # (c) TV share of EV
    ev = br["enterprise_value"]
    share = br["pv_terminal_value"] / ev if ev > 0 else _NAN
    if math.isnan(share) or ev <= 0:
        s, d = "FAIL", "Enterprise value is not positive."
    elif share > 1.0:
        s, d = "FAIL", f"TV = {share:.0%} of EV: explicit-period cash flows are negative."
    elif share > 0.80:
        s, d = "WARN", f"TV = {share:.0%} of EV (> 80 %): value is dominated by the terminal assumptions."
    else:
        s, d = "PASS", f"TV = {share:.0%} of EV."
    checks.append(_check("Terminal value share of EV", s, d,
                         "Damodaran: a TV above ~80 % of value signals an over-reliance on terminal assumptions."))

    # (d) implied exit multiple sanity
    mult = tv["implied_exit_ev_ebitda"]
    if math.isnan(mult) or mult <= 0:
        s, d = "FAIL", "Implied exit EV/EBITDA is undefined or non-positive."
    elif 4.0 <= mult <= 25.0:
        s, d = "PASS", f"Implied exit EV/EBITDA = {mult:.1f}x (sane band 4-25x); assumed exit multiple = {a.exit_ev_ebitda_multiple:.1f}x."
    else:
        s, d = "WARN", f"Implied exit EV/EBITDA = {mult:.1f}x is outside the 4-25x band."
    checks.append(_check("Implied exit EV/EBITDA", s, d,
                         "Damodaran: cross-check the Gordon TV against what a pricing multiple would imply."))

    # (e) interest coverage / distress
    icr = w["icr"]
    if isinstance(icr, float) and math.isnan(icr):
        s, d = "WARN", "ICR unavailable; synthetic-rating fallback ICR was used."
    elif icr < 0 and model_type == "convergence_fcff":
        s, d = "WARN", (f"ICR = {icr:.2f}: negative EBIT is expected for a loss-making convergence "
                        f"company; synthetic rating {w['synthetic_rating']} raises the cost of debt.")
    elif icr < 0:
        s, d = "FAIL", f"ICR = {icr:.2f}: negative EBIT; distress, synthetic rating {w['synthetic_rating']}."
    elif icr < 1.5:
        s, d = "WARN", f"ICR = {icr:.2f}: weak coverage, synthetic rating {w['synthetic_rating']}."
    else:
        icr_txt = "inf (no interest expense)" if math.isinf(icr) else f"{icr:.2f}"
        s, d = "PASS", f"ICR = {icr_txt}, synthetic rating {w['synthetic_rating']}."
    checks.append(_check("Interest coverage / distress", s, d,
                         "Damodaran: synthetic ratings from ICR; ICR < 1.5 indicates distress risk in the cost of debt."))

    # (f) WACC - g spread
    spread = wacc - g
    s = "FAIL" if spread <= 0 else ("WARN" if spread < 0.015 else "PASS")
    checks.append(_check("WACC minus terminal growth", s,
                         f"WACC {wacc:.2%} - g {g:.2%} = {spread:.2%}.",
                         "A thin spread makes the Gordon TV explode; Damodaran warns against WACC ~ g."))

    # (g) equity value
    s = "PASS" if br["equity_value"] > 0 else "FAIL"
    checks.append(_check("Equity value positive", s,
                         f"Equity value = INR {br['equity_value']:,.0f} Cr.",
                         "Limited liability: equity cannot be worth less than zero."))

    # (h) target margin vs history
    hist_margin = float(compute_cleaned_history_stats(company)["ebit_margin_best_clean"])   # v3.0: CLEANED best margin
    if model_type == "convergence_fcff":
        bench = float(get_sector_benchmarks(_sector_label(company))["target_operating_margin"])
        if abs(a.target_ebit_margin - bench) > 0.05:
            s, d = "WARN", f"Target margin {a.target_ebit_margin:.1%} deviates > 5 pts from the sector benchmark {bench:.1%}."
        else:
            s, d = "PASS", f"Target margin {a.target_ebit_margin:.1%} vs sector benchmark {bench:.1%} (sector convergence)."
    elif not math.isnan(hist_margin) and a.target_ebit_margin > hist_margin + GOV_MARGIN_TOLERANCE:
        s, d = "WARN", (f"Target margin {a.target_ebit_margin:.1%} is > {GOV_MARGIN_TOLERANCE * 1e4:.0f} bps above the best "
                        f"cleaned historical margin {hist_margin:.1%}.")
    else:
        s, d = "PASS", f"Target margin {a.target_ebit_margin:.1%} vs best cleaned historical {hist_margin:.1%}."
    checks.append(_check("Target margin vs history", s, d,
                         "Damodaran: margin convergence targets should be defensible against history and sector."))

    # (i) sales-to-capital vs sector
    sector = get_sector_benchmarks(_sector_label(company))
    ratio = a.sales_to_capital_ratio / sector["avg_sales_to_capital"]
    if ratio > GOV_S2C_TOLERANCE or ratio < 1.0 / 3.0:
        s = "WARN"
    else:
        s = "PASS"
    checks.append(_check("Sales-to-capital vs sector", s,
                         f"S/C = {a.sales_to_capital_ratio:.2f} vs {sector['sector']} benchmark "
                         f"{sector['avg_sales_to_capital']:.2f} ({ratio:.1f}x).",
                         "Damodaran: reinvestment efficiency should be consistent with industry capital intensity."))

    # (j) peer relative valuation (implied multiples at the intrinsic price vs the sector band)
    checks.extend(_peer_multiple_checks(company, float(br["intrinsic_price"]), float(br["enterprise_value"]),
                                        float(br["diluted_shares_cr"]), a))
    # (k) ESOP double counting
    checks.extend(_esop_double_count_check(a))
    # (l) v2.1 governance checks
    checks.extend(_v21_governance_checks(company, a, w, tv, br))
    # (l2) v3.0 strict governance checks (six rows, always emitted)
    checks.extend(_v30_governance_checks(company, a, w, tv, br))
    # (m) v2.2 conglomerate SOTP flag
    checks.extend(_conglomerate_sotp_checks(company, a, br))
    return checks


def _is_conglomerate(company: CompanyFinancials) -> bool:
    """True for a diversified / conglomerate classification (sector ``Diversified`` or 'conglomerate' text).

    Deliberately reads the RAW sector / industry strings: ``_sector_label`` falls back to "Diversified" for any
    unmapped sector, which would flag every unclassified company.
    """
    sector = str(getattr(company, "sector", "") or "").strip().lower()
    industry = str(getattr(company, "industry", "") or "").strip().lower()
    return sector == "diversified" or "conglomerate" in sector or "conglomerate" in industry


def _route_id_of(company: CompanyFinancials) -> str | None:
    """``sector_router`` route id for ``company`` (lazy import: the router imports this module), ``None`` if unavailable."""
    try:
        from sector_router import route_company       # noqa: PLC0415 - circular at import time, fine at call time
        return str(route_company(company).route_id)
    except Exception:  # noqa: BLE001 - governance must never sink the valuation
        return None


def conglomerate_sotp_metrics(company: CompanyFinancials, assumptions: DCFAssumptions, ev: float,
                              route_id: str | None = None) -> dict:
    """``{"applies", "non_op_cr", "ev_cr", "pct_of_ev", "route_conglomerate"}`` for the conglomerate SOTP flag.

    ``applies`` is True whenever the sector route is ``conglomerate`` (``route_id`` when given, else the router's verdict,
    else the raw sector / industry classification).  Book non-operating investments are NOT a precondition: listed
    associates (for example a hotels or FMCG-adjacent arm) carry a low book value while holding a large market value.
    For a company the router does not call a conglomerate the legacy rule still applies: diversified classification AND
    ``ev > 0`` AND ``non_operating_investments_cr / ev > 10 %``.
    """
    non_op = float(assumptions.non_operating_investments_cr)
    ev = float(ev)
    pct = non_op / ev if ev > 0.0 else _NAN
    rid = route_id if route_id is not None else _route_id_of(company)
    route_flag = bool(_is_conglomerate(company)) if rid is None else rid == "conglomerate"
    legacy = bool(_is_conglomerate(company) and ev > 0.0 and math.isfinite(pct)
                  and pct > SOTP_NON_OP_PCT_OF_EV_THRESHOLD)
    return {"applies": bool(route_flag or legacy), "non_op_cr": non_op, "ev_cr": ev, "pct_of_ev": pct,
            "route_conglomerate": bool(route_flag)}


def _conglomerate_sotp_checks(company: CompanyFinancials, a: DCFAssumptions, br: dict,
                              route_id: str | None = None) -> list[dict]:
    """WARN ``Conglomerate SOTP Recommended``.

    Conglomerate route: always exactly one record (WARN, or PASS once a SOTP cross-check is supplied through
    ``segment_inputs``), so the governance count stays constant.  Other companies: added only when the legacy
    diversified / non-operating-investment rule fires and no SOTP was supplied.
    """
    m = conglomerate_sotp_metrics(company, a, float(br["enterprise_value"]), route_id)
    name = "Conglomerate SOTP Recommended"
    rule = ("A single consolidated DCF blends segments with different risk, growth and capital intensity; "
            "a SOTP is the cross-check, and listed associates sit at book value in the balance sheet while their "
            "market value can be far higher.")
    if m["route_conglomerate"]:
        if a.segment_inputs:
            return [_check(name, "PASS", "Conglomerate route: a SOTP cross-check is supplied through segment_inputs and "
                           "reported next to the consolidated DCF.", rule)]
        share = (f" (book non-operating investments {m['non_op_cr']:,.0f} Cr = {m['pct_of_ev']:.1%} of EV "
                 f"{m['ev_cr']:,.0f} Cr, which understates listed associates held at book)"
                 if math.isfinite(m["pct_of_ev"]) else "")
        return [_check(name, "WARN",
                       f"Conglomerate route{share}; run a Sum-of-the-Parts valuation alongside the consolidated DCF.",
                       rule)]
    if a.segment_inputs or not m["applies"]:      # a SOTP cross-check was supplied, or no flag fires
        return []
    return [_check(name, "WARN",
                   f"Diversified / conglomerate with non-operating investments {m['non_op_cr']:,.0f} Cr = "
                   f"{m['pct_of_ev']:.1%} of EV {m['ev_cr']:,.0f} Cr (> {SOTP_NON_OP_PCT_OF_EV_THRESHOLD:.0%}); "
                   "run a Sum-of-the-Parts valuation alongside the consolidated DCF.", rule)]


def _v21_governance_checks(company: CompanyFinancials, a: DCFAssumptions, w: dict, tv: dict,
                           br: dict) -> list[dict]:
    """The five v2.1 governance checks (each always emits exactly one record; zero-denominator safe)."""
    hist = company.historical_df
    last = hist.iloc[-1]
    checks: list[dict] = []

    # 1. Historical CapEx integrity
    bad_years = [str(y) for y in hist.index[(hist["revenue"] > 0.0) & (hist["capex"] <= 0.0)]]
    if bad_years:
        s, d = "WARN", (f"CapEx <= 0 while revenue > 0 in {bad_years}: demerger / disposal artifact or missing "
                        "data; those years are excluded from the incremental sales-to-capital estimate.")
    else:
        s, d = "PASS", f"CapEx > 0 in all {len(hist)} historical years with revenue > 0."
    checks.append(_check("Historical CapEx Integrity", s, d,
                         "Reinvestment history must be observable: zero / negative capex with positive revenue "
                         "distorts historical sales-to-capital."))

    # 2. Non-operating investments omission
    ebit, ebt, interest = float(last["ebit"]), float(last["ebt"]), float(last["interest_expense"])
    other_income = ebt - ebit + interest          # EBT = EBIT + other income - interest
    non_op = float(a.non_operating_investments_cr)
    if ebit > 0.0:
        ratio = other_income / ebit
        if ratio > OTHER_INCOME_OMISSION_THRESHOLD and non_op == 0.0:
            s, d = "FAIL", (f"Other income {other_income:,.0f} Cr = {ratio:.1%} of EBIT (> "
                            f"{OTHER_INCOME_OMISSION_THRESHOLD:.0%}) but non-operating investments are 0.0 Cr: the "
                            "income-producing assets are neither in EV nor added back in the equity bridge.")
        else:
            s, d = "PASS", (f"Other income {other_income:,.0f} Cr = {ratio:.1%} of EBIT; non-operating "
                            f"investments {non_op:,.0f} Cr.")
    else:
        s, d = "PASS", f"EBIT {ebit:,.0f} Cr <= 0: other-income / EBIT test not applicable."
    checks.append(_check("Non-Op Investments Omission", s, d,
                         "Investment income lives outside EBIT, so the investments that earn it must be added "
                         "to equity value."))

    # 3. Minority interest omission
    net_income = float(last["net_income"])
    mi_info = resolve_minority_interest(company, a)
    minority = float(mi_info["value_cr"])
    if net_income > 0.0:
        leakage = (ebt - float(last["tax_expense"]) - net_income) / net_income
        if leakage > MINORITY_OMISSION_THRESHOLD and minority == 0.0:
            s, d = "WARN", (f"(EBT - Tax - Net Income) / Net Income = {leakage:.1%} (> "
                            f"{MINORITY_OMISSION_THRESHOLD:.0%}) with minority interest 0.0 Cr: profit leaks to "
                            "non-controlling holders that the bridge does not deduct.")
        else:
            s, d = "PASS", (f"Profit leakage {leakage:.1%} of net income; minority interest {minority:,.0f} Cr"
                            + (f" {mi_info['tag']}." if mi_info["estimated"] else "."))
    else:
        s, d = "PASS", f"Net income {net_income:,.0f} Cr <= 0: minority-leakage test not applicable."
    checks.append(_check("Minority Interest Omission", s, d,
                         "Consolidated EV includes 100 % of subsidiaries; the NCI share must be deducted."))

    # 4. Dual terminal value divergence
    active_ev = float(br["enterprise_value"])
    gordon_pv, exit_pv = tv.get("pv_gordon_tv", _NAN), tv.get("pv_exit_multiple_tv", _NAN)
    if (tv.get("gordon_feasible") and np.isfinite(gordon_pv) and np.isfinite(exit_pv) and active_ev > 0.0):
        pv_explicit = float(br["pv_explicit_fcff"])
        gap = abs((pv_explicit + gordon_pv) - (pv_explicit + exit_pv)) / active_ev
        if gap > DUAL_TV_DIVERGENCE_THRESHOLD:
            s, d = "WARN", (f"Gordon EV {pv_explicit + gordon_pv:,.0f} Cr vs exit-multiple EV "
                            f"{pv_explicit + exit_pv:,.0f} Cr differ by {gap:.0%} of the active EV (> "
                            f"{DUAL_TV_DIVERGENCE_THRESHOLD:.0%}).")
        else:
            s, d = "PASS", f"Gordon and exit-multiple EV differ by {gap:.0%} of the active EV."
    else:
        s, d = "PASS", "Dual terminal-value comparison not applicable (Gordon undefined or active EV <= 0)."
    checks.append(_check("Dual Terminal Value Divergence", s, d,
                         "Two independent terminal-value methods should corroborate each other."))

    # 5. Fallback beta alert
    code = w.get("beta_source_code", _beta_source_code(company, a))
    # v3.0: judge the beta the SOURCE returned (before cash adjustment / blending), not the transformed one
    beta_used = float(w.get("equity_beta_input", w["levered_beta"])) if code == "nse_regression_2y" \
        else float(w["levered_beta"])
    effective_beta = float(w["levered_beta"])                           # the beta the WACC / Section 3 really uses
    raw_diag = (getattr(company, "beta_diagnostics", None) or {}).get("raw_regression_beta")
    raw_beta = float(raw_diag) if isinstance(raw_diag, (int, float)) and math.isfinite(float(raw_diag)) else None
    adj_op = w.get("operating_beta_adjustment") or {}
    blend = w.get("beta_blend") or {}
    steps = []
    if isinstance(adj_op, dict) and adj_op.get("applied"):
        steps.append("cash-adj.")
    if isinstance(blend, dict) and blend.get("applied"):
        steps.append("50/50 blended")
    detail_bits = []
    if raw_beta is not None and code == "nse_regression_2y":
        detail_bits.append(f"raw NSE 2y = {raw_beta:.3f}")
    elif code == "user_override":
        detail_bits.append("analyst override")
    else:
        detail_bits.append(f"source {code}")
    if steps:
        detail_bits.append(" & ".join(steps))
    beta_text = f"Beta used = {effective_beta:.2f} ({', '.join(detail_bits)})"
    if abs(beta_used - 1.0) < 1e-6 and code != "user_override":
        s, d = "WARN", f"{beta_text}: the source beta ({beta_used:.4f}) is indistinguishable from a silent 1.0 fallback."
    else:
        s, d = "PASS", f"{beta_text}."
    checks.append(_check("Fallback Beta Alert", s, d,
                         "A beta of exactly 1.0 that was not entered by the analyst signals a failed beta source."))
    return checks


def _is_overridden(a: DCFAssumptions, key: str) -> bool:
    """True when the analyst (or an approved AI proposal) set this input."""
    return a.assumption_lineage.get(key) in OVERRIDE_TAGS


def _macro_age_days(a: DCFAssumptions) -> int:
    """Days from the macro snapshot in force (pinned ``MACRO_DATA_AS_OF`` or a live sync date) to the valuation date."""
    val_date = _parse_valuation_date(a.valuation_date)
    return macro_data_age_days(val_date) if a.macro_as_of is None else int((val_date - a.macro_as_of_date).days)


def _macro_freshness_check(a: DCFAssumptions) -> dict:
    """``Macro Input Freshness``: WARN when the macro snapshot is > 60 days old and the G-Sec yield was not overridden.

: the snapshot date is ``macro_as_of`` (a live sync from ``sync_live_macro_and_damodaran`` re-dates it) and
    otherwise the pinned ``MACRO_DATA_AS_OF`` (14 Dec 2026 baseline).  A negative age (valuation date before the
    snapshot) counts as fresh.
    """
    age = _macro_age_days(a)
    overridden = _is_overridden(a, "india_10y_gsec")
    live = a.macro_source != "pinned"
    if age > GOV_MACRO_STALE_DAYS and not overridden:
        s, d = "WARN", (f"The macro table is {age} days old at the valuation date (> {GOV_MACRO_STALE_DAYS}) and the "
                        "10Y G-Sec yield was not overridden: Rf / ERP may be stale.")
    else:
        _sl = {"partial_live": "live market / Damodaran macro sync",
               "live": "live market & Damodaran sync",
               "pinned": "pinned Damodaran macro table"}.get(str(a.macro_source), str(a.macro_source))
        s, d = "PASS", (f"Macro table age {age} days (limit {GOV_MACRO_STALE_DAYS})"
                        + (f"; macro source {_sl} dated {a.macro_as_of_date.isoformat()}" if live else "")
                        + ("; the 10Y G-Sec yield is analyst-overridden." if overridden else "."))
    return _check("Macro Input Freshness", s, d,
                  "Risk-free rate and ERP move with the market; a stale snapshot silently mis-prices the discount rate.")


def _beta_precision_check(company: CompanyFinancials) -> dict:
    """``Beta Precision (SE / R\u00b2)``: WARN when the regression is imprecise (SE > 0.12 or R\u00b2 < 0.20)."""
    prec = _beta_precision(company)
    name = "Beta Precision (SE / R\u00b2)"
    rule = "A regression beta with a wide standard error or low R\u00b2 is mostly noise; weight it with a bottom-up beta."
    if not prec["regression"]:
        return _check(name, "PASS", f"Not applicable: beta source is '{getattr(company, 'beta_source', 'unknown')}'.", rule)
    se, r2 = prec["std_error"], prec["r_squared"]
    bad = (math.isfinite(se) and se > GOV_BETA_SE) or (math.isfinite(r2) and r2 < GOV_BETA_R2)
    _bm_label = {"^CRSLDX": "Nifty 500", "^NSEI": "Nifty 50"}.get(str(prec.get("benchmark") or ""), prec.get("benchmark") or "index")
    detail = (f"Regression vs {_bm_label}: SE {se:.3f} (limit {GOV_BETA_SE:.2f}), R\u00b2 {r2:.2f} "
              f"(floor {GOV_BETA_R2:.2f}), {prec['n_obs']} observations.") if (math.isfinite(se) or math.isfinite(r2)) \
        else "Regression precision statistics were not recorded."
    return _check(name, "WARN" if bad else "PASS", detail, rule)


def _v30_governance_checks(company: CompanyFinancials, a: DCFAssumptions, w: dict, tv: dict, br: dict) -> list[dict]:
    """The six v3.0 governance checks (each always emits exactly one record)."""
    hist = company.historical_df
    last = hist.iloc[-1]
    checks: list[dict] = []

    # 1. Year-1 growth vs latest actual
    latest = compute_latest_actual_growth(company, a)
    if math.isfinite(latest):
        if a.initial_rev_growth > latest + GOV_GROWTH_TOLERANCE:
            s, d = "WARN", (f"Year-1 growth {a.initial_rev_growth:.2%} exceeds the latest actual growth {latest:.2%} by "
                            f"{(a.initial_rev_growth - latest) * 1e4:.0f} bps (> {GOV_GROWTH_TOLERANCE * 1e4:.0f} bps).")
        else:
            s, d = "PASS", f"Year-1 growth {a.initial_rev_growth:.2%} vs latest actual growth {latest:.2%}."
    else:
        s, d = "PASS", "Latest actual growth is not computable (fewer than two years of revenue)."
    checks.append(_check("Year-1 Growth vs. Latest Actual", s, d,
                         "A forecast that starts above the current run-rate needs an explicit catalyst."))

    # 2. Macro freshness
    checks.append(_macro_freshness_check(a))

    # 3. Beta precision
    checks.append(_beta_precision_check(company))

    # 4. Minority interest adequacy
    m = nci_leakage_metrics(company)
    deducted = float(br["less_minority_interest"])
    if math.isfinite(m["leakage_ratio"]) and m["leakage_ratio"] > MINORITY_OMISSION_THRESHOLD:
        floor = NCI_ADEQUACY_FRACTION * m["required_cr"]
        if deducted < floor:
            s, d = "WARN", (f"Leakage {m['leakage_ratio']:.1%} of net income ({m['leakage_cr']:,.0f} Cr x sector median P/E "
                            f"{m['sector_median_pe']:.1f} = {m['required_cr']:,.0f} Cr); deducted NCI {deducted:,.0f} Cr is "
                            f"below {NCI_ADEQUACY_FRACTION:.0%} of that ({floor:,.0f} Cr): book value understates the claim.")
        else:
            s, d = "PASS", (f"Leakage {m['leakage_ratio']:.1%} of net income; deducted NCI {deducted:,.0f} Cr covers "
                            f"\u2265 {NCI_ADEQUACY_FRACTION:.0%} of {m['required_cr']:,.0f} Cr.")
    else:
        ratio_txt = "not computable" if not math.isfinite(m["leakage_ratio"]) else f"{m['leakage_ratio']:.1%}"
        s, d = "PASS", f"NCI leakage {ratio_txt} of net income: adequacy test not triggered."
    checks.append(_check("Minority Interest Adequacy", s, d,
                         "The deducted NCI must be commensurate with the profit share that leaks to outside holders."))

    # 5. Terminal FCFF cliff
    cliff = tv.get("terminal_fcff_cliff_pct", _NAN)
    if isinstance(cliff, float) and math.isfinite(cliff):
        if abs(cliff) > GOV_TERMINAL_CLIFF:
            s, d = "WARN", (f"Normalised terminal FCFF is {cliff:+.1%} versus Year-N FCFF grown at g (|cliff| > "
                            f"{GOV_TERMINAL_CLIFF:.0%}): the Year-N -> terminal reinvestment step is discontinuous.")
        else:
            s, d = "PASS", f"Terminal FCFF cliff {cliff:+.1%} (limit \u00b1{GOV_TERMINAL_CLIFF:.0%})."
    else:
        s, d = "PASS", "Terminal FCFF cliff not computable (Year-N FCFF <= 0)."
    checks.append(_check("Terminal FCFF Cliff", s, d,
                         "Explicit-period reinvestment should flow smoothly into the terminal reinvestment rate g / ROIC."))

    # 6. Lease double-count: judged strictly on the VALUATION-DATE balance sheet (interim when anchored, else the latest FY).
    #    Interim leases are never compared with a stale fiscal-year borrowings spike once interim borrowings normalised.
    vbs = resolve_valuation_balance_sheet(company)
    val_date_leases, val_date_borrowings = float(vbs["lease_liabilities_cr"]), float(vbs["total_debt_cr"])
    lease, debt_ex = val_date_leases, val_date_borrowings
    combined = float(vbs["total_borrowings_incl_leases_cr"])
    deducted = bool(vbs["lease_deducted_from_borrowings"])
    exceeds = bool(vbs["lease_exceeds_borrowings"]) or float(vbs["borrowings_reconcile_gap_cr"]) > LEASE_RECONCILE_TOL_CR
    jump = False
    prior_debt = None
    if vbs["anchor"] == "interim":
        # borrowings at the interim date versus the latest fiscal year-end (the balance sheet the interim one replaced)
        prior_debt = float(hist["total_debt"].iloc[-1]) if len(hist) >= 1 else None
    elif len(hist) >= 2:
        prior_debt = float(hist["total_debt"].iloc[-2])
    if prior_debt is not None:
        jump = val_date_borrowings > DEBT_JUMP_MULTIPLE * prior_debt and (val_date_borrowings - prior_debt) > DEBT_JUMP_MIN_DELTA_CR
    if exceeds:
        s, d = "WARN", (f"Lease liabilities {lease:,.0f} Cr exceed the reported borrowings {combined:,.0f} Cr: debt ex-leases is "
                        f"floored at {debt_ex:,.0f} Cr, so verify that the borrowings row really includes Ind AS 116 leases.")
    elif deducted:
        s, d = "PASS", (f"Leases {lease:,.0f} Cr are netted once from combined borrowings {combined:,.0f} Cr: debt ex-leases "
                        f"{debt_ex:,.0f} Cr + leases = {float(vbs['debt_incl_leases_cr']):,.0f} Cr is deducted a single time "
                        f"in the bridge and the WACC ({vbs['anchor']} balance sheet).")
    elif lease > 0.0 and jump:
        s, d = "WARN", (f"Lease liabilities {lease:,.0f} Cr are reported AND valuation-date Borrowings jumped to "
                        f"{val_date_borrowings:,.0f} Cr from {prior_debt:,.0f} Cr: verify "
                        "that Borrowings excludes Ind AS 116 leases, otherwise they are deducted twice.")
    elif lease > 0.0:
        s, d = "PASS", (f"Lease liabilities {lease:,.0f} Cr are reported separately against valuation-date borrowings "
                        f"{val_date_borrowings:,.0f} Cr ({vbs['anchor']} balance sheet); no unexplained borrowings jump, "
                        "but ingest did not confirm the netting.")
    else:
        s, d = "PASS", "No separately reported lease liability to double count."
    checks.append(_check("Lease Double-Count Check", s, d,
                         "Debt and Ind AS 116 leases are deducted separately; a lease sitting in both double-counts."))
    up_fcff = float(br.get("upside_pct", _NAN))
    if math.isfinite(up_fcff) and abs(up_fcff) > 0.25:
        s_div, d_div = "WARN", (f"Intrinsic value diverges {up_fcff:+.1%} from market price (> 25% threshold): review WACC, "
                                "normalized margin / cycle anchor, Year-1 growth, and net debt / leverage sensitivity.")
    else:
        s_div, d_div = "PASS", (f"Intrinsic value is within 25% of market price ({up_fcff:+.1%})."
                                if math.isfinite(up_fcff) else "Market price unavailable for divergence check.")
    checks.append(_check("Market price divergence", s_div, d_div,
                         "Large divergence (> 25%) on a liquid stock warrants reviewing discount rate, cycle-margin anchor, and leverage."))
    return checks


# --------------------------------------------------------------------------- #
# Route A - Excess Return (Residual Income) model for financial services
# --------------------------------------------------------------------------- #
def compute_terminal_payout_ratio(terminal_growth: float, terminal_roe: float) -> float:
    """Sustainable terminal payout ratio = 1 - g / ROE (clipped to [0, 1]).

    In stable growth, book value must grow at g, so retention = g / ROE.  If
    g > ROE the formula would imply negative payout (equity issuance); the ratio
    is clipped at 0 and the audit flags the inconsistency.

    Args:
        terminal_growth: Perpetual growth of book value / earnings (decimal).
        terminal_roe: Terminal return on equity (decimal, > 0).

    Raises:
        TerminalValueError: if ``terminal_roe <= 0``.
    """
    if terminal_roe <= 0:
        raise TerminalValueError(f"Terminal ROE must be positive, got {terminal_roe:.2%}.")
    return float(min(max(1.0 - terminal_growth / terminal_roe, 0.0), 1.0))


def compute_excess_return_projections(bv0: float, ke: float, initial_roe: float, terminal_roe: float,
                                      initial_payout: float, terminal_payout: float,
                                      forecast_years: int, stub_fraction: float | None = None,
                                      mid_year: bool = True) -> pd.DataFrame:
    """Project the residual-income schedule for Years 1..N (end-of-year discounting).

    With ``stub_fraction`` given (stub-period mode) Year 1's excess return is scaled by the
    stub fraction and every year is discounted on the :func:`compute_discount_timing` grid
    (mid-period when ``mid_year`` is True, year-end otherwise).  ``stub_fraction=None`` is
    the v1 behaviour (year-end timing ``t``, full Year 1).  Book value, net income and
    dividends always roll forward over the full fiscal year; only the valued cash flow is
    prorated.

    For t = 1..N, with w_t = (t-1)/(N-1) (Year 1 = initial, Year N = terminal):
        roe_t          = initial_roe    + (terminal_roe    - initial_roe)    x w_t
        payout_ratio_t = initial_payout + (terminal_payout - initial_payout) x w_t
        net_income_t   = bv_start_t x roe_t
        equity_charge_t= bv_start_t x Ke
        excess_return_t= net_income_t - equity_charge_t
        pv_excess_t    = excess_return_t / (1 + Ke)^t
        bv_end_t       = bv_start_t + net_income_t x (1 - payout_ratio_t)
        bv_start_{t+1} = bv_end_t                       (bv_start_1 = BV_0)

    Args:
        bv0: Starting book value of equity BV_0 (INR Cr).
        ke: Cost of equity (decimal).
        initial_roe: ROE in Year 1.
        terminal_roe: ROE reached in Year N.
        initial_payout: Dividend payout ratio in Year 1.
        terminal_payout: Payout ratio reached in Year N.
        forecast_years: N (5 or 10).
        stub_fraction: ``None`` (v1 timing) or the stub fraction of Year 1.
        mid_year: Mid-period discounting when ``stub_fraction`` is given.

    Returns:
        DataFrame indexed ``"Year 1".."Year N"`` with columns ``roe, payout_ratio,
        bv_start, net_income, equity_charge, excess_return, discount_factor,
        pv_excess_return, dividends, retained_earnings, bv_end, book_growth`` plus
        ``cash_flow_fraction`` and ``discount_timing``.  ``excess_return`` is the full-year
        figure; ``pv_excess_return`` = ``excess_return x cash_flow_fraction x discount_factor``.
    """
    n = int(forecast_years)
    rows: list[dict] = []
    bv_start = float(bv0)
    for t in range(1, n + 1):
        w = (t - 1) / (n - 1) if n > 1 else 1.0
        roe_t = initial_roe + (terminal_roe - initial_roe) * w
        payout_t = initial_payout + (terminal_payout - initial_payout) * w
        net_income = bv_start * roe_t
        equity_charge = bv_start * ke
        excess_return = net_income - equity_charge
        eff_stub = 1.0 if stub_fraction is None else float(stub_fraction)
        fraction = float(stub_fraction) if (stub_fraction is not None and t == 1) else 1.0
        timing = compute_discount_timing(t, eff_stub, mid_year)
        discount_factor = (1.0 + ke) ** (-timing)
        dividends = net_income * payout_t
        retained = net_income * (1.0 - payout_t)
        bv_end = bv_start + retained
        rows.append({
            "roe": roe_t, "payout_ratio": payout_t, "bv_start": bv_start, "net_income": net_income,
            "equity_charge": equity_charge, "excess_return": excess_return,
            "discount_factor": discount_factor,
            "pv_excess_return": excess_return * fraction * discount_factor,
            "dividends": dividends, "retained_earnings": retained, "bv_end": bv_end,
            "book_growth": bv_end / bv_start - 1.0 if bv_start != 0 else _NAN,
            "cash_flow_fraction": fraction, "discount_timing": timing,
        })
        bv_start = bv_end
    out = pd.DataFrame(rows, index=[f"Year {t}" for t in range(1, n + 1)])
    out.index.name = "year"
    out.attrs.update({"bv0": float(bv0), "ke": ke})
    return out


def compute_excess_return_terminal(bv_end_n: float, terminal_roe: float, ke: float,
                                   terminal_growth: float, forecast_years: int,
                                   discount_timing: float | None = None) -> dict:
    """Terminal excess-return value (Gordon growth on residual income).

        terminal_er    = bv_end_N x (terminal_roe - Ke) / (Ke - g)       (value at year N)
        pv_terminal_er = terminal_er / (1 + Ke)^N

    Args:
        bv_end_n: Book value at the end of Year N (INR Cr).
        terminal_roe: Perpetual ROE.
        ke: Cost of equity.
        terminal_growth: Perpetual growth g.
        forecast_years: N.
        discount_timing: Years from the valuation date at which the terminal value is
            struck; ``None`` -> ``N`` (v1).  Stub mode passes the timing of the Year-N cash flow.

    Returns:
        dict ``{terminal_er, pv_terminal_er, discount_factor, excess_roe_spread,
        ke_minus_g, terminal_excess_return_next_year, bv_end_n}``.

    Raises:
        TerminalValueError: if ``Ke <= g``.
    """
    spread = ke - terminal_growth
    if spread <= 0:
        raise TerminalValueError(
            f"Excess return terminal value undefined: Ke ({ke:.2%}) must exceed terminal growth ({terminal_growth:.2%}).")
    next_year_er = bv_end_n * (terminal_roe - ke)
    terminal_er = next_year_er / spread
    discount_factor = ((1.0 + ke) ** (-int(forecast_years)) if discount_timing is None
                       else (1.0 + ke) ** (-float(discount_timing)))
    return {
        "terminal_er": terminal_er, "pv_terminal_er": terminal_er * discount_factor,
        "discount_factor": discount_factor, "excess_roe_spread": terminal_roe - ke,
        "ke_minus_g": spread, "terminal_excess_return_next_year": next_year_er,
        "bv_end_n": bv_end_n,
    }


def run_excess_return_valuation(bv0: float, shares_cr: float, ke: float, terminal_growth: float,
                                initial_roe: float, terminal_roe: float,
                                initial_payout_ratio: float | None, forecast_years: int,
                                option_value_cr: float = 0.0, current_price: float = _NAN,
                                terminal_payout_ratio: float | None = None,
                                esop_options_cr: float = 0.0, esop_strike_price: float = 0.0,
                                stub_fraction: float | None = None, mid_year: bool = True,
                                accretion_years: float = 0.0, interim_dividends_cr: float = 0.0) -> dict:
    """Value equity directly: BV_0 + PV(excess returns) + PV(terminal excess return).

    No WACC, no enterprise value, no debt deduction, no working capital.
        Total equity = BV_0 + sum(pv_excess_return_t) + pv_terminal_er - options
        Price        = Total equity / diluted shares (Cr)

    Args:
        bv0: Starting book equity (INR Cr).
        shares_cr: Diluted shares (Cr).
        ke: Cost of equity (decimal).
        terminal_growth: Perpetual growth (must be < Ke).
        initial_roe, terminal_roe: ROE fade endpoints.
        initial_payout_ratio: Year-1 payout; ``None`` -> the terminal payout.
        forecast_years: 5 or 10.
        option_value_cr: Employee option value deducted (INR Cr).
        current_price: Market price for the upside calculation.
        terminal_payout_ratio: Override; default ``1 - g / terminal_roe`` (clipped).
        esop_options_cr, esop_strike_price: ESOPs diluted with the Treasury Stock Method
            (zero options -> ``shares_cr`` is used unchanged).
        stub_fraction, mid_year: Stub-period timing (see
            :func:`compute_excess_return_projections`); ``None`` -> v1 year-end timing.
        accretion_years, interim_dividends_cr: v2.1 FY-end -> valuation-date roll-forward for annual-only
            balance sheets: ``equity = equity_fy_end x (1 + Ke)^accretion_years - interim_dividends_cr``
            (defaults ``0.0`` leave the value untouched).

    Returns:
        dict with ``projection_df`` (explicit years + ``"Terminal"`` row),
        ``terminal`` (see :func:`compute_excess_return_terminal`),
        ``pv_excess_returns, pv_terminal_er, book_value_0, equity_value,
        intrinsic_price, upside_pct, price_to_book, initial_payout_ratio,
        terminal_payout_ratio, diluted_shares_cr, tsm_dilution_shares_cr, equity_value_fy_end,
        accretion_factor, interim_dividends_deducted``.

    Raises:
        TerminalValueError: if ``Ke <= g`` or ``terminal_roe <= 0``.
    """
    payout_terminal = (terminal_payout_ratio if terminal_payout_ratio is not None
                       else compute_terminal_payout_ratio(terminal_growth, terminal_roe))
    payout_initial = payout_terminal if initial_payout_ratio is None else float(initial_payout_ratio)
    proj = compute_excess_return_projections(bv0, ke, initial_roe, terminal_roe, payout_initial,
                                             payout_terminal, forecast_years,
                                             stub_fraction=stub_fraction, mid_year=mid_year)
    eff_stub = 1.0 if stub_fraction is None else float(stub_fraction)
    term_timing = compute_discount_timing(int(forecast_years), eff_stub, mid_year)
    term = compute_excess_return_terminal(float(proj["bv_end"].iloc[-1]), terminal_roe, ke,
                                          terminal_growth, forecast_years, discount_timing=term_timing)
    pv_excess = float(proj["pv_excess_return"].sum())
    equity_value = bv0 + pv_excess + term["pv_terminal_er"] - option_value_cr
    equity_value_fy_end = equity_value
    accretion_factor = 1.0
    if accretion_years > 0.0:
        accretion_factor = (1.0 + ke) ** accretion_years
        equity_value = equity_value_fy_end * accretion_factor - interim_dividends_cr
    pre_dilution = equity_value / shares_cr if shares_cr > 0 else _NAN
    diluted = (compute_tsm_diluted_shares(shares_cr, esop_options_cr, esop_strike_price, pre_dilution)
               if shares_cr > 0 else shares_cr)
    price = equity_value / diluted if diluted > 0 else _NAN

    bv_n = term["bv_end_n"]
    terminal_row = pd.DataFrame([{
        "roe": terminal_roe, "payout_ratio": payout_terminal, "bv_start": bv_n,
        "net_income": bv_n * terminal_roe, "equity_charge": bv_n * ke,
        "excess_return": term["terminal_excess_return_next_year"],
        "discount_factor": term["discount_factor"], "pv_excess_return": _NAN,
        "dividends": bv_n * terminal_roe * payout_terminal,
        "retained_earnings": bv_n * terminal_roe * (1.0 - payout_terminal),
        "bv_end": bv_n * (1.0 + terminal_growth), "book_growth": terminal_growth,
        "cash_flow_fraction": 1.0,
        "discount_timing": float(forecast_years) if term_timing is None else term_timing,
    }], index=["Terminal"])
    full = pd.concat([proj, terminal_row])
    full.index.name = "year"
    full.attrs.update({"bv0": float(bv0), "ke": ke})
    return {
        "projection_df": full, "terminal": term, "pv_excess_returns": pv_excess,
        "pv_terminal_er": term["pv_terminal_er"], "book_value_0": float(bv0),
        "equity_value": equity_value, "intrinsic_price": price,
        "upside_pct": price / current_price - 1.0 if current_price and current_price > 0 else _NAN,
        "price_to_book": equity_value / bv0 if bv0 > 0 else _NAN,
        "initial_payout_ratio": payout_initial, "terminal_payout_ratio": payout_terminal,
        "diluted_shares_cr": diluted, "tsm_dilution_shares_cr": diluted - shares_cr,
        "equity_value_fy_end": equity_value_fy_end, "accretion_factor": accretion_factor,
        "interim_dividends_deducted": interim_dividends_cr if accretion_years > 0.0 else 0.0,
    }


def summarize_audit_status(audit_checks: list[dict]) -> str:
    """Overall audit status: ``"FAIL"`` if any check fails, else ``"WARN"`` if any
    warns, else ``"PASS"``."""
    statuses = {c["status"] for c in audit_checks}
    if "FAIL" in statuses:
        return "FAIL"
    return "WARN" if "WARN" in statuses else "PASS"


def run_excess_return_audit_checks(result_parts: dict) -> list[dict]:
    """Financial-services governance checks for an Excess Return valuation.

    Args:
        result_parts: dict with ``assumptions, er_inputs`` (resolved inputs from
            ``_resolve_er_inputs``), ``er_valuation`` (output of
            :func:`run_excess_return_valuation`).

    Returns:
        list of ``{check_name, status, detail, rule_reference}`` covering
        terminal g vs clean Rf, Ke > g, book value > 0, terminal ROE vs Ke,
        terminal payout feasibility, initial ROE sanity, terminal-value share,
        equity value sign and implied price-to-book.
    """
    inp, val = result_parts["er_inputs"], result_parts["er_valuation"]
    ke, g, rf = inp["ke"], inp["terminal_growth"], inp["rf"]
    roe_t, roe_0 = inp["terminal_roe"], inp["initial_roe"]
    checks: list[dict] = []

    ok = g <= rf + 1e-9
    checks.append(_check("Terminal growth <= clean risk-free rate", "PASS" if ok else "FAIL",
                         f"g = {g:.2%} vs clean Rf = {rf:.2%}.",
                         "Damodaran: a stable-growth rate cannot exceed the risk-free rate (economy-wide growth cap)."))

    spread = ke - g
    s = "FAIL" if spread <= 0 else ("WARN" if spread < 0.015 else "PASS")
    checks.append(_check("Cost of equity exceeds terminal growth (Ke > g)", s,
                         f"Ke {ke:.2%} - g {g:.2%} = {spread:.2%}.",
                         "The terminal excess-return perpetuity is undefined when Ke <= g and explodes when the spread is thin."))

    bv0 = val["book_value_0"]
    checks.append(_check("Book value of equity positive", "PASS" if bv0 > 0 else "FAIL",
                         f"BV0 = INR {bv0:,.0f} Cr.",
                         "Residual income is anchored on book equity; a non-positive base invalidates the model."))

    if roe_t <= 0:
        s, d = "FAIL", f"Terminal ROE {roe_t:.2%} is not positive."
    elif roe_t > ke + 0.10:
        s, d = "FAIL", f"Terminal ROE {roe_t:.2%} exceeds Ke {ke:.2%} by > 10 pts: implausible perpetual excess return."
    elif roe_t > ke + 0.05:
        s, d = "WARN", f"Terminal ROE {roe_t:.2%} exceeds Ke {ke:.2%} by > 5 pts: requires a durable franchise."
    elif roe_t < ke - 0.005:
        s, d = "WARN", f"Terminal ROE {roe_t:.2%} < Ke {ke:.2%}: growth destroys value in perpetuity."
    else:
        s, d = "PASS", f"Terminal ROE {roe_t:.2%} vs Ke {ke:.2%} (spread {roe_t - ke:+.2%}): consistent with fading excess returns."
    checks.append(_check("Terminal ROE realistic vs Ke", s, d,
                         "Damodaran: in stable growth ROE converges toward the cost of equity as competition erodes excess returns."))

    raw_payout = 1.0 - g / roe_t if roe_t > 0 else _NAN
    if math.isnan(raw_payout) or raw_payout < 0.0:
        s, d = "FAIL", f"Terminal g {g:.2%} exceeds terminal ROE {roe_t:.2%}: sustainable payout would be negative."
    else:
        s, d = "PASS", f"Sustainable terminal payout = 1 - {g:.2%} / {roe_t:.2%} = {raw_payout:.1%}."
    checks.append(_check("Terminal payout feasible", s, d,
                         "Growth must be financed by retained earnings: g = retention x ROE."))

    if roe_0 < 0 or roe_0 > 0.35:
        s, d = "WARN", f"Initial ROE {roe_0:.2%} is negative or above 35 %: confirm it is sustainable."
    else:
        s, d = "PASS", f"Initial ROE {roe_0:.2%} fades to {roe_t:.2%} by Year {inp['forecast_years']}."
    checks.append(_check("Initial ROE plausibility", s, d,
                         "Damodaran: current ROE is a starting point, not a perpetuity."))

    equity = val["equity_value"]
    share = val["pv_terminal_er"] / equity if equity > 0 else _NAN
    if math.isnan(share):
        s, d = "FAIL", "Equity value is not positive."
    elif share > 0.80:
        s, d = "WARN", f"PV(terminal excess return) = {share:.0%} of equity value (> 80 %)."
    else:
        s, d = "PASS", f"PV(terminal excess return) = {share:.0%} of equity value."
    checks.append(_check("Terminal excess return share of equity value", s, d,
                         "Damodaran: over-reliance on terminal assumptions signals fragile value."))

    checks.append(_check("Equity value positive", "PASS" if equity > 0 else "FAIL",
                         f"Equity value = INR {equity:,.0f} Cr.",
                         "Limited liability: equity cannot be worth less than zero."))

    pb = val["price_to_book"]
    if math.isnan(pb):
        s, d = "FAIL", "Implied price-to-book is undefined."
    elif 0.5 <= pb <= 6.0:
        s, d = "PASS", f"Implied P/B = {pb:.2f}x (sane band 0.5-6x)."
    else:
        s, d = "WARN", f"Implied P/B = {pb:.2f}x is outside the 0.5-6x band."
    checks.append(_check("Implied price-to-book", s, d,
                         "Cross-check: P/B = (ROE - g) / (Ke - g) for a stable-growth financial."))

    # v2: peer relative valuation (P/E, P/B vs the sector band; EV/EBITDA is not meaningful here)
    checks.extend(_peer_multiple_checks(result_parts["company"], float(val["intrinsic_price"]), None,
                                        float(val["diluted_shares_cr"]), result_parts["assumptions"]))
    checks.extend(_esop_double_count_check(result_parts["assumptions"]))
    # v3.0: discount-rate inputs are equally relevant for the equity model
    checks.append(_macro_freshness_check(result_parts["assumptions"]))
    checks.append(_beta_precision_check(result_parts["company"]))

    # v4.1: financial-services subsidiary SOTP / NCI leakage & severe market-price divergence checks
    co_er = result_parts["company"]
    est_nci = float(getattr(co_er, "estimated_minority_interest_cr", 0.0) or 0.0)
    bs_nci = float(co_er.historical_df["minority_interest"].iloc[-1]) if "minority_interest" in co_er.historical_df.columns else 0.0
    nci_val = max(est_nci, bs_nci)
    if nci_val > 0.0:
        s_nci, d_nci = "WARN", (f"Material subsidiary / NCI exposure (INR {nci_val:,.0f} Cr) sits at historical book cost inside "
                                "consolidated BV0; evaluate listed subsidiaries separately via Bank + Subsidiaries SOTP.")
    else:
        s_nci, d_nci = "PASS", "No material minority-interest / subsidiary profit leakage detected."
    checks.append(_check("Subsidiary / NCI SOTP review", s_nci, d_nci,
                         "Consolidated book equity understates listed financial subsidiaries (life, AMC, NBFC); value via SOTP when material."))

    up_er = float(val.get("upside_pct", _NAN))
    if math.isfinite(up_er) and abs(up_er) > 0.25:
        s_div, d_div = "WARN", (f"Intrinsic value diverges {up_er:+.1%} from market price (> 25% threshold): review Ke, "
                                "ROE recovery path, terminal g, and uncaptured subsidiary SOTP value.")
    else:
        s_div, d_div = "PASS", (f"Intrinsic value is within 25% of market price ({up_er:+.1%})."
                                if math.isfinite(up_er) else "Market price unavailable for divergence check.")
    checks.append(_check("Market price divergence", s_div, d_div,
                         "Large divergence (> 25%) on a liquid lender signals either trough ROE anchoring, conservative Ke/g, or missing subsidiary SOTP."))
    return checks


def _resolve_er_inputs(company: CompanyFinancials, a: DCFAssumptions) -> dict:
    """Resolve every Excess Return input (Ke, BV0, ROE fade, payout fade) from data + assumptions."""
    rf = compute_clean_risk_free_rate(a.india_10y_gsec, a.sovereign_default_spread)
    erp = a.total_india_erp
    stack = _resolve_beta_stack(company, a, 0.0, equity_model=True)
    beta, beta_source, unlevered = stack["beta"], stack["source"], stack["unlevered"]
    ke = _ke_for_beta(a, beta)
    g = a.terminal_growth
    roe_t = float(a.terminal_roe) if a.terminal_roe is not None else ke + a.terminal_roe_spread
    roe_t_src = TAG_USER if a.assumption_lineage.get("terminal_roe") == TAG_USER else TAG_ENGINE
    payout_t = compute_terminal_payout_ratio(g, roe_t) if roe_t > 0 else _NAN
    roe_0 = float(a.initial_roe) if a.initial_roe is not None else roe_t
    payout_0_set = a.initial_payout_ratio is not None
    vbs = resolve_valuation_balance_sheet(company)
    use_interim_bv = bool(vbs["anchor"] == "interim" and float(vbs.get("equity_cr") or 0.0) > 0.0)
    bv0_val = float(vbs["equity_cr"]) if use_interim_bv else float(company.historical_df["total_equity"].iloc[-1])
    accretion_years, interim_dividends = compute_accretion_params(company, a, fy_clock=not use_interim_bv)
    return {
        "accretion_years": accretion_years, "interim_dividends": interim_dividends,
        "vbs": vbs, "use_interim_bv": use_interim_bv,
        "rf": rf, "erp": erp, "beta": beta, "beta_source": beta_source, "unlevered_beta": unlevered,
        "beta_stack": stack, "ke": ke, "terminal_growth": g, "terminal_roe": roe_t, "terminal_roe_source": roe_t_src,
        "initial_roe": roe_0, "initial_roe_is_default": a.initial_roe is None,
        "initial_payout": float(a.initial_payout_ratio) if payout_0_set else None,
        "terminal_payout": payout_t, "forecast_years": int(a.forecast_years),
        "bv0": bv0_val,
        "shares_cr": float(resolve_share_base(company, a)["pre_tsm_shares_cr"]),
        "options": float(a.employee_option_value_cr),
        "current_price": float(company.current_price),
        "esop_options_cr": float(a.esop_options_cr), "esop_strike_price": float(a.esop_strike_price),
        "stub_fraction": a.effective_stub_fraction if a.use_stub_period else None,
        "mid_year": bool(a.mid_year_convention),
    }


def _er_value(inp: dict, **changes: float) -> dict:
    """Run :func:`run_excess_return_valuation` from resolved inputs with ``changes`` applied
    (``ke, terminal_growth, initial_roe, terminal_roe``); terminal payout is re-derived."""
    p = {**inp, **changes}
    return run_excess_return_valuation(
        bv0=p["bv0"], shares_cr=p["shares_cr"], ke=p["ke"], terminal_growth=p["terminal_growth"],
        initial_roe=p["initial_roe"], terminal_roe=p["terminal_roe"],
        initial_payout_ratio=p["initial_payout"], forecast_years=p["forecast_years"],
        option_value_cr=p["options"], current_price=p["current_price"],
        esop_options_cr=p["esop_options_cr"], esop_strike_price=p["esop_strike_price"],
        stub_fraction=p["stub_fraction"], mid_year=p["mid_year"],
        accretion_years=p["accretion_years"], interim_dividends_cr=p["interim_dividends"])


def _er_safe_price(inp: dict, **changes: float) -> float:
    """Intrinsic price for a grid / scenario cell; NaN when the model is undefined."""
    try:
        return float(_er_value(inp, **changes)["intrinsic_price"])
    except TerminalValueError:
        return _NAN


def _er_sensitivity_ke_vs_g(inp: dict) -> pd.DataFrame:
    """5x5 grid: rows Ke (+/-1 % in 0.5 % steps), columns terminal growth; INR / share."""
    kes = [inp["ke"] + d for d in SENSITIVITY_WACC_STEPS]
    gs = [inp["terminal_growth"] + d for d in SENSITIVITY_G_STEPS]
    grid = np.full((5, 5), _NAN)
    for i, k in enumerate(kes):
        for j, g in enumerate(gs):
            grid[i, j] = _er_safe_price(inp, ke=k, terminal_growth=g)
    out = pd.DataFrame(grid, index=pd.Index(kes, name="Cost of equity (Ke)"),
                       columns=pd.Index(gs, name="Terminal growth"))
    out.attrs["units"] = "INR per share"
    return out


def _er_sensitivity_roe(inp: dict) -> pd.DataFrame:
    """5x5 grid: rows terminal ROE (+/-2 pts), columns initial ROE (+/-2 pts); INR / share."""
    roes_t = [inp["terminal_roe"] + d for d in SENSITIVITY_ROE_STEPS]
    roes_0 = [inp["initial_roe"] + d for d in SENSITIVITY_ROE_STEPS]
    grid = np.full((5, 5), _NAN)
    for i, rt in enumerate(roes_t):
        for j, r0 in enumerate(roes_0):
            grid[i, j] = _er_safe_price(inp, terminal_roe=rt, initial_roe=r0)
    out = pd.DataFrame(grid, index=pd.Index(roes_t, name="Terminal ROE"),
                       columns=pd.Index(roes_0, name="Initial ROE"))
    out.attrs["units"] = "INR per share"
    return out


def _er_scenarios(inp: dict, rf: float, probabilities: dict[str, float] | None = None) -> dict:
    """Probability-weighted Bear / Base / Bull / Regulatory-Macro Shock Excess Return valuations (FCFF-shaped dicts)."""
    probs = probabilities or DEFAULT_SCENARIO_PROBABILITIES
    out: dict[str, dict] = {}
    for name, shock in ER_SCENARIO_SHOCKS.items():
        ke = inp["ke"] + shock["ke"]
        g = min(inp["terminal_growth"] + shock["terminal_growth"], rf)
        roe_0 = inp["initial_roe"] + shock["initial_roe"]
        roe_t = inp["terminal_roe"] + shock["terminal_roe"]
        try:
            v = _er_value(inp, ke=ke, terminal_growth=g, initial_roe=roe_0, terminal_roe=roe_t)
            price, equity = float(v["intrinsic_price"]), float(v["equity_value"])
        except TerminalValueError:
            price = equity = _NAN
        out[name] = {
            "intrinsic_price": price, "enterprise_value": 0.0, "equity_value": equity,
            "upside_pct": price / inp["current_price"] - 1.0 if inp["current_price"] > 0 else _NAN,
            "wacc": ke, "probability": float(probs[name]),
            "drivers": {"initial_roe": roe_0, "terminal_roe": roe_t, "terminal_growth": g, "cost_of_equity": ke},
            "deltas": {"initial_roe": roe_0 - inp["initial_roe"], "terminal_roe": roe_t - inp["terminal_roe"],
                       "terminal_growth": g - inp["terminal_growth"], "cost_of_equity": ke - inp["ke"]},
        }
    return out


# --------------------------------------------------------------------------- #
# Internal orchestration helpers
# --------------------------------------------------------------------------- #
def compute_cash_adjusted_operating_beta(equity_beta: float, cash_cr: float, non_op_cr: float,
                                         market_cap_cr: float, total_debt_cr: float, *,
                                         threshold: float = CASH_ADJ_BETA_THRESHOLD,
                                         min_denominator: float = CASH_ADJ_MIN_DENOMINATOR) -> dict:
    """Cash-adjusted OPERATING beta (cash and investments carry ~zero beta, diluting the observed equity beta).

        ratio          = (Cash + NonOpInv) / (MarketCap + TotalDebt)
        beta_operating = beta_equity / (1 - ratio)          (denominator floored at ``min_denominator`` = 0.40)

    Applied only when ``ratio > threshold`` (5 %); otherwise the equity beta is returned unchanged.

    Returns:
        ``{applied, ratio, denominator, capped, equity_beta, operating_beta, factor, cash_plus_non_op_cr,
        enterprise_base_cr}``.
    """
    cash_plus = max(float(cash_cr), 0.0) + max(float(non_op_cr), 0.0)
    base = max(float(market_cap_cr), 0.0) + max(float(total_debt_cr), 0.0)
    ratio = cash_plus / base if base > 0.0 else 0.0
    applied = bool(ratio > threshold)
    raw_denominator = 1.0 - ratio
    denominator = max(raw_denominator, min_denominator) if applied else 1.0
    factor = 1.0 / denominator if applied else 1.0
    return {"applied": applied, "ratio": float(ratio), "denominator": float(denominator),
            "capped": bool(applied and raw_denominator < min_denominator), "equity_beta": float(equity_beta),
            "operating_beta": float(equity_beta) * factor, "factor": float(factor),
            "cash_plus_non_op_cr": float(cash_plus), "enterprise_base_cr": float(base)}


def _validate_segment_weights(segments: list[dict]) -> list[float]:
    """EBIT weights (positive EBIT only); revenue weights when no segment earns a positive EBIT."""
    ebit = np.array([max(float(sg["ebit_cr"]), 0.0) for sg in segments])
    if ebit.sum() <= 0.0:
        ebit = np.array([max(float(sg["revenue_cr"]), 0.0) for sg in segments])
    total = float(ebit.sum())
    return [float(x / total) for x in ebit] if total > 0.0 else [1.0 / len(segments)] * len(segments)


def compute_segment_weighted_inputs(segment_inputs: list[dict] | None, marginal_tax_rate: float) -> dict | None:
    """EBIT-weighted bottom-up unlevered beta and sector-implied ROIC across ``segment_inputs`` (else ``None``).

    Each segment's ``sector`` is resolved with :func:`get_sector_benchmarks`; its ROIC proxy is
    ``target_operating_margin x (1 - t) x avg_sales_to_capital``.
    """
    if not segment_inputs:
        return None
    weights = _validate_segment_weights(list(segment_inputs))
    rows, beta_u, roic = [], 0.0, 0.0
    for seg, w in zip(segment_inputs, weights):
        bench = get_sector_benchmarks(str(seg["sector"]))
        seg_roic = float(bench["target_operating_margin"]) * (1.0 - marginal_tax_rate) * float(bench["avg_sales_to_capital"])
        beta_u += w * float(bench["unlevered_beta"])
        roic += w * seg_roic
        rows.append({"name": str(seg["name"]), "sector": bench["sector"], "weight": w,
                     "unlevered_beta": float(bench["unlevered_beta"]), "roic": seg_roic})
    return {"unlevered_beta": float(beta_u), "roic": float(roic), "segments": rows}


def _bottom_up_unlevered(assumptions: DCFAssumptions) -> tuple[float, dict | None]:
    """Unlevered bottom-up beta: EBIT-weighted segment beta when ``segment_inputs`` exist, else the sector input."""
    seg = compute_segment_weighted_inputs(assumptions.segment_inputs, assumptions.marginal_tax_rate)
    if seg is not None:
        return float(seg["unlevered_beta"]), seg
    return float(assumptions.bottom_up_unlevered_beta), None


def _beta_precision(company: CompanyFinancials) -> dict:
    """Regression precision from ``company.beta_diagnostics`` (only meaningful for the 2-year NSE regression)."""
    diag = company.beta_diagnostics or {}

    def num(key: str) -> float:
        value = diag.get(key, _NAN)
        return float(value) if isinstance(value, (int, float)) and math.isfinite(float(value)) else _NAN

    r2, se = num("r_squared"), num("std_error")
    regression = str(getattr(company, "beta_source", "")) == "nse_regression_2y"
    low = bool(regression and ((math.isfinite(r2) and r2 < BETA_LOW_R2) or (math.isfinite(se) and se > BETA_LOW_SE)))
    lo, hi = num("ci_95_low_blume"), num("ci_95_high_blume")
    return {"regression": regression, "r_squared": r2, "std_error": se, "low_precision": low,
            "ci_95": (lo, hi) if (math.isfinite(lo) and math.isfinite(hi)) else None,
            "benchmark": diag.get("benchmark_ticker"), "n_obs": diag.get("n_obs")}


def _resolve_beta_stack(company: CompanyFinancials, assumptions: DCFAssumptions, debt_cr: float, *,
                        equity_model: bool = False) -> dict:
    """Full beta pipeline (v3.0): override > bottom-up > regression with cash adjustment and precision blend.

    1. ``beta_override`` > 0 -> used as is (no adjustment, no blend).
    2. ``use_bottom_up_beta`` -> sector (or EBIT-weighted segment) beta, re-levered (not re-levered for equity models).
    3. Otherwise the (Blume-adjusted) regression beta of ``company.beta``:
       a. FCFF routes with ``use_cash_adjusted_beta``: converted to an OPERATING beta (cash / non-op carry ~0 beta);
          only for a regression-sourced beta - a caller-supplied company beta is taken as given;
       b. low precision (``R^2 < 0.25`` or ``SE > 0.10``): blended 50 / 50 with the bottom-up beta.
    Returns a dict with ``beta, source, unlevered, regression_beta, cash_adjustment, blend, precision, beta_ci_95``.
    """
    precision = _beta_precision(company)
    unlevered_bu, seg = _bottom_up_unlevered(assumptions)
    bu_beta = unlevered_bu if equity_model else compute_relevered_beta(
        unlevered_bu, debt_cr, company.market_cap_cr, assumptions.marginal_tax_rate)
    out: dict[str, Any] = {
        "beta": 0.0, "source": "", "unlevered": float("nan"), "regression_beta": float(company.beta),
        "cash_adjustment": {"applied": False, "ratio": 0.0, "denominator": 1.0, "capped": False,
                            "equity_beta": float(company.beta), "operating_beta": float(company.beta),
                            "factor": 1.0, "cash_plus_non_op_cr": 0.0, "enterprise_base_cr": 0.0},
        "blend": {"applied": False, "weight_regression": 1.0, "regression_beta": float(company.beta),
                  "bottom_up_beta": float(bu_beta), "reason": ""},
        "precision": precision, "beta_ci_95": precision["ci_95"], "segment": seg,
    }
    if assumptions.beta_override_active:
        out.update(beta=float(assumptions.beta_override), source="user override", beta_ci_95=None)
        return out
    if assumptions.use_bottom_up_beta:
        label = ("bottom-up sector beta (not re-levered: debt is raw material for financials)" if equity_model
                 else "bottom-up sector beta (re-levered)")
        if seg is not None:
            label = label.replace("sector", "EBIT-weighted segment")
        out.update(beta=float(bu_beta), source=label, unlevered=float(unlevered_bu), beta_ci_95=None)
        return out

    beta = float(company.beta)
    source = "regression beta (ingest)"
    factor = 1.0
    if (not equity_model) and assumptions.use_cash_adjusted_beta and precision["regression"]:
        adj = compute_cash_adjusted_operating_beta(
            beta, float(resolve_valuation_balance_sheet(company)["cash_cr"]),
            float(assumptions.non_operating_investments_cr),
            float(company.market_cap_cr), float(debt_cr))
        out["cash_adjustment"] = adj
        if adj["applied"]:
            beta, factor = float(adj["operating_beta"]), float(adj["factor"])
            source += ", cash-adjusted operating beta"
    ci = precision["ci_95"]
    ci = (ci[0] * factor, ci[1] * factor) if ci else None
    if precision["low_precision"] and not assumptions.beta_override_active:
        w = BETA_BLEND_WEIGHT
        reason = (f"R^2 {precision['r_squared']:.2f} / SE {precision['std_error']:.3f} fails the precision test "
                  f"(R^2 >= {BETA_LOW_R2:.2f} and SE <= {BETA_LOW_SE:.2f})")
        out["blend"] = {"applied": True, "weight_regression": w, "regression_beta": float(beta),
                        "bottom_up_beta": float(bu_beta), "reason": reason}
        beta = w * beta + (1.0 - w) * float(bu_beta)
        ci = (w * ci[0] + (1.0 - w) * bu_beta, w * ci[1] + (1.0 - w) * bu_beta) if ci else None
        source += " blended 50/50 with " + ("EBIT-weighted segment" if seg is not None else "bottom-up sector") + " beta"
        out["unlevered"] = float(unlevered_bu)
    out.update(beta=float(beta), source=source, beta_ci_95=ci)
    return out


def _levered_beta(company: CompanyFinancials, assumptions: DCFAssumptions,
                  debt_cr: float) -> tuple[float, str, float]:
    """``(beta, source text, unlevered beta)``: override > bottom-up (re-levered) > regression (v3.0 pipeline)."""
    stack = _resolve_beta_stack(company, assumptions, debt_cr)
    return stack["beta"], stack["source"], stack["unlevered"]


def _esg_premium(assumptions: DCFAssumptions) -> float:
    """Visible ESG / exclusion surcharge on the cost of equity (decimal)."""
    return float(assumptions.esg_exclusion_premium_bps) / 1e4


def _ke_for_beta(assumptions: DCFAssumptions, beta: float) -> float:
    """CAPM cost of equity plus the optional ESG surcharge."""
    return compute_cost_of_equity(assumptions.clean_rf, beta, assumptions.total_india_erp) + _esg_premium(assumptions)


def _beta_source_code(company: CompanyFinancials, assumptions: DCFAssumptions) -> str:
    """Strict-enum beta provenance: ``user_override`` | ``bottom_up_fallback`` | ``nse_regression_2y``."""
    if assumptions.beta_override_active:
        return "user_override"
    if assumptions.use_bottom_up_beta:
        return "bottom_up_fallback"
    return str(company.beta_source)


def _build_wacc_breakdown(company: CompanyFinancials, assumptions: DCFAssumptions) -> dict:
    """Run steps 1-4 (Rf, Ke, synthetic Kd, WACC) and assemble the breakdown dict."""
    last = company.historical_df.iloc[-1]
    vbs = resolve_valuation_balance_sheet(company)
    debt_cr = float(vbs["total_debt_cr"] + vbs["lease_liabilities_cr"])     # ex-lease debt + leases, counted once
    rf = compute_clean_risk_free_rate(assumptions.india_10y_gsec, assumptions.sovereign_default_spread)
    erp = assumptions.total_india_erp
    stack = _resolve_beta_stack(company, assumptions, debt_cr)
    beta, beta_source, unlevered = stack["beta"], stack["source"], stack["unlevered"]
    ke = _ke_for_beta(assumptions, beta)
    anchor = compute_anchor_figures(company, assumptions)             #: ICR on TTM EBIT / TTM interest when anchored
    icr = compute_icr(float(anchor["ebit"]), float(anchor["interest"]))
    kd = compute_synthetic_cost_of_debt(rf, assumptions.sovereign_default_spread, icr,
                                        company.market_cap_cr, assumptions.marginal_tax_rate)
    mix = compute_wacc(ke, kd["aftertax_cost_of_debt"], company.market_cap_cr, debt_cr)
    return {
        "rf": rf, "erp_india": erp, "levered_beta": beta, "cost_of_equity": ke,
        "icr": icr, "icr_basis": str(anchor["basis"]), "synthetic_rating": kd["synthetic_rating"],
        "company_default_spread": kd["company_default_spread"],
        "pretax_cost_of_debt": kd["pretax_cost_of_debt"],
        "aftertax_cost_of_debt": kd["aftertax_cost_of_debt"],
        "market_value_debt_cr": mix["market_value_debt_cr"],
        "market_value_equity_cr": mix["market_value_equity_cr"],
        "weight_equity": mix["weight_equity"], "weight_debt": mix["weight_debt"],
        "wacc": mix["wacc"],
        # extras
        "sovereign_default_spread": assumptions.sovereign_default_spread,
        "beta_source": beta_source, "unlevered_beta": unlevered,
        "rating_tier": kd["rating_tier"], "icr_used": kd["icr_used"],
        "tax_rate": assumptions.marginal_tax_rate,
        "beta_source_code": _beta_source_code(company, assumptions),
        # --- v3.0 ---
        "beta_ci_95": stack["beta_ci_95"],
        "operating_beta_adjustment": stack["cash_adjustment"],
        "beta_blend": stack["blend"],
        "beta_precision": stack["precision"],
        "equity_beta_input": stack["regression_beta"],
        "esg_exclusion_premium_bps": float(assumptions.esg_exclusion_premium_bps),
        "esg_exclusion_premium": _esg_premium(assumptions),
        "cost_of_equity_pre_esg": ke - _esg_premium(assumptions),
        "low_debt_weight_note": LOW_DEBT_WEIGHT_NOTE if mix["weight_debt"] < LOW_DEBT_WEIGHT else "",
        # --- --
        "debt_incl_leases_cr": debt_cr, "debt_ex_leases_cr": float(vbs["total_debt_cr"]),
        "lease_liabilities_cr": float(vbs["lease_liabilities_cr"]), "balance_sheet_anchor": str(vbs["anchor"]),
        "balance_sheet_date": vbs.get("balance_sheet_date") or vbs.get("bs_date"),
        "balance_sheet_basis": str(vbs.get("balance_sheet_basis") or ""),
        "macro_as_of": assumptions.macro_as_of_date.isoformat(), "macro_source": assumptions.macro_source,
    }


def _valuation_core(company: CompanyFinancials, assumptions: DCFAssumptions, wacc: float,
                    cost_of_equity: float | None = None) -> dict:
    """Projection -> terminal value -> equity bridge for a given (assumptions, wacc).

    ``cost_of_equity`` feeds the FY-end -> valuation-date accretion factor.  v3.0 fix: any caller that flexes the WACC
    must flex Ke with it (``Ke' = Ke + (WACC' - WACC)``) instead of leaving the accretion at the base-case Ke.
    """
    projection = project_explicit_fcff(company, assumptions, wacc)
    explicit = projection.iloc[:-1]
    pv_explicit = float(explicit["pv_fcff"].sum())
    last_row = explicit.iloc[-1]
    latest = company.historical_df.iloc[-1]
    da_pct = float(latest["depreciation"] / latest["revenue"]) if latest["revenue"] > 0 else 0.0
    last_ebitda_margin = float(last_row["ebit_margin"]) + da_pct
    tv = compute_terminal_value(projection, assumptions, wacc, last_ebitda_margin)
    bridge = compute_equity_bridge(pv_explicit, tv["active_pv_tv"], company, assumptions, cost_of_equity)
    return {"projection_df": projection, "terminal_value_breakdown": tv,
            "equity_bridge": bridge, "last_ebitda_margin": last_ebitda_margin}


def _safe_valuation(company: CompanyFinancials, assumptions: DCFAssumptions, wacc: float,
                    cost_of_equity: float | None = None) -> tuple[float, float, float]:
    """(price, EV, equity) for a scenario / grid cell; NaNs if the TV is undefined."""
    try:
        br = _valuation_core(company, assumptions, wacc, cost_of_equity)["equity_bridge"]
        return br["intrinsic_price"], br["enterprise_value"], br["equity_value"]
    except TerminalValueError:
        return _NAN, _NAN, _NAN


def _flexed_ke(base_ke: float, base_wacc: float, wacc: float) -> float:
    """Ke consistent with a WACC shift: the whole shift passes through the cost of equity used for accretion."""
    return float(base_ke) + (float(wacc) - float(base_wacc))


def _sensitivity_wacc_vs_g(company: CompanyFinancials, assumptions: DCFAssumptions,
                           base_wacc: float, base_ke: float | None = None) -> pd.DataFrame:
    """5x5 grid: rows WACC (+/-1.0 % in 0.5 % steps), columns terminal growth.

    v3.0: Ke flexes with the WACC shift inside the accretion factor (no frozen base-case Ke).
    """
    ke0 = _cost_of_equity_for(company, assumptions) if base_ke is None else float(base_ke)
    waccs = [base_wacc + d for d in SENSITIVITY_WACC_STEPS]
    growths = [assumptions.terminal_growth + d for d in SENSITIVITY_G_STEPS]
    grid = np.full((5, 5), _NAN)
    for i, w in enumerate(waccs):
        ke_w = _flexed_ke(ke0, base_wacc, w)
        for j, g in enumerate(growths):
            grid[i, j] = _safe_valuation(company, replace(assumptions, terminal_growth=g), w, ke_w)[0]
    out = pd.DataFrame(grid, index=pd.Index(waccs, name="WACC"),
                       columns=pd.Index(growths, name="Terminal growth"))
    out.attrs["units"] = "INR per share"
    return out


def _sensitivity_margin_vs_growth(company: CompanyFinancials, assumptions: DCFAssumptions,
                                  base_wacc: float) -> pd.DataFrame:
    """5x5 grid: rows target EBIT margin (+/-2 pts), columns initial revenue growth (+/-2 pts)."""
    margins = [assumptions.target_ebit_margin + d for d in SENSITIVITY_MARGIN_STEPS]
    growths = [assumptions.initial_rev_growth + d for d in SENSITIVITY_GROWTH_STEPS]
    grid = np.full((5, 5), _NAN)
    for i, m in enumerate(margins):
        for j, g in enumerate(growths):
            grid[i, j] = _safe_valuation(
                company, replace(assumptions, target_ebit_margin=m, initial_rev_growth=g), base_wacc)[0]
    out = pd.DataFrame(grid, index=pd.Index(margins, name="Target EBIT margin"),
                       columns=pd.Index(growths, name="Initial revenue growth"))
    out.attrs["units"] = "INR per share"
    return out


def compute_terminal_roic_sensitivity(company: CompanyFinancials, assumptions: DCFAssumptions, base_wacc: float,
                                      base_ke: float | None = None) -> tuple[dict[str, float], pd.DataFrame]:
    """Intrinsic price at terminal ROIC = 12 % / 15 % / 20 % / 25 % / WACC, plus the 5x5 WACC x ROIC grid.

    Returns ``(prices, grid)``: ``prices`` is keyed by :data:`TERMINAL_ROIC_GRID_LABELS` at the base WACC; ``grid`` has
    rows = WACC (+/-1 % in 0.5 % steps, Ke flexed with the shift) and the same five column labels, the ``"WACC"``
    column pinning the terminal ROIC to each row's own WACC.  The S2C fade follows each ROIC (terminal-implied S2C).
    """
    ke0 = _cost_of_equity_for(company, assumptions) if base_ke is None else float(base_ke)

    def price(roic: float, wacc: float) -> float:
        return _safe_valuation(company, replace(assumptions, terminal_roic=max(float(roic), 1e-4)), wacc,
                               _flexed_ke(ke0, base_wacc, wacc))[0]

    prices = {label: price(r, base_wacc) for label, r in zip(TERMINAL_ROIC_GRID_LABELS[:4], TERMINAL_ROIC_GRID)}
    prices["WACC"] = price(base_wacc, base_wacc)
    waccs = [base_wacc + d for d in SENSITIVITY_WACC_STEPS]
    grid = np.full((5, 5), _NAN)
    for i, w in enumerate(waccs):
        for j, r in enumerate(list(TERMINAL_ROIC_GRID) + [w]):
            grid[i, j] = price(r, w)
    out = pd.DataFrame(grid, index=pd.Index(waccs, name="WACC"),
                       columns=pd.Index(list(TERMINAL_ROIC_GRID_LABELS), name="Terminal ROIC"))
    out.attrs["units"] = "INR per share"
    return prices, out


def compute_probability_weighted_price(scenarios: dict, probabilities: dict[str, float] | None = None) -> float:
    """Probability-weighted intrinsic price over the discrete scenarios (NaN scenarios are dropped and the rest
    renormalised).  Default probabilities: Bear 20 %, Base 50 %, Bull 20 %, Regulatory / Macro Shock 10 %."""
    probs = probabilities or DEFAULT_SCENARIO_PROBABILITIES
    pairs = [(float(probs.get(name, 0.0)), float(v["intrinsic_price"])) for name, v in scenarios.items()
             if np.isfinite(v["intrinsic_price"])]
    mass = sum(p for p, _ in pairs)
    return float(sum(p * x for p, x in pairs) / mass) if mass > 0.0 else _NAN


def _run_scenarios(company: CompanyFinancials, assumptions: DCFAssumptions,
                   base_wacc: float, base_ke: float | None = None) -> dict:
    """Probability-weighted Bear / Base / Bull / Regulatory-Macro Shock valuations (drivers and deltas vs Base).

    Each scenario's WACC shock also moves Ke inside the accretion factor, and every record carries its ``probability``.
    """
    rf = assumptions.clean_rf
    ke0 = _cost_of_equity_for(company, assumptions) if base_ke is None else float(base_ke)
    probs = assumptions.scenario_probabilities or DEFAULT_SCENARIO_PROBABILITIES
    out: dict[str, dict] = {}
    for name, shock in SCENARIO_SHOCKS.items():
        g_term = min(assumptions.terminal_growth + shock["terminal_growth"], rf)
        scen = replace(
            assumptions,
            initial_rev_growth=assumptions.initial_rev_growth + shock["initial_rev_growth"],
            target_ebit_margin=assumptions.target_ebit_margin + shock["target_ebit_margin"],
            sales_to_capital_ratio=assumptions.sales_to_capital_ratio * shock["sales_to_capital_mult"],
            terminal_growth=g_term,
        )
        wacc = base_wacc + shock["wacc"]
        price, ev, equity = _safe_valuation(company, scen, wacc, _flexed_ke(ke0, base_wacc, wacc))
        out[name] = {
            "intrinsic_price": price, "enterprise_value": ev, "equity_value": equity,
            "upside_pct": price / company.current_price - 1.0 if company.current_price > 0 else _NAN,
            "wacc": wacc, "probability": float(probs[name]),
            "drivers": {
                "initial_rev_growth": scen.initial_rev_growth,
                "target_ebit_margin": scen.target_ebit_margin,
                "sales_to_capital_ratio": scen.sales_to_capital_ratio,
                "terminal_growth": scen.terminal_growth,
                "wacc": wacc,
            },
            "deltas": {
                "initial_rev_growth": scen.initial_rev_growth - assumptions.initial_rev_growth,
                "target_ebit_margin": scen.target_ebit_margin - assumptions.target_ebit_margin,
                "sales_to_capital_ratio": scen.sales_to_capital_ratio - assumptions.sales_to_capital_ratio,
                "terminal_growth": scen.terminal_growth - assumptions.terminal_growth,
                "wacc": wacc - base_wacc,
            },
        }
    return out


def _tornado_row(driver: str, low_label: str, high_label: str, low_input: float, high_input: float,
                 price_low: float, price_high: float, base_price: float) -> dict:
    """One tornado record (prices at the two ends of the driver's range, ordered into downside / upside)."""
    finite = [x for x in (price_low, price_high) if np.isfinite(x)]
    down, up = (min(finite), max(finite)) if finite else (_NAN, _NAN)
    return {"driver": driver, "low_label": low_label, "high_label": high_label,
            "low_input": float(low_input), "high_input": float(high_input),
            "price_at_low_input": float(price_low), "price_at_high_input": float(price_high),
            "downside_price": float(down), "upside_price": float(up), "base_price": float(base_price),
            "downside_delta": float(down - base_price) if finite else _NAN,
            "upside_delta": float(up - base_price) if finite else _NAN,
            "swing": float(up - down) if finite else _NAN}


def compute_tornado_sensitivity(company: CompanyFinancials, assumptions: DCFAssumptions, wacc_breakdown: dict,
                                base_price: float) -> list[dict]:
    """One-way (tornado) sensitivities of the FCFF intrinsic price, sorted by swing (largest first).

    Drivers: WACC +/-100 bps; operating beta +/-0.15 (Ke moves by 0.15 x ERP, WACC by the equity weight of that);
    terminal ROIC 15 % - 25 %; Year-1 growth +/-200 bps; target margin +/-200 bps; terminal g +/-50 bps (capped at the
    clean Rf); non-operating investments haircut 0 % - 20 %.  Whenever the discount rate moves, Ke moves with it inside
    the accretion factor.
    """
    a = assumptions
    w0, ke0 = float(wacc_breakdown["wacc"]), float(wacc_breakdown["cost_of_equity"])
    we, erp = float(wacc_breakdown["weight_equity"]), float(wacc_breakdown["erp_india"])
    rows: list[dict] = []

    def px(aa: DCFAssumptions, w: float | None = None, ke: float | None = None) -> float:
        w = w0 if w is None else w
        return _safe_valuation(company, aa, w, ke0 if ke is None else ke)[0]

    lo, hi = w0 - TORNADO_WACC_BPS, w0 + TORNADO_WACC_BPS
    rows.append(_tornado_row("WACC \u00b1100 bps", "-100 bps", "+100 bps", lo, hi,
                             px(a, lo, _flexed_ke(ke0, w0, lo)), px(a, hi, _flexed_ke(ke0, w0, hi)), base_price))
    d_ke = TORNADO_BETA * erp
    b0 = float(wacc_breakdown["levered_beta"])
    rows.append(_tornado_row("Operating Beta \u00b10.15", "-0.15", "+0.15", b0 - TORNADO_BETA, b0 + TORNADO_BETA,
                             px(a, w0 - we * d_ke, ke0 - d_ke), px(a, w0 + we * d_ke, ke0 + d_ke), base_price))
    rows.append(_tornado_row("Terminal ROIC 15%\u201325%", "15%", "25%", TORNADO_ROIC[0], TORNADO_ROIC[1],
                             px(replace(a, terminal_roic=TORNADO_ROIC[0])),
                             px(replace(a, terminal_roic=TORNADO_ROIC[1])), base_price))
    g0 = a.initial_rev_growth
    rows.append(_tornado_row("Year-1 Growth \u00b1200 bps", "-200 bps", "+200 bps", g0 - TORNADO_GROWTH,
                             g0 + TORNADO_GROWTH, px(replace(a, initial_rev_growth=g0 - TORNADO_GROWTH)),
                             px(replace(a, initial_rev_growth=g0 + TORNADO_GROWTH)), base_price))
    m0 = a.target_ebit_margin
    rows.append(_tornado_row("Target Margin \u00b1200 bps", "-200 bps", "+200 bps", m0 - TORNADO_MARGIN,
                             m0 + TORNADO_MARGIN, px(replace(a, target_ebit_margin=m0 - TORNADO_MARGIN)),
                             px(replace(a, target_ebit_margin=m0 + TORNADO_MARGIN)), base_price))
    gt = a.terminal_growth
    g_hi = min(gt + TORNADO_G, a.clean_rf)
    rows.append(_tornado_row("Terminal g \u00b150 bps", "-50 bps", "+50 bps", gt - TORNADO_G, g_hi,
                             px(replace(a, terminal_growth=gt - TORNADO_G)),
                             px(replace(a, terminal_growth=g_hi)), base_price))
    rows.append(_tornado_row("Non-Op Investments Haircut 0%\u201320%", "0%", "20%", TORNADO_HAIRCUT[0],
                             TORNADO_HAIRCUT[1], px(replace(a, non_op_investments_haircut_pct=TORNADO_HAIRCUT[0])),
                             px(replace(a, non_op_investments_haircut_pct=TORNADO_HAIRCUT[1])), base_price))
    rows.sort(key=lambda r: (-(r["swing"] if np.isfinite(r["swing"]) else -1.0)))
    return rows


def _er_tornado(inp: dict, rf: float, base_price: float) -> list[dict]:
    """Excess Return tornado: Ke +/-100 bps, beta +/-0.15, terminal ROE +/-100 bps, initial ROE +/-200 bps, g +/-50 bps."""
    rows = [
        _tornado_row("Cost of Equity \u00b1100 bps", "-100 bps", "+100 bps", inp["ke"] - 0.01, inp["ke"] + 0.01,
                     _er_safe_price(inp, ke=inp["ke"] - 0.01), _er_safe_price(inp, ke=inp["ke"] + 0.01), base_price),
        _tornado_row("Beta \u00b10.15", "-0.15", "+0.15", inp["beta"] - TORNADO_BETA, inp["beta"] + TORNADO_BETA,
                     _er_safe_price(inp, ke=inp["ke"] - TORNADO_BETA * inp["erp"]),
                     _er_safe_price(inp, ke=inp["ke"] + TORNADO_BETA * inp["erp"]), base_price),
        _tornado_row("Terminal ROE \u00b1100 bps", "-100 bps", "+100 bps", inp["terminal_roe"] - 0.01,
                     inp["terminal_roe"] + 0.01, _er_safe_price(inp, terminal_roe=inp["terminal_roe"] - 0.01),
                     _er_safe_price(inp, terminal_roe=inp["terminal_roe"] + 0.01), base_price),
        _tornado_row("Initial ROE \u00b1200 bps", "-200 bps", "+200 bps", inp["initial_roe"] - 0.02,
                     inp["initial_roe"] + 0.02, _er_safe_price(inp, initial_roe=inp["initial_roe"] - 0.02),
                     _er_safe_price(inp, initial_roe=inp["initial_roe"] + 0.02), base_price),
        _tornado_row("Terminal g \u00b150 bps", "-50 bps", "+50 bps", inp["terminal_growth"] - TORNADO_G,
                     min(inp["terminal_growth"] + TORNADO_G, rf),
                     _er_safe_price(inp, terminal_growth=inp["terminal_growth"] - TORNADO_G),
                     _er_safe_price(inp, terminal_growth=min(inp["terminal_growth"] + TORNADO_G, rf)), base_price),
    ]
    rows.sort(key=lambda r: (-(r["swing"] if np.isfinite(r["swing"]) else -1.0)))
    return rows


def _tags(assumptions: DCFAssumptions, *keys: str, extra: tuple[str, ...] = ()) -> list[str]:
    """Unique, ordered lineage tags for the given assumption keys (+ extras)."""
    seen: list[str] = []
    for tag in [assumptions.assumption_lineage.get(k, TAG_ENGINE) for k in keys] + list(extra):
        if tag and tag not in seen:
            seen.append(tag)
    return seen


def _inr(x: float) -> str:
    """Format INR Cr with thousands separators."""
    return f"{x:,.0f}"


def _build_glass_box_audit(company: CompanyFinancials, a: DCFAssumptions, wb: dict,
                           proj: pd.DataFrame, tv: dict, br: dict) -> dict[str, dict]:
    """Assemble the five glass-box stage descriptions with numbers substituted."""
    n = a.forecast_years
    y1, yn, term = proj.iloc[0], proj.iloc[n - 1], proj.loc["Terminal"]
    icr_txt = "inf" if math.isinf(wb["icr"]) else f"{wb['icr']:.2f}"
    timing = "t - 0.5" if a.mid_year_convention else "t"
    stub_text = ""
    if a.use_stub_period:
        stub = proj.attrs.get("stub_fraction", 1.0)
        stub_text += (f"\nSTUB PERIOD: valuation date {a.valuation_date or 'today'}, stub fraction {stub:.3f} of the FY; "
                      f"Year-1 FCFF {_inr(y1['fcff_full_year'])} x {stub:.3f} = {_inr(y1['fcff'])} Cr, discounted at "
                      f"t = {y1['discount_timing']:.3f}; Year 2 at t = {proj.iloc[1]['discount_timing']:.3f} "
                      f"(timing grid stub/2, stub + 0.5, stub + 1.5, ...)")
    if proj.attrs.get("operating_mode") == "bottom_up_ib":
        stub_text += (f"\nBOTTOM-UP IB: reinvestment = capex - D&A + dNWC; Year 1 capex {_inr(y1['capex'])}, "
                      f"D&A {_inr(y1['d_and_a'])}, dNWC {_inr(y1['change_in_nwc'])} Cr")

    wacc_stage = {
        "title": "Cost of Capital (WACC) - Damodaran synthetic-rating build",
        "latex": (r"R_f = y_{G\text{-}Sec} - \lambda_{sov};\quad K_e = R_f + \beta\,(ERP_{mature} + CRP_{India});\quad "
                  r"K_d = R_f + \lambda_{sov} + \lambda_{firm}(ICR);\quad "
                  r"WACC = \frac{E}{D+E}K_e + \frac{D}{D+E}K_d(1-t)"),
        "substituted_math": (
            f"Rf = {a.india_10y_gsec:.2%} - {a.sovereign_default_spread:.2%} = {wb['rf']:.2%}\n"
            f"ERP_India = {a.mature_market_erp:.2%} + {a.india_crp:.2%} = {wb['erp_india']:.2%}\n"
            f"Ke = {wb['rf']:.2%} + {wb['levered_beta']:.3f} x {wb['erp_india']:.2%} = {wb['cost_of_equity']:.2%}"
            f"   [beta: {wb['beta_source']}]\n"
            f"ICR = {icr_txt} -> synthetic rating {wb['synthetic_rating']} ({wb['rating_tier']}), "
            f"firm spread {wb['company_default_spread']:.2%}\n"
            f"Kd = {wb['rf']:.2%} + {a.sovereign_default_spread:.2%} + {wb['company_default_spread']:.2%} "
            f"= {wb['pretax_cost_of_debt']:.2%};  after-tax = {wb['pretax_cost_of_debt']:.2%} x "
            f"(1 - {a.marginal_tax_rate:.2%}) = {wb['aftertax_cost_of_debt']:.2%}\n"
            f"E = INR {_inr(wb['market_value_equity_cr'])} Cr ({wb['weight_equity']:.1%}),  "
            f"D = INR {_inr(wb['market_value_debt_cr'])} Cr incl. leases ({wb['weight_debt']:.1%})\n"
            f"WACC = {wb['weight_equity']:.4f} x {wb['cost_of_equity']:.2%} + {wb['weight_debt']:.4f} x "
            f"{wb['aftertax_cost_of_debt']:.2%} = {wb['wacc']:.2%}"),
        "function_name": "compute_wacc",
        "function_names": ["compute_clean_risk_free_rate", "compute_cost_of_equity",
                           "compute_synthetic_cost_of_debt", "compute_wacc"],
        "lineage_tags": _tags(a, "india_10y_gsec", "sovereign_default_spread", "mature_market_erp",
                              "india_crp", "marginal_tax_rate", "beta_override",
                              extra=("[DAMODARAN SYNTHETIC RATING TABLE]",)),
    }

    reinvest_stage = {
        "title": "Growth-Reinvestment Link (Sales-to-Capital)",
        "latex": r"Reinvestment_t = \frac{\max(Revenue_t - Revenue_{t-1},\,0)}{Sales/Capital};\quad "
                 r"g = Reinvestment\ Rate \times ROIC",
        "substituted_math": (
            f"Year 1: delta revenue = {_inr(y1['revenue'])} - {_inr(proj.attrs['base_revenue'])} = "
            f"{_inr(y1['revenue'] - proj.attrs['base_revenue'])} Cr\n"
            f"Reinvestment_1 = {_inr(y1['revenue'] - proj.attrs['base_revenue'])} / "
            f"{a.sales_to_capital_ratio:.2f} = {_inr(y1['reinvestment'])} Cr\n"
            f"Cumulative reinvestment Years 1-{n} = {_inr(proj.iloc[:n]['reinvestment'].sum())} Cr; "
            f"invested capital {_inr(proj.attrs['base_invested_capital'])} -> {_inr(yn['invested_capital'])} Cr"),
        "function_name": "compute_reinvestment",
        "function_names": ["compute_reinvestment"],
        "lineage_tags": _tags(a, "sales_to_capital_ratio", "initial_rev_growth"),
    }

    fcff_stage = {
        "title": f"Explicit-Period FCFF (Years 1-{n}) and Discounting",
        "latex": (r"FCFF_t = EBIT_t(1-\tau_t) - Reinvestment_t;\quad "
                  r"PV_t = \frac{FCFF_t}{(1+WACC)^{" + timing.replace(" ", "") + r"}}"),
        "substituted_math": (
            f"Growth fades {a.initial_rev_growth:.2%} -> {a.terminal_growth:.2%}; EBIT margin "
            f"{proj.attrs['base_ebit_margin']:.1%} -> {a.target_ebit_margin:.1%} by Year {a.margin_convergence_year}; "
            f"tax {a.initial_tax_rate:.1%} -> {a.marginal_tax_rate:.1%}\n"
            f"Year 1: Rev {_inr(y1['revenue'])}, EBIT {_inr(y1['ebit'])}, NOPAT {_inr(y1['nopat'])}, "
            f"Reinv {_inr(y1['reinvestment'])} -> FCFF {_inr(y1['fcff'])}; DF = {y1['discount_factor']:.4f}; "
            f"PV = {_inr(y1['pv_fcff'])}\n"
            f"Year {n}: Rev {_inr(yn['revenue'])}, EBIT {_inr(yn['ebit'])}, NOPAT {_inr(yn['nopat'])}, "
            f"Reinv {_inr(yn['reinvestment'])} -> FCFF {_inr(yn['fcff'])}; DF = {yn['discount_factor']:.4f}; "
            f"PV = {_inr(yn['pv_fcff'])}\n"
            f"Sum of PV(FCFF) = INR {_inr(br['pv_explicit_fcff'])} Cr  (discount timing: {timing}, WACC {wb['wacc']:.2%})"
            + stub_text),
        "function_name": "project_explicit_fcff",
        "function_names": ["project_explicit_fcff", "compute_reinvestment", "compute_discount_timing",
                           "compute_stub_fraction"],
        "lineage_tags": _tags(a, "initial_rev_growth", "terminal_growth", "target_ebit_margin",
                              "margin_convergence_year", "initial_tax_rate", "marginal_tax_rate",
                              "sales_to_capital_ratio", "mid_year_convention", "use_stub_period",
                              "operating_mode"),
    }

    tv_stage = {
        "title": "Terminal Value - Gordon Growth (fundamental law) and Exit Multiple",
        "latex": (r"ROIC_{T} = \min\big(25\%,\ \max(WACC,\ 0.5\,WACC + 0.5\,ROIC_{N})\big);\quad "
                  r"RR = \frac{g}{ROIC_{T}};\quad TV_{Gordon} = \frac{NOPAT_{N+1}(1-\frac{g}{ROIC_{T}})}{WACC - g};\quad "
                  r"TV_{Exit} = EBITDA_N \times Multiple;\quad Implied\ Multiple = \frac{TV_{Gordon}}{EBITDA_N}"),
        "substituted_math": (
            (f"ROIC_T = min({TERMINAL_ROIC_CAP:.0%}, max({wb['wacc']:.2%}, 0.5 x {wb['wacc']:.2%} + 0.5 x "
             f"{tv['roic_year_n']:.2%})) = {tv['terminal_roic_used']:.2%}  [faded competitive advantage]\n"
             if tv.get("terminal_roic_source") == "faded_competitive_advantage" else
             f"ROIC_T = {tv['terminal_roic_used']:.2%}  [user override; Year-N ROIC {tv['roic_year_n']:.2%}]\n")
            + f"ROIC_terminal = {tv['terminal_roic_used']:.2%};  RR = {a.terminal_growth:.2%} / "
            f"{tv['terminal_roic_used']:.2%} = {tv['terminal_reinvestment_rate']:.2%}\n"
            f"NOPAT_(N+1) = {_inr(tv['terminal_nopat'])} Cr;  FCFF_(N+1) = {_inr(tv['terminal_fcff'])} Cr\n"
            f"TV_Gordon = {_inr(tv['terminal_fcff'])} / ({wb['wacc']:.2%} - {a.terminal_growth:.2%}) = "
            f"{_inr(tv['gordon_tv']) if tv['gordon_feasible'] else 'undefined'} Cr;  "
            f"PV = {_inr(tv['pv_gordon_tv']) if tv['gordon_feasible'] else 'n/a'} Cr "
            f"(timing {tv['gordon_discount_timing']:g})\n"
            f"EBITDA_N = {_inr(tv['ebitda_terminal_year'])} Cr;  TV_Exit = {_inr(tv['ebitda_terminal_year'])} x "
            f"{a.exit_ev_ebitda_multiple:.1f} = {_inr(tv['exit_multiple_tv'])} Cr;  "
            f"PV = {_inr(tv['pv_exit_multiple_tv'])} Cr (timing {tv['exit_discount_timing']:g})\n"
            f"Implied exit EV/EBITDA (from Gordon) = {tv['implied_exit_ev_ebitda']:.1f}x\n"
            f"ACTIVE method: {a.terminal_method} -> PV(TV) = INR {_inr(tv['active_pv_tv'])} Cr"),
        "function_name": "compute_terminal_value",
        "function_names": ["compute_terminal_value", "compute_terminal_reinvestment_rate"],
        "lineage_tags": _tags(a, "terminal_growth", "terminal_roic", "terminal_method",
                              "exit_ev_ebitda_multiple", "marginal_tax_rate"),
    }

    bridge_extra = ""
    if br["plus_non_operating_investments"]:
        bridge_extra += f" + {_inr(br['plus_non_operating_investments'])} (non-operating investments)"
    if br["less_preferred_stock"]:
        bridge_extra += f" - {_inr(br['less_preferred_stock'])} (preferred stock)"
    if br["less_unfunded_pension"]:
        bridge_extra += f" - {_inr(br['less_unfunded_pension'])} (unfunded pension)"
    tsm_text = ""
    sb = br.get("share_bridge")
    if sb and br["tsm_dilution_shares_cr"] > 0:
        tsm_text = (f" (basic {sb['basic_shares_cr']:,.2f} + ESOP {sb['esop_tsm_net_shares_cr']:,.3f} + warrants and "
                    f"convertibles {sb['warrants_convertibles_cr']:,.3f}; dilution {sb['dilution_pct']:.2f}% of basic)")
    bridge_stage = {
        "title": "Enterprise Value to Equity Value per Share",
        "latex": (r"EV = \sum PV(FCFF) + PV(TV);\quad Equity = EV + NonOp - Debt - Leases - Minority - Pref - Pension "
                  r"+ Cash - Options;\quad Price = \frac{Equity}{Diluted\ Shares_{TSM}}"),
        "substituted_math": (
            f"EV = {_inr(br['pv_explicit_fcff'])} + {_inr(br['pv_terminal_value'])} = {_inr(br['enterprise_value'])} Cr\n"
            f"Equity = {_inr(br['enterprise_value'])} - {_inr(br['less_total_debt'])} - "
            f"{_inr(br['less_lease_liabilities'])} - {_inr(br['less_minority_interest'])} + "
            f"{_inr(br['plus_cash'])} - {_inr(br['less_options'])}{bridge_extra} = "
            f"{_inr(br.get('equity_value_fy_end', br['equity_value']))} Cr\n"
            + (f"Temporal alignment: anchor-date equity {_inr(br['equity_value_fy_end'])} Cr x (1 + Ke)^{br['accretion_years']:.3f} "
               f"= x{br['accretion_factor']:.4f}, less {_inr(br['interim_dividends_deducted'])} Cr interim dividends\n"
               if br.get("accretion_years", 0.0) > 0 else "")
            + f"Price = {_inr(br['equity_value'])} / {br['diluted_shares_cr']:,.2f} Cr shares{tsm_text} = "
            f"INR {br['intrinsic_price']:,.2f}  vs market INR {br['current_price']:,.2f}  "
            f"({br['upside_pct']:+.1%})"),
        "function_name": "compute_equity_bridge",
        "function_names": ["compute_equity_bridge", "compute_tsm_diluted_shares"],
        "lineage_tags": _tags(a, "employee_option_value_cr", "esop_options_cr",
                              "non_operating_investments_cr", "preferred_stock_cr", "unfunded_pension_cr",
                              extra=tuple(sorted({company.lineage.get(k, "") for k in
                                                  ("total_debt", "lease_liabilities", "minority_interest",
                                                   "cash_and_equivalents", "diluted_shares_cr",
                                                   "current_price")}))),
    }

    return {"wacc": wacc_stage, "reinvestment": reinvest_stage, "explicit_fcff": fcff_stage,
            "terminal_value": tv_stage, "equity_bridge": bridge_stage}


# --------------------------------------------------------------------------- #
# v2: vectorised valuation kernels, reverse DCF, Monte Carlo
# --------------------------------------------------------------------------- #
def _tsm_shares_vector(equity: np.ndarray, basic: float, options: float, strike: float) -> np.ndarray:
    """Vectorised :func:`compute_tsm_diluted_shares` (closed form, element-wise)."""
    equity = np.asarray(equity, dtype=float)
    if options <= 0.0 or basic <= 0.0:
        return np.full(equity.shape, basic, dtype=float)
    itm = (equity / basic > strike) & (equity > 0.0)
    denom = np.where(itm, equity + options * strike, 1.0)
    return np.where(itm, (basic + options) * equity / denom, basic)


def _fcff_context(company: CompanyFinancials, a: DCFAssumptions) -> dict:
    """Scalar inputs of the FCFF valuation that do not vary across Monte Carlo / reverse-DCF draws."""
    hist = company.historical_df
    last = hist.iloc[-1]
    vbs = resolve_valuation_balance_sheet(company)
    fy_revenue = float(last["revenue"])
    base_revenue, base_margin_v3, _ttm = _projection_base(company, a)
    if vbs["anchor"] == "interim":
        raw_capital = float(vbs["equity_cr"] + vbs["total_debt_cr"] + vbs["lease_liabilities_cr"]
                            + vbs["minority_interest_cr"] - vbs["cash_cr"] - vbs["investments_cr"])
    else:
        raw_capital = float(last["total_equity"] + last["total_debt"] + last["lease_liabilities"]
                            - last["cash_and_equivalents"]) - float(a.non_operating_investments_cr)
    accretion_years, interim_dividends = compute_accretion_params(company, a)
    minority = float(resolve_minority_interest(company, a, vbs)["value_cr"])
    return {
        "base_capital": raw_capital if raw_capital > 0 else None,
        "accretion_years": accretion_years, "interim_dividends": interim_dividends,
        "ke": _cost_of_equity_for(company, a) if accretion_years > 0.0 else _NAN,
        "n": int(a.forecast_years), "base_revenue": base_revenue, "fy_revenue": fy_revenue,
        "base_margin": base_margin_v3, "fade": bool(a.fade_s2c_to_terminal) and not _is_bottom_up(a),
        "g_term": a.terminal_growth, "conv": max(int(a.margin_convergence_year), 1),
        "tax0": a.initial_tax_rate, "tax_marg": a.marginal_tax_rate,
        "stub": a.effective_stub_fraction, "mid": bool(a.mid_year_convention),
        "use_nol": bool(a.use_nol_carryforward), "nol0": float(a.nol_opening_balance_cr),
        "bottom_up": _is_bottom_up(a),
        "bu": _resolve_bottom_up_inputs(company, a) if _is_bottom_up(a) else {},
        "da_pct": float(last["depreciation"]) / fy_revenue if fy_revenue > 0 else 0.0,
        "method": a.terminal_method, "exit_multiple": a.exit_ev_ebitda_multiple,
        "terminal_roic": (float(a.terminal_roic) if (a.terminal_roic is not None and a.terminal_roic > 0.0)
                          else None),
        "debt": float(vbs["total_debt_cr"]), "leases": float(vbs["lease_liabilities_cr"]),
        "minority": minority, "cash": float(vbs["cash_cr"]),
        "options": float(a.employee_option_value_cr), "non_op": net_non_operating_investments(a)[0],
        "preferred": float(a.preferred_stock_cr), "pension": float(a.unfunded_pension_cr),
        "basic_shares": float(resolve_share_base(company, a)["pre_tsm_shares_cr"]),
        "esop_options": float(a.esop_options_cr),
        "esop_strike": float(a.esop_strike_price), "current_price": float(company.current_price),
        "target_margin": a.target_ebit_margin, "s2c": a.sales_to_capital_ratio,
    }


def _vec_projection(ctx: dict, g0: np.ndarray, mt: np.ndarray, s2c_v: np.ndarray, w: np.ndarray,
                    scale: np.ndarray, s2c_target: np.ndarray | None) -> dict:
    """One vectorised projection pass (mirrors :func:`_project_pass`); ``s2c_target`` enables the S2C fade."""
    n, stub, mid = ctx["n"], ctx["stub"], ctx["mid"]
    g_term, base_margin, bu = ctx["g_term"], ctx["base_margin"], ctx["bu"]
    h = n // 2
    revenue_prev = np.full(g0.shape, ctx["base_revenue"])
    nol = np.full(g0.shape, ctx["nol0"] if ctx["use_nol"] else 0.0)
    pv_explicit = np.zeros(g0.shape)
    margin = np.zeros(g0.shape)
    if ctx["base_capital"] is not None:
        capital = np.full(g0.shape, ctx["base_capital"])
    else:
        capital = ctx["fy_revenue"] / (ctx["s2c"] if ctx["bottom_up"] else s2c_v)
        capital = np.broadcast_to(np.asarray(capital, dtype=float), g0.shape).copy()
    nopat_n = np.zeros(g0.shape)
    capital_n = np.zeros(g0.shape)
    fcff_n = np.zeros(g0.shape)
    for t in range(1, n + 1):
        growth_t = g0 + (g_term - g0) * (t - 1) / (n - 1)
        revenue = revenue_prev * (1.0 + growth_t)
        margin = base_margin + (mt - base_margin) * min(t / ctx["conv"], 1.0)
        tax_rate = ctx["tax0"] + (ctx["tax_marg"] - ctx["tax0"]) * t / n
        ebit = revenue * margin
        if ctx["use_nol"]:
            nol_used = np.minimum(nol, np.maximum(ebit, 0.0))
            taxable = np.maximum(ebit, 0.0) - nol_used
            nol = nol - nol_used + np.maximum(-ebit, 0.0)
            nopat = ebit - taxable * tax_rate
        else:
            nopat = ebit - np.maximum(ebit, 0.0) * tax_rate
        delta = np.maximum(revenue - revenue_prev, 0.0)
        if ctx["bottom_up"]:
            capex_t = (_bu_maintenance_pct(bu, ctx["da_pct"], t, n) * revenue + bu["growth_capex_pct_inc_rev"] * delta) * scale
            d_nwc = _bu_nwc_change(bu, revenue, revenue_prev) * scale    # unfloored release
            reinvestment = capex_t - ctx["da_pct"] * revenue + d_nwc
        else:
            s2c_t = s2c_v if (s2c_target is None or t <= h) else s2c_v + (s2c_target - s2c_v) * (t - h) / (n - h)
            reinvestment = delta / s2c_t
        nopat_n, capital_n, fcff_n = nopat, capital, nopat - reinvestment
        capital = capital + reinvestment
        fcff = (nopat - reinvestment) * (stub if t == 1 else 1.0)
        pv_explicit = pv_explicit + fcff * (1.0 + w) ** (-compute_discount_timing(t, stub, mid))
        revenue_prev = revenue
    return {"pv_explicit": pv_explicit, "nopat_n": nopat_n, "capital_n": capital_n, "revenue_n": revenue_prev,
            "margin_n": margin, "fcff_n": fcff_n}


def _vec_faded_roic(w: np.ndarray, nopat_n: np.ndarray, capital_n: np.ndarray) -> np.ndarray:
    """Vectorised :func:`compute_faded_terminal_roic` from a pass's Year-N NOPAT / opening capital."""
    with np.errstate(divide="ignore", invalid="ignore"):
        roic_n = np.where(capital_n > 0.0, nopat_n / np.where(capital_n > 0.0, capital_n, 1.0), _NAN)
    faded = TERMINAL_ROIC_FADE_WEIGHT * w + (1.0 - TERMINAL_ROIC_FADE_WEIGHT) * roic_n
    faded = np.where(np.isfinite(roic_n), faded, w)
    return np.minimum(TERMINAL_ROIC_CAP, np.maximum(w, faded))


def _fcff_price_vector(ctx: dict, growth: Any, margin_target: Any, s2c: Any, wacc: Any,
                       reinvest_scale: Any = 1.0, terminal_roic: Any = None, ke: Any = None) -> np.ndarray:
    """Intrinsic price per share for MANY driver draws at once (no pandas, no Python loop over trials).

    Replicates :func:`project_explicit_fcff` -> :func:`compute_terminal_value` ->
    :func:`compute_equity_bridge` element-wise: linear growth fade, margin convergence, tax glide, NOL shelter,
    stub / mid-year timing, Gordon or exit-multiple TV, the full EV-to-equity bridge (incl. the v3.0 non-operating
    haircut and NCI basis, resolved in ``ctx``) and Treasury-Stock-Method dilution.  The faded terminal ROIC
    ``min(25 %, max(WACC, 0.5 WACC + 0.5 ROIC_N))`` is recomputed per draw; v3.0 also replicates the sales-to-capital
    fade with the same fixed-point iteration as the scalar projection (skipped when the terminal ROIC is supplied or
    pinned, where one pass is exact).  At scalar inputs it matches the engine to floating-point noise.

    Args:
        ctx: Output of :func:`_fcff_context`.
        growth, margin_target, s2c, wacc: Scalars or equal-length arrays of draws.
        reinvest_scale: Multiplier on capex and NWC intensity in ``bottom_up_ib`` mode (ignored
            in ``sales_to_capital`` mode, where ``s2c`` carries reinvestment efficiency).
        terminal_roic: Optional scalar / array of terminal ROIC draws (Monte Carlo); overrides both the
            user value in ``ctx`` and the faded default.
        ke: Optional cost-of-equity draws for the annual-only accretion (default ``ctx["ke"]``).

    Returns:
        Array of intrinsic prices; ``NaN`` where a Gordon TV is undefined (``wacc <= g``).
    """
    inputs = [growth, margin_target, s2c, wacc, reinvest_scale]
    if terminal_roic is not None:
        inputs.append(terminal_roic)
    if ke is not None:
        inputs.append(ke)
    shaped = np.broadcast_arrays(*(np.atleast_1d(np.asarray(x, dtype=float)) for x in inputs))
    g0, mt, s2c_v, w, scale = shaped[:5]
    if terminal_roic is not None:
        terminal_roic = shaped[5]
    if ke is not None:
        ke = shaped[-1]
    n, stub, mid = ctx["n"], ctx["stub"], ctx["mid"]
    g_term = ctx["g_term"]
    fixed_roic: np.ndarray | None = None
    if terminal_roic is not None:
        fixed_roic = np.broadcast_to(np.asarray(terminal_roic, dtype=float), g0.shape)
    elif ctx["terminal_roic"] is not None:
        fixed_roic = np.broadcast_to(np.asarray(ctx["terminal_roic"], dtype=float), g0.shape)

    res = _vec_projection(ctx, g0, mt, s2c_v, w, scale, None)
    roic = fixed_roic if fixed_roic is not None else _vec_faded_roic(w, res["nopat_n"], res["capital_n"])
    if ctx["fade"]:
        for _ in range(S2C_FADE_MAX_ITER):
            target = np.clip(roic / np.maximum(mt * (1.0 - ctx["tax_marg"]), 1e-6), *S2C_TARGET_BOUNDS)
            res = _vec_projection(ctx, g0, mt, s2c_v, w, scale, target)
            if fixed_roic is not None:
                break
            new = _vec_faded_roic(w, res["nopat_n"], res["capital_n"])
            done = bool(np.all(np.abs(new - roic) < S2C_FADE_TOL))
            roic = new
            if done:
                break
    pv_explicit, revenue_prev, margin = res["pv_explicit"], res["revenue_n"], res["margin_n"]
    reinvestment_rate = g_term / roic
    t_ebit = revenue_prev * (1.0 + g_term) * margin
    t_nopat = t_ebit - np.maximum(t_ebit, 0.0) * ctx["tax_marg"]
    spread = w - g_term
    feasible = spread > 0
    gordon_timing = compute_discount_timing(n, stub, True) if mid else stub + n - 1.0
    exit_timing = stub + n - 1.0
    if ctx["method"] == "gordon":
        pv_tv = (t_nopat * (1.0 - reinvestment_rate) / np.where(feasible, spread, 1.0)
                 ) / (1.0 + w) ** gordon_timing
    else:
        ebitda_n = revenue_prev * (margin + ctx["da_pct"])
        pv_tv = ebitda_n * ctx["exit_multiple"] / (1.0 + w) ** exit_timing
    enterprise_value = pv_explicit + pv_tv
    equity = enterprise_value - ctx["debt"] - ctx["leases"] - ctx["minority"] + ctx["cash"] - ctx["options"]
    equity = equity + ctx["non_op"] - ctx["preferred"] - ctx["pension"]
    if ctx["accretion_years"] > 0.0:
        ke_v = ctx["ke"] if ke is None else np.asarray(ke, dtype=float)
        equity = equity * (1.0 + ke_v) ** ctx["accretion_years"] - ctx["interim_dividends"]
    shares = _tsm_shares_vector(equity, ctx["basic_shares"], ctx["esop_options"], ctx["esop_strike"])
    price = equity / shares
    if ctx["method"] == "gordon":
        price = np.where(feasible, price, _NAN)
    return price


def _er_price_vector(inp: dict, ke: Any, g: Any, initial_roe: Any, terminal_roe: Any,
                     initial_payout: Any = None) -> np.ndarray:
    """Vectorised Excess Return intrinsic price (mirrors :func:`run_excess_return_valuation`).

    Args:
        inp: Resolved inputs from :func:`_resolve_er_inputs` (carries stub / ESOP / option terms).
        ke, g, initial_roe, terminal_roe: Scalars or equal-length arrays of draws.
        initial_payout: Year-1 payout (scalar / array); ``None`` -> the sustainable terminal payout.

    Returns:
        Array of prices; ``NaN`` where ``Ke <= g`` (terminal value undefined).
    """
    arrays = [ke, g, initial_roe, terminal_roe] + ([] if initial_payout is None else [initial_payout])
    bc = np.broadcast_arrays(*(np.atleast_1d(np.asarray(x, dtype=float)) for x in arrays))
    ke_v, g_v, roe0, roe_t = bc[:4]
    roe_t = np.maximum(roe_t, 1e-6)
    payout_t = np.clip(1.0 - g_v / roe_t, 0.0, 1.0)
    payout_0 = payout_t if initial_payout is None else bc[4]
    n, stub, mid = int(inp["forecast_years"]), inp["stub_fraction"], inp["mid_year"]
    bv0 = float(inp["bv0"])
    bv = np.full(ke_v.shape, bv0)
    pv_excess = np.zeros(ke_v.shape)
    for t in range(1, n + 1):
        w = (t - 1) / (n - 1) if n > 1 else 1.0
        roe_k = roe0 + (roe_t - roe0) * w
        payout_k = payout_0 + (payout_t - payout_0) * w
        net_income = bv * roe_k
        excess = net_income - bv * ke_v
        eff_stub = 1.0 if stub is None else float(stub)
        fraction = (float(stub) if (stub is not None and t == 1) else 1.0)
        timing = compute_discount_timing(t, eff_stub, mid)
        pv_excess = pv_excess + excess * fraction * (1.0 + ke_v) ** (-timing)
        bv = bv + net_income * (1.0 - payout_k)
    spread = ke_v - g_v
    feasible = spread > 0
    eff_stub_t = 1.0 if stub is None else float(stub)
    term_timing = compute_discount_timing(n, eff_stub_t, mid)
    terminal_er = bv * (roe_t - ke_v) / np.where(feasible, spread, 1.0)
    equity = bv0 + pv_excess + terminal_er * (1.0 + ke_v) ** (-term_timing) - inp["options"]
    if inp["accretion_years"] > 0.0:
        equity = equity * (1.0 + ke_v) ** inp["accretion_years"] - inp["interim_dividends"]
    shares = _tsm_shares_vector(equity, inp["shares_cr"], inp["esop_options_cr"], inp["esop_strike_price"])
    return np.where(feasible, equity / shares, _NAN)


def _bisect_root(func: Any, lo: float, hi: float, target_scale: float) -> tuple[float, int, float]:
    """Deterministic bisection of ``func`` on a bracketing interval ``[lo, hi]``.

    Stops when ``|func(x)| <= REVERSE_DCF_PRICE_TOL x target_scale``, the interval collapses, or
    ``REVERSE_DCF_MAX_ITER`` halvings are done.  Returns ``(root, iterations, residual)``.
    """
    f_lo = func(lo)
    mid, f_mid = 0.5 * (lo + hi), float("nan")
    for iteration in range(1, REVERSE_DCF_MAX_ITER + 1):
        mid = 0.5 * (lo + hi)
        f_mid = func(mid)
        if abs(f_mid) <= REVERSE_DCF_PRICE_TOL * target_scale or (hi - lo) < 1e-15:
            return mid, iteration, f_mid
        if f_lo * f_mid <= 0.0:
            hi = mid
        else:
            lo, f_lo = mid, f_mid
    return mid, REVERSE_DCF_MAX_ITER, f_mid


def _solve_driver(curve: Any, lo: float, hi: float, model_value: float, current: float) -> dict:
    """Solve ``curve(x) = 0`` (price - market) for the root nearest ``model_value`` on ``[lo, hi]``.

    A 161-point vectorised scan brackets the roots, then deterministic bisection refines the nearest one.  Returns
    ``{"value", "converged", "iterations", "bracketed", "closest"}``; ``value`` is NaN when no sign change exists
    (``closest`` then holds the grid point with the smallest absolute gap, and ``side`` says on which side of the market
    the model stays).
    """
    grid = np.linspace(lo, hi, 161)
    values = np.asarray(curve(grid), dtype=float)
    finite = np.isfinite(values)
    brackets = [i for i in range(len(grid) - 1)
                if finite[i] and finite[i + 1] and values[i] * values[i + 1] <= 0.0]
    if not brackets:
        pick = int(np.nanargmin(np.abs(np.where(finite, values, np.inf)))) if finite.any() else 0
        side = "below" if (finite.any() and values[pick] < 0) else "above"
        return {"value": _NAN, "converged": False, "iterations": 0, "bracketed": False,
                "closest": float(grid[pick]), "side": side}
    best = min(brackets, key=lambda i: abs(0.5 * (grid[i] + grid[i + 1]) - model_value))

    def scalar(x: float) -> float:
        return float(np.asarray(curve(x), dtype=float)[0])

    root, iterations, residual = _bisect_root(scalar, float(grid[best]), float(grid[best + 1]), current)
    return {"value": float(root), "converged": bool(abs(residual) <= 1e-6 * current), "iterations": int(iterations),
            "bracketed": True, "closest": float(root), "side": ""}


def compute_reverse_dcf(company: CompanyFinancials, assumptions: DCFAssumptions,
                        base_result: DCFResult) -> dict:
    """Market-implied expectations: the driver value at which intrinsic price == market price (one driver at a time).

    FCFF routes (``fcff``, ``normalized_fcff``, ``convergence_fcff``) solve, each with everything else at the base case:
    ``implied_rev_growth`` (Year-1 revenue growth), ``implied_wacc`` (Ke moves with it), ``implied_equity_irr`` (the cost of
    equity that makes the model price equal the market price; WACC moves by the equity weight of that shift) and
    ``implied_terminal_roic``.  The Excess Return route solves ``implied_terminal_roe`` and ``implied_equity_irr`` (``Ke``).
    The v2 keys (``driver_name``, ``implied_value``, ``model_value``, ``spread_bps``, ``converged``, ``interpretation``,
    ``current_price``, ``model_price``, ``iterations``, ``model_type``) are unchanged and refer to the primary driver
    (growth / terminal ROE).  Each unsolved quantity is ``None`` (not applicable) or NaN (no root inside the bounds).

    Wording is neutral: when ``|implied growth - latest actual growth| <= 0.75 pt`` the interpretation reads
    "Market is pricing a continuation of the current run-rate"; otherwise it says the market prices in more / less growth
    (or terminal ROE) than the model assumes.
    """
    model = base_result.model_type
    a = _adapt_assumptions_to_model(company, assumptions, model)
    current = float(company.current_price)
    model_price = float(base_result.equity_bridge["intrinsic_price"])
    latest_growth = compute_latest_actual_growth(company, a)
    wb = base_result.wacc_breakdown
    ke0 = float(wb["cost_of_equity"])

    result: dict[str, Any] = {
        "driver_name": "", "implied_value": _NAN, "model_value": _NAN, "spread_bps": _NAN, "converged": False,
        "interpretation": "", "current_price": current, "model_price": model_price, "iterations": 0, "model_type": model,
        "implied_rev_growth": None, "implied_terminal_roe": None, "implied_wacc": None, "implied_equity_irr": None,
        "implied_terminal_roic": None, "model_wacc": float(wb["wacc"]), "model_ke": ke0,
        "model_terminal_roic": None, "latest_actual_growth": latest_growth, "solved": {},
    }
    if model == "excess_return":
        driver, (lo, hi) = "terminal_roe", REVERSE_DCF_ROE_BOUNDS
        inp = _resolve_er_inputs(company, a)
        model_value = float(inp["terminal_roe"])
        tie_initial = bool(inp["initial_roe_is_default"])

        def curve(x: Any) -> np.ndarray:
            x = np.asarray(x, dtype=float)
            return _er_price_vector(inp, inp["ke"], inp["terminal_growth"],
                                    x if tie_initial else inp["initial_roe"], x, inp["initial_payout"]) - current
        label, fmt = "terminal ROE", "{:.2%}"

        def irr_curve(x: Any) -> np.ndarray:
            return _er_price_vector(inp, np.asarray(x, dtype=float), inp["terminal_growth"], inp["initial_roe"],
                                    inp["terminal_roe"], inp["initial_payout"]) - current
        irr_bounds = (inp["terminal_growth"] + MC_WACC_SPREAD_FLOOR, 0.50)
        extra: dict[str, tuple[Any, tuple[float, float], float]] = {
            "implied_equity_irr": (irr_curve, irr_bounds, ke0)}
    else:
        driver, (lo, hi) = "initial_revenue_growth", REVERSE_DCF_GROWTH_BOUNDS
        ctx = _fcff_context(company, a)
        wacc0 = float(wb["wacc"])
        we = float(wb["weight_equity"])
        model_value = float(a.initial_rev_growth)
        roic_model = float(base_result.terminal_value_breakdown["terminal_roic_used"])
        result["model_terminal_roic"] = roic_model
        ke_accr = lambda w: (ctx["ke"] + (w - wacc0)) if ctx["accretion_years"] > 0.0 else None   # noqa: E731

        def curve(x: Any) -> np.ndarray:
            return _fcff_price_vector(ctx, x, ctx["target_margin"], ctx["s2c"], wacc0) - current
        label, fmt = "Year-1 revenue growth", "{:.2%}"

        def wacc_curve(x: Any) -> np.ndarray:
            x = np.asarray(x, dtype=float)
            return _fcff_price_vector(ctx, a.initial_rev_growth, ctx["target_margin"], ctx["s2c"], x,
                                      ke=ke_accr(x)) - current

        def irr_curve(x: Any) -> np.ndarray:
            x = np.asarray(x, dtype=float)
            w = wacc0 + we * (x - ke0)
            return _fcff_price_vector(ctx, a.initial_rev_growth, ctx["target_margin"], ctx["s2c"], w,
                                      ke=(x if ctx["accretion_years"] > 0.0 else None)) - current

        def roic_curve(x: Any) -> np.ndarray:
            return _fcff_price_vector(ctx, a.initial_rev_growth, ctx["target_margin"], ctx["s2c"], wacc0,
                                      terminal_roic=np.asarray(x, dtype=float)) - current

        def margin_curve(x: Any) -> np.ndarray:
            return _fcff_price_vector(ctx, a.initial_rev_growth, np.asarray(x, dtype=float), ctx["s2c"], wacc0) - current

        result["model_target_ebit_margin"] = float(ctx["target_margin"])
        lo_w = a.terminal_growth + MC_WACC_SPREAD_FLOOR
        extra = {"implied_wacc": (wacc_curve, (lo_w, 0.40), wacc0),
                 "implied_equity_irr": (irr_curve, (max(lo_w, 0.02), 0.50), ke0),
                 "implied_target_ebit_margin": (margin_curve, (0.01, 0.70), float(ctx["target_margin"])),
                 "implied_terminal_roic": (roic_curve, (0.01, 1.0), roic_model)}
    result["driver_name"], result["model_value"] = driver, model_value
    if not (math.isfinite(current) and current > 0):
        result["interpretation"] = "Reverse DCF unavailable: no valid market price."
        return result

    fmt_spec = fmt if isinstance(fmt, str) and fmt else "{:.4f}"

    def _fmt_val(v: Any) -> str:
        try:
            fv = float(v)
            if not math.isfinite(fv):
                return "n/a"
            return fmt_spec.format(fv)
        except (TypeError, ValueError, KeyError):
            return "n/a"

    primary = _solve_driver(curve, lo, hi, model_value, current)
    if not primary["bracketed"]:
        result["implied_value"] = primary["closest"]
        result["spread_bps"] = (result["implied_value"] - model_value) * 1e4
        result["interpretation"] = (
            f"Market price INR {current:,.2f} cannot be matched by varying {label} between "
            f"{_fmt_val(lo)} and {_fmt_val(hi)}: even at the closest value ({_fmt_val(primary['closest'])}) "
            f"the model stays {primary['side']} the market, so the market is pricing in something this driver alone "
            "cannot explain.")
    else:
        root = primary["value"]
        spread_bps = (root - model_value) * 1e4
        if driver == "initial_revenue_growth" and math.isfinite(latest_growth) and abs(root - latest_growth) <= 0.0075:
            stance = (f"Market is pricing a continuation of the current run-rate (latest actual growth "
                      f"{latest_growth:.2%})")
        elif abs(spread_bps) < 25.0:
            stance = "in line with the base case"
        elif root > model_value:
            stance = f"the market prices in more {label} than the model assumes"
        else:
            stance = f"the market prices in less {label} than the model assumes"
        result.update({
            "implied_value": float(root), "spread_bps": float(spread_bps), "converged": primary["converged"],
            "iterations": primary["iterations"],
            "interpretation": (f"At INR {current:,.2f} the market implies {label} of {_fmt_val(root)} versus "
                               f"{_fmt_val(model_value)} in the model ({spread_bps:+,.0f} bps): {stance}."),
        })
    if driver == "initial_revenue_growth":
        result["implied_rev_growth"] = result["implied_value"] if primary["bracketed"] else _NAN
    else:
        result["implied_terminal_roe"] = result["implied_value"] if primary["bracketed"] else _NAN
    result["solved"][driver] = {k: primary[k] for k in ("converged", "iterations", "bracketed")}
    for key, (fn, (blo, bhi), mval) in extra.items():
        sol = _solve_driver(fn, blo, bhi, mval, current)
        result[key] = sol["value"]
        result["solved"][key] = {k: sol[k] for k in ("converged", "iterations", "bracketed")}
    if not primary["bracketed"] and driver == "initial_revenue_growth":
        _inc = float(ctx["target_margin"]) * (1.0 - float(ctx["tax_marg"])) * float(ctx["s2c"])
        _parts = ([f"Incremental ROIC {_inc:.1%} < WACC {wacc0:.1%}; higher growth reduces value, "
                   f"so Year-1 growth alone cannot reach INR {current:,.2f}."]
                  if math.isfinite(_inc) and _inc < wacc0 else [result["interpretation"]])
        _alt = []
        _mi, _wi = result.get("implied_target_ebit_margin"), result.get("implied_wacc")
        if _mi is not None and math.isfinite(float(_mi)):
            _alt.append(f"market-implied target EBIT margin is {float(_mi):.2%} (vs model {float(ctx['target_margin']):.2%})")
        if _wi is not None and math.isfinite(float(_wi)):
            _alt.append(f"implied WACC is {float(_wi):.2%} (vs model {wacc0:.2%})")
        if _alt:
            _parts.append("Alternative single-driver equivalents: " + "; ".join(_alt) + ".")
        result["interpretation"] = " ".join(_parts)
    return result


def _triangular(rng: np.random.Generator, left: float, mode: float, right: float, size: int) -> np.ndarray:
    """Triangular draws with a degenerate-bound guard.

    Whenever ``left >= right`` or ``right - left < 1e-9`` (or a bound is NaN) ``rng.triangular`` is NOT called
    (it would raise ``ValueError``); a constant array filled with ``mode`` is returned instead.
    """
    if not (right - left >= MC_TRIANGULAR_MIN_WIDTH) or left >= right:
        return np.full(size, float(mode))
    return rng.triangular(left, min(max(mode, left), right), right, size)


_VERF = np.frompyfunc(math.erf, 1, 1)


def _norm_cdf(x: np.ndarray) -> np.ndarray:
    """Standard normal CDF (vectorised via ``math.erf``; no SciPy)."""
    return 0.5 * (1.0 + np.asarray(_VERF(np.asarray(x, dtype=float) / math.sqrt(2.0)), dtype=float))


def _triangular_ppf(u: np.ndarray, left: float, mode: float, right: float) -> np.ndarray:
    """Inverse CDF of Triangular(left, mode, right); a constant ``mode`` array for a degenerate range."""
    u = np.clip(np.asarray(u, dtype=float), 1e-12, 1.0 - 1e-12)
    if not (right - left >= MC_TRIANGULAR_MIN_WIDTH) or left >= right:
        return np.full(u.shape, float(mode))
    mode = min(max(mode, left), right)
    width, c = right - left, (mode - left) / (right - left)
    return np.where(u < c, left + np.sqrt(u * width * (mode - left)),
                    right - np.sqrt((1.0 - u) * width * (right - mode)))


def _mc_cholesky(correlation: tuple[tuple[float, ...], ...] = MC_CORRELATION) -> np.ndarray:
    """Lower Cholesky factor of the MC correlation matrix (eigenvalue-clipped to PSD if it is not positive definite)."""
    c = np.asarray(correlation, dtype=float)
    try:
        return np.linalg.cholesky(c)
    except np.linalg.LinAlgError:
        vals, vecs = np.linalg.eigh(0.5 * (c + c.T))
        fixed = vecs @ np.diag(np.clip(vals, 1e-8, None)) @ vecs.T
        d = np.sqrt(np.diag(fixed))
        return np.linalg.cholesky(fixed / np.outer(d, d))


def _mc_beta_se(wb: dict) -> float:
    """Standard error of the beta used (Blume scale, cash-adjustment scaled); ``MC_DEFAULT_BETA_SE`` if not recorded."""
    prec = wb.get("beta_precision") or {}
    se = prec.get("std_error", _NAN)
    if isinstance(se, (int, float)) and math.isfinite(float(se)) and prec.get("regression"):
        factor = float((wb.get("operating_beta_adjustment") or {}).get("factor", 1.0))
        return float(se) * (2.0 / 3.0) * factor
    return MC_DEFAULT_BETA_SE


def run_monte_carlo(company: CompanyFinancials, assumptions: DCFAssumptions, base_result: DCFResult,
                    n_trials: int = MC_DEFAULT_TRIALS, seed: int = MC_DEFAULT_SEED) -> dict:
    """Vectorised, CORRELATED Monte Carlo of the intrinsic price (default 5,000 trials, seeded, < 0.5 s).

    v3.0 draws the four principal drivers jointly: standard normals are correlated with the Cholesky factor of
    :data:`MC_CORRELATION` (growth, margin, WACC, terminal ROIC; growth-margin +0.35, margin-ROIC +0.50, WACC negative
    to all) and mapped through a Gaussian copula onto the familiar bounded triangular marginals (Bear / Bull envelope of
    ``SCENARIO_SHOCKS``).  The WACC / Ke draw is NOT a plain +/-125 bp band any more: it is
    ``sd x z`` with ``sd = sqrt((E/V x ERP x SE_beta)^2 + sd_Rf^2)`` so regression-beta standard error and risk-free-rate
    uncertainty (``MC_RF_SD`` = 30 bp) drive it (clipped at 3 sd, floored 25 bp above terminal growth).  Sales-to-capital
    moves independently.  Finally every trial has an ``MC_JUMP_PROB`` (8 %) chance of a jump-risk shock - the
    ``Regulatory/Macro Shock`` scenario deltas applied on top of the draw.

    * FCFF routes: growth, margin, WACC, terminal ROIC ~ Triangular(WACC, base, max(base, Year-N ROIC)) floored at that
      trial's WACC, sales-to-capital x0.85..x1.15.
    * Excess Return: initial ROE, terminal ROE, Ke and terminal growth are the correlated set; payout is independent.
    The generator is ``numpy.random.default_rng(seed)``: a fixed seed reproduces every number.

    Returns:
        ``{"prices", "p10", "p25", "p50", "p75", "p90", "mean", "std", "pct_trials_above_price",
        "prob_undervalued" (alias, same value), "pct_trials_above_price_label", ...}`` plus ``n_trials, seed,
        current_price, base_price, model_type, valid_trials, drivers, driver_draws, correlation_matrix, jump_prob,
        n_jump_trials,
        wacc_sd, beta_se_used, rf_sd, cholesky, runtime_s``.  ``pct_trials_above_price`` is the share of trials whose
        intrinsic price exceeds the market price - a statement about the MODEL's distribution, not a probability that the
        stock is mispriced.
    """
    started = time.perf_counter()
    n_trials = int(n_trials)
    if n_trials < 1:
        raise ValueError("n_trials must be >= 1.")
    model = base_result.model_type
    a = _adapt_assumptions_to_model(company, assumptions, model)
    rng = np.random.default_rng(seed)
    current = float(company.current_price)
    rf = a.clean_rf
    wb = base_result.wacc_breakdown
    chol = _mc_cholesky()
    z = rng.standard_normal((n_trials, 4)) @ chol.T
    u = _norm_cdf(z)
    beta_se = _mc_beta_se(wb)
    erp = float(wb["erp_india"])

    if model == "excess_return":
        inp = _resolve_er_inputs(company, a)
        shock, jump_shock = ER_SCENARIO_SHOCKS, ER_SCENARIO_SHOCKS["Regulatory/Macro Shock"]
        g0 = inp["terminal_growth"]
        sd_ke = math.sqrt((erp * beta_se) ** 2 + MC_RF_SD ** 2)
        roe0 = inp["initial_roe"] + (_triangular_ppf(u[:, 0], shock["Bear"]["initial_roe"], 0.0, shock["Bull"]["initial_roe"]))
        roe_t = inp["terminal_roe"] + _triangular_ppf(u[:, 1], shock["Bear"]["terminal_roe"], 0.0, shock["Bull"]["terminal_roe"])
        dke = np.clip(sd_ke * z[:, 2], -3.0 * sd_ke, 3.0 * sd_ke)
        g = _triangular_ppf(u[:, 3], g0 + shock["Bear"]["terminal_growth"], g0,
                            max(min(g0 + shock["Bull"]["terminal_growth"], rf), g0))
        base_payout = inp["initial_payout"] if inp["initial_payout"] is not None else float(inp["terminal_payout"])
        payout_draw = _triangular(rng, -MC_PAYOUT_HALF_RANGE, 0.0, MC_PAYOUT_HALF_RANGE, n_trials)
        jump = rng.random(n_trials) < MC_JUMP_PROB
        roe0 = np.where(jump, roe0 + jump_shock["initial_roe"], roe0)
        roe_t = np.maximum(np.where(jump, roe_t + jump_shock["terminal_roe"], roe_t), 0.005)
        dke = np.where(jump, dke + jump_shock["ke"], dke)
        payout0 = np.clip(base_payout + payout_draw, 0.0, 1.0)
        ke = np.maximum(inp["ke"] + dke, g + MC_WACC_SPREAD_FLOOR)
        prices = _er_price_vector(inp, ke, g, roe0, roe_t, payout0)
        sd_w = sd_ke
        draws = {"initial_roe": roe0, "terminal_roe": roe_t, "cost_of_equity": ke, "terminal_growth": g}
        drivers = {"terminal_growth": (float(g.min()), g0, float(g.max())),
                   "initial_roe": (float(roe0.min()), inp["initial_roe"], float(roe0.max())),
                   "terminal_roe": (float(roe_t.min()), inp["terminal_roe"], float(roe_t.max())),
                   "initial_payout": (float(payout0.min()), base_payout, float(payout0.max())),
                   "cost_of_equity": (float(ke.min()), inp["ke"], float(ke.max()))}
    else:
        ctx = _fcff_context(company, a)
        wacc0 = float(wb["wacc"])
        bear, bull, jump_shock = SCENARIO_SHOCKS["Bear"], SCENARIO_SHOCKS["Bull"], SCENARIO_SHOCKS["Regulatory/Macro Shock"]
        growth = _triangular_ppf(u[:, 0], a.initial_rev_growth + bear["initial_rev_growth"], a.initial_rev_growth,
                                 a.initial_rev_growth + bull["initial_rev_growth"])
        margin = _triangular_ppf(u[:, 1], a.target_ebit_margin + bear["target_ebit_margin"], a.target_ebit_margin,
                                 a.target_ebit_margin + bull["target_ebit_margin"])
        s2c_mult = _triangular(rng, bear["sales_to_capital_mult"], 1.0, bull["sales_to_capital_mult"], n_trials)
        sd_w = math.sqrt((float(wb["weight_equity"]) * erp * beta_se) ** 2 + MC_RF_SD ** 2)
        dw = np.clip(sd_w * z[:, 2], -3.0 * sd_w, 3.0 * sd_w)
        tv_base = base_result.terminal_value_breakdown
        roic_mode = float(tv_base["terminal_roic_used"])
        roic_high = max(roic_mode, float(tv_base["roic_year_n"]) if np.isfinite(tv_base["roic_year_n"]) else roic_mode)
        jump = rng.random(n_trials) < MC_JUMP_PROB
        growth = np.where(jump, growth + jump_shock["initial_rev_growth"], growth)
        margin = np.where(jump, margin + jump_shock["target_ebit_margin"], margin)
        s2c_mult = np.where(jump, s2c_mult * jump_shock["sales_to_capital_mult"], s2c_mult)
        dw = np.where(jump, dw + jump_shock["wacc"], dw)
        wacc = np.maximum(wacc0 + dw, a.terminal_growth + MC_WACC_SPREAD_FLOOR)
        roic_draw = _triangular_ppf(u[:, 3], wacc0, roic_mode, roic_high)
        terminal_roic = np.maximum(roic_draw, wacc)
        ke_trial = ctx["ke"] + (wacc - wacc0) if ctx["accretion_years"] > 0.0 else None
        prices = _fcff_price_vector(ctx, growth, margin, a.sales_to_capital_ratio * s2c_mult, wacc,
                                    reinvest_scale=1.0 / s2c_mult, terminal_roic=terminal_roic, ke=ke_trial)
        draws = {"growth": growth, "margin": margin, "wacc": wacc, "terminal_roic": terminal_roic}
        drivers = {"initial_rev_growth": (float(growth.min()), a.initial_rev_growth, float(growth.max())),
                   "target_ebit_margin": (float(margin.min()), a.target_ebit_margin, float(margin.max())),
                   "sales_to_capital_multiplier": (float(s2c_mult.min()), 1.0, float(s2c_mult.max())),
                   "wacc": (float(wacc.min()), wacc0, float(wacc.max())),
                   "terminal_roic": (float(terminal_roic.min()), roic_mode, float(terminal_roic.max()))}

    ok = prices[np.isfinite(prices)]
    if ok.size:
        p10, p25, p50, p75, p90 = (float(v) for v in np.percentile(ok, [10, 25, 50, 75, 90]))
        mean, std = float(ok.mean()), float(ok.std())
        prob = float(np.mean(ok > current))
    else:
        p10 = p25 = p50 = p75 = p90 = mean = std = prob = _NAN
    return {
        "prices": prices, "driver_draws": draws, "p10": p10, "p25": p25, "p50": p50, "p75": p75, "p90": p90,
        "mean": mean, "std": std,
        "pct_trials_above_price": prob, "prob_undervalued": prob,
        "pct_trials_above_price_label": MC_PCT_ABOVE_LABEL,
        "n_trials": n_trials, "seed": int(seed), "current_price": current,
        "base_price": float(base_result.equity_bridge["intrinsic_price"]), "model_type": model,
        "valid_trials": int(ok.size), "drivers": drivers,
        "correlation_matrix": [list(row) for row in MC_CORRELATION], "correlation_order": list(MC_CORRELATION_ORDER),
        "cholesky": chol.tolist(), "jump_prob": MC_JUMP_PROB, "n_jump_trials": int(np.sum(jump)),
        "wacc_sd": float(sd_w), "beta_se_used": float(beta_se), "rf_sd": MC_RF_SD,
        "runtime_s": time.perf_counter() - started,
    }


def _expected_dps_next_12m(company: CompanyFinancials, a: DCFAssumptions, model: str,
                           result: DCFResult) -> float:
    """Dividend per share expected over the next 12 months (INR).

    * Excess Return: Year-1 modelled dividends (net income x payout) / diluted shares.
    * FCFF routes: latest reported ``dividends_paid`` / shares, grown at the Year-1 revenue growth.
    Never negative.
    """
    shares = float(result.equity_bridge["diluted_shares_cr"])
    if not shares > 0:
        return 0.0
    if model == "excess_return":
        return max(float(result.projection_df["dividends"].iloc[0]) / shares, 0.0)
    last_dividends = float(company.historical_df["dividends_paid"].iloc[-1])
    return max(last_dividends / shares * (1.0 + a.initial_rev_growth), 0.0)


# --------------------------------------------------------------------------- #
# v3.0 cross-checks: DDM, SOTP, peer comps, football field
# --------------------------------------------------------------------------- #
DIVIDEND_COVERAGE_BASIS: str = "FY Actual Dividends / Year-1 FCFF"


def compute_dividend_coverage(company: CompanyFinancials, projection_df: pd.DataFrame) -> dict:
    """The single dividend-coverage definition used by Governance (#28), the archetype metrics and the DDM cross-check:
    ``FY actual dividends (latest fiscal year, never TTM or pro-rated) / Year-1 FULL-YEAR FCFF``."""
    column = "fcff_full_year" if "fcff_full_year" in projection_df.columns else "fcff"
    y1 = float(projection_df[column].iloc[0])
    dividends = float(company.historical_df["dividends_paid"].iloc[-1])
    ratio = dividends / y1 if y1 > 0.0 else _NAN
    return {"fy_actual_dividends_cr": dividends, "year1_fcff_cr": y1, "ratio": float(ratio),
            "pct": float(ratio * 100.0) if np.isfinite(ratio) else _NAN, "basis": DIVIDEND_COVERAGE_BASIS}


def compute_ddm_crosscheck(company: CompanyFinancials, assumptions: DCFAssumptions, result: DCFResult) -> dict | None:
    """Gordon dividend-discount cross-check (``None`` when the company pays no dividends).

        DDM value = D1 / (Ke - g),   D1 = expected DPS over the next 12 months (:func:`_expected_dps_next_12m`),
        g = terminal growth,  Ke = the model's cost of equity (incl. any ESG surcharge)

    ``payout_vs_fcff_ratio`` = latest dividends / Year-1 FCFF (FCFF routes; Year-1 net income on the Excess Return
    route, ``basis == "net_income"``); ``flag`` is True when dividends consume >= 95 % of that cash flow.
    """
    last = company.historical_df.iloc[-1]
    dividends = float(last["dividends_paid"])
    if not dividends > 0.0:
        return None
    shares = float(result.equity_bridge["diluted_shares_cr"])
    ke = float(result.wacc_breakdown["cost_of_equity"])
    g = float(assumptions.terminal_growth)
    d1 = float(result.expected_dps_next_12m)
    ddm_method = "gordon_ddm"
    if result.model_type == "excess_return":
        denominator, basis = float(result.projection_df["net_income"].iloc[0]), "net_income"
        ddm_method = "two_stage_ddm"
        if ke > g and shares > 0.0:
            proj = result.projection_df
            exp = proj.iloc[:-1]
            pv_exp_div = float((exp["dividends"] * exp["cash_flow_fraction"] * exp["discount_factor"]).sum())
            term_div = float(proj.loc["Terminal", "dividends"])
            term_df = float(proj.loc["Terminal", "discount_factor"])
            pv_term_div = (term_div / (ke - g)) * term_df
            br = result.equity_bridge
            eq_ddm = (pv_exp_div + pv_term_div - float(br.get("less_options", 0.0))) * float(br.get("accretion_factor", 1.0)) - float(br.get("interim_dividends_deducted", 0.0))
            value = eq_ddm / shares
        else:
            value = _NAN
    else:
        value = d1 / (ke - g) if ke > g else _NAN
        denominator, basis = float(compute_dividend_coverage(company, result.projection_df)["year1_fcff_cr"]), "fcff"
    ratio = dividends / denominator if denominator > 0.0 else _NAN
    flag = bool(np.isfinite(ratio) and ratio >= DDM_PAYOUT_FLAG) or (denominator <= 0.0)
    price = float(result.equity_bridge["intrinsic_price"])
    return {
        "method": ddm_method,
        "ddm_value": float(value), "dps_latest": dividends / shares if shares > 0 else _NAN, "d1": d1, "ke": ke, "g": g,
        "latest_dividends_cr": dividends, "year1_cash_flow_cr": denominator, "payout_basis": basis,
        "payout_basis_label": DIVIDEND_COVERAGE_BASIS if basis == "fcff" else "FY Actual Dividends / Year-1 Net Income",
        "payout_vs_fcff_ratio": float(ratio), "flag": flag,
        "flag_text": (f"Dividends of {dividends:,.0f} Cr are {ratio:.0%} of Year-1 {basis.replace('_', ' ')} "
                      f"({denominator:,.0f} Cr): the payout is not covered by the modelled cash flow."
                      if flag and np.isfinite(ratio) else
                      (f"Year-1 {basis.replace('_', ' ')} is not positive while dividends are {dividends:,.0f} Cr."
                       if flag else "")),
        "premium_vs_intrinsic": float(value / price - 1.0) if (np.isfinite(value) and price > 0) else _NAN,
    }


def compute_sotp_summary(company: CompanyFinancials, assumptions: DCFAssumptions, result: DCFResult) -> dict | None:
    """Generic Sum-of-the-Parts cross-check from ``assumptions.segment_inputs`` (``None`` without segments / on the
    Excess Return route).

    Segment EBITDA = ``ebitda_cr`` when supplied, else ``ebit_cr x (company EBITDA / EBIT)``; the multiple is the
    segment's ``ev_ebitda_multiple`` (range +/-15 %) or, when absent, its sector's EV/EBITDA band (range = the band).
    Segment EV is bridged to equity with the SAME net debt, NCI, non-operating investments, options, preferred and
    pension as the DCF and rolled forward with the DCF's accretion, then divided by the DCF's diluted shares.
    """
    segments = assumptions.segment_inputs
    if not segments or result.model_type == "excess_return":
        return None
    br = result.equity_bridge
    anchor = compute_anchor_figures(company, assumptions)             #: same window as the segment EBIT inputs
    ebitda_to_ebit = float(anchor["ebitda"]) / float(anchor["ebit"]) if float(anchor["ebit"]) > 0 else 1.0
    rows: list[dict] = []
    ev_mid = ev_low = ev_high = 0.0
    for seg in segments:
        sector = get_sector_multiples(str(seg["sector"]))
        ebit = float(seg["ebit_cr"])
        ebitda = float(seg["ebitda_cr"]) if seg.get("ebitda_cr") is not None else (ebit * ebitda_to_ebit if ebit > 0 else ebit)
        given = seg.get("ev_ebitda_multiple")
        band = sector["ev_ebitda_range"] if sector["ev_ebitda_applicable"] else None
        if given is not None:
            mult, source = float(given), "segment input"
            lo_m, hi_m = mult * 0.85, mult * 1.15
        elif band is not None:
            lo_m, hi_m = float(band[0]), float(band[1])
            mult, source = 0.5 * (lo_m + hi_m), f"{sector['sector']} sector band"
        else:
            mult = lo_m = hi_m = _NAN
            source = "unavailable (EV/EBITDA not meaningful for the sector)"
        valued = np.isfinite(mult) and ebitda > 0.0
        ev, ev_lo, ev_hi = ((ebitda * mult, ebitda * lo_m, ebitda * hi_m) if valued else (0.0, 0.0, 0.0))
        ev_mid, ev_low, ev_high = ev_mid + ev, ev_low + ev_lo, ev_high + ev_hi
        rows.append({"name": str(seg["name"]), "sector": sector["sector"], "revenue_cr": float(seg["revenue_cr"]),
                     "ebit_cr": ebit, "ebitda_cr": float(ebitda), "multiple": float(mult), "multiple_source": source,
                     "ev_cr": float(ev), "valued": bool(valued)})
    for row in rows:
        row["weight"] = row["ev_cr"] / ev_mid if ev_mid > 0 else _NAN
    net = (-float(br["less_total_debt"]) - float(br["less_lease_liabilities"]) - float(br["less_minority_interest"])
           + float(br["plus_cash"]) - float(br["less_options"]) + float(br["plus_non_operating_investments"])
           - float(br["less_preferred_stock"]) - float(br["less_unfunded_pension"]))
    factor, interim = float(br["accretion_factor"]), float(br["interim_dividends_deducted"])
    shares = float(br["diluted_shares_cr"])

    def to_price(ev: float) -> float:
        equity = (ev + net) * factor - interim
        return equity / shares if shares > 0 else _NAN

    sotp_price = to_price(ev_mid)
    cons_rev, cons_ebit = float(last["revenue"]), float(last["ebit"])
    seg_rev = sum(r["revenue_cr"] for r in rows)
    seg_ebit = sum(r["ebit_cr"] for r in rows)
    rev_cov = seg_rev / cons_rev if cons_rev > 0 else _NAN
    ebit_cov = seg_ebit / cons_ebit if cons_ebit > 0 else _NAN
    weighted = compute_segment_weighted_inputs(segments, assumptions.marginal_tax_rate)
    dcf_price = float(br["intrinsic_price"])
    return {
        "segments": rows, "total_segment_ev_cr": float(ev_mid), "net_bridge_cr": float(net),
        "sotp_equity_cr": float((ev_mid + net) * factor - interim), "sotp_price": float(sotp_price),
        "price_low": float(to_price(ev_low)), "price_high": float(to_price(ev_high)),
        "dcf_price": dcf_price, "premium_to_dcf_pct": float(sotp_price / dcf_price - 1.0) if dcf_price > 0 else _NAN,
        "revenue_coverage_pct": float(rev_cov), "ebit_coverage_pct": float(ebit_cov),
        "reconciles": bool(np.isfinite(rev_cov) and 0.90 <= rev_cov <= 1.10),
        "weighted_unlevered_beta": float(weighted["unlevered_beta"]) if weighted else _NAN,
        "weighted_roic": float(weighted["roic"]) if weighted else _NAN,
        "method": "Segment EBITDA x EV/EBITDA, bridged with the DCF's net debt, NCI, non-operating investments and accretion.",
    }


def compute_peer_comps_band(company: CompanyFinancials, assumptions: DCFAssumptions, result: DCFResult) -> dict | None:
    """Per-share value band from peer multiples: live peers (``assumptions.live_peer_multiples``) else the sector table.

    FCFF routes: EV/EBITDA x latest EBITDA bridged to equity (P/E x EPS when EV/EBITDA is not applicable or EBITDA <= 0);
    Excess Return: P/B x book value per share.  Returns ``{low, high, point, basis, source}`` or ``None``.
    """
    bands = get_sector_multiples(_sector_label(company))
    live = assumptions.live_peer_multiples or {}
    last = company.historical_df.iloc[-1]
    shares = float(result.equity_bridge["diluted_shares_cr"]) or float(company.diluted_shares_cr)
    if shares <= 0:
        return None

    def pick(key: str, table_range: tuple[float, float]) -> tuple[float, float, float, str]:
        band = live.get(key) if isinstance(live, dict) else None
        if band:
            return float(band["min"]), float(band["max"]), float(band["median"]), "live peers"
        lo, hi = float(table_range[0]), float(table_range[1])
        return lo, hi, 0.5 * (lo + hi), f"{bands['sector']} sector band"

    if result.model_type == "excess_return":
        bvps = float(last["total_equity"]) / shares
        if bvps <= 0:
            return None
        lo, hi, mid, src = pick("pb", bands["pb_range"])
        return {"low": lo * bvps, "high": hi * bvps, "point": mid * bvps, "basis": "P/B x book value per share",
                "source": src}
    br = result.equity_bridge
    anchor = compute_anchor_figures(company, assumptions)             #: TTM EBITDA / EPS under the TTM anchor
    ebitda = float(anchor["ebitda"])
    if bands["ev_ebitda_applicable"] and ebitda > 0:
        lo, hi, mid, src = pick("ev_ebitda", bands["ev_ebitda_range"])
        net = (-float(br["less_total_debt"]) - float(br["less_lease_liabilities"]) - float(br["less_minority_interest"])
               + float(br["plus_cash"]) - float(br["less_options"]) + float(br["plus_non_operating_investments"])
               - float(br["less_preferred_stock"]) - float(br["less_unfunded_pension"]))
        conv = lambda m: (ebitda * m + net) / shares            # noqa: E731
        return {"low": conv(lo), "high": conv(hi), "point": conv(mid), "basis": "EV/EBITDA x TTM EBITDA" if anchor["ttm_active"] else "EV/EBITDA x latest EBITDA",
                "source": src}
    eps = float(anchor["net_income"]) / shares
    if eps > 0:
        lo, hi, mid, src = pick("pe", bands["pe_range"])
        return {"low": lo * eps, "high": hi * eps, "point": mid * eps,
                "basis": "P/E x TTM EPS" if anchor["ttm_active"] else "P/E x EPS", "source": src}
    return None


def _ff_entry(low: float, high: float, point: float | None, basis: str) -> dict | None:
    """Football-field record ``{low, high, point, basis}`` ordered low <= high, or ``None`` if not finite."""
    if not (np.isfinite(low) and np.isfinite(high)):
        return None
    lo, hi = (float(low), float(high)) if low <= high else (float(high), float(low))
    return {"low": lo, "high": hi, "point": float(point) if (point is not None and np.isfinite(point)) else None,
            "basis": basis}


def compute_football_field(company: CompanyFinancials, assumptions: DCFAssumptions, result: DCFResult) -> dict:
    """Per-share valuation ranges for the football field (always all :data:`FOOTBALL_FIELD_KEYS`; ``None`` = unavailable).

    * ``52_week_range``      company 52-week low / high (point = current price);
    * ``gordon_dcf``         Gordon-growth DCF, WACC +/-50 bp x g -/+50 bp (Ke flexed with WACC);
    * ``exit_multiple_dcf``  exit-multiple DCF, multiple +/-2x (FCFF routes);
    * ``peer_comps_band``    :func:`compute_peer_comps_band`;
    * ``ddm_value``          Gordon DDM at Ke +/-100 bp;
    * ``sotp_range``         the SOTP low / high from ``segment_inputs``.
    """
    a = assumptions
    ff: dict[str, dict | None] = {k: None for k in FOOTBALL_FIELD_KEYS}
    if company.week_52_low is not None and company.week_52_high is not None:
        ff["52_week_range"] = _ff_entry(company.week_52_low, company.week_52_high, company.current_price,
                                        "52-week trading range")
    wb = result.wacc_breakdown
    w0, ke0 = float(wb["wacc"]), float(wb["cost_of_equity"])
    rf = a.clean_rf
    if result.model_type == "excess_return":
        inp = _resolve_er_inputs(company, a)
        point = _er_safe_price(inp)
        lo = _er_safe_price(inp, ke=inp["ke"] + 0.005, terminal_growth=inp["terminal_growth"] - 0.005)
        hi = _er_safe_price(inp, ke=inp["ke"] - 0.005, terminal_growth=min(inp["terminal_growth"] + 0.005, rf))
        ff["gordon_dcf"] = _ff_entry(lo, hi, point, "Excess Return, Ke \u00b150 bp x g \u221250/+50 bp")
    else:
        ag = replace(a, terminal_method="gordon")
        point = _safe_valuation(company, ag, w0, ke0)[0]
        lo = _safe_valuation(company, replace(ag, terminal_growth=a.terminal_growth - 0.005), w0 + 0.005,
                             _flexed_ke(ke0, w0, w0 + 0.005))[0]
        hi = _safe_valuation(company, replace(ag, terminal_growth=min(a.terminal_growth + 0.005, rf)), w0 - 0.005,
                             _flexed_ke(ke0, w0, w0 - 0.005))[0]
        ff["gordon_dcf"] = _ff_entry(lo, hi, point, "Gordon growth, WACC \u00b150 bp x g \u00b150 bp")
        ax = replace(a, terminal_method="exit_multiple")
        m = a.exit_ev_ebitda_multiple
        px = _safe_valuation(company, ax, w0, ke0)[0]
        lo = _safe_valuation(company, replace(ax, exit_ev_ebitda_multiple=max(m - 2.0, 1.0)), w0, ke0)[0]
        hi = _safe_valuation(company, replace(ax, exit_ev_ebitda_multiple=m + 2.0), w0, ke0)[0]
        ff["exit_multiple_dcf"] = _ff_entry(lo, hi, px, f"Exit EV/EBITDA {m:.1f}x \u00b12x")
    comps = compute_peer_comps_band(company, a, result)
    if comps:
        ff["peer_comps_band"] = _ff_entry(comps["low"], comps["high"], comps["point"],
                                          f"{comps['basis']} ({comps['source']})")
    ddm = result.ddm_crosscheck
    if ddm and np.isfinite(ddm["ddm_value"]) and ddm["d1"] > 0:
        g = ddm["g"]
        if ddm.get("method") == "two_stage_ddm":
            proj, br = result.projection_df, result.equity_bridge
            exp = proj.iloc[:-1]
            shares_d = float(br["diluted_shares_cr"])
            term_div = float(proj.loc["Terminal", "dividends"])
            term_tim = float(proj.loc["Terminal", "discount_timing"])
            opt_d = float(br.get("less_options", 0.0))
            acc_y = float(br.get("accretion_years", 0.0))
            idiv_d = float(br.get("interim_dividends_deducted", 0.0))

            def _ddm2_at(ke_k: float) -> float:
                if ke_k <= g or shares_d <= 0.0:
                    return _NAN
                pv_e = float((exp["dividends"] * exp["cash_flow_fraction"] * ((1.0 + ke_k) ** (-exp["discount_timing"]))).sum())
                pv_t = (term_div / (ke_k - g)) * ((1.0 + ke_k) ** (-term_tim))
                accf_k = ((1.0 + ke_k) ** acc_y) if acc_y > 0.0 else 1.0
                return ((pv_e + pv_t - opt_d) * accf_k - idiv_d) / shares_d

            lo, hi = _ddm2_at(ddm["ke"] + 0.01), _ddm2_at(ddm["ke"] - 0.01)
            ff["ddm_value"] = _ff_entry(lo, hi, ddm["ddm_value"], "2-Stage DDM, Ke \u00b1100 bp")
        else:
            lo = ddm["d1"] / (ddm["ke"] + 0.01 - g)
            hi = ddm["d1"] / (ddm["ke"] - 0.01 - g) if ddm["ke"] - 0.01 > g else _NAN
            ff["ddm_value"] = _ff_entry(lo, hi, ddm["ddm_value"], "Gordon DDM, Ke \u00b1100 bp")
    sotp = result.sotp_summary
    if sotp and np.isfinite(sotp["sotp_price"]):
        ff["sotp_range"] = _ff_entry(sotp["price_low"], sotp["price_high"], sotp["sotp_price"],
                                     "SOTP, segment multiples \u00b1 band")
    return ff


# --------------------------------------------------------------------------- #
# v2.1 number-backed assumption audit notes (analyst judgment queue)
# --------------------------------------------------------------------------- #
# --------------------------------------------------------------------------- #
#: archetype cross-check metrics, DCF confidence, conglomerate SOTP, governance
# --------------------------------------------------------------------------- #
def _latest_fcf_proxy_cr(company: CompanyFinancials, assumptions: DCFAssumptions) -> tuple[float, str]:
    """Latest fiscal-year free cash flow (INR Cr) and its basis: ``cfo - capex`` when both series exist, else a NOPAT proxy.

    The proxy is ``EBIT x (1 - t if EBIT > 0) + depreciation - capex - change in NWC`` (positive ``change_in_nwc`` is a
    cash outflow, the same convention as the sales-to-capital history).
    """
    year = str(company.historical_years[-1])
    cfo, capex = getattr(company, "cfo_series", None) or {}, getattr(company, "capex_series", None) or {}
    if year in cfo and year in capex and math.isfinite(float(cfo[year])) and math.isfinite(float(capex[year])):
        return float(cfo[year]) - float(capex[year]), "cfo_minus_capex"
    last = company.historical_df.iloc[-1]
    ebit = float(last["ebit"])
    nopat = ebit - max(ebit, 0.0) * float(assumptions.marginal_tax_rate)
    return nopat + float(last["depreciation"]) - float(last["capex"]) - float(last["change_in_nwc"]), "nopat_proxy"


def compute_archetype_metrics(company: CompanyFinancials, assumptions: DCFAssumptions, result: DCFResult) -> dict:
    """Deterministic archetype / cross-check metrics for ``sector_router``, ``truth_object`` and the Excel SOTP.

    Market EV = market cap + debt + leases + NCI + preferred + pension - cash - non-operating investments, all at the
    valuation-date balances of the equity bridge (``None`` on the Excess Return route, where EV is not defined).
    Returned keys (every value is ``None`` / ``False`` when it cannot be computed; nothing here raises):

    * ``ev_to_sales``: market EV / base revenue (TTM revenue when ``use_ttm_anchor`` carries it, else the fiscal year);
      ``intrinsic_ev_to_sales`` uses the DCF enterprise value instead.
    * ``rule_of_40_pct``: revenue growth in percent points (latest actual growth, true YoY TTM growth under the TTM anchor)
      plus the EBIT margin in percent points, or the free-cash-flow margin when the base EBIT margin is not positive
      (``margin_basis`` says which).
    * ``cash_runway_months``: (cash + investments after the haircut) / annualised free-cash-flow burn x 12 when the
      latest fiscal-year FCF is negative, else ``None``.
    * ``ev_to_invested_capital``: market EV / (equity + NCI + debt + leases - cash - investments) at book, ``None``
      when the capital base is not positive; ``intrinsic_ev_to_invested_capital`` is the DCF-EV twin.
    * ``dividend_to_y1_fcff_pct`` (percent points) and ``dividend_coverage_flag``: latest annual dividends versus the
      full-year Year-1 FCFF; the flag is True above ``DIVIDEND_COVERAGE_FLAG_PCT`` (90) or when dividends are paid
      while Year-1 FCFF is not positive.
    """
    br = result.equity_bridge
    vbs = resolve_valuation_balance_sheet(company)
    is_er = result.model_type == "excess_return"
    hist = company.historical_df
    base_revenue, base_margin, ttm_used = _projection_base(company, assumptions)
    out: dict[str, Any] = {
        "market_ev_cr": None, "ev_to_sales": None, "intrinsic_ev_to_sales": None, "rule_of_40_pct": None,
        "revenue_growth_pct": None, "margin_pct": None, "margin_basis": None, "cash_runway_months": None,
        "free_cash_flow_cr": None, "free_cash_flow_basis": None, "ev_to_invested_capital": None,
        "intrinsic_ev_to_invested_capital": None, "invested_capital_book_cr": None,
        "dividend_to_y1_fcff_pct": None, "dividend_coverage_flag": False, "dividend_coverage_note": "",
        "base_revenue_cr": float(base_revenue), "ttm_anchor_used": bool(ttm_used),
    }
    if is_er:
        out["dividend_coverage_note"] = "Not applicable on the equity-direct (Excess Return) route."
        return out

    non_op_net = float(br["plus_non_operating_investments"])
    market_ev = (float(company.market_cap_cr) + float(vbs["debt_incl_leases_cr"]) + float(br["less_minority_interest"])
                 + float(br["less_preferred_stock"]) + float(br["less_unfunded_pension"])
                 - float(vbs["cash_cr"]) - non_op_net)
    out["market_ev_cr"] = float(market_ev)
    if base_revenue > 0.0:
        if math.isfinite(market_ev) and market_ev > 0.0:
            out["ev_to_sales"] = float(market_ev / base_revenue)
        if float(br["enterprise_value"]) > 0.0:
            out["intrinsic_ev_to_sales"] = float(float(br["enterprise_value"]) / base_revenue)

    capital = (float(vbs["equity_cr"]) + float(br["less_minority_interest"]) + float(vbs["debt_incl_leases_cr"])
               - float(vbs["cash_cr"]) - float(vbs["investments_cr"]))
    out["invested_capital_book_cr"] = float(capital)
    if capital > 0.0:
        if math.isfinite(market_ev) and market_ev > 0.0:
            out["ev_to_invested_capital"] = float(market_ev / capital)
        if float(br["enterprise_value"]) > 0.0:
            out["intrinsic_ev_to_invested_capital"] = float(float(br["enterprise_value"]) / capital)

    fcf, fcf_basis = _latest_fcf_proxy_cr(company, assumptions)
    fy_revenue = float(hist["revenue"].iloc[-1])
    out["free_cash_flow_cr"], out["free_cash_flow_basis"] = float(fcf), fcf_basis
    growth = float(result.latest_actual_growth)
    if math.isfinite(growth):
        out["revenue_growth_pct"] = growth * 100.0
        if base_margin > 0.0:
            out["margin_pct"], out["margin_basis"] = float(base_margin) * 100.0, "ebit"
        elif fy_revenue > 0.0:
            out["margin_pct"], out["margin_basis"] = float(fcf) / fy_revenue * 100.0, "fcf"
        if out["margin_pct"] is not None:
            out["rule_of_40_pct"] = float(out["revenue_growth_pct"] + out["margin_pct"])
    if fcf < 0.0:
        liquid = float(vbs["cash_cr"]) + float(vbs["investments_cr"]) * (1.0 - float(assumptions.non_op_investments_haircut_pct))
        out["cash_runway_months"] = float(max(liquid, 0.0) / (-fcf) * 12.0)

    cover = compute_dividend_coverage(company, result.projection_df)
    y1, dividends = float(cover["year1_fcff_cr"]), float(cover["fy_actual_dividends_cr"])
    out["dividend_coverage_basis"] = DIVIDEND_COVERAGE_BASIS
    if dividends > 0.0:
        if y1 > 0.0:
            pct = dividends / y1 * 100.0
            out["dividend_to_y1_fcff_pct"] = float(pct)
            out["dividend_coverage_flag"] = bool(pct > DIVIDEND_COVERAGE_FLAG_PCT)
            out["dividend_coverage_note"] = (
                f"FY actual dividends {dividends:,.0f} Cr are {pct:.1f}% of Year-1 FCFF {y1:,.0f} Cr"
                + (f" (above the {DIVIDEND_COVERAGE_FLAG_PCT:.0f}% coverage limit)." if pct > DIVIDEND_COVERAGE_FLAG_PCT else "."))
        else:
            out["dividend_coverage_flag"] = True
            out["dividend_coverage_note"] = (f"Annual dividends {dividends:,.0f} Cr are paid while Year-1 FCFF is "
                                             f"{y1:,.0f} Cr (not positive).")
    elif y1 > 0.0:
        out["dividend_to_y1_fcff_pct"] = 0.0
        out["dividend_coverage_note"] = "No dividends paid in the latest fiscal year."
    return out


def compute_dcf_confidence(result: DCFResult) -> tuple[str, list[str]]:
    """``(level, reasons)``: ``"HIGH"`` | ``"MEDIUM"`` | ``"LOW"`` from deterministic penalty points.

    Points: convergence route +2, cycle-normalised route +1, latest EBIT <= 0 on an FCFF route +2, terminal value above
    80 % of EV +2 (above 70 % +1, non-positive EV +3), audit FAIL +3 (3 or more WARN +1, 5 or more +2), Monte Carlo
    std / |mean| above 0.60 +1, two or more anomalous history years +1, a low-precision regression beta +1, a non-finite
    intrinsic price +3.  Total <= 1 is HIGH, <= 3 MEDIUM, otherwise LOW.  ``reasons`` lists every point charged.
    """
    points, reasons = 0, []

    def charge(n: int, why: str) -> None:
        nonlocal points
        points += n
        reasons.append(f"+{n}: {why}")

    model, br = result.model_type, result.equity_bridge
    if not math.isfinite(float(br["intrinsic_price"])):
        charge(3, "the intrinsic price is not finite")
    if model == "convergence_fcff":
        charge(2, "pre-profit convergence route: value rests on a sector-benchmark margin")
    elif model == "normalized_fcff":
        charge(1, "cycle-normalised route: value rests on a through-cycle margin")
    elif model == "excess_return":
        charge(1, "excess-return equity model: sensitive to Ke, ROE fade, and book-value / subsidiary accounting")
        est_nci = max(float(getattr(result.company, "estimated_minority_interest_cr", 0.0) or 0.0),
                      float(result.company.historical_df["minority_interest"].iloc[-1])
                      if "minority_interest" in result.company.historical_df.columns else 0.0)
        if est_nci > 0.0:
            charge(1, f"material subsidiary / NCI value (INR {est_nci:,.0f} Cr) is not separated into SOTP")
        up_er = float(br.get("upside_pct", _NAN))
        if math.isfinite(up_er) and abs(up_er) > 0.25:
            charge(1, f"intrinsic value diverges {up_er:+.1%} from market price (> 25%)")
    if model != "excess_return":
        if float(result.company.historical_df["ebit"].iloc[-1]) <= 0.0:
            charge(2, "latest fiscal-year EBIT is not positive")
        ev = float(br["enterprise_value"])
        if ev <= 0.0:
            charge(3, "enterprise value is not positive")
        else:
            share = float(br["pv_terminal_value"]) / ev
            if share > TV_SHARE_CONF_HIGH:
                charge(2, f"terminal value is {share:.0%} of EV")
            elif share > TV_SHARE_CONF_MEDIUM:
                charge(1, f"terminal value is {share:.0%} of EV")
    status = summarize_audit_status(result.audit_checks)
    warns = sum(1 for c in result.audit_checks if c["status"] == "WARN")
    if status == "FAIL":
        charge(3, "at least one governance check fails")
    elif warns >= 5:
        charge(2, f"{warns} governance warnings")
    elif warns >= 3:
        charge(1, f"{warns} governance warnings")
    mc = result.monte_carlo or {}
    try:
        mean, std = float(mc.get("mean", _NAN)), float(mc.get("std", _NAN))
        if math.isfinite(mean) and math.isfinite(std) and abs(mean) > 0.0 and std / abs(mean) > DCF_CONF_MC_CV:
            charge(1, f"Monte Carlo dispersion std / |mean| = {std / abs(mean):.2f}")
    except (TypeError, ValueError):
        pass
    if len(getattr(result.company, "anomalous_history_years", []) or []) >= 2:
        charge(1, "two or more anomalous history years")
    precision = result.wacc_breakdown.get("beta_precision") or {}
    if precision.get("regression") and precision.get("low_precision"):
        charge(1, "low-precision regression beta")
    level = ("HIGH" if points <= DCF_CONF_MAX_PENALTY_HIGH
             else "MEDIUM" if points <= DCF_CONF_MAX_PENALTY_MEDIUM else "LOW")
    return level, reasons


def _sotp_ratio(value: Any, name: str, *, upper: float | None = None) -> float:
    """Finite non-negative float helper for :func:`compute_sotp_valuation` inputs."""
    number = float(value)
    if not math.isfinite(number) or number < 0.0 or (upper is not None and number > upper):
        raise ValueError(f"{name} must be a finite number >= 0" + (f" and <= {upper}." if upper is not None else "."))
    return number


def compute_sotp_valuation(segments: list[dict], *, shares_cr: float,
                           debt_ex_leases_cr: float = 0.0, lease_liabilities_cr: float = 0.0,
                           cash_cr: float = 0.0, treasury_investments_cr: float = 0.0,
                           associates: list[dict] | None = None, holdco_discount: float = 0.0,
                           nci_market_value_cr: float = 0.0, preferred_stock_cr: float = 0.0,
                           unfunded_pension_cr: float = 0.0, employee_options_cr: float = 0.0,
                           current_price: float | None = None) -> dict:
    """Deterministic conglomerate Sum-of-the-Parts; pure, offline, no hidden state.

        equity = operating segments EV + listed associate stakes + treasury cash and investments
                 - debt ex-leases - lease liabilities - NCI at market - preferred - pension - employee options
        SOTP value per share = equity / ``shares_cr``   (pass the fully diluted count of ``share_bridge``)

    Args:
        segments: Operating segments, each a dict with ``name`` and one valuation basis:
            ``ebitda_cr`` + ``multiple`` (EV/EBITDA), ``ebit_cr`` + ``multiple`` (EV/EBIT), ``revenue_cr`` + ``multiple``
            (EV/Sales), or a segment DCF ``ev_cr``.  An explicit ``method`` (``"ev_ebitda"`` | ``"ev_ebit"`` |
            ``"ev_sales"`` | ``"dcf"``) wins; otherwise the first of those keys present decides.  Optional
            ``multiple_low`` / ``multiple_high`` (default +/-15 % around ``multiple``) or ``ev_low_cr`` / ``ev_high_cr`` give
            the range.  A non-positive metric values the segment at zero (reported, never negative).
        shares_cr: Fully diluted shares (Cr), > 0.
        debt_ex_leases_cr: GROSS borrowings ex-leases.  Cash is added once through ``cash_cr`` and
            ``treasury_investments_cr``; ``net_debt_ex_leases_cr`` is reported as ``debt - cash - treasury investments``.
        lease_liabilities_cr: Ind AS 116 leases, deducted separately so they are never counted inside the debt figure.
        cash_cr, treasury_investments_cr: Liquid treasury, kept DISTINCT from the listed associate stakes below.
        associates: Listed stakes, each ``{"name", "associate_mcap_cr", "stake_pct"[, "holdco_discount"]}``; value =
            ``associate_mcap_cr x stake_pct x (1 - holdco_discount)``.  ``stake_pct`` is a decimal (0.37); a value above
            1 and up to 100 is read as percent points.
        holdco_discount: Default holding-company discount (0 to 1) for associates without their own.
        nci_market_value_cr: Non-controlling interest at market value.
        preferred_stock_cr, unfunded_pension_cr, employee_options_cr: Other claims on equity (default 0).
        current_price: Optional market price for the premium / discount.

    Returns:
        ``{segments, associates, operating_ev_cr, associates_value_cr, treasury_cash_and_investments_cr,
        gross_debt_ex_leases_cr, net_debt_ex_leases_cr, lease_liabilities_cr, nci_market_value_cr, preferred_stock_cr,
        unfunded_pension_cr, employee_options_cr, gross_asset_value_cr, equity_value_cr, equity_value_low_cr,
        equity_value_high_cr, shares_cr, sotp_value_per_share, sotp_price (alias), price_low, price_high,
        current_price, premium_to_market_pct (decimal), equity_positive, line_items, method}``.  ``line_items`` is the
        ordered ``[{label, value_cr, sign}]`` list (sign +1 / -1) that reproduces ``equity_value_cr``.

    Raises:
        ValueError: no segments and no associates, ``shares_cr`` <= 0, an unknown ``method``, a missing metric or
            multiple, or a negative / non-finite money input.
    """
    if not segments and not associates:
        raise ValueError("compute_sotp_valuation needs at least one segment or associate.")
    shares = float(shares_cr)
    if not math.isfinite(shares) or shares <= 0.0:
        raise ValueError("shares_cr must be a finite number > 0.")
    debt = _sotp_ratio(debt_ex_leases_cr, "debt_ex_leases_cr")
    leases = _sotp_ratio(lease_liabilities_cr, "lease_liabilities_cr")
    cash = _sotp_ratio(cash_cr, "cash_cr")
    treasury_inv = _sotp_ratio(treasury_investments_cr, "treasury_investments_cr")
    nci = _sotp_ratio(nci_market_value_cr, "nci_market_value_cr")
    preferred = _sotp_ratio(preferred_stock_cr, "preferred_stock_cr")
    pension = _sotp_ratio(unfunded_pension_cr, "unfunded_pension_cr")
    options = _sotp_ratio(employee_options_cr, "employee_options_cr")
    default_discount = _sotp_ratio(holdco_discount, "holdco_discount", upper=1.0)

    basis_keys = (("ev_ebitda", "ebitda_cr"), ("ev_ebit", "ebit_cr"), ("ev_sales", "revenue_cr"))
    seg_rows: list[dict] = []
    ev_mid = ev_low = ev_high = 0.0
    for i, seg in enumerate(segments or []):
        if not isinstance(seg, dict) or "name" not in seg:
            raise ValueError(f"segments[{i}] must be a dict with a 'name'.")
        method = seg.get("method")
        if method is None:
            if "ev_cr" in seg and not any(k in seg for _, k in basis_keys):
                method = "dcf"
            else:
                method = next((m for m, k in basis_keys if k in seg), "dcf" if "ev_cr" in seg else None)
        if method not in ("ev_ebitda", "ev_ebit", "ev_sales", "dcf"):
            raise ValueError(f"segments[{i}] needs a valuation basis (ebitda_cr / ebit_cr / revenue_cr + multiple, or ev_cr).")
        metric_cr = mult = None
        if method == "dcf":
            if seg.get("ev_cr") is None or not math.isfinite(float(seg["ev_cr"])):
                raise ValueError(f"segments[{i}] method 'dcf' needs a finite ev_cr.")
            ev = max(float(seg["ev_cr"]), 0.0)
            lo = max(float(seg.get("ev_low_cr", ev * 0.85)), 0.0)
            hi = max(float(seg.get("ev_high_cr", ev * 1.15)), 0.0)
        else:
            key = dict(basis_keys)[method.replace("ev_", "ev_")] if method in dict(basis_keys) else None
            metric_cr = float(seg[key]) if seg.get(key) is not None else None
            mult = float(seg["multiple"]) if seg.get("multiple") is not None else None
            if metric_cr is None or not math.isfinite(metric_cr) or mult is None or not math.isfinite(mult) or mult <= 0.0:
                raise ValueError(f"segments[{i}] needs a finite {key} and a multiple > 0.")
            lo_m = float(seg.get("multiple_low", mult * 0.85))
            hi_m = float(seg.get("multiple_high", mult * 1.15))
            positive = metric_cr > 0.0
            ev = metric_cr * mult if positive else 0.0
            lo, hi = (metric_cr * lo_m, metric_cr * hi_m) if positive else (0.0, 0.0)
        ev_mid, ev_low, ev_high = ev_mid + ev, ev_low + lo, ev_high + hi
        seg_rows.append({"name": str(seg["name"]), "method": method, "metric_cr": metric_cr, "multiple": mult,
                         "ev_cr": float(ev), "ev_low_cr": float(lo), "ev_high_cr": float(hi)})
    for row in seg_rows:
        row["weight"] = row["ev_cr"] / ev_mid if ev_mid > 0.0 else _NAN

    assoc_rows: list[dict] = []
    assoc_total = 0.0
    for i, item in enumerate(associates or []):
        if not isinstance(item, dict) or not {"name", "associate_mcap_cr", "stake_pct"} <= set(item):
            raise ValueError(f"associates[{i}] needs name, associate_mcap_cr and stake_pct.")
        mcap = _sotp_ratio(item["associate_mcap_cr"], f"associates[{i}].associate_mcap_cr")
        stake = _sotp_ratio(item["stake_pct"], f"associates[{i}].stake_pct", upper=100.0)
        stake = stake / 100.0 if stake > 1.0 else stake
        disc = _sotp_ratio(item.get("holdco_discount", default_discount), f"associates[{i}].holdco_discount", upper=1.0)
        value = mcap * stake * (1.0 - disc)
        assoc_total += value
        assoc_rows.append({"name": str(item["name"]), "associate_mcap_cr": mcap, "stake_pct": stake,
                           "holdco_discount": disc, "stake_value_before_discount_cr": mcap * stake,
                           "value_cr": float(value)})

    treasury = cash + treasury_inv
    claims = debt + leases + nci + preferred + pension + options
    gross_asset_value = ev_mid + assoc_total + treasury
    equity = gross_asset_value - claims
    equity_low = ev_low + assoc_total + treasury - claims
    equity_high = ev_high + assoc_total + treasury - claims
    per_share = equity / shares
    price = float(current_price) if current_price is not None and math.isfinite(float(current_price)) and float(current_price) > 0 else None
    items = [{"label": "Operating segments EV", "value_cr": float(ev_mid), "sign": 1},
             {"label": "Listed associate stakes (after holdco discount)", "value_cr": float(assoc_total), "sign": 1},
             {"label": "Treasury cash", "value_cr": float(cash), "sign": 1},
             {"label": "Treasury investments", "value_cr": float(treasury_inv), "sign": 1},
             {"label": "Debt ex-leases (gross)", "value_cr": float(debt), "sign": -1},
             {"label": "Lease liabilities (Ind AS 116)", "value_cr": float(leases), "sign": -1},
             {"label": "NCI at market value", "value_cr": float(nci), "sign": -1},
             {"label": "Preferred stock", "value_cr": float(preferred), "sign": -1},
             {"label": "Unfunded pension", "value_cr": float(pension), "sign": -1},
             {"label": "Employee options", "value_cr": float(options), "sign": -1}]
    return {
        "segments": seg_rows, "associates": assoc_rows, "operating_ev_cr": float(ev_mid),
        "holdco_discount_default": float(default_discount),
        "associates_value_cr": float(assoc_total), "treasury_cash_and_investments_cr": float(treasury),
        "gross_debt_ex_leases_cr": float(debt), "net_debt_ex_leases_cr": float(debt - treasury),
        "lease_liabilities_cr": float(leases), "nci_market_value_cr": float(nci),
        "preferred_stock_cr": float(preferred), "unfunded_pension_cr": float(pension),
        "employee_options_cr": float(options), "gross_asset_value_cr": float(gross_asset_value),
        "equity_value_cr": float(equity), "equity_value_low_cr": float(equity_low),
        "equity_value_high_cr": float(equity_high), "shares_cr": shares,
        "sotp_value_per_share": float(per_share), "sotp_price": float(per_share),
        "price_low": float(equity_low / shares), "price_high": float(equity_high / shares),
        "current_price": price, "premium_to_market_pct": float(per_share / price - 1.0) if price else None,
        "equity_positive": bool(equity > 0.0), "line_items": items,
        "method": ("Segment EV (EBITDA / EBIT / Sales multiple or segment DCF) + listed associate stakes at market x stake x "
                   "(1 - holdco discount) + treasury cash and investments - debt ex-leases - leases - NCI at market - "
                   "preferred - pension - options, divided by fully diluted shares."),
    }


def sotp_bridge_inputs(result: DCFResult, *, nci_market_value_cr: float | None = None,
                       listed_stakes_in_investments_cr: float = 0.0) -> dict:
    """Keyword arguments for :func:`compute_sotp_valuation` taken from a valuation result (FCFF routes).

    Uses the valuation-date balances of the equity bridge: gross debt ex-leases, leases, cash, non-operating investments
    (less ``listed_stakes_in_investments_cr``, the part of that line you value separately as listed associates, so the
    stake is not counted twice), NCI (book unless ``nci_market_value_cr`` is given), preferred, pension, options and the
    fully diluted share count.
    """
    br, vbs = result.equity_bridge, result.valuation_balance_sheet or resolve_valuation_balance_sheet(result.company)
    investments = max(float(br["plus_non_operating_investments"]) - float(listed_stakes_in_investments_cr), 0.0)
    return {
        "shares_cr": float(br["fully_diluted_shares_cr"]), "debt_ex_leases_cr": float(vbs["total_debt_cr"]),
        "lease_liabilities_cr": float(vbs["lease_liabilities_cr"]), "cash_cr": float(vbs["cash_cr"]),
        "treasury_investments_cr": investments,
        "nci_market_value_cr": float(br["less_minority_interest"] if nci_market_value_cr is None else nci_market_value_cr),
        "preferred_stock_cr": float(br["less_preferred_stock"]),
        "unfunded_pension_cr": float(br["less_unfunded_pension"]),
        "employee_options_cr": float(br["less_options"]), "current_price": float(br["current_price"]),
    }


def _extended_governance_checks(result: DCFResult) -> list[dict]:
    """governance rows appended AFTER the v3.0 set (so earlier check positions never move).

    Always: ``Share Count Bridge Integrity`` and ``Valuation Balance Sheet Anchor``.  FCFF routes add
    ``TTM Regime Shift Anchor`` and ``Dividend Coverage vs Year-1 FCFF``.
    """
    company, a, br = result.company, result.assumptions, result.equity_bridge
    checks: list[dict] = []

    # 1. share bridge integrity
    sb, detail = result.share_bridge, result.share_bridge_detail
    parts = float(sb["basic_shares_cr"]) + float(sb["esop_tsm_net_shares_cr"]) + float(sb["warrants_convertibles_cr"])
    fd = float(sb["fully_diluted_shares_cr"])
    price = float(br["intrinsic_price"])
    implied = float(br["equity_value"]) / fd if fd > 0.0 else _NAN
    problems: list[str] = []
    if abs(parts - fd) > SHARE_RECONCILE_TOL * max(1.0, fd):
        problems.append(f"basic + ESOP + warrants = {parts:,.4f} Cr but fully diluted = {fd:,.4f} Cr")
    if math.isfinite(price) and math.isfinite(implied) and abs(implied - price) > SHARE_RECONCILE_TOL * max(1.0, abs(price)):
        problems.append(f"equity / fully diluted = INR {implied:,.4f} but the intrinsic price is INR {price:,.4f}")
    notes: list[str] = []
    if detail.get("warrants_suppressed_double_count"):
        notes.append("company warrants figure suppressed: the ingest ESOP net already equals diluted - basic")
    if float(detail.get("ingest_esop_replaced_cr", 0.0)) > 0.0:
        notes.append("ingest ESOP estimate replaced by the engine Treasury Stock Method on esop_options_cr")
    if problems:
        s, d = "FAIL", "Share bridge does not reconcile: " + "; ".join(problems) + "."
    elif float(sb["dilution_pct"]) > SHARE_DILUTION_WARN_PCT:
        s, d = "WARN", (f"Fully diluted {fd:,.3f} Cr is {float(sb['dilution_pct']):.2f}% above basic "
                        f"{float(sb['basic_shares_cr']):,.3f} Cr (limit {SHARE_DILUTION_WARN_PCT:.0f}%): verify the option and "
                        "convertible schedule.")
    else:
        s, d = "PASS", (f"Basic {float(sb['basic_shares_cr']):,.3f} + ESOP {float(sb['esop_tsm_net_shares_cr']):,.3f} + warrants "
                        f"{float(sb['warrants_convertibles_cr']):,.3f} = fully diluted {fd:,.3f} Cr (dilution "
                        f"{float(sb['dilution_pct']):.2f}%); equity / fully diluted shares reconciles to the price"
                        + (("; " + "; ".join(notes)) if notes else "") + ".")
    checks.append(_check("Share Count Bridge Integrity", s, d,
                         "Per-share value must equal equity / fully diluted shares, with ESOPs and warrants applied once "
                         "on top of basic shares."))

    # 2. balance-sheet anchor
    vbs = result.valuation_balance_sheet
    val_date = _parse_valuation_date(a.valuation_date)
    bs_date = _safe_date(vbs.get("bs_date")) if vbs.get("is_interim") else None
    if bs_date is not None and bs_date > val_date:
        s, d = "WARN", (f"The interim balance sheet ({bs_date.isoformat()}) is dated after the valuation date "
                        f"({val_date.isoformat()}): the roll-forward cannot run backwards.")
    elif vbs.get("is_interim"):
        s, d = "PASS", (f"{vbs.get('balance_sheet_basis') or 'Interim balance sheet'} anchors the bridge; roll-forward clock "
                        f"{result.roll_forward_anchor_date} -> {result.valuation_date_used} = {result.roll_forward_years:.3f} y, so the "
                        "months between FY-end and the interim date are not accreted twice.")
    else:
        s, d = "PASS", (f"{vbs.get('balance_sheet_basis') or 'FY Annual'} anchors the bridge; roll-forward clock "
                        f"{result.roll_forward_anchor_date} -> {result.valuation_date_used} = {result.roll_forward_years:.3f} y.")
        if ttm_anchor_active(company, a) and result.model_type != "excess_return":
            s, d = "WARN", (d + f" The P&L runs on the TTM to {company.ttm_period_end} but no interim balance sheet was "
                            "ingested: cash and debt are stale versus the earnings anchor, so accretion from the fiscal "
                            "year-end can double-count the months already inside the TTM.")
    checks.append(_check("Valuation Balance Sheet Anchor", s, d,
                         "Cash, debt, leases and the roll-forward clock must share one balance-sheet date."))
    if result.model_type == "excess_return":
        return checks

    # 3. TTM regime shift
    regime = compute_margin_regime(company)
    if regime["triggered"]:
        bps = float(regime["bps"])
        if not a.use_ttm_anchor:
            s, d = "WARN", (f"EBIT margin shifted {bps:+.0f} bps (TTM {regime['ttm_margin']:.1%} vs FY {regime['fy_margin']:.1%}) "
                            "but use_ttm_anchor is off: the projection starts from the stale fiscal-year base.")
        elif bps < 0 and a.target_ebit_margin > float(regime["ttm_margin"]) + TTM_SHOCK_THRESHOLD:
            s, d = "WARN", (f"EBIT margin shifted {bps:+.0f} bps, yet the target margin {a.target_ebit_margin:.1%} sits more than "
                            f"{TTM_SHOCK_THRESHOLD * 1e4:.0f} bps above the TTM run-rate {regime['ttm_margin']:.1%}: the model "
                            "mean-reverts to pre-shock margins.")
        else:
            s, d = "PASS", (f"EBIT margin shifted {bps:+.0f} bps; TTM anchor on"
                            + (" (auto-triggered)" if a.ttm_shock_auto_triggered else " (analyst choice)")
                            + f", target margin {a.target_ebit_margin:.1%}.")
    else:
        s, d = "PASS", ("No TTM regime shift above 200 bps." if regime["available"]
                        else "TTM run-rate not available: regime-shift test not applicable.")
    checks.append(_check("TTM Regime Shift Anchor", s, d,
                         "A margin regime shift above 200 bps must not be averaged away by stale fiscal-year margins."))

    # 4. dividend coverage
    metrics = result.archetype_metrics
    pct = metrics.get("dividend_to_y1_fcff_pct")
    if metrics.get("dividend_coverage_flag"):
        s, d = "WARN", metrics.get("dividend_coverage_note") or "Dividends are not covered by Year-1 FCFF."
    else:
        s, d = "PASS", metrics.get("dividend_coverage_note") or (
            "Dividend coverage not computable." if pct is None else f"Dividends are {pct:.1f}% of Year-1 FCFF.")
    checks.append(_check("Dividend Coverage vs Year-1 FCFF", s, d,
                         f"{DIVIDEND_COVERAGE_BASIS}: annual dividends above {DIVIDEND_COVERAGE_FLAG_PCT:.0f}% of Year-1 "
                         "operating FCFF are not sustainable without leverage or asset sales."))
    return checks


_BANNED_PHRASE_REPLACEMENTS: tuple[tuple[str, str], ...] = (
    ("engine default", "model-set value"), ("default value", "preset value"),
    ("imputed zero", "placeholder of 0.0"), ("n/a", "not applicable"),
)


def _scrub_banned(text: str) -> str:
    """Defensive hard ban: the vague placeholder phrases can never leave this module (case-insensitive)."""
    for phrase, replacement in _BANNED_PHRASE_REPLACEMENTS:
        text = re.sub(re.escape(phrase), replacement, text, flags=re.IGNORECASE)
    return text


def _fmt_cr(value: float) -> str:
    return f"\u20b9{float(value):,.1f} Cr" if math.isfinite(float(value)) else "not computable"


def _fmt_pct(value: float, digits: int = 1) -> str:
    return f"{float(value) * 100:.{digits}f}%" if math.isfinite(float(value)) else "not computable"


def _audit_note(parameter: str, value_display: str, rationale: str, review: str, action: str) -> dict:
    """One ``assumption_audit_notes`` record in the exact required schema."""
    if review not in REVIEW_LEVELS:
        raise ValueError(f"human_review must be one of {REVIEW_LEVELS}, got {review!r}.")
    return {
        "parameter": parameter,
        "value_display": value_display,
        "quantitative_rationale": _scrub_banned(rationale),
        "human_review": review,
        "analyst_action": _scrub_banned(action),
        "signoff_status": SIGNOFF_BY_REVIEW[review],       # v3.0: never blank (REQUIRED / REVIEW / VERIFIED)
    }


def build_assumption_audit_notes(company: CompanyFinancials, assumptions: DCFAssumptions,
                                 result: DCFResult) -> list[dict]:
    """Number-backed assumption notes + analyst judgment queue (sorted HIGH -> MEDIUM -> LOW).

    Every record has exactly the keys ``parameter, value_display, quantitative_rationale, human_review,
    analyst_action``.  ``human_review`` is ``"HIGH"`` when data is missing / anomalous or valuation-sensitive
    (leases not disclosed, NCI omission detected, CapEx <= 0 anomaly, bottom-up beta fallback, non-operating
    investment omission, a measured-days gap, or terminal value > 75 % of EV), ``"MEDIUM"`` for judgment-heavy
    operating drivers (growth, target margin, terminal ROIC, reinvestment) and ``"LOW"`` for clean
    market-anchored inputs.  Drivers covered depend on the active model: FCFF routes -> growth, target margin,
    reinvestment (sales-to-capital or DSO / DIO / DPO), beta, cost of debt, terminal growth, terminal ROIC,
    non-operating investments, leases, minority interest, ESOP; Excess Return -> initial ROE, terminal ROE,
    payout, beta, terminal growth, ESOP.  Vague placeholder phrases are banned from every rationale and action.
    """
    a = assumptions
    df = company.historical_df
    last = df.iloc[-1]
    fy = str(company.historical_years[-1]) if company.historical_years else str(df.index[-1])
    source = company.data_source
    model = result.model_type
    is_er = model == "excess_return"
    wb, tv, br = result.wacc_breakdown, result.terminal_value_breakdown, result.equity_bridge
    sector = get_sector_benchmarks(_sector_label(company))
    notes: list[dict] = []

    def user_set(key: str) -> bool:
        return a.assumption_lineage.get(key) in OVERRIDE_TAGS

    hist_stats = result.historical_summary or compute_cleaned_history_stats(company)

    # ---- valuation-sensitivity flag: terminal value share ---------------------------------------- #
    if is_er:
        base_value = float(br.get("equity_value_fy_end", br["equity_value"]))
        tv_share = float(br["pv_terminal_value"]) / base_value if base_value > 0 else _NAN
        tv_basis = "equity value"
    else:
        ev = float(br["enterprise_value"])
        tv_share = float(br["pv_terminal_value"]) / ev if ev > 0 else _NAN
        tv_basis = "EV"
    tv_dominant = math.isfinite(tv_share) and tv_share > TV_DOMINANCE_HIGH_REVIEW

    # ---- history statistics ----------------------------------------------------------------------- #
    revenue = df["revenue"].astype(float)
    n_periods = len(df) - 1
    cagr = ((revenue.iloc[-1] / revenue.iloc[0]) ** (1.0 / n_periods) - 1.0
            if n_periods >= 1 and revenue.iloc[0] > 0 and revenue.iloc[-1] > 0 else _NAN)
    valid = revenue > 0
    margins = (df.loc[valid, "ebit"] / revenue[valid]) if valid.any() else pd.Series(dtype=float)
    avg_margin = float(margins.mean()) if len(margins) else _NAN
    best_margin = float(margins.max()) if len(margins) else _NAN
    latest_margin = float(last["ebit"] / last["revenue"]) if last["revenue"] > 0 else _NAN
    anomalies = capex_anomaly_years(company)
    span = f"{company.historical_years[0]}-{fy}" if company.historical_years else fy

    # ---- 1. growth / ROE drivers ------------------------------------------------------------------ #
    if not is_er:
        origin = "User-set" if user_set("initial_rev_growth") else "Derived"
        latest_growth = compute_latest_actual_growth(company, a)
        trimmed = compute_trimmed_cagr(company)
        notes.append(_audit_note(
            "Revenue Growth (Year 1)", _fmt_pct(a.initial_rev_growth),
            f"{origin} Year-1 growth of {_fmt_pct(a.initial_rev_growth)} = damped run-rate min(latest actual growth "
            f"{_fmt_pct(latest_growth)}, trimmed 5Y CAGR {_fmt_pct(trimmed)}); the {span} endpoint CAGR is "
            f"{_fmt_pct(cagr)} (\u20b9{revenue.iloc[0]:,.0f} Cr to \u20b9{revenue.iloc[-1]:,.0f} Cr over "
            f"{n_periods} periods); fades linearly to the {_fmt_pct(a.terminal_growth, 2)} terminal rate by "
            f"Year {a.forecast_years}.",
            "MEDIUM",
            "Cross-check Year-1 growth against management guidance, order book and sector outlook; "
            "override initial_rev_growth if the run-rate has structurally changed."))
        origin = "User-set" if user_set("target_ebit_margin") else "Derived"
        notes.append(_audit_note(
            "Target EBIT Margin", _fmt_pct(a.target_ebit_margin),
            f"{origin} target of {_fmt_pct(a.target_ebit_margin)} reached by Year {a.margin_convergence_year}; "
            f"latest EBIT margin {_fmt_pct(latest_margin)}, cleaned 3Y median "
            f"{_fmt_pct(hist_stats['ebit_margin_median_3y'])}, {len(margins)}-year average {_fmt_pct(avg_margin)}, "
            f"best {_fmt_pct(best_margin)}"
            + (f" (anomalous years excluded from the medians: {hist_stats['anomalous_years']})"
               if hist_stats["anomalous_years"] else "")
            + f"; {sector['sector']} sector benchmark "
            f"{_fmt_pct(float(sector['target_operating_margin']))}.",
            "MEDIUM",
            "Validate the margin path against segment margins, raw-material cost pass-through and pricing "
            "power in the latest Annual Report and investor presentation."))
    else:
        roe0 = float(a.initial_roe) if a.initial_roe is not None else float(tv["terminal_roe"])
        notes.append(_audit_note(
            "Initial ROE (Year 1)", _fmt_pct(roe0),
            f"Year-1 ROE {_fmt_pct(roe0)} fades to the terminal ROE {_fmt_pct(float(tv['terminal_roe']))} over "
            f"{a.forecast_years} years; latest net income \u20b9{float(last['net_income']):,.0f} Cr on book equity "
            f"\u20b9{float(last['total_equity']):,.0f} Cr ({fy}).",
            "MEDIUM",
            "Compare Year-1 ROE with the latest reported RoE and the next-year guidance in the earnings call."))
        notes.append(_audit_note(
            "Terminal ROE", _fmt_pct(float(tv["terminal_roe"])),
            f"Terminal ROE {_fmt_pct(float(tv['terminal_roe']))} = cost of equity "
            f"{_fmt_pct(float(wb['cost_of_equity']))} + {_fmt_pct(a.terminal_roe_spread)} moat spread"
            + ("" if a.terminal_roe is None else " (overridden by the analyst)") + ".",
            "MEDIUM",
            "Judge whether the franchise can sustain a spread over the cost of equity beyond the explicit period."))

    # ---- 2. reinvestment -------------------------------------------------------------------------- #
    if is_er:
        payout0 = a.initial_payout_ratio if a.initial_payout_ratio is not None else float(tv["terminal_payout_ratio"])
        notes.append(_audit_note(
            "Dividend Payout (Retention)", _fmt_pct(float(payout0)),
            f"Year-1 payout {_fmt_pct(float(payout0))} against a sustainable terminal payout of "
            f"{_fmt_pct(float(tv['terminal_payout_ratio']))} (1 - g / ROE); latest dividends "
            f"\u20b9{float(last['dividends_paid']):,.0f} Cr on net income \u20b9{float(last['net_income']):,.0f} Cr.",
            "MEDIUM",
            "Check the dividend policy and capital-adequacy headroom (Tier-1 ratio) before accepting the retention rate."))
    elif _is_bottom_up(a):
        bu = _resolve_bottom_up_inputs(company, a)
        measured_gap = [k for k in ("dso_days", "dio_days", "dpo_days") if bu["sources"].get(k) == "sector_benchmark"]
        notes.append(_audit_note(
            "Reinvestment (DSO / DIO / DPO)",
            f"DSO {bu['dso_days']:.0f} / DIO {bu['dio_days']:.0f} / DPO {bu['dpo_days']:.0f} days",
            f"Net working capital {bu['net_nwc_days']:.1f} days (DSO {bu['dso_days']:.1f} + DIO {bu['dio_days']:.1f} "
            f"- DPO {bu['dpo_days']:.1f}); sources {bu['sources']}; maintenance capex "
            f"{_fmt_pct(bu['maint_capex_pct_rev'], 2)} of revenue, growth capex "
            f"{bu['growth_capex_pct_inc_rev']:.2f} per rupee of incremental revenue."
            + (f" Days for {measured_gap} come from the {sector['sector']} sector benchmark because the balance-sheet "
               "row is not disclosed." if measured_gap else "")
            + (f" CapEx <= 0 in {anomalies}; those years are excluded from the capex ratios." if anomalies else ""),
            "HIGH" if (measured_gap or anomalies) else "MEDIUM",
            "Recompute receivable, inventory and payable days from the Annual Report balance sheet and enter "
            "dso_days, dio_days and dpo_days explicitly."))
    else:
        origin = "User-set" if user_set("sales_to_capital_ratio") else "Derived"
        notes.append(_audit_note(
            "Reinvestment (Sales-to-Capital)", f"{a.sales_to_capital_ratio:.2f}x",
            f"{origin} sales-to-capital {a.sales_to_capital_ratio:.2f}x (cleaned median, the same figure shown on "
            f"Historical Data: {hist_stats['sales_to_capital']:.2f}x over {len(hist_stats['s2c_years_used'])} clean "
            f"years) versus the {sector['sector']} benchmark "
            f"{float(sector['avg_sales_to_capital']):.2f}x; "
            + (f"fades linearly to the terminal-implied {float(tv['s2c_fade'].get('s2c_target', _NAN)):.2f}x by Year "
               f"{a.forecast_years}; " if tv.get("s2c_fade", {}).get("applied") else "")
            + f"latest book invested capital "
            f"\u20b9{_base_invested_capital(company, a.sales_to_capital_ratio, a.non_operating_investments_cr):,.0f} Cr "
            f"on revenue \u20b9{float(last['revenue']):,.0f} Cr."
            + (f" CapEx <= 0 with revenue > 0 in {anomalies} (demerger / disposal artifact); those years are "
               "excluded from the incremental ratio." if anomalies else ""),
            "HIGH" if anomalies else "MEDIUM",
            "Verify capex in the cash-flow statement for the flagged years and confirm the incremental "
            "capital intensity against capacity-expansion plans." if anomalies else
            "Confirm the incremental capital intensity against announced capacity-expansion plans."))

    # ---- 3. beta ---------------------------------------------------------------------------------- #
    code = wb.get("beta_source_code", _beta_source_code(company, a))
    diag = company.beta_diagnostics or {}
    beta_used = float(wb["levered_beta"])
    if code == "nse_regression_2y":
        r2 = diag.get("r_squared", _NAN)
        n_obs = diag.get("n_obs", 0)
        low_fit = (isinstance(r2, float) and math.isfinite(r2) and r2 < 0.10) or bool(wb.get("beta_blend", {}).get("applied"))
        adj = wb.get("operating_beta_adjustment") or {}
        blend = wb.get("beta_blend") or {}
        ci = wb.get("beta_ci_95")
        notes.append(_audit_note(
            "Beta", f"{beta_used:.2f}",
            f"Two-year weekly regression of the stock against {({'^CRSLDX': 'Nifty 500', '^NSEI': 'Nifty 50'}).get(str(diag.get('benchmark_ticker') or '^NSEI'), diag.get('benchmark_ticker') or 'Nifty 50')} gives a raw "
            f"beta of {float(diag.get('raw_regression_beta', diag.get('beta', beta_used))):.2f}; the Blume-adjusted "
            f"beta (2/3 x raw + 1/3) over {n_obs} observations has R-squared "
            f"{_fmt_pct(float(r2), 0) if isinstance(r2, float) else 'not recorded'}, standard error "
            f"{float(diag.get('std_error', _NAN)):.3f}"
            + (f" and a 95% interval of {ci[0]:.2f}-{ci[1]:.2f}" if ci else "")
            + ". "
            + (f"Cash and non-operating investments are {adj['ratio']:.1%} of market cap plus debt, so the equity beta "
               f"{adj['equity_beta']:.2f} is converted to an operating beta {adj['operating_beta']:.2f}"
               + (" (denominator floored at 0.40)" if adj.get("capped") else "") + ". " if adj.get("applied") else "")
            + (f"Low precision ({blend['reason']}): blended 50/50 with the bottom-up beta "
               f"{blend['bottom_up_beta']:.2f}. " if blend.get("applied") else "")
            + f"Beta used {beta_used:.2f}; cost of equity {_fmt_pct(float(wb['cost_of_equity']), 2)} at clean Rf "
            f"{_fmt_pct(float(wb['rf']), 2)} and ERP {_fmt_pct(float(wb['erp_india']), 2)}"
            + (f", incl. {float(wb['esg_exclusion_premium_bps']):.0f} bp ESG surcharge"
               if float(wb.get("esg_exclusion_premium_bps", 0.0)) > 0 else "") + ".",
            "MEDIUM" if low_fit else "LOW",
            "Low explanatory power: compare with the " + sector["sector"] + f" bottom-up beta "
            f"{float(sector['unlevered_beta']):.2f} (unlevered) before relying on the regression."
            if low_fit else
            "Refresh the regression window at each valuation date; no manual action unless the stock "
            "had a structural event inside the window."))
    elif code == "bottom_up_fallback":
        reason = diag.get("reason", "regression not requested")
        notes.append(_audit_note(
            "Beta", f"{beta_used:.2f}",
            f"Regression beta unavailable ({reason}); using the {sector['sector']} bottom-up beta "
            f"(unlevered {float(wb['unlevered_beta']) if math.isfinite(float(wb['unlevered_beta'])) else float(sector['unlevered_beta']):.2f}"
            f", re-levered to {beta_used:.2f} at the latest D/E); cost of equity "
            f"{_fmt_pct(float(wb['cost_of_equity']), 2)}.",
            "HIGH",
            "Re-run the ingestion with network access to obtain the 2-year NSE regression beta, or enter "
            "beta_override from a vetted source."))
    else:
        notes.append(_audit_note(
            "Beta", f"{beta_used:.2f}",
            f"Analyst-supplied beta {beta_used:.2f} gives a cost of equity of "
            f"{_fmt_pct(float(wb['cost_of_equity']), 2)}; the {sector['sector']} bottom-up beta is "
            f"{float(sector['unlevered_beta']):.2f} unlevered.",
            "MEDIUM",
            "Document the source and date of the supplied beta and reconcile it with the sector bottom-up beta."))

    # ---- 4. cost of debt (FCFF only) -------------------------------------------------------------- #
    if not is_er:
        icr = wb["icr"]
        icr_text = ("infinite (no interest expense)" if isinstance(icr, float) and math.isinf(icr)
                    else f"{icr:.2f}" if isinstance(icr, float) and math.isfinite(icr) else "not computable")
        weak = (isinstance(icr, float) and math.isfinite(icr) and icr < 1.5)
        notes.append(_audit_note(
            "Cost of Debt", _fmt_pct(float(wb["pretax_cost_of_debt"]), 2),
            f"Synthetic rating {wb['synthetic_rating']} from an interest-coverage ratio of {icr_text} adds a "
            f"{_fmt_pct(float(wb['company_default_spread']), 2)} default spread to the clean Rf "
            f"{_fmt_pct(float(wb['rf']), 2)} and the sovereign spread; after-tax cost "
            f"{_fmt_pct(float(wb['aftertax_cost_of_debt']), 2)}; debt weight {_fmt_pct(float(wb['weight_debt']), 1)}.",
            "MEDIUM" if weak else "LOW",
            "Compare with the weighted-average borrowing cost disclosed in the Annual Report debt note."
            if not weak else
            "Coverage is thin: review debt covenants and refinancing risk before accepting the synthetic spread."))

    # ---- 5. terminal growth ----------------------------------------------------------------------- #
    if user_set("terminal_growth"):
        g_level = "HIGH" if tv_dominant else "MEDIUM"
    else:
        g_level = "HIGH" if tv_dominant else "LOW"
    notes.append(_audit_note(
        "Terminal Growth", _fmt_pct(a.terminal_growth, 2),
        f"Terminal growth {_fmt_pct(a.terminal_growth, 2)} sits {(a.clean_rf - a.terminal_growth) * 1e4:.0f} bp below "
        f"the clean risk-free rate {_fmt_pct(a.clean_rf, 2)}; terminal value is {_fmt_pct(tv_share, 0)} of {tv_basis}"
        + (f" (above the {TV_DOMINANCE_HIGH_REVIEW:.0%} threshold)." if tv_dominant else "."),
        g_level,
        "Terminal value dominates the result: stress-test g and the terminal return with the sensitivity grid "
        "before relying on the point estimate." if tv_dominant else
        "Keep g at or below the clean risk-free rate; revisit only if long-run nominal GDP expectations shift."))

    # ---- 6. terminal ROIC (FCFF only) ------------------------------------------------------------- #
    if not is_er:
        faded = tv["terminal_roic_source"] == "faded_competitive_advantage"
        notes.append(_audit_note(
            "Terminal ROIC", _fmt_pct(float(tv["terminal_roic_used"]), 2),
            (f"Faded competitive advantage: min({TERMINAL_ROIC_CAP:.0%}, max(WACC {_fmt_pct(float(wb['wacc']), 2)}, "
             f"0.5 x WACC + 0.5 x Year-N ROIC {_fmt_pct(float(tv['roic_year_n']), 2)})) = "
             f"{_fmt_pct(float(tv['terminal_roic_used']), 2)}"
             if faded else
             f"Analyst-set terminal ROIC {_fmt_pct(float(tv['terminal_roic_used']), 2)} versus WACC "
             f"{_fmt_pct(float(wb['wacc']), 2)} and Year-N ROIC {_fmt_pct(float(tv['roic_year_n']), 2)}")
            + f"; terminal reinvestment rate {_fmt_pct(float(tv['terminal_reinvestment_rate']), 1)}.",
            "HIGH" if tv_dominant else "MEDIUM",
            "Judge how long the moat lasts: a ROIC closer to WACC lowers value, a ROIC at the 25% cap raises it; "
            "override terminal_roic if the franchise economics are weaker or stronger."))

    # ---- 7. non-operating investments / leases / minority interest (FCFF only) -------------------- #
    if not is_er:
        other_income = float(last["ebt"] - last["ebit"] + last["interest_expense"])
        oi_ratio = other_income / float(last["ebit"]) if float(last["ebit"]) > 0 else _NAN
        non_op = float(a.non_operating_investments_cr)
        omission = (math.isfinite(oi_ratio) and oi_ratio > OTHER_INCOME_OMISSION_THRESHOLD and non_op == 0.0)
        parsed = float(company.non_operating_investments_cr)
        if omission:
            non_op_level = "HIGH"
            non_op_action = ("Identify the investment portfolio (treasury, strategic stakes) in the Annual Report, "
                             "enter it as non_operating_investments_cr at market value, or confirm that the income "
                             "is operating in nature.")
        elif non_op > 0:
            non_op_level = "MEDIUM"
            non_op_action = ("The balance is at book value: mark listed holdings to market and confirm none of the "
                             "balance is operating (for example, captive-business subsidiaries).")
        else:
            non_op_level = "LOW"
            non_op_action = "Confirm there is no treasury or strategic investment portfolio outside operations."
        notes.append(_audit_note(
            "Non-Operating Investments", _fmt_cr(non_op),
            f"{_fmt_cr(non_op)} added to equity and deducted from book invested capital; parsed from {source} "
            f"{_fmt_cr(parsed)} ({fy}); other income {_fmt_cr(other_income)} is {_fmt_pct(oi_ratio)} of EBIT "
            f"{_fmt_cr(float(last['ebit']))} (omission threshold {OTHER_INCOME_OMISSION_THRESHOLD:.0%}).",
            non_op_level, non_op_action))
        sotp = conglomerate_sotp_metrics(company, a, float(br["enterprise_value"]))
        if sotp["applies"]:
            pct_known = math.isfinite(sotp["pct_of_ev"])
            notes.append(_audit_note(
                "Conglomerate SOTP Recommended", f"{sotp['pct_of_ev']:.1%} of EV" if pct_known else "Conglomerate route",
                f"Diversified / conglomerate classification with Non-Op Investments {_fmt_cr(sotp['non_op_cr'])}"
                + (f" = {sotp['pct_of_ev']:.1%} of EV {_fmt_cr(sotp['ev_cr'])}" if pct_known else "")
                + ("; listed associates sit at book value in that line while their market value can be far higher"
                   if sotp["route_conglomerate"] else
                   f" (threshold {SOTP_NON_OP_PCT_OF_EV_THRESHOLD:.0%})")
                + "; a single consolidated DCF blends holdings and operating segments with different risk and growth.",
                "HIGH",
                "Run a Sum-of-the-Parts (SOTP) valuation alongside the consolidated DCF: value listed holdings at "
                "market (less a holding-company discount) and each operating segment on its own DCF or multiple, "
                "then reconcile with this consolidated value."))

        note_vbs = resolve_valuation_balance_sheet(company)
        lease = float(note_vbs["lease_liabilities_cr"])
        borrowings = float(note_vbs["total_debt_cr"])
        gross = borrowings + lease
        bs_label = f"{fy}; interim balance sheet {note_vbs['bs_date']}" if note_vbs["is_interim"] else fy
        if lease > 0.0:                    # v3.0: a live latest-year lease liability auto-clears the HIGH flag
            notes.append(_audit_note(
                "Lease Liabilities (Ind AS 116)", _fmt_cr(lease),
                f"Included in the bridge: lease liabilities {_fmt_cr(lease)} are {_fmt_pct(lease / gross)} of gross "
                f"debt {_fmt_cr(gross)} ({bs_label}, {source}) and are deducted together with Borrowings "
                f"{_fmt_cr(borrowings)}.",
                "LOW",
                "Tie the figure to the lease note once a year; confirm Borrowings excludes Ind AS 116 leases."))
        elif company.leases_imputed_zero:
            notes.append(_audit_note(
                "Lease Liabilities (Ind AS 116)", _fmt_cr(lease),
                f"Not separately disclosed in the {source} balance-sheet export; Total Borrowings = "
                f"{_fmt_cr(borrowings)} ({bs_label}), so any Ind AS 116 liability is missing from net debt.",
                "HIGH",
                "Verify the Borrowings and Right-of-Use Assets notes in the Annual Report and enter the exact "
                "Ind AS 116 lease liability."))
        else:
            notes.append(_audit_note(
                "Lease Liabilities (Ind AS 116)", _fmt_cr(lease),
                f"Reported lease liabilities are {_fmt_cr(lease)} against Borrowings {_fmt_cr(borrowings)} "
                f"({bs_label}, {source}); nothing further is deducted.",
                "LOW",
                "Tie the figure to the lease note once a year; no action unless new long-term leases were signed."))

        mi_info = resolve_minority_interest(company, a)
        minority = float(mi_info["value_cr"])
        leak = (float(last["ebt"]) - float(last["tax_expense"]) - float(last["net_income"]))
        leak_ratio = leak / float(last["net_income"]) if float(last["net_income"]) > 0 else _NAN
        est = float(company.estimated_minority_interest_cr)
        nci_omitted = minority == 0.0 and ((math.isfinite(leak_ratio) and leak_ratio > MINORITY_OMISSION_THRESHOLD)
                                           or est > 0.0)
        nci_m = nci_leakage_metrics(company)
        material = math.isfinite(leak_ratio) and leak_ratio > MINORITY_OMISSION_THRESHOLD
        inadequate = material and minority < NCI_ADEQUACY_FRACTION * nci_m["required_cr"]
        if mi_info["source"] == "estimated_nci":
            notes.append(_audit_note(
                "Minority Interest (NCI)", f"{_fmt_cr(minority)} {mi_info['tag']}",
                f"The balance sheet reports 0.0 minority interest, yet EBT - Tax - Net Income = {_fmt_cr(leak)} "
                f"({_fmt_pct(leak_ratio)} of net income) in {fy}, persisting in {len(company.nci_leakage_years)} "
                f"years; the estimated NCI value {_fmt_cr(minority)} (latest NCI profit x sector median P/E) is "
                "deducted in the equity bridge (auto_estimate_nci).",
                "HIGH",
                "Read the NCI line in the consolidated balance sheet and set minority_interest_override_cr to the "
                "reported figure; the estimate is an indicative placeholder, not a filing number."))
        elif nci_omitted:
            suggestion = (f"{_fmt_cr(est)}" if est > 0.0 else
                          f"{_fmt_cr(leak * float(get_sector_multiples(_sector_label(company))['pe_range'][0]))} or more")
            notes.append(_audit_note(
                "Minority Interest (NCI)", _fmt_cr(minority),
                f"No minority interest in the bridge, yet EBT - Tax - Net Income = {_fmt_cr(leak)} "
                f"({_fmt_pct(leak_ratio)} of net income) in {fy}; leakage persisted in "
                f"{len(company.nci_leakage_years)} years; estimated NCI value {_fmt_cr(est)} "
                "(latest NCI profit x sector median P/E).",
                "HIGH",
                f"Read the NCI line in the consolidated balance sheet and set minority_interest_override_cr "
                f"(indicative {suggestion}) so equity value is not overstated."))
        elif inadequate:
            notes.append(_audit_note(
                "Minority Interest (NCI)", _fmt_cr(minority),
                f"Deducted NCI {_fmt_cr(minority)} is below {NCI_ADEQUACY_FRACTION:.0%} of the indicative claim "
                f"{_fmt_cr(nci_m['required_cr'])} (leakage {_fmt_cr(leak)} = {_fmt_pct(leak_ratio)} of net income x "
                f"sector median P/E {nci_m['sector_median_pe']:.1f}); book NCI {_fmt_cr(float(mi_info['book_value_cr']))} "
                "understates the market value of the outside holders' share.",
                "HIGH",
                "Set nci_valuation_basis to 'market_value' or enter minority_interest_override_cr from the filing."))
        elif material:
            notes.append(_audit_note(
                "Minority Interest (NCI)", f"{_fmt_cr(minority)}" + (f" {mi_info['tag']}" if mi_info["tag"] else ""),
                f"NCI leakage is {_fmt_pct(leak_ratio)} of net income; covered by reported NCI / override "
                f"({_fmt_cr(minority)} deducted, basis {mi_info['basis']}, indicative claim "
                f"{_fmt_cr(nci_m['required_cr'])}).",
                "LOW",
                "Re-test when a subsidiary with outside shareholders is consolidated or listed."))
        else:
            notes.append(_audit_note(
                "Minority Interest (NCI)", _fmt_cr(minority),
                f"Minority interest {_fmt_cr(minority)} ({fy}); profit leakage (EBT - Tax - Net Income) is "
                f"{_fmt_pct(leak_ratio)} of net income, below the {MINORITY_OMISSION_THRESHOLD:.0%} omission threshold.",
                "LOW",
                "Re-test when a subsidiary with outside shareholders is consolidated or listed."))

        if float(a.non_op_investments_haircut_pct) > 0.0:
            notes.append(_audit_note(
                "Non-Operating Investments Haircut", _fmt_pct(float(a.non_op_investments_haircut_pct), 0),
                f"{_fmt_pct(float(a.non_op_investments_haircut_pct), 0)} haircut removes "
                f"{_fmt_cr(float(br['non_op_haircut_cr']))} from the {_fmt_cr(float(br['non_op_investments_gross']))} "
                f"of non-operating investments added in the bridge (net {_fmt_cr(float(br['plus_non_operating_investments']))}).",
                "MEDIUM", "Support the haircut with a holding-company discount or the liquidity of the portfolio."))

    # ---- 7b. v3.0 macro freshness -------------------------------------------------------------------- #
    age = _macro_age_days(a)
    stale = age > GOV_MACRO_STALE_DAYS and not user_set("india_10y_gsec")
    notes.append(_audit_note(
        "Macro Inputs (Rf / ERP)", f"Rf {_fmt_pct(float(wb['rf']), 2)} / ERP {_fmt_pct(float(wb['erp_india']), 2)}",
        f"The macro table is dated {a.macro_as_of_date.isoformat()} ({'live market / Damodaran macro sync' if a.macro_source == 'partial_live' else a.macro_source}), {age} days before the valuation date "
        f"(freshness limit {GOV_MACRO_STALE_DAYS} days); clean Rf {_fmt_pct(float(wb['rf']), 2)} after the sovereign "
        f"spread, total India ERP {_fmt_pct(float(wb['erp_india']), 2)}.",
        "MEDIUM" if stale else "LOW",
        "Refresh the 10Y G-Sec yield and the Damodaran ERP, or override india_10y_gsec explicitly."
        if stale else "No action: the macro snapshot is inside the freshness window or analyst-overridden."))

    # ---- 8. ESOP dilution -------------------------------------------------------------------------- #
    if a.esop_options_cr > 0:
        notes.append(_audit_note(
            "ESOP Dilution", f"{a.esop_options_cr:,.2f} Cr options @ \u20b9{a.esop_strike_price:,.0f}",
            f"{a.esop_options_cr:,.2f} Cr options at a \u20b9{a.esop_strike_price:,.2f} strike add "
            f"{float(br['share_bridge']['esop_tsm_net_shares_cr']):,.3f} Cr shares by the Treasury Stock Method on a basic base of "
            f"{float(br['basic_shares_cr']):,.2f} Cr.",
            "LOW",
            "Update the option count and weighted-average strike from the latest ESOP note."))
    else:
        notes.append(_audit_note(
            "ESOP Dilution", "0.00 Cr options",
            f"No ESOP options entered, so diluted shares equal the {source} share count of "
            f"{float(br['basic_shares_cr']):,.2f} Cr (0.000 Cr dilution); stock compensation stays inside EBIT.",
            "MEDIUM",
            "Check the ESOP / RSU note in the Annual Report and enter esop_options_cr and esop_strike_price "
            "if options are outstanding."))

    interim_div = float(getattr(result, "interim_dividends_deducted", 0.0) or 0.0)
    if (interim_div > 0.0 and getattr(result, "roll_forward_basis", "") == "interim_bs_date"
            and a.actual_interim_dividends_cr is None):
        equity_now = float(br.get("equity_value", 0.0) or 0.0)
        notes.append(_audit_note(
            "Interim Dividends (pro-rata)", _fmt_cr(interim_div),
            f"Pro-rata annual dividends of {_fmt_cr(interim_div)} are deducted over the interim balance-sheet window "
            f"{result.roll_forward_anchor_date} to {result.valuation_date_used} ({result.roll_forward_years:.3f} y); "
            "if no ex-dividend date fell in that window the true deduction is nil.",
            "MEDIUM" if equity_now > 0.0 and interim_div > 0.01 * equity_now else "LOW",
            "Check the ex-dividend dates since the interim balance-sheet date and set actual_interim_dividends_cr to the "
            "amount paid (0.0 when none fell in the window)."))

    order = {level: i for i, level in enumerate(REVIEW_LEVELS)}
    notes.sort(key=lambda note: order[note["human_review"]])       # stable: HIGH -> MEDIUM -> LOW
    return notes


def _attach_v2_outputs(result: DCFResult, include_simulations: bool) -> DCFResult:
    """Fill the v2 fields of ``result`` in place: stub fraction, forward target, reverse DCF, Monte Carlo."""
    company, a = result.company, result.assumptions
    result.stub_fraction = a.effective_stub_fraction
    result.accretion_factor = float(result.equity_bridge.get("accretion_factor", 1.0))
    result.interim_dividends_deducted = float(result.equity_bridge.get("interim_dividends_deducted", 0.0))
    result.temporal_alignment = _temporal_alignment(company, a)
    if result.model_type != "excess_return":
        nol_cols = ["nol_balance_start", "nol_added", "nol_utilised", "taxable_ebit", "nol_balance"]
        result.nol_schedule = result.projection_df.iloc[:-1][nol_cols].copy()
    result.expected_dps_next_12m = _expected_dps_next_12m(company, a, result.model_type, result)
    result.forward_target_price_12m = compute_forward_target_price(
        result.equity_bridge["intrinsic_price"], result.wacc_breakdown["cost_of_equity"],
        result.expected_dps_next_12m)
    # --- v3.0 deterministic analytics (always populated) ------------------------------------------- #
    result.historical_summary = compute_cleaned_history_stats(company)
    result.latest_actual_growth = compute_latest_actual_growth(company, a)
    result.anchor_figures = compute_anchor_figures(company, a)
    result.ttm_rev_growth_yoy = compute_ttm_rev_growth_yoy(company)
    result.ttm_interest_cr = compute_ttm_interest_cr(company, a)
    result.anchor_figures["ttm_rev_growth_yoy"] = result.ttm_rev_growth_yoy
    result.anchor_figures["ttm_interest_cr"] = result.ttm_interest_cr
    result.probability_weighted_price = compute_probability_weighted_price(
        result.scenarios, a.scenario_probabilities)
    price0 = float(result.equity_bridge["intrinsic_price"])
    try:
        if result.model_type == "excess_return":
            result.tornado_sensitivity = _er_tornado(_resolve_er_inputs(company, a), a.clean_rf, price0)
        else:
            w0, ke0 = float(result.wacc_breakdown["wacc"]), float(result.wacc_breakdown["cost_of_equity"])
            result.terminal_roic_sensitivity, result.sensitivity_wacc_vs_roic = compute_terminal_roic_sensitivity(
                company, a, w0, ke0)
            result.tornado_sensitivity = compute_tornado_sensitivity(company, a, result.wacc_breakdown, price0)
    except Exception as exc:  # noqa: BLE001 - optional analytics must never sink the valuation
        result.notes.append(f"Sensitivity analytics unavailable: {type(exc).__name__}: {exc}")
    result.ddm_crosscheck = compute_ddm_crosscheck(company, a, result)
    result.sotp_summary = compute_sotp_summary(company, a, result)
    try:
        result.football_field_ranges = compute_football_field(company, a, result)
    except Exception as exc:  # noqa: BLE001
        result.football_field_ranges = {k: None for k in FOOTBALL_FIELD_KEYS}
        result.notes.append(f"Football field unavailable: {type(exc).__name__}: {exc}")
    if a.use_stub_period:
        result.notes.append(
            f"Stub-period discounting: valuation date {a.valuation_date or 'today'}, stub fraction "
            f"{result.stub_fraction:.3f} of the fiscal year; net debt is taken at the latest reported balance sheet.")
    if result.temporal_alignment == "annual_accreted":
        result.notes.append(
            f"Annual-only balance sheet: equity value at the "
            f"{(result.valuation_balance_sheet.get('balance_sheet_basis') or 'balance-sheet date')} "
            f"{result.equity_bridge.get('roll_forward_anchor_date') or ''} accreted to {a.valuation_date or 'today'} at "
            f"(1 + Ke)^{result.equity_bridge['accretion_years']:.3f} = x{result.accretion_factor:.4f}, less "
            f"INR {result.interim_dividends_deducted:,.0f} Cr of pro-rata interim dividends (stub discounting is off).")
    if a.esop_options_cr > 0:
        result.notes.append(
            f"ESOP dilution (Treasury Stock Method): {a.esop_options_cr:,.2f} Cr options at INR "
            f"{a.esop_strike_price:,.2f} add {result.equity_bridge['tsm_dilution_shares_cr']:,.3f} Cr shares. "
            "Stock-based compensation remains inside EBIT / FCFF (never added back).")
    if include_simulations:
        try:
            result.reverse_dcf = compute_reverse_dcf(company, a, result)
        except Exception as exc:  # noqa: BLE001 - an optional analytic must never sink the valuation
            result.notes.append(f"Reverse DCF unavailable: {type(exc).__name__}: {exc}")
        try:
            result.monte_carlo = run_monte_carlo(company, a, result)
        except Exception as exc:  # noqa: BLE001
            result.notes.append(f"Monte Carlo unavailable: {type(exc).__name__}: {exc}")
    # -- outputs --------------------------------------------------------------------------------- #
    result.valuation_date_used = _parse_valuation_date(a.valuation_date).isoformat()
    result.valuation_balance_sheet = resolve_valuation_balance_sheet(company)
    er_interim_bv = bool(result.model_type == "excess_return"
                         and result.valuation_balance_sheet.get("anchor") == "interim"
                         and float(result.valuation_balance_sheet.get("equity_cr") or 0.0) > 0.0)
    roll = compute_roll_forward(company, a, fy_clock=(result.model_type == "excess_return" and not er_interim_bv))
    result.roll_forward_anchor_date, result.roll_forward_basis = roll["anchor_date"], str(roll["basis"])
    result.roll_forward_years, result.roll_forward_active = float(roll["years"]), bool(roll["active"])
    result.ttm_shock_auto_triggered, result.ttm_shock_bps = bool(a.ttm_shock_auto_triggered), float(a.ttm_shock_bps)
    result.share_bridge = {k: float(v) for k, v in result.equity_bridge["share_bridge"].items()}
    result.share_bridge_detail = dict(result.equity_bridge["share_bridge_detail"])
    result.macro_as_of, result.macro_source = a.macro_as_of_date.isoformat(), a.macro_source
    metrics = compute_archetype_metrics(company, a, result)
    result.archetype_metrics = metrics
    result.ev_to_sales, result.rule_of_40_pct = metrics["ev_to_sales"], metrics["rule_of_40_pct"]
    result.cash_runway_months, result.ev_to_invested_capital = metrics["cash_runway_months"], metrics["ev_to_invested_capital"]
    result.dividend_to_y1_fcff_pct = metrics["dividend_to_y1_fcff_pct"]
    result.dividend_coverage_flag = bool(metrics["dividend_coverage_flag"])
    metrics["ttm_rev_growth_yoy"], metrics["ttm_interest_cr"] = result.ttm_rev_growth_yoy, result.ttm_interest_cr
    result.audit_checks.extend(_extended_governance_checks(result))
    level, reasons = compute_dcf_confidence(result)
    result.dcf_confidence = level
    metrics["dcf_confidence"], metrics["dcf_confidence_reasons"] = level, reasons
    for field_name, message in a.lineage_notes.items():
        if field_name == "use_ttm_anchor":
            result.notes.append(message)
    if result.roll_forward_basis == "interim_bs_date" and result.roll_forward_active:
        result.notes.append(
            f"{result.valuation_balance_sheet.get('balance_sheet_basis') or 'Interim balance sheet'}: the equity roll-forward starts at that date "
            f"({result.roll_forward_years:.3f} y to {result.valuation_date_used}), not at the fiscal year-end.")
    result.assumption_audit_notes = build_assumption_audit_notes(company, a, result)
    return result


# --------------------------------------------------------------------------- #
# Router
# --------------------------------------------------------------------------- #
def resolve_valuation_model(company: CompanyFinancials, assumptions: DCFAssumptions) -> tuple[str, str]:
    """Choose the valuation model for a company.

    Priority: ``assumptions.model_override`` > ``ARCHETYPE_TO_MODEL[company.archetype]``.

    Args:
        company: Company with an ``archetype`` and ``preflight_flags`` from ``ingest``.
        assumptions: Assumptions (reads ``model_override``).

    Returns:
        ``(model_type, routing_reason)``; the reason cites the pre-flight
        classification evidence or the manual override.
    """
    archetype = getattr(company, "archetype", "standard_corporate")
    auto = ARCHETYPE_TO_MODEL.get(archetype, "fcff")
    evidence = next((f["message"] for f in getattr(company, "preflight_flags", [])
                     if f.get("code") == "ARCHETYPE_CLASSIFIED"), f"archetype '{archetype}'")
    if assumptions.model_override is not None:
        model = assumptions.model_override
        return model, (f"Manual model_override='{model}' (auto-routing on archetype '{archetype}' "
                       f"would have selected '{auto}'). {evidence}")
    return auto, f"Archetype '{archetype}' -> '{auto}'. {evidence}"


def _preflight_notes(company: CompanyFinancials) -> list[str]:
    """Surface WARN / CRITICAL pre-flight flags as engine notes."""
    return [f"Pre-flight {f['severity']} {f['code']}: {f['message']} Action: {f['action_taken']}"
            for f in getattr(company, "preflight_flags", []) if f.get("severity") in ("WARN", "CRITICAL")]


def _er_glass_box_audit(a: DCFAssumptions, inp: dict, val: dict, company: CompanyFinancials) -> dict[str, dict]:
    """Five glass-box stages for the Excess Return model (same keys as the FCFF audit)."""
    n = inp["forecast_years"]
    proj, term = val["projection_df"], val["terminal"]
    y1, yn = proj.iloc[0], proj.iloc[n - 1]
    ke, g, roe_t = inp["ke"], inp["terminal_growth"], inp["terminal_roe"]
    wacc_stage = {
        "title": "Cost of Equity (CAPM) - no WACC for financial services",
        "latex": (r"R_f = y_{G\text{-}Sec} - \lambda_{sov};\quad K_e = R_f + \beta\,(ERP_{mature} + CRP_{India});\quad "
                  r"\text{debt is raw material: no } K_d,\ \text{no WACC}"),
        "substituted_math": (
            f"Rf = {a.india_10y_gsec:.2%} - {a.sovereign_default_spread:.2%} = {inp['rf']:.2%}\n"
            f"ERP_India = {a.mature_market_erp:.2%} + {a.india_crp:.2%} = {inp['erp']:.2%}\n"
            f"Ke = {inp['rf']:.2%} + {inp['beta']:.3f} x {inp['erp']:.2%} = {ke:.2%}   [beta: {inp['beta_source']}]\n"
            f"Discount rate for every cash flow = Ke (no debt weighting)"),
        "function_name": "compute_cost_of_equity",
        "function_names": ["compute_clean_risk_free_rate", "compute_cost_of_equity"],
        "lineage_tags": _tags(a, "india_10y_gsec", "sovereign_default_spread", "mature_market_erp",
                              "india_crp", "beta_override"),
    }
    reinvest_stage = {
        "title": "Retention and Sustainable Payout (growth financed by retained earnings)",
        "latex": r"Payout_{T} = 1 - \frac{g}{ROE_{T}};\quad BV_{end,t} = BV_{start,t} + NI_t\,(1-Payout_t)",
        "substituted_math": (
            f"Payout_T = 1 - {g:.2%} / {roe_t:.2%} = {val['terminal_payout_ratio']:.1%}\n"
            f"Payout fades {val['initial_payout_ratio']:.1%} (Year 1) -> {val['terminal_payout_ratio']:.1%} (Year {n})\n"
            f"Book value grows {y1['book_growth']:.1%} in Year 1 and {yn['book_growth']:.1%} in Year {n}; "
            f"BV: {_inr(val['book_value_0'])} -> {_inr(yn['bv_end'])} Cr"),
        "function_name": "compute_terminal_payout_ratio",
        "function_names": ["compute_terminal_payout_ratio", "compute_excess_return_projections"],
        "lineage_tags": _tags(a, "initial_payout_ratio", "terminal_growth", "terminal_roe"),
    }
    fcff_stage = {
        "title": f"Explicit-Period Excess Returns (Years 1-{n}) and Discounting",
        "latex": (r"NI_t = BV_{start,t}\,ROE_t;\quad ER_t = NI_t - K_e\,BV_{start,t};\quad "
                  r"PV_t = \frac{ER_t}{(1+K_e)^t}"),
        "substituted_math": (
            f"ROE fades {inp['initial_roe']:.2%} -> {roe_t:.2%}; payout {val['initial_payout_ratio']:.1%} -> "
            f"{val['terminal_payout_ratio']:.1%}\n"
            f"Year 1: BV_start {_inr(y1['bv_start'])}, NI {_inr(y1['net_income'])}, charge {_inr(y1['equity_charge'])}, "
            f"ER {_inr(y1['excess_return'])}, DF {y1['discount_factor']:.4f}, PV {_inr(y1['pv_excess_return'])}\n"
            f"Year {n}: BV_start {_inr(yn['bv_start'])}, NI {_inr(yn['net_income'])}, charge {_inr(yn['equity_charge'])}, "
            f"ER {_inr(yn['excess_return'])}, DF {yn['discount_factor']:.4f}, PV {_inr(yn['pv_excess_return'])}\n"
            f"Sum of PV(excess returns) = INR {_inr(val['pv_excess_returns'])} Cr  ("
            + (f"stub-period timing: Year-1 excess return x {inp['stub_fraction']:.3f}, discounted at "
               f"{y1['discount_timing']:.3f}, Year 2 at {proj.iloc[1]['discount_timing']:.3f}; Ke"
               if inp["stub_fraction"] is not None else "end-of-year discounting at Ke") + ")"),
        "function_name": "compute_excess_return_projections",
        "function_names": ["compute_excess_return_projections"],
        "lineage_tags": _tags(a, "initial_roe", "terminal_roe", "terminal_roe_spread", "initial_payout_ratio"),
    }
    tv_stage = {
        "title": "Terminal Excess Return Value",
        "latex": (r"TV_{ER} = \frac{BV_{end,N}\,(ROE_T - K_e)}{K_e - g};\quad PV = \frac{TV_{ER}}{(1+K_e)^N}"),
        "substituted_math": (
            f"TV_ER = {_inr(term['bv_end_n'])} x ({roe_t:.2%} - {ke:.2%}) / ({ke:.2%} - {g:.2%}) = "
            f"{_inr(term['terminal_er'])} Cr\n"
            f"PV(TV_ER) = {_inr(term['terminal_er'])} x {term['discount_factor']:.4f} = INR {_inr(term['pv_terminal_er'])} Cr"),
        "function_name": "compute_excess_return_terminal",
        "function_names": ["compute_excess_return_terminal", "compute_terminal_payout_ratio"],
        "lineage_tags": _tags(a, "terminal_growth", "terminal_roe", "terminal_roe_spread"),
    }
    price = val["intrinsic_price"]
    bridge_stage = {
        "title": "Book Value plus PV of Excess Returns = Equity Value per Share",
        "latex": (r"Equity = BV_0 + \sum PV(ER_t) + PV(TV_{ER}) - Options;\quad Price = \frac{Equity}{Diluted\ Shares}"),
        "substituted_math": (
            f"Equity = {_inr(val['book_value_0'])} + {_inr(val['pv_excess_returns'])} + {_inr(val['pv_terminal_er'])} - "
            f"{_inr(inp['options'])} = {_inr(val['equity_value'])} Cr  (no EV, no debt deduction, no NWC)\n"
            f"Price = {_inr(val['equity_value'])} / {val['diluted_shares_cr']:,.2f} Cr shares"
            + (f" (basic {inp['shares_cr']:,.2f} + TSM {val['tsm_dilution_shares_cr']:,.2f})"
               if val["tsm_dilution_shares_cr"] > 0 else "") + f" = INR {price:,.2f}  vs market "
            f"INR {inp['current_price']:,.2f}  ({val['upside_pct']:+.1%});  implied P/B = {val['price_to_book']:.2f}x"),
        "function_name": "run_excess_return_valuation",
        "function_names": ["run_excess_return_valuation"],
        "lineage_tags": _tags(a, "employee_option_value_cr",
                              extra=tuple(sorted({company.lineage.get(k, "") for k in
                                                  ("total_equity", "diluted_shares_cr", "current_price",
                                                   "dividends_paid", "net_income")}))),
    }
    return {"wacc": wacc_stage, "reinvestment": reinvest_stage, "explicit_fcff": fcff_stage,
            "terminal_value": tv_stage, "equity_bridge": bridge_stage}


def _run_excess_return(company: CompanyFinancials, a: DCFAssumptions, reason: str,
                       include_simulations: bool = True) -> DCFResult:
    """Route A: full Excess Return valuation packaged as a ``DCFResult``."""
    inp = _resolve_er_inputs(company, a)
    val = _er_value(inp)
    term, proj = val["terminal"], val["projection_df"]
    n = inp["forecast_years"]

    wb = {
        "rf": inp["rf"], "erp_india": inp["erp"], "levered_beta": inp["beta"], "cost_of_equity": inp["ke"],
        "icr": _NAN, "synthetic_rating": "N/A (equity model)", "company_default_spread": 0.0,
        "pretax_cost_of_debt": 0.0, "aftertax_cost_of_debt": 0.0, "market_value_debt_cr": 0.0,
        "market_value_equity_cr": float(company.market_cap_cr), "weight_equity": 1.0, "weight_debt": 0.0,
        "wacc": inp["ke"],
        "sovereign_default_spread": a.sovereign_default_spread, "beta_source": inp["beta_source"],
        "unlevered_beta": inp["unlevered_beta"], "rating_tier": "N/A", "icr_used": _NAN,
        "tax_rate": a.marginal_tax_rate,
        "discount_rate_type": "cost_of_equity", "wacc_applicable": False,
        "beta_source_code": _beta_source_code(company, a),
        "beta_ci_95": inp["beta_stack"]["beta_ci_95"], "operating_beta_adjustment": inp["beta_stack"]["cash_adjustment"],
        "beta_blend": inp["beta_stack"]["blend"], "beta_precision": inp["beta_stack"]["precision"],
        "equity_beta_input": inp["beta_stack"]["regression_beta"],
        "esg_exclusion_premium_bps": float(a.esg_exclusion_premium_bps), "esg_exclusion_premium": _esg_premium(a),
        "cost_of_equity_pre_esg": inp["ke"] - _esg_premium(a), "low_debt_weight_note": "",
    }
    g, roe_t = inp["terminal_growth"], inp["terminal_roe"]
    tv = {
        "gordon_tv": term["terminal_er"], "pv_gordon_tv": term["pv_terminal_er"],
        "terminal_reinvestment_rate": 1.0 - val["terminal_payout_ratio"],
        "exit_multiple_tv": _NAN, "pv_exit_multiple_tv": _NAN, "implied_exit_ev_ebitda": _NAN,
        "active_tv": term["terminal_er"], "active_pv_tv": term["pv_terminal_er"],
        "terminal_method": "excess_return", "terminal_roic_used": roe_t,
        "terminal_nopat": float(proj.loc["Terminal", "net_income"]),
        "terminal_fcff": term["terminal_excess_return_next_year"],
        "wacc_minus_g": term["ke_minus_g"], "gordon_feasible": True, "ebitda_terminal_year": _NAN,
        "gordon_discount_timing": float(proj.loc["Terminal", "discount_timing"]), "exit_discount_timing": _NAN,
        # Excess Return native keys
        "terminal_er": term["terminal_er"], "pv_terminal_er": term["pv_terminal_er"],
        "bv_end_n": term["bv_end_n"], "terminal_roe": roe_t,
        "terminal_payout_ratio": val["terminal_payout_ratio"], "ke_minus_g": term["ke_minus_g"],
        "terminal_excess_return_next_year": term["terminal_excess_return_next_year"],
    }
    er_share_bridge, er_share_detail = build_share_bridge(company, a, float(val["equity_value"]))
    br = {
        "pv_explicit_fcff": val["pv_excess_returns"], "pv_terminal_value": val["pv_terminal_er"],
        "enterprise_value": 0.0, "less_total_debt": 0.0, "less_lease_liabilities": 0.0,
        "less_minority_interest": 0.0, "plus_cash": 0.0, "less_options": inp["options"],
        "plus_non_operating_investments": 0.0, "less_preferred_stock": 0.0, "less_unfunded_pension": 0.0,
        "equity_value": val["equity_value"], "basic_shares_cr": er_share_bridge["basic_shares_cr"],
        "tsm_dilution_shares_cr": float(val["diluted_shares_cr"]) - er_share_bridge["basic_shares_cr"],
        "fully_diluted_shares_cr": val["diluted_shares_cr"], "equity_value_cr": val["equity_value"],
        "share_bridge": er_share_bridge, "share_bridge_detail": er_share_detail,
        "valuation_anchor": "interim_book_value" if inp["use_interim_bv"] else "fy_annual_book_value",
        "roll_forward_basis": "interim_bs_date" if inp["use_interim_bv"] else "fy_end",
        "balance_sheet_date": (inp["vbs"]["balance_sheet_date"] if inp["use_interim_bv"] else _fy_balance_sheet_labels(company)[0]),
        "balance_sheet_basis": (inp["vbs"]["balance_sheet_basis"] if inp["use_interim_bv"] else _fy_balance_sheet_labels(company)[1]),
        "esop_options_cr": inp["esop_options_cr"], "esop_strike_price": inp["esop_strike_price"],
        "diluted_shares_cr": val["diluted_shares_cr"],
        "intrinsic_price": val["intrinsic_price"], "current_price": inp["current_price"],
        "upside_pct": val["upside_pct"],
        "bridge_type": "equity_direct", "enterprise_value_applicable": False,
        "book_value_equity": val["book_value_0"], "pv_excess_returns": val["pv_excess_returns"],
        "pv_terminal_excess_return": val["pv_terminal_er"], "price_to_book": val["price_to_book"],
        "equity_value_fy_end": val["equity_value_fy_end"], "accretion_factor": val["accretion_factor"],
        "accretion_years": inp["accretion_years"],
        "interim_dividends_deducted": val["interim_dividends_deducted"],
        "minority_interest_source": "not_applicable_equity_model",
        "minority_interest_estimated": False, "minority_interest_tag": "",
    }
    scenarios = _er_scenarios(inp, inp["rf"], a.scenario_probabilities)
    parts = {"company": company, "assumptions": a, "er_inputs": inp, "er_valuation": val}
    audit = run_excess_return_audit_checks(parts)
    glass = _er_glass_box_audit(a, inp, val, company)

    notes = ["Excess Return model: equity valued directly; no WACC, enterprise value, debt deduction or NWC. "
             "Debt is raw material for a lender, so FCFF is not meaningful."]
    if a.initial_payout_ratio is None:
        notes.append("Initial payout ratio unavailable (no dividend history): Year-1 payout set to the sustainable "
                     "terminal payout.")
    if a.initial_roe is None:
        notes.append("Initial ROE unavailable: ROE starts at the terminal ROE (no fade).")
    if a.terminal_roe is None:
        notes.append(f"terminal_roe not set: Ke + {a.terminal_roe_spread:.1%} moat spread = {roe_t:.2%}.")
    if a.operating_mode != "sales_to_capital":
        notes.append("operating_mode 'bottom_up_ib' applies to FCFF routes only; ignored by the Excess Return model.")
    if a.non_operating_investments_cr or a.preferred_stock_cr or a.unfunded_pension_cr:
        notes.append("EV-to-equity bridge items (non-operating investments, preferred, pension) do not apply to the "
                     "equity-direct Excess Return model: book equity already reflects them.")
    notes.extend(_preflight_notes(company))
    result = DCFResult(
        company=company, assumptions=a, wacc_breakdown=wb, projection_df=proj,
        terminal_value_breakdown=tv, equity_bridge=br,
        sensitivity_wacc_vs_g=_er_sensitivity_ke_vs_g(inp),
        sensitivity_margin_vs_growth=_er_sensitivity_roe(inp), scenarios=scenarios,
        audit_checks=audit, glass_box_audit=glass, notes=notes,
        model_type="excess_return", routing_reason=reason)
    return _attach_v2_outputs(result, include_simulations)


def _augment_glass_box(glass: dict, model: str, a: DCFAssumptions, proj: pd.DataFrame,
                       company: CompanyFinancials) -> None:
    """Append route-specific explanation to the explicit-FCFF stage (in place)."""
    stage = glass["explicit_fcff"]
    n = a.forecast_years
    if model == "normalized_fcff":
        hist = company.historical_df
        margins = (hist["ebit"] / hist["revenue"]).where(hist["revenue"] > 0)
        stage["title"] += " [cycle-normalised]"
        stage["substituted_math"] += (
            f"\nCYCLE NORMALISATION: historical EBIT margins {', '.join(f'{m:.1%}' for m in margins.dropna())} "
            f"-> multi-year average target {a.target_ebit_margin:.1%} (latest {proj.attrs['base_ebit_margin']:.1%}); "
            f"sales-to-capital {a.sales_to_capital_ratio:.2f} = multi-year average capital turnover")
        stage["lineage_tags"] = list(dict.fromkeys(
            stage["lineage_tags"] + _tags(a, "target_ebit_margin", "sales_to_capital_ratio")))
    elif model == "convergence_fcff" and "nol_balance_end" in proj.columns:
        explicit = proj.iloc[:n]
        stage["title"] += " [sector convergence + NOL shelter]"
        stage["substituted_math"] += (
            f"\nSECTOR CONVERGENCE: margin {proj.attrs['base_ebit_margin']:.1%} -> sector benchmark "
            f"{a.target_ebit_margin:.1%} by Year {a.margin_convergence_year}\n"
            f"NOL: opening pool INR {_inr(a.nol_opening_balance_cr)} Cr + losses {_inr(explicit['nol_added'].sum())} - "
            f"utilised {_inr(explicit['nol_utilised'].sum())} = closing INR {_inr(explicit['nol_balance_end'].iloc[-1])} Cr; "
            f"tax shielded = INR {_inr((explicit['nol_utilised'] * explicit['tax_rate']).sum())} Cr")
        stage["lineage_tags"] = list(dict.fromkeys(
            stage["lineage_tags"] + _tags(a, "target_ebit_margin", "nol_opening_balance_cr",
                                          "margin_convergence_year")))


def _run_fcff_family(company: CompanyFinancials, a: DCFAssumptions, model: str, reason: str,
                     include_simulations: bool = True) -> DCFResult:
    """Routes B / C / D: the FCFF + WACC engine (Route D is the original, unchanged math)."""
    wb = _build_wacc_breakdown(company, a)
    core = _valuation_core(company, a, wb["wacc"])
    proj, tv, br = core["projection_df"], core["terminal_value_breakdown"], core["equity_bridge"]
    br["bridge_type"] = "enterprise_value"
    br["enterprise_value_applicable"] = True

    sens_wg = _sensitivity_wacc_vs_g(company, a, wb["wacc"])
    sens_mg = _sensitivity_margin_vs_growth(company, a, wb["wacc"])
    scenarios = _run_scenarios(company, a, wb["wacc"])

    parts = {"company": company, "assumptions": a, "wacc_breakdown": wb, "projection_df": proj,
             "terminal_value_breakdown": tv, "equity_bridge": br, "model_type": model}
    audit = run_damodaran_audit_checks(parts)
    glass = _build_glass_box_audit(company, a, wb, proj, tv, br)
    _augment_glass_box(glass, model, a, proj, company)

    notes: list[str] = []
    if wb["weight_debt"] == 0.0:
        notes.append("No debt: WACC equals the cost of equity.")
    if tv["terminal_roic_source"] == "faded_competitive_advantage":
        notes.append(
            f"Terminal ROIC faded: min({TERMINAL_ROIC_CAP:.0%}, max(WACC {wb['wacc']:.2%}, 0.5 x WACC + 0.5 x "
            f"Year-N ROIC {tv['roic_year_n']:.2%})) = {tv['terminal_roic_used']:.2%}; "
            "(WACC - g) no longer cancels out of the terminal value.")
    if "Banking" in get_sector_benchmarks(_sector_label(company))["sector"]:
        notes.append("Financial-sector company: FCFF is not appropriate; prefer an equity-based model.")
    if model == "normalized_fcff":
        notes.append("Cycle-normalised FCFF: target margin and sales-to-capital use multi-year historical averages.")
    if model == "convergence_fcff":
        notes.append(f"Convergence FCFF: target margin set to the sector benchmark; opening NOL pool "
                     f"INR {a.nol_opening_balance_cr:,.0f} Cr shelters early positive EBIT from tax.")
    if _is_bottom_up(a):
        bu = _resolve_bottom_up_inputs(company, a)
        notes.append(
            f"Bottom-up IB operating mode: capex = {bu['maint_capex_pct_rev']:.2%} of revenue + "
            f"{bu['growth_capex_pct_inc_rev']:.2f} per rupee of incremental revenue; working capital "
            f"{bu['net_nwc_days']:.1f} net days (DSO {bu['dso_days']:.1f} + DIO {bu['dio_days']:.1f} - "
            f"DPO {bu['dpo_days']:.1f}); sources: {bu['sources']}. The sales-to-capital Bear / Bull "
            f"shock is not applicable in this mode.")
    notes.extend(_preflight_notes(company))
    result = DCFResult(
        company=company, assumptions=a, wacc_breakdown=wb, projection_df=proj,
        terminal_value_breakdown=tv, equity_bridge=br, sensitivity_wacc_vs_g=sens_wg,
        sensitivity_margin_vs_growth=sens_mg, scenarios=scenarios, audit_checks=audit,
        glass_box_audit=glass, notes=notes, model_type=model, routing_reason=reason,
    )
    return _attach_v2_outputs(result, include_simulations)


# --------------------------------------------------------------------------- #
# Orchestrator
# --------------------------------------------------------------------------- #
def run_dcf_valuation(company: CompanyFinancials,
                      assumptions: DCFAssumptions | None = None, *,
                      include_simulations: bool = True,
                      valuation_date: dt.date | str | None = None,
                      live_macro: dict | None = None) -> DCFResult:
    """Route the company to the right valuation model and return a :class:`DCFResult`.

    Routing (``company.archetype``, or ``assumptions.model_override``):
        financial_services      -> ``excess_return``     (Residual Income; no WACC / EV / debt / NWC)
        cyclical                -> ``normalized_fcff``   (cycle-averaged margin and sales-to-capital)
        high_growth_loss_making -> ``convergence_fcff``  (sector target margin, NOL carry-forward)
        standard_corporate      -> ``fcff``              (original FCFF + WACC engine)

    FCFF routes: validate -> WACC -> projection -> terminal value -> equity bridge.
    Excess Return route: Ke -> residual-income projection -> terminal excess
    return -> equity.  Every route then builds two 5x5 sensitivity grids,
    Bear/Base/Bull scenarios, audit checks and the five-stage glass-box audit.

    Args:
        company: ``CompanyFinancials`` from ``ingest``.
        assumptions: Optional ``DCFAssumptions``; defaults to
            :func:`build_default_assumptions` (initialised for the routed model).
        include_simulations: When True (default) also run the reverse DCF and the 5,000-trial
            Monte Carlo and attach them to the result; ``False`` skips both (``reverse_dcf`` and
            ``monte_carlo`` stay ``None``).  The forward target price and stub fraction are
            always populated.
        valuation_date: optional pin (``datetime.date`` or ISO string) that overrides the assumptions' date so a
            golden test is fully reproducible.  When no date is pinned anywhere, today is read ONCE and frozen into
            ``result.assumptions.valuation_date`` for the whole run.
        live_macro: optional dict from ``damodaran_data.sync_live_macro_and_damodaran()``; applied with
            :func:`apply_live_macro`.  The engine itself makes no network call.

    Returns:
        Fully populated ``DCFResult`` with ``model_type`` and ``routing_reason``.

    Raises:
        ValueError: invalid assumptions.
        TerminalValueError: terminal value undefined (WACC / Ke <= g on an active Gordon / ER terminal).
    """
    if assumptions is None:
        a = build_default_assumptions(company, valuation_date=valuation_date, live_macro=live_macro)
    else:
        a = apply_live_macro(assumptions, live_macro) if live_macro is not None else assumptions
        if valuation_date is not None:
            a = apply_user_overrides(a, valuation_date=_parse_valuation_date(valuation_date).isoformat())
    if a.valuation_date is None:                       # freeze "today" once so every stage shares the same clock
        a = replace(a, valuation_date=_parse_valuation_date(None).isoformat())
    a.validate()
    model, reason = resolve_valuation_model(company, a)
    a = _adapt_assumptions_to_model(company, a, model)
    a.validate()
    if model == "excess_return":
        return _run_excess_return(company, a, reason, include_simulations)
    return _run_fcff_family(company, a, model, reason, include_simulations)


__all__ = [
    "DCFAssumptions", "DCFResult", "TerminalValueError",
    "build_default_assumptions", "apply_user_overrides", "compute_opening_nol",
    "build_assumption_audit_notes", "compute_faded_terminal_roic", "resolve_terminal_roic",
    "compute_accretion_params", "capex_anomaly_years", "TERMINAL_ROIC_CAP", "REVIEW_LEVELS",
    "compute_clean_risk_free_rate", "compute_cost_of_equity", "compute_relevered_beta",
    "compute_synthetic_cost_of_debt", "compute_wacc", "compute_reinvestment",
    "compute_terminal_reinvestment_rate", "project_explicit_fcff", "compute_terminal_value",
    "compute_equity_bridge", "run_damodaran_audit_checks", "run_dcf_valuation",
    "compute_tsm_diluted_shares", "compute_stub_fraction", "compute_discount_timing",
    "compute_forward_target_price", "compute_reverse_dcf", "run_monte_carlo",
    "OPERATING_MODES",
    "compute_terminal_payout_ratio", "compute_excess_return_projections",
    "compute_excess_return_terminal", "run_excess_return_valuation",
    "run_excess_return_audit_checks", "resolve_valuation_model", "summarize_audit_status",
    "VALID_LINEAGE_TAGS", "SCENARIO_SHOCKS", "ER_SCENARIO_SHOCKS", "MODEL_TYPES", "ARCHETYPE_TO_MODEL",
    # --- v3.0 ---
    "MANTIS_VERSION", "TAG_AI_OVERRIDE", "OVERRIDE_TAGS", "DEFAULT_SCENARIO_PROBABILITIES", "SCENARIO_NAMES",
    "FOOTBALL_FIELD_KEYS", "SIGNOFF_STATUSES",
    "compute_cash_adjusted_operating_beta", "compute_segment_weighted_inputs", "compute_cleaned_history_stats",
    "compute_latest_actual_growth", "compute_ttm_rev_growth_yoy", "compute_ttm_interest_cr", "compute_trimmed_cagr", "compute_s2c_path", "compute_terminal_implied_s2c",
    "compute_terminal_roic_sensitivity", "compute_tornado_sensitivity", "compute_probability_weighted_price",
    "compute_ddm_crosscheck", "compute_sotp_summary", "compute_peer_comps_band", "compute_football_field",
    "nci_leakage_metrics", "resolve_minority_interest", "net_non_operating_investments",
    # --- --
    "resolve_valuation_balance_sheet", "compute_roll_forward", "resolve_share_base", "build_share_bridge",
    "compute_margin_regime", "apply_live_macro", "compute_archetype_metrics", "compute_dcf_confidence",
    "compute_sotp_valuation", "sotp_bridge_inputs", "TAG_LIVE_MACRO", "TAG_TTM_SHOCK", "TAG_VALUATION_BS",
    "SHARE_BRIDGE_KEYS", "DIVIDEND_COVERAGE_FLAG_PCT", "TTM_SHOCK_THRESHOLD", "DCF_CONFIDENCE_LEVELS",
    "DEFAULT_INDIA_10Y_GSEC",
]


# --------------------------------------------------------------------------- #
# Verification helpers + smoke run
# --------------------------------------------------------------------------- #
def _core_audit_status(res: DCFResult) -> str:
    """Audit status over the original governance checks (excludes the peer-multiple warnings)."""
    return summarize_audit_status([c for c in res.audit_checks if not c["check_name"].startswith("Peer check")])


def _scaled_company(base: CompanyFinancials, factor: float, **changes: Any) -> CompanyFinancials:
    """Test helper: copy ``base`` with all money columns scaled and fields replaced."""
    df = base.historical_df.copy()
    money = [c for c in df.columns]
    df[money] = df[money] * factor
    changes.setdefault("non_operating_investments_cr", float(base.non_operating_investments_cr) * factor)
    return replace(base, historical_df=df, archetype="standard_corporate", preflight_flags=[], **changes)


def _synthetic_company(*, financial: bool = False) -> CompanyFinancials:
    """Self-contained offline company used by the smoke run (no network, no demo loader)."""
    from ingest import ALL_COLUMNS

    years = ["FY22", "FY23", "FY24", "FY25", "FY26"]
    revenue = np.array([18000.0, 20000.0, 22000.0, 24000.0, 26000.0])
    ebit = revenue * (0.0 if financial else 0.26)
    frame = pd.DataFrame(0.0, index=years, columns=ALL_COLUMNS)
    frame["revenue"], frame["ebit"] = revenue, ebit
    frame["depreciation"] = revenue * 0.03
    frame["ebitda"] = frame["ebit"] + frame["depreciation"]
    frame["interest_expense"] = 60.0
    frame["ebt"] = frame["ebit"] + 240.0
    frame["tax_expense"] = frame["ebt"] * 0.25
    frame["net_income"] = frame["ebt"] - frame["tax_expense"]
    frame["capex"] = 900.0
    frame["change_in_nwc"] = 150.0
    frame["total_equity"] = 28000.0
    frame["total_debt"] = 250.0
    frame["cash_and_equivalents"] = 5000.0
    frame["dividends_paid"] = frame["net_income"] * 0.5
    tag = "[YFINANCE LIVE]"
    lineage = {k: tag for k in ["ticker", "company_name", "sector", "currency", "data_source", "current_price",
                                "diluted_shares_cr", "market_cap_cr", "beta", "historical_years", *ALL_COLUMNS]}
    return CompanyFinancials(
        ticker="SYN.NS", company_name="Synthetic Co", sector="Consumer Defensive", currency="INR Cr",
        data_source="Yahoo Finance", current_price=400.0, diluted_shares_cr=125.0, market_cap_cr=50000.0,
        beta=0.9, historical_years=years, historical_df=frame, lineage=lineage, warnings=[],
        archetype="financial_services" if financial else "standard_corporate", preflight_flags=[],
        quarterly_balance_sheet_available=True)


if __name__ == "__main__":
    co = _synthetic_company()
    res = run_dcf_valuation(co, apply_user_overrides(build_default_assumptions(co), valuation_date="2026-11-30"))
    b, w, t = res.equity_bridge, res.wacc_breakdown, res.terminal_value_breakdown
    assert res.model_type == "fcff" and b["intrinsic_price"] > 0
    assert abs(res.sensitivity_wacc_vs_g.iloc[2, 2] - b["intrinsic_price"]) < 1e-6
    assert abs(res.scenarios["Base"]["intrinsic_price"] - b["intrinsic_price"]) < 1e-6
    assert t["terminal_roic_used"] >= w["wacc"] - 1e-12 and t["terminal_roic_used"] <= TERMINAL_ROIC_CAP + 1e-12
    assert res.monte_carlo is not None and res.monte_carlo["runtime_s"] < 2.0
    assert {n["human_review"] for n in res.assumption_audit_notes} <= set(REVIEW_LEVELS)
    print(f"{co.company_name}: price INR {b['intrinsic_price']:,.2f} vs {b['current_price']:,.2f} | WACC "
          f"{w['wacc']:.2%} | terminal ROIC {t['terminal_roic_used']:.2%} (Year-N {t['roic_year_n']:.2%}) | "
          f"audit {res.audit_status} | alignment {res.temporal_alignment}")
    bank = _synthetic_company(financial=True)
    bres = run_dcf_valuation(bank, apply_user_overrides(build_default_assumptions(bank), valuation_date="2026-11-30"))
    assert bres.model_type == "excess_return" and bres.equity_bridge["intrinsic_price"] > 0
    print(f"{bank.company_name} (equity model): price INR {bres.equity_bridge['intrinsic_price']:,.2f} | "
          f"audit {bres.audit_status}")
    # -- offline checks (pinned dates, no network) --------------------------------------------------- #
    from datetime import date as _date

    pin = _date(2026, 12, 15)
    base_run = run_dcf_valuation(co, valuation_date=pin)
    again = run_dcf_valuation(co, valuation_date="2026-12-15")
    assert base_run.equity_bridge["intrinsic_price"] == again.equity_bridge["intrinsic_price"]
    sb = base_run.share_bridge
    assert tuple(sb) == SHARE_BRIDGE_KEYS
    assert abs(base_run.equity_bridge["equity_value"] / sb["fully_diluted_shares_cr"]
               - base_run.equity_bridge["intrinsic_price"]) < 1e-9
    assert base_run.audit_checks[18]["check_name"] == "Macro Input Freshness" and base_run.audit_checks[18]["status"] == "PASS"
    assert base_run.audit_checks[22]["check_name"] == "Lease Double-Count Check"
    assert base_run.dcf_confidence in DCF_CONFIDENCE_LEVELS and base_run.roll_forward_anchor_date == "2026-03-31"
    shocked = replace(co, ttm_available=True, ttm_revenue_cr=27000.0, ttm_ebit_cr=27000.0 * 0.20, ttm_period_end="2026-09-30")
    shock_a = build_default_assumptions(shocked, valuation_date=pin)
    assert shock_a.use_ttm_anchor and shock_a.ttm_shock_auto_triggered and shock_a.target_ebit_margin <= 0.2 + 1e-12
    annual = replace(co, quarterly_balance_sheet_available=False, data_source="Screener.in", latest_bs_is_interim=True,
                     latest_bs_date="2026-09-30", latest_bs_borrowings_cr=300.0, latest_bs_cash_cr=5200.0,
                     latest_bs_investments_cr=0.0, latest_bs_equity_cr=29000.0, latest_bs_lease_liabilities_cr=50.0,
                     lease_deducted_from_borrowings=True, total_borrowings_incl_leases_cr=250.0)
    interim_run = run_dcf_valuation(annual, valuation_date=pin)
    assert interim_run.roll_forward_basis == "interim_bs_date" and interim_run.roll_forward_anchor_date == "2026-09-30"
    assert interim_run.audit_checks[22]["status"] == "PASS"
    _ivbs = interim_run.valuation_balance_sheet
    _base_ic = interim_run.projection_df.attrs.get("base_invested_capital")
    if _base_ic is not None and _ivbs["is_interim"]:       # base operating IC comes strictly from the interim block
        assert abs(_base_ic - (_ivbs["equity_cr"] + _ivbs["total_debt_cr"] + _ivbs["lease_liabilities_cr"]
                               + _ivbs["minority_interest_cr"] - _ivbs["cash_cr"] - _ivbs["investments_cr"])) < 1e-6
    sotp = compute_sotp_valuation([{"name": "Core", "ebitda_cr": 1000.0, "multiple": 10.0}], shares_cr=100.0,
                                  debt_ex_leases_cr=1000.0, lease_liabilities_cr=100.0, cash_cr=200.0,
                                  associates=[{"name": "Listed", "associate_mcap_cr": 5000.0, "stake_pct": 0.2}],
                                  holdco_discount=0.25)
    assert abs(sotp["associates_value_cr"] - 750.0) < 1e-9 and abs(sotp["equity_value_cr"] - 9850.0) < 1e-9
    print("dcf_engine checks passed.")
    print("dcf_engine smoke run passed.")
