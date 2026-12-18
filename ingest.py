"""
ingest.py
=========
Engineered by Dinu Denny Culas

Dual data-ingestion layer for the Damodaran DCF engine.  Two data entry points
plus the NSE directory helper produce the SAME ``CompanyFinancials`` contract, consumed by ``dcf_engine.py``:

    fetch_from_yfinance(ticker, lookback_years=4)      live Yahoo Finance
    parse_screener_excel(file_or_path, lookback_years=10)  Screener.in .xlsx export
    load_nse_equity_list()                             NSE master ticker directory (UI selector)
    reconcile_screener_with_yfinance(company)          Screener-vs-Yahoo cross-source audit (offline-safe)

Contract guarantees (enforced by ``CompanyFinancials.validate()``)
-----------------------------------------------------------------
* ALL monetary values are INR Crores (1 Cr = 1e7 INR); shares are in Crores.
* ``historical_df`` is indexed by ``historical_years`` (oldest -> newest,
  e.g. ["FY22", ..., "FY26"]) and holds the 15 ``REQUIRED_COLUMNS`` PLUS the
  ``dividends_paid`` column (``OPTIONAL_COLUMNS``), with no NaN values.
  ``dividends_paid`` is a POSITIVE magnitude (INR Cr); when no source reports
  it, it is derived from the payout ratio or imputed ``0.0`` with the lineage
  tag ``"[IMPUTED ZERO]"``.
* ``capex``, ``interest_expense`` and ``depreciation`` are POSITIVE magnitudes.
* ``total_debt`` EXCLUDES ``lease_liabilities`` (the engine adds both).  Screener ``Borrowings`` and Yahoo
  ``Total Debt`` INCLUDE Ind AS 116 leases, so a disclosed lease is netted out of them exactly once.
* ``historical_df`` is strictly fiscal-year-end.  A newer interim (H1 / Q2 / Q3) balance sheet is held ONLY in the
  ``latest_bs_*`` scalars and served by ``CompanyFinancials.valuation_balance_sheet()``.
* ``change_in_nwc`` is POSITIVE when working capital absorbs cash (an
  investment), NEGATIVE when it releases cash.  FCFF = EBIT(1-t) + D&A
  - capex - change_in_nwc.
* ``ebit`` is operating income (excludes other / non-operating income) and
  ``ebitda == ebit + depreciation``.
* ``lineage`` maps EVERY scalar field and EVERY column to an origin tag.
  Columns whose years come from mixed origins show combined tags such as
  "[YFINANCE LIVE]+[IMPUTED ZERO]".
* ``warnings`` logs every missing line item, derivation, fallback and unit
  conversion.

Pre-flight guardrails (Layer 2)
-------------------------------
Every constructor finishes by running :func:`run_preflight`, which sets

* ``CompanyFinancials.archetype``       one of ``"financial_services"``,
  ``"cyclical"``, ``"high_growth_loss_making"``, ``"standard_corporate"``;
* ``CompanyFinancials.preflight_flags`` list of ``{severity, code, message,
  action_taken}`` dicts (severity ``INFO`` / ``WARN`` / ``CRITICAL``).

``dcf_engine.run_dcf_valuation`` routes on ``archetype``.  The checks cover
EBIT > Revenue, Sales-to-Capital < 0.25x, negative book equity, negative
interest coverage, missing / stale share count and zero cash-flow rows.

v2.1 ingestion upgrades
-----------------------
* Real 2-year weekly NSE regression beta (``fetch_regression_beta`` / ``compute_regression_beta``):
  Cov(R_i, R_m) / Var(R_m) of adjusted-close returns vs ``^NSEI``.  ``CompanyFinancials.beta_source`` is one of
  ``"nse_regression_2y"``, ``"bottom_up_fallback"`` or ``"user_override"``.  A failed download, fewer than 40
  overlapping weekly observations, a market variance <= 1e-12 or a non-positive beta NEVER falls back to a
  silent 1.0: the sector bottom-up beta (re-levered with Hamada) is used and ``beta_source`` says so (the
  engine then also switches ``use_bottom_up_beta`` on).
* Direct CapEx (Screener ``Fixed assets purchased``, Yahoo ``Capital Expenditure``) with a demerger / zero-capex
  anomaly guard on the derived path (``capex_anomaly_years`` + a structured ``CAPEX_NONPOSITIVE_ANOMALY`` flag).
* ``Investments`` (Screener) / ``Investments And Advances`` (Yahoo) -> optional column
  ``non_operating_investments`` + scalar ``non_operating_investments_cr``; deducted from book invested capital.
* Minority interest parsed when present; otherwise programmatic NCI-leakage detection
  (``EBT - Tax - Net Income > 0`` in >= 3 years) with ``estimated_minority_interest_cr`` = latest NCI profit x
  sector median P/E (a recommendation only: it is never written into the balance sheet).
* ``leases_imputed_zero`` metadata; historical ``dso_days`` / ``dio_days`` / ``dpo_days`` from Receivables /
  Inventory / Accounts Payable (sector benchmark only where a row is genuinely absent).

v2.2 precision patch
--------------------
* Blume-adjusted market beta: the 2-year weekly ``^NSEI`` regression beta is shrunk toward 1.0,
  ``beta_Blume = 2/3 x beta_raw + 1/3``.  ``beta_diagnostics`` carries BOTH ``raw_regression_beta`` and
  ``blume_adjusted_beta``; the Blume value is the market beta used by the engine.  A failed download or fewer than
  40 weekly observations still falls back to the granular sub-sector bottom-up beta (``bottom_up_fallback``).
  A caller-supplied beta of ``0.0`` (or ``None``) means "auto"; only a value > 0 is a ``user_override``.
* :func:`sanitize_ticker` strips OS duplicate-download suffixes (``"ITC (1)"`` -> ``"ITC"``) from file names and
  tickers before they are used as symbols.
* Lease liabilities: parsed from the Screener ``Lease Liabilities`` row when present; when the latest value is a
  0.0 placeholder, :func:`enrich_lease_liabilities_from_yfinance` can (optionally, timeout-protected, never raising)
  read Yahoo's ``Capital Lease Obligations`` for a valid NSE / BSE ticker.  No HTML / AJAX scraping of Screener.
* The estimated minority interest (``estimated_minority_interest_cr``) is still never written into the balance sheet
  here; ``dcf_engine`` deducts it by default (``auto_estimate_nci``) and tags it ``TAG_ESTIMATED_NCI``.

v3.0 institutional upgrades
---------------------------
* Broader-index beta: the 2-year weekly regression now runs against ``^CRSLDX`` (Nifty 500) and falls back cleanly to
  ``^NSEI`` when the broader series is unavailable.  ``beta_diagnostics`` carries ``benchmark_ticker``,
  ``raw_regression_beta``, ``blume_adjusted_beta``, ``r_squared``, ``std_error``, ``ci_95_low``, ``ci_95_high`` and
  ``n_obs`` (the standard error / CI are of the RAW OLS slope; ``*_blume`` variants are rescaled with the same
  2/3 x + 1/3 transform so they sit on the scale of the beta the engine uses).
* TTM run-rate (``ttm_revenue_cr``, ``ttm_ebit_cr``, ``ttm_available``) from Screener quarterly rows / Yahoo
  quarterly statements, and ``week_52_low`` / ``week_52_high``.
* Anomalous / demerger history detection (``anomalous_history_years`` + ``anomaly_reasons``) and the DUAL
  historical invested capital (``total_invested_capital`` = Debt + Leases + Equity; ``operating_invested_capital`` =
  ex-cash and ex-non-operating investments) via :func:`compute_dual_invested_capital`.  A sudden single-year debt jump
  raises the ``DEBT_JUMP_POSSIBLE_LEASE_RECLASS`` preflight flag.
* :func:`fetch_live_peer_multiples` - optional, timeout-protected live peer EV/EBITDA, P/E and P/B bands.

upgrades
-------------
* Ind AS 116 lease double-count fix on the Screener, Yahoo and Yahoo-lease-enrichment paths.
* Interim balance-sheet detection, kept separate from the annual history.
* Forensic series, minority interest scalars, Bank / NBFC layout detection and dilution-bridge fields.
* :func:`screener_consolidated_url` and three offline demo fixtures (:func:`load_sample_company`).

forensic patch
-------------------
* Interim (H1 / Sep) balance-sheet ingestion tied to the TTM P&L date: Screener's newest interim Balance Sheet
  column is used when present; when it is absent or unusable and a TTM anchor exists, the latest Yahoo
  ``quarterly_balance_sheet`` column inside the interim window is used instead (``.NS`` then ``.BO``).  Cash,
  investments, borrowings (and therefore M&A cash outflows / new borrowings) then match the TTM date instead of the
  stale 31 March figures.  ``balance_sheet_date`` and ``balance_sheet_basis`` carry human labels such as
  ``"H1 Interim (30 Sep 2026)"`` / ``"FY Annual (31 Mar 2026)"`` - never a raw ``fy_annual`` enum string.
* ``industry_key`` (canonical Damodaran-aligned sector key) and ``granular_industry`` (cleaned Screener / Yahoo
  sector-industry string) are always populated, so ``Assumptions!C9`` is never blank.
* ``fetch_regression_beta`` retries empty / failed weekly downloads and falls back from ``.NS`` to the ``.BO``
  listing before giving up on the regression beta.

Cross-source reconciliation (v2)
--------------------------------
:func:`reconcile_screener_with_yfinance` re-pulls latest-FY Revenue, Net Income,
Total Debt (ex-leases, same definition as the contract) and Market Cap from
Yahoo Finance for a ``data_source == "Screener.in"`` company and flags any
metric whose variance exceeds 5 % as ``WARN``.  Every failure mode (no
``yfinance``, offline, rate-limited, timeout, schema change) degrades to an
empty / partial result -- it never raises.
"""

from __future__ import annotations

import csv
import io
import math
import re
import threading
import time
import urllib.request
import zipfile
from dataclasses import dataclass, field, replace
from datetime import date, datetime
from pathlib import Path
from typing import Any, Sequence
from urllib.parse import quote

import numpy as np
import pandas as pd

from damodaran_data import (
    INDIA_MACRO_DEFAULTS,
    get_sector_benchmarks,
    get_sector_multiples,
    resolve_sector_label,
)

# --------------------------------------------------------------------------- #
# Constants
# --------------------------------------------------------------------------- #
CRORE: float = 1e7
MIN_LOOKBACK_YEARS: int = 3
MAX_LOOKBACK_YEARS: int = 10

REQUIRED_COLUMNS: list[str] = [
    "revenue", "ebit", "ebitda", "depreciation", "interest_expense",
    "tax_expense", "ebt", "net_income", "total_debt", "lease_liabilities",
    "cash_and_equivalents", "minority_interest", "total_equity", "capex",
    "change_in_nwc",
]

OPTIONAL_COLUMNS: list[str] = ["dividends_paid", "non_operating_investments"]
ALL_COLUMNS: list[str] = [*REQUIRED_COLUMNS, *OPTIONAL_COLUMNS]

ARCHETYPES: tuple[str, ...] = (
    "standard_corporate", "financial_services", "cyclical", "high_growth_loss_making",
)

SCALAR_LINEAGE_FIELDS: tuple[str, ...] = (
    "ticker", "company_name", "sector", "currency", "data_source",
    "current_price", "diluted_shares_cr", "market_cap_cr", "beta",
    "historical_years",
)

POSITIVE_ONLY_COLUMNS: tuple[str, ...] = ("capex", "interest_expense", "depreciation",
                                          "dividends_paid", "non_operating_investments")

TAG_YFINANCE: str = "[YFINANCE LIVE]"
TAG_DERIVED: str = "[DERIVED]"
TAG_IMPUTED_ZERO: str = "[IMPUTED ZERO]"
TAG_IMPUTED_DEFAULT: str = "[IMPUTED DEFAULT]"   # non-zero fallback (sector)
TAG_BETA_REGRESSION: str = "[NSE REGRESSION BETA 2Y | BLUME-ADJ]"
TAG_BETA_BOTTOM_UP: str = "[BOTTOM-UP SECTOR BETA]"
TAG_USER_INPUT: str = "[USER INPUT]"
TAG_SECTOR_BENCHMARK: str = "[SECTOR BENCHMARK]"
TAG_ESTIMATED_NCI: str = "[ESTIMATED \u2014 VERIFY FILING]"   # v2.2: auto-applied estimated minority interest

# --- v2.1 constants ------------------------------------------------------------------------------ #
BETA_SOURCES: tuple[str, ...] = ("nse_regression_2y", "bottom_up_fallback", "user_override")
BETA_MIN_OBSERVATIONS: int = 40            # overlapping weekly return observations required
BETA_MIN_MARKET_VARIANCE: float = 1e-12    # Var(R_m) floor
BETA_LOOKBACK_WEEKS: int = 104             # 2 years of weekly returns
BETA_MARKET_SYMBOL: str = "^NSEI"          # legacy name == the fallback benchmark (kept for importers)
BETA_PRIMARY_SYMBOL: str = "^CRSLDX"       # v3.0: Nifty 500 - broad benchmark, avoids single-constituent distortion
BETA_FALLBACK_SYMBOL: str = "^NSEI"        # v3.0: Nifty 50 fallback when the Nifty 500 series is unavailable
BETA_BENCHMARKS: tuple[str, ...] = (BETA_PRIMARY_SYMBOL, BETA_FALLBACK_SYMBOL)
BETA_DOWNLOAD_TIMEOUT_S: float = 20.0      # hard wall-clock cap for the (stock + index) download
BLUME_RAW_WEIGHT: float = 2.0 / 3.0        # Blume (1971) adjustment: beta_adj = 2/3 x beta_raw + 1/3 x 1.0
BLUME_MARKET_WEIGHT: float = 1.0 / 3.0
NCI_MIN_LEAK_YEARS: int = 3                # years of EBT - Tax - NI > 0 needed to suspect an NCI
NCI_LEAK_MIN_PCT_OF_NI: float = 0.005      # rounding guard: leakage must exceed 0.5 % of net income
WC_DAYS_MAX: float = 730.0                 # clamp for computed working-capital days

# --- v3.0 constants ------------------------------------------------------------------------------ #
ANOMALY_EBT_TO_EBIT: float = 1.30          # EBT > 1.30 x EBIT (with EBIT > 0): non-operating gain distorts the year
ANOMALY_MIN_EFFECTIVE_TAX: float = 0.15    # effective tax < 15 % on a profitable year
ANOMALY_REV_GROWTH: float = 0.35           # |YoY revenue growth| > 35 % ...
ANOMALY_ASSET_DROP: float = 0.20           # ... paired with a >= 20 % drop in the fixed-asset / capital base
DEBT_JUMP_MULTIPLE: float = 3.0            # latest_debt > 3 x prior_debt ...
DEBT_JUMP_MIN_DELTA_CR: float = 500.0      # ... and delta_debt > 500 Cr  -> possible lease reclassification
TTM_MIN_QUARTERS: int = 4
PEER_FETCH_TIMEOUT_S: float = 15.0

# -- constants ------------------------------------------------------------------------------ #
INTERIM_MIN_DAYS: int = 45                 # a balance sheet this far past FY-end is not the FY-end column
INTERIM_MAX_DAYS: int = 340                # beyond this it is a new fiscal year, not an interim
# -- constants ------------------------------------------------------------------------------ #
BETA_DOWNLOAD_RETRIES: int = 3             # attempts per symbol (empty weekly history / transient Yahoo failures)
BETA_RETRY_BACKOFF_S: float = 0.4          # linear back-off between attempts (0.4 s, 0.8 s, ...)
ENRICHMENT_TIMEOUT_S: float = 12.0         # hard cap for the optional Yahoo interim-balance / industry lookup
INTERIM_TTM_TOLERANCE_DAYS: int = 20       # a quarterly balance sheet this close to the TTM end "matches" it
BANKING_LAYOUT_LABELS: frozenset[str] = frozenset(
    {"financing profit", "financing margin %", "deposits", "interest earned"})
TAG_SAMPLE: str = "[MANTIS SAMPLE FIXTURE]"
TAG_PEER_LIVE: str = "[YFINANCE LIVE PEERS]"


def sanitize_ticker(raw_ticker: Any) -> str:
    r"""Strip OS duplicate-download suffixes from a raw file stem / ticker (``"ITC (1)"`` -> ``"ITC"``).

    Browsers and file managers rename repeat downloads to ``"ITC (1).xlsx"``; the trailing ``" (n)"`` is not part of
    the symbol.  Implemented as ``re.sub(r'\s*\(\d+\)$', '', raw).strip()`` (applied until stable, so
    ``"ITC (1) (2)"`` also resolves to ``"ITC"``).  ``None`` / non-strings degrade to ``""``.
    """
    text = ("" if raw_ticker is None else str(raw_ticker)).strip()
    while True:
        cleaned = re.sub(r"\s*\(\d+\)$", "", text).strip()
        if cleaned == text.strip():
            return cleaned
        text = cleaned


class DataIngestionError(RuntimeError):
    """Raised when a source cannot provide the minimum data for a valuation."""


# --------------------------------------------------------------------------- #
# Data contract
# --------------------------------------------------------------------------- #
def _fy_number(label: str) -> int:
    """Return the 2-digit year of a label like 'FY25' (-> 25)."""
    match = re.fullmatch(r"FY(\d{2})", str(label))
    if not match:
        raise ValueError(f"Fiscal-year label must look like 'FY25', got {label!r}.")
    return int(match.group(1))


@dataclass(kw_only=True)
class CompanyFinancials:
    """Standardised company dataset (all money in INR Crores).

    Construct with KEYWORD arguments only.  Validation runs automatically.

    Attributes:
        ticker: Exchange symbol, e.g. "ITC.NS".
        company_name: Display name.
        sector: Sector label (feed to ``damodaran_data.get_sector_benchmarks``).
        currency: Always "INR Cr".
        data_source: "Yahoo Finance" or "Screener.in".
        current_price: Latest share price in INR.
        diluted_shares_cr: Diluted share count in Crores of shares.
        market_cap_cr: Market capitalisation in INR Cr.
        beta: Regression beta vs. the market (1.0 when unavailable).
        historical_years: Fiscal-year labels, oldest -> newest.
        historical_df: DataFrame indexed by ``historical_years`` with the 15
            ``REQUIRED_COLUMNS`` plus the ``OPTIONAL_COLUMNS`` ``dividends_paid`` and
            (v2.1) ``non_operating_investments`` (INR Cr).
        lineage: field/column name -> origin tag.
        warnings: Human-readable log of every gap, derivation and conversion.
        archetype: Auto-classified valuation archetype (see
            :func:`classify_archetype`); consumed by ``dcf_engine``'s router.
        preflight_flags: Pre-flight findings, each
            ``{"severity", "code", "message", "action_taken"}``.
        industry: Optional industry label (Yahoo ``industry`` / Screener META); the engine prefers it over
            ``sector`` when it resolves to a granular sub-sector.
        beta_source: ``"nse_regression_2y"`` | ``"bottom_up_fallback"`` | ``"user_override"`` (default for a
            manually supplied beta).
        beta_diagnostics: ``{n_obs, r_squared, reason, ...}`` of the regression attempt.
        non_operating_investments_cr: Latest non-operating investments (INR Cr); deducted from book invested
            capital and (by default) added back in the EV-to-equity bridge.
        estimated_minority_interest_cr: Estimated NCI market value (latest NCI profit x sector median P/E) when
            NCI leakage was detected and no minority interest is reported.  A review recommendation only.
        nci_leakage_years: Fiscal years with ``EBT - Tax - Net Income`` above the materiality guard.
        leases_imputed_zero: True when ``lease_liabilities`` is a 0.0 placeholder (not disclosed in the export).
        capex_anomaly_years: Years with revenue > 0 and capex <= 0 (demerger / disposal artifacts); excluded
            from the incremental sales-to-capital estimate.
        dso_days, dio_days, dpo_days: Latest-year working-capital days; ``working_capital_days_source`` maps each
            to ``"historical"`` or ``"sector_benchmark"``.
        quarterly_balance_sheet_available: True only when balances are quarter-aligned (stub-period valid).
    """

    ticker: str
    company_name: str
    sector: str
    currency: str = "INR Cr"
    data_source: str
    current_price: float
    diluted_shares_cr: float | None = None    #: falls back to basic_shares_cr (always a float after init)
    market_cap_cr: float
    beta: float
    historical_years: list[str]
    historical_df: pd.DataFrame
    lineage: dict[str, str] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    archetype: str = "standard_corporate"
    preflight_flags: list[dict] = field(default_factory=list)
    # --- v2.1 ----------------------------------------------------------------------------------- #
    industry: str = ""
    beta_source: str = "user_override"
    beta_diagnostics: dict = field(default_factory=dict)
    non_operating_investments_cr: float = 0.0
    estimated_minority_interest_cr: float = 0.0
    nci_leakage_years: list[str] = field(default_factory=list)
    leases_imputed_zero: bool = False
    capex_anomaly_years: list[str] = field(default_factory=list)
    dso_days: float | None = None
    dio_days: float | None = None
    dpo_days: float | None = None
    working_capital_days_source: dict[str, str] = field(default_factory=dict)
    quarterly_balance_sheet_available: bool = False
    # --- v3.0 ----------------------------------------------------------------------------------- #
    ttm_revenue_cr: float | None = None
    ttm_ebit_cr: float | None = None
    ttm_available: bool = False
    ttm_period_end: str | None = None
    # --: full TTM set so EBITDA / P/E / ICR / growth all run on the SAME trailing window ------------- #
    ttm_depreciation_cr: float | None = None
    ttm_ebitda_cr: float | None = None
    ttm_interest_cr: float | None = None
    ttm_net_income_cr: float | None = None
    ttm_prior_revenue_cr: float | None = None            # the four quarters ending one year before ttm_period_end
    latest_quarter_revenue_cr: float | None = None
    prior_year_quarter_revenue_cr: float | None = None   # the same fiscal quarter one year earlier
    cogs_pct_revenue: float | None = None                # latest-FY COGS / revenue (None when COGS is not disclosed)
    week_52_low: float | None = None
    week_52_high: float | None = None
    anomalous_history_years: list[str] = field(default_factory=list)
    anomaly_reasons: dict[str, list[str]] = field(default_factory=dict)
    net_fixed_assets: pd.Series | None = None
    # --: Ind AS 116 (latest FY) ----------------------------------------------------------- #
    total_borrowings_incl_leases_cr: float = 0.0
    lease_deducted_from_borrowings: bool = False
    lease_exceeds_borrowings: bool = False
    # --: latest balance sheet (interim kept outside historical_df) ------------------------ #
    latest_bs_date: str | None = None
    latest_bs_is_interim: bool = False
    fy_borrowings_cr: float | None = None
    latest_bs_borrowings_cr: float | None = None
    latest_bs_cash_cr: float | None = None
    latest_bs_investments_cr: float | None = None
    latest_bs_equity_cr: float | None = None
    latest_bs_lease_liabilities_cr: float | None = None
    latest_bs_minority_interest_cr: float | None = None
    # --: forensics, sector router --------------------------------------------------------- #
    receivables_series: dict[str, float] = field(default_factory=dict)
    dividends_paid_series: dict[str, float] = field(default_factory=dict)
    cfo_series: dict[str, float] = field(default_factory=dict)
    capex_series: dict[str, float] = field(default_factory=dict)
    debt_flow_series: dict[str, float] = field(default_factory=dict)
    minority_interest_pat_cr: float = 0.0
    minority_interest_bs_cr: float = 0.0
    has_banking_layout: bool = False
    # --: dilution bridge ------------------------------------------------------------------ #
    basic_shares_cr: float = 0.0
    esop_tsm_net_shares_cr: float = 0.0
    warrants_convertibles_cr: float = 0.0
    # --: balance-sheet labels (derived in __post_init__) and granular industry -------------- #
    balance_sheet_date: str | None = None          # ISO date of the balance sheet used in the EV-to-equity bridge
    balance_sheet_basis: str = ""                  # "H1 Interim (30 Sep 2026)" / "FY Annual (31 Mar 2026)"
    balance_sheet_source: str = ""                 # who supplied the interim column (empty for FY-end balances)
    industry_key: str = ""                         # canonical sector key, e.g. "Tobacco" (never blank after init)
    granular_industry: str = ""                    # cleaned source string, e.g. "Cigarettes & Tobacco Products"

    def __post_init__(self) -> None:
        if self.diluted_shares_cr is None:
            self.diluted_shares_cr = float(self.basic_shares_cr or 0.0)
        if not self.basic_shares_cr:
            self.basic_shares_cr = float(self.diluted_shares_cr)
        self._ensure_optional_columns()
        self._sync_non_operating_investments()
        if not self.leases_imputed_zero and "IMPUTED ZERO" in self.lineage.get("lease_liabilities", ""):
            self.leases_imputed_zero = True
        self.validate()
        if not self.minority_interest_bs_cr:
            self.minority_interest_bs_cr = max(float(self.historical_df["minority_interest"].iloc[-1]), 0.0)
        if not self.preflight_flags:
            # Manually constructed object (constructors below pass results in).
            self.archetype, self.preflight_flags = run_preflight(
                ticker=self.ticker, sector=self.sector, industry="",
                df=self.historical_df, lineage=self.lineage,
                diluted_shares_cr=self.diluted_shares_cr, market_cap_cr=self.market_cap_cr,
                current_price=self.current_price,
                explicit_archetype=(self.archetype if self.archetype != "standard_corporate" else None),
            )
        self._scan_anomalies()
        self._sync_balance_sheet_labels()
        self._sync_industry_labels()

    def _balance_sheet_label_pair(self, interim: bool) -> tuple[str, str]:
        """``(ISO date, display basis)`` of the balance sheet the bridge uses."""
        if interim and self.latest_bs_date:
            return format_balance_sheet_basis(self.latest_bs_date, True)
        try:
            fy_end = date(2000 + _fy_number(self.historical_years[-1]), 3, 31).isoformat()
        except (ValueError, IndexError):
            fy_end = self.latest_bs_date or ""
        return format_balance_sheet_basis(fy_end, False) if fy_end else ("", "FY Annual")

    def _sync_balance_sheet_labels(self) -> None:
        """Derive ``balance_sheet_date`` / ``balance_sheet_basis`` from the anchor the bridge will really use."""
        interim = bool(self.latest_bs_is_interim and None not in (
            self.latest_bs_borrowings_cr, self.latest_bs_cash_cr, self.latest_bs_investments_cr))
        self.balance_sheet_date, self.balance_sheet_basis = self._balance_sheet_label_pair(interim)
        if not interim:
            self.balance_sheet_source = ""
        elif not self.balance_sheet_source:
            self.balance_sheet_source = "Screener interim balance sheet" \
                if self.data_source == "Screener.in" else f"{self.data_source} interim balance sheet"

    def _sync_industry_labels(self) -> None:
        """Make ``industry_key`` / ``granular_industry`` (and ``industry``) non-blank on every construction path."""
        if not str(self.industry_key or "").strip():
            self.industry_key = resolve_sector_label(str(self.sector), str(self.industry or ""))
        if not str(self.granular_industry or "").strip():
            self.granular_industry = (str(self.industry or "").strip() or str(self.sector or "").strip()
                                      or self.industry_key)
        if not str(self.industry or "").strip():
            self.industry = self.granular_industry

    @property
    def minority_interest_cr(self) -> float:
        """Latest reported minority interest (INR Cr) from the balance sheet."""
        return float(self.historical_df["minority_interest"].iloc[-1])

    @property
    def annual_only_balance_sheet(self) -> bool:
        """True when balances are fiscal-year-end only (Screener.in, or no quarterly balance sheet)."""
        return self.data_source == "Screener.in" or not self.quarterly_balance_sheet_available

    def _scan_anomalies(self) -> None:
        """v3.0: detect distorted fiscal years; supplied lists / reasons are merged, never dropped."""
        try:
            years, reasons = detect_anomalous_years(
                self.historical_df, self.net_fixed_assets, financial=self.archetype == "financial_services")
        except Exception:  # noqa: BLE001 - an optional diagnostic must never block construction
            years, reasons = [], {}
        flagged = ({str(y) for y in years} | {str(y) for y in self.anomalous_history_years}
                   | {str(y) for y in self.capex_anomaly_years})
        merged: dict[str, list[str]] = {str(k): list(v) for k, v in reasons.items()}
        for key, items in self.anomaly_reasons.items():
            bucket = merged.setdefault(str(key), [])
            bucket.extend(r for r in items if r not in bucket)
        for year in self.capex_anomaly_years:
            bucket = merged.setdefault(str(year), [])
            if not any("CapEx" in r for r in bucket):
                bucket.append("CapEx <= 0 while revenue > 0")
        ordered = [str(y) for y in self.historical_df.index if str(y) in flagged]
        self.anomalous_history_years = ordered
        self.anomaly_reasons = {y: merged.get(y, []) for y in ordered}

    def valuation_balance_sheet(self) -> dict[str, Any]:
        """Valuation-date balances (INR Cr) for the EV-to-equity bridge; never alters ``historical_df``.

        ``anchor`` is ``"interim"`` only when an interim balance sheet exists AND its borrowings, cash and
        investments are all valid.  Otherwise every bridge item comes from the latest fiscal year, so dates are
        never mixed (a debt paydown funded from cash must not be counted without the lower cash).  Leases are
        netted from interim borrowings exactly once; an undisclosed interim lease carries the FY value forward.
        """
        last = self.historical_df.iloc[-1]
        lease = float(last["lease_liabilities"])
        if self.archetype == "financial_services":
            interim = bool(self.latest_bs_is_interim and self.latest_bs_equity_cr is not None
                           and float(self.latest_bs_equity_cr) > 0.0)
        else:
            interim = bool(self.latest_bs_is_interim and None not in (
                self.latest_bs_borrowings_cr, self.latest_bs_cash_cr, self.latest_bs_investments_cr))
        if interim:
            if self.latest_bs_lease_liabilities_cr is not None:
                lease = float(self.latest_bs_lease_liabilities_cr)
            if self.latest_bs_borrowings_cr is not None:
                combined = float(self.latest_bs_borrowings_cr)
                debt = max(0.0, combined - lease)
            else:
                debt = float(last["total_debt"])
                combined = debt + lease
            cash = (float(self.latest_bs_cash_cr) if self.latest_bs_cash_cr is not None
                    else float(last["cash_and_equivalents"]))
            investments = (float(self.latest_bs_investments_cr) if self.latest_bs_investments_cr is not None
                           else float(self.non_operating_investments_cr))
        else:
            debt = float(last["total_debt"])
            combined = debt + lease
            if self.lease_exceeds_borrowings:
                combined = float(self.total_borrowings_incl_leases_cr)
            cash, investments = float(last["cash_and_equivalents"]), float(self.non_operating_investments_cr)
        equity = self.latest_bs_equity_cr if interim else None
        minority = self.latest_bs_minority_interest_cr if interim else None
        label_date, label_basis = self._balance_sheet_label_pair(interim)
        return {
            "anchor": "interim" if interim else "fy_annual",
            "bs_date": self.latest_bs_date if interim else None,
            "balance_sheet_date": label_date,
            "balance_sheet_basis": label_basis,
            "fiscal_year": str(self.historical_years[-1]),
            "total_debt_cr": debt,
            "lease_liabilities_cr": lease,
            "total_borrowings_incl_leases_cr": combined,
            "cash_cr": cash,
            "investments_cr": investments,
            "equity_cr": float(last["total_equity"] if equity is None else equity),
            "minority_interest_cr": float(last["minority_interest"] if minority is None else minority),
        }

    def historical_capital_frame(self) -> pd.DataFrame:
        """Per-year dual invested capital + both ROIC definitions (see :func:`compute_dual_invested_capital`)."""
        return compute_dual_invested_capital(self.historical_df)

    def _ensure_optional_columns(self) -> None:
        """Add any omitted optional column (0.0, ``[IMPUTED ZERO]``) so older callers keep working."""
        for column in OPTIONAL_COLUMNS:
            if column not in self.historical_df.columns:
                self.historical_df = self.historical_df.copy()
                self.historical_df[column] = 0.0
                self.warnings.append(
                    f"{column}: column absent from supplied historical_df; imputed 0.0 INR Cr.")
            self.lineage.setdefault(column, TAG_IMPUTED_ZERO)

    def _sync_non_operating_investments(self) -> None:
        """Keep the scalar ``non_operating_investments_cr`` and the latest column value consistent."""
        scalar = float(self.non_operating_investments_cr or 0.0)
        latest = float(self.historical_df["non_operating_investments"].iloc[-1])
        if scalar > 0.0 and latest == 0.0:
            frame = self.historical_df.copy()
            frame.loc[frame.index[-1], "non_operating_investments"] = scalar
            self.historical_df = frame
        elif scalar == 0.0 and latest > 0.0:
            self.non_operating_investments_cr = latest

    def validate(self) -> None:
        """Raise ``ValueError`` if the dataset violates the contract."""
        missing = [c for c in REQUIRED_COLUMNS if c not in self.historical_df.columns]
        if missing:
            raise ValueError(f"historical_df is missing columns: {missing}")
        if list(self.historical_df.index) != list(self.historical_years):
            raise ValueError("historical_df index must equal historical_years.")
        numbers = [_fy_number(y) for y in self.historical_years]
        if numbers != sorted(set(numbers)):
            raise ValueError("historical_years must be unique and sorted oldest -> newest.")
        if self.historical_df[REQUIRED_COLUMNS].isna().any().any():
            raise ValueError("historical_df must not contain NaN values.")
        for col in POSITIVE_ONLY_COLUMNS:
            if (self.historical_df[col] < 0).any():
                raise ValueError(f"Column '{col}' must be a positive magnitude.")
        if self.historical_df["dividends_paid"].isna().any():
            raise ValueError("historical_df['dividends_paid'] must not contain NaN values.")
        absent = [k for k in [*SCALAR_LINEAGE_FIELDS, *ALL_COLUMNS] if k not in self.lineage]
        if absent:
            raise ValueError(f"lineage is missing keys: {absent}")
        if self.archetype not in ARCHETYPES:
            raise ValueError(f"archetype must be one of {ARCHETYPES}, got {self.archetype!r}.")
        if self.beta_source not in BETA_SOURCES:
            raise ValueError(f"beta_source must be one of {BETA_SOURCES}, got {self.beta_source!r}.")
        if float(self.non_operating_investments_cr) < 0 or float(self.estimated_minority_interest_cr) < 0:
            raise ValueError("non_operating_investments_cr and estimated_minority_interest_cr must be >= 0.")
        for name in ("dso_days", "dio_days", "dpo_days"):
            value = getattr(self, name)
            if value is not None and (not math.isfinite(float(value)) or float(value) < 0):
                raise ValueError(f"{name} must be a finite number >= 0 when provided.")
        for name in ("ttm_depreciation_cr", "ttm_ebitda_cr", "ttm_interest_cr", "ttm_net_income_cr",
                     "ttm_prior_revenue_cr", "latest_quarter_revenue_cr", "prior_year_quarter_revenue_cr",
                     "cogs_pct_revenue"):
            value = getattr(self, name)
            if value is not None and not math.isfinite(float(value)):
                raise ValueError(f"{name} must be a finite number or None.")
        for name in ("ttm_revenue_cr", "ttm_ebit_cr", "week_52_low", "week_52_high", "fy_borrowings_cr",
                     "latest_bs_borrowings_cr", "latest_bs_cash_cr", "latest_bs_investments_cr",
                     "latest_bs_equity_cr", "latest_bs_lease_liabilities_cr", "latest_bs_minority_interest_cr",
                     "total_borrowings_incl_leases_cr", "minority_interest_pat_cr", "minority_interest_bs_cr",
                     "basic_shares_cr", "esop_tsm_net_shares_cr", "warrants_convertibles_cr"):
            value = getattr(self, name)
            if value is not None and not math.isfinite(float(value)):
                raise ValueError(f"{name} must be a finite number or None.")


# --------------------------------------------------------------------------- #
# Shared helpers
# --------------------------------------------------------------------------- #
def _clamp_lookback(requested: int, warnings: list[str]) -> int:
    """Clamp the lookback window to [3, 10] years, logging any change."""
    value = int(requested)
    clamped = max(MIN_LOOKBACK_YEARS, min(MAX_LOOKBACK_YEARS, value))
    if clamped != value:
        warnings.append(
            f"lookback_years={value} outside [{MIN_LOOKBACK_YEARS}, {MAX_LOOKBACK_YEARS}]; "
            f"clamped to {clamped}."
        )
    return clamped


def _fy_label(timestamp: Any) -> str:
    """Map a fiscal period-end date to an Indian FY label (Mar-2025 -> 'FY25').

    Months Jan-Mar belong to the FY ending that calendar year; Apr-Dec roll
    into the next FY label.
    """
    ts = pd.Timestamp(timestamp)
    fy = ts.year if ts.month <= 3 else ts.year + 1
    return f"FY{fy % 100:02d}"


def _norm(text: Any) -> str:
    """Lower-case, whitespace-collapsed label; '' for NaN/None."""
    if text is None or (isinstance(text, float) and math.isnan(text)):
        return ""
    return re.sub(r"\s+", " ", str(text)).strip().lower()


def _safe_float(value: Any) -> float | None:
    """Convert to a finite float or return None."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _new_frames(years: list[str]) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Create the empty value frame (NaN) and the parallel lineage-tag frame."""
    index = pd.Index(years, name="fiscal_year")
    values = pd.DataFrame(np.nan, index=index, columns=REQUIRED_COLUMNS, dtype=float)
    tags = pd.DataFrame("", index=index, columns=REQUIRED_COLUMNS, dtype=object)
    return values, tags


def _fill_direct(
    values: pd.DataFrame, tags: pd.DataFrame, column: str,
    series: pd.Series | None, tag: str, warnings: list[str], description: str,
) -> None:
    """Fill still-empty cells of ``column`` from a source series (by year label)."""
    if series is None:
        warnings.append(f"{column}: source row not found ({description}).")
        return
    aligned = series.reindex(values.index)
    mask = values[column].isna() & aligned.notna()
    values.loc[mask, column] = aligned[mask].astype(float)
    tags.loc[mask, column] = tag


def _fill_derived(
    values: pd.DataFrame, tags: pd.DataFrame, column: str,
    candidate: pd.Series | None, warnings: list[str], description: str,
) -> None:
    """Fill still-empty cells with a derived series and log which years."""
    if candidate is None:
        return
    aligned = candidate.reindex(values.index)
    mask = values[column].isna() & aligned.notna()
    if not mask.any():
        return
    values.loc[mask, column] = aligned[mask].astype(float)
    tags.loc[mask, column] = TAG_DERIVED
    warnings.append(f"{column}: derived for {list(values.index[mask])} via {description}.")


def _impute_zero(values: pd.DataFrame, tags: pd.DataFrame, warnings: list[str]) -> None:
    """Replace any remaining NaN with 0.0, tagging and logging each gap."""
    for column in REQUIRED_COLUMNS:
        mask = values[column].isna()
        if mask.any():
            values.loc[mask, column] = 0.0
            tags.loc[mask, column] = TAG_IMPUTED_ZERO
            warnings.append(
                f"{column}: no data for {list(values.index[mask])}; imputed 0.0 INR Cr."
            )


def _enforce_positive(values: pd.DataFrame, warnings: list[str]) -> None:
    """Store capex / interest / depreciation as positive magnitudes."""
    for column in POSITIVE_ONLY_COLUMNS:
        if column not in values.columns:
            continue
        negative = values[column] < 0
        if negative.any():
            values.loc[negative, column] = values.loc[negative, column].abs()
            warnings.append(
                f"{column}: negative (cash-outflow) sign converted to positive magnitude "
                f"for {list(values.index[negative])}."
            )


def _combine_tags(tag_series: pd.Series) -> str:
    """Collapse per-year tags into one column tag (joined with '+' if mixed)."""
    unique = list(dict.fromkeys(t for t in tag_series if t))
    return "+".join(unique) if unique else TAG_IMPUTED_ZERO


def _lineage_from_tags(tags: pd.DataFrame) -> dict[str, str]:
    """Build {column: tag} for all 15 columns."""
    return {column: _combine_tags(tags[column]) for column in REQUIRED_COLUMNS}


def _net_leases_from_borrowings(values: pd.DataFrame, tags: pd.DataFrame, eligible: pd.Series,
                                warnings: list[str], source_label: str) -> dict[str, Any]:
    """Ind AS 116: turn lease-inclusive ``total_debt`` into debt ex-leases, in place and exactly once per year.

    ``eligible`` marks years whose ``total_debt`` came from a lease-inclusive row (Screener ``Borrowings`` /
    Yahoo ``Total Debt``).  Returns the latest-FY facts for the ``CompanyFinancials`` scalars.
    """
    combined = values["total_debt"].astype(float).copy()
    lease = values["lease_liabilities"].fillna(0.0).astype(float)
    mask = eligible & (lease > 0.0) & combined.notna()
    latest = values.index[-1]
    info: dict[str, Any] = {
        "total_borrowings_incl_leases_cr": 0.0, "lease_deducted_from_borrowings": False,
        "lease_exceeds_borrowings": False, "note": "",
        "fy_borrowings_cr": None if pd.isna(combined[latest]) else float(combined[latest])}
    if not mask.any():
        return info
    values.loc[mask, "total_debt"] = (combined[mask] - lease[mask]).clip(lower=0.0)
    tags.loc[mask, "total_debt"] = TAG_DERIVED
    exceeds = [str(y) for y in values.index[mask & (lease > combined)]]
    if bool(mask[latest]):
        info.update(total_borrowings_incl_leases_cr=float(combined[latest]), lease_deducted_from_borrowings=True,
                    lease_exceeds_borrowings=bool(lease[latest] > combined[latest]))
        info["note"] = (f"{latest}: lease {lease[latest]:,.0f} Cr netted from {source_label} "
                        f"{combined[latest]:,.0f} Cr; debt ex-leases {values.loc[latest, 'total_debt']:,.0f} Cr")
    else:
        info["note"] = f"leases netted from {source_label} for {list(values.index[mask])}"
    warnings.append(f"total_debt: Ind AS 116 leases netted from {source_label} for {list(values.index[mask])} "
                    f"(no double count). {info['note']}.")
    if exceeds:
        warnings.append(f"lease_liabilities: exceed {source_label} in {exceeds}; debt ex-leases floored at 0. "
                        "Verify that the source row really includes leases.")
    return info


def _lease_flags(info: dict) -> list[dict]:
    """Pre-flight records describing the lease netting."""
    if info["lease_exceeds_borrowings"]:
        return [_flag("WARN", "LEASE_EXCEEDS_BORROWINGS", info["note"] + ".",
                      "Debt ex-leases floored at 0; check the lease note and the borrowings definition.")]
    if info["lease_deducted_from_borrowings"]:
        return [_flag("INFO", "LEASES_NETTED_FROM_BORROWINGS", info["note"] + ".",
                      "total_debt + lease_liabilities equals the reported combined borrowings.")]
    return []


def _series_dict(series: pd.Series | None, years: Sequence[str], *, positive: bool = False) -> dict[str, float]:
    """``{FY label: value}`` of the reported years only (no imputation); ``{}`` when the row is absent."""
    if series is None:
        return {}
    out: dict[str, float] = {}
    for year in years:
        value = _safe_float(series.get(year))
        if value is not None:
            out[str(year)] = abs(value) if positive else value
    return out


def _net_debt_flow(direct: pd.Series | None, issued: pd.Series | None,
                   repaid: pd.Series | None) -> pd.Series | None:
    """Net borrowing cash flow (+ raised, - repaid): the net row, else issuance less repayment."""
    if direct is not None and direct.notna().any():
        return direct
    if issued is None and repaid is None:
        return None
    parts = [part.abs() * sign for part, sign in ((issued, 1.0), (repaid, -1.0)) if part is not None]
    return parts[0] if len(parts) == 1 else parts[0].add(parts[1], fill_value=0.0)


# --------------------------------------------------------------------------- #
# v2.1 helpers: invested capital, regression beta, optional balance series, NCI, capex guard, WC days
# --------------------------------------------------------------------------- #
def compute_invested_capital_series(df: pd.DataFrame) -> pd.Series:
    """Book invested capital per year = equity + debt + leases - cash - non-operating investments.

    Non-operating investments (Screener ``Investments``) are deducted so that neither historical ROIC nor the
    engine's base invested capital is inflated by assets that earn non-operating income.
    """
    non_op = df["non_operating_investments"] if "non_operating_investments" in df.columns else 0.0
    return (df["total_equity"] + df["total_debt"] + df["lease_liabilities"]
            - df["cash_and_equivalents"] - non_op).astype(float)


def compute_total_invested_capital_series(df: pd.DataFrame) -> pd.Series:
    """v3.0 (a) TOTAL invested capital per year = Debt + Leases + Equity (cash and investments NOT netted)."""
    return (df["total_equity"] + df["total_debt"] + df["lease_liabilities"]).astype(float)


def compute_operating_invested_capital_series(df: pd.DataFrame) -> pd.Series:
    """v3.0 (b) OPERATING invested capital = Debt + Leases + Equity - Cash - Non-operating investments."""
    return compute_invested_capital_series(df)


def compute_dual_invested_capital(df: pd.DataFrame, tax_rate: float | None = None) -> pd.DataFrame:
    """Dual historical invested capital so both ROIC definitions reconcile in the Historical Data view.

    Columns (index = fiscal year): ``total_invested_capital``, ``operating_invested_capital``, ``nopat`` (EBIT x
    (1 - t) with ``t`` the year's effective tax clipped to [0, 0.40] when EBT > 0, else the marginal rate) and
    ``roic_total`` / ``roic_operating`` = NOPAT / BEGINNING-of-year capital (NaN for the first year or when the
    opening capital is not positive).
    """
    marginal = float(INDIA_MACRO_DEFAULTS["marginal_corporate_tax_rate"]) if tax_rate is None else float(tax_rate)
    ebt = df["ebt"].astype(float)
    eff = (df["tax_expense"].astype(float) / ebt.where(ebt > 0.0)).clip(0.0, 0.40).fillna(marginal)
    nopat = df["ebit"].astype(float) * (1.0 - eff)
    total = compute_total_invested_capital_series(df)
    operating = compute_operating_invested_capital_series(df)
    out = pd.DataFrame({"total_invested_capital": total, "operating_invested_capital": operating,
                        "nopat": nopat}, index=df.index)
    for label, series in (("roic_total", total), ("roic_operating", operating)):
        opening = series.shift(1)
        out[label] = (nopat / opening.where(opening > 0.0)).astype(float)
    return out


def detect_anomalous_years(df: pd.DataFrame, net_fixed_assets: pd.Series | None = None, *,
                           financial: bool = False) -> tuple[list[str], dict[str, list[str]]]:
    """Detect distorted fiscal years (demergers, disposals, one-off gains, tax holidays).

    A year is anomalous when ANY of these holds (all ratios universal; no company-specific rule):
        1. ``CapEx <= 0`` while ``Revenue > 0``;
        2. ``EBT > 1.30 x EBIT`` with ``EBIT > 0`` (non-operating gain inflates profit);
        3. effective tax ``Tax / EBT < 15 %`` on a profitable year (``EBT > 0``);
        4. ``|YoY revenue growth| > 35 %`` paired with a sharp (>= 20 %) drop in net fixed assets
           (``net_fixed_assets`` when supplied, else the operating invested-capital base as a proxy).

    Financial-services balance sheets are not diagnosed (EBIT / capex semantics differ): returns ``([], {})``.

    Returns:
        ``(years oldest -> newest, {year: [reasons]})``.
    """
    if financial or df is None or df.empty:
        return [], {}
    reasons: dict[str, list[str]] = {}

    def add(year: Any, text: str) -> None:
        reasons.setdefault(str(year), []).append(text)

    revenue, ebit = df["revenue"].astype(float), df["ebit"].astype(float)
    ebt, tax, capex = df["ebt"].astype(float), df["tax_expense"].astype(float), df["capex"].astype(float)
    growth = revenue.pct_change()
    base = (net_fixed_assets.reindex(df.index).astype(float) if net_fixed_assets is not None
            else compute_operating_invested_capital_series(df))
    base_change = base.pct_change()
    for year in df.index:
        if revenue[year] > 0.0 and capex[year] <= 0.0:
            add(year, f"CapEx <= 0 ({capex[year]:,.0f} Cr) while revenue > 0")
        if ebit[year] > 0.0 and ebt[year] > ANOMALY_EBT_TO_EBIT * ebit[year]:
            add(year, f"EBT {ebt[year]:,.0f} Cr > {ANOMALY_EBT_TO_EBIT:.2f} x EBIT {ebit[year]:,.0f} Cr "
                      "(non-operating income distorts the year)")
        if ebt[year] > 0.0 and (tax[year] / ebt[year]) < ANOMALY_MIN_EFFECTIVE_TAX:
            add(year, f"effective tax {tax[year] / ebt[year]:.1%} < {ANOMALY_MIN_EFFECTIVE_TAX:.0%} on a profitable year")
        g, drop = growth.get(year, np.nan), base_change.get(year, np.nan)
        if (np.isfinite(g) and np.isfinite(drop) and abs(g) > ANOMALY_REV_GROWTH and drop <= -ANOMALY_ASSET_DROP):
            add(year, f"revenue {g:+.0%} YoY with a {drop:.0%} drop in the fixed-asset / capital base (demerger pattern)")
    years = [str(y) for y in df.index if str(y) in reasons]
    return years, {y: reasons[y] for y in years}


def _build_balance_series(index: pd.Index, direct: pd.Series | None, source_tag: str,
                          warnings: list[str], name: str) -> tuple[pd.Series, str]:
    """Positive-magnitude balance-sheet series aligned to ``index`` (0.0 + ``[IMPUTED ZERO]`` where absent)."""
    out = pd.Series(np.nan, index=index, dtype=float)
    tags = pd.Series("", index=index, dtype=object)
    if direct is not None:
        aligned = direct.reindex(index).abs()
        mask = aligned.notna()
        out[mask] = aligned[mask]
        tags[mask] = source_tag
    gaps = out.isna()
    if gaps.any():
        out[gaps] = 0.0
        tags[gaps] = TAG_IMPUTED_ZERO
        warnings.append(f"{name}: no data for {list(index[gaps])}; set to 0.0 INR Cr.")
    return out, _combine_tags(tags)


def _weekly_close(series: Any) -> pd.Series:
    """Clean weekly adjusted-close series: tz-naive, de-duplicated, sorted, positive, W-FRI bins."""
    s = pd.Series(series).dropna().astype(float)
    s = s[s > 0.0]
    index = pd.DatetimeIndex(pd.to_datetime(s.index))
    if index.tz is not None:
        index = index.tz_localize(None)
    s.index = index
    s = s[~s.index.duplicated(keep="last")].sort_index()
    return s.resample("W-FRI").last().dropna()


def compute_blume_adjusted_beta(raw_beta: float) -> float:
    """Blume-adjusted beta: ``2/3 x raw + 1/3`` (mean reversion of the raw regression beta toward 1.0).

    Non-finite input returns NaN.  Example: raw 1.5 -> 1.3333; raw 0.6 -> 0.7333.
    """
    try:
        raw = float(raw_beta)
    except (TypeError, ValueError):
        return _NAN_F
    if not math.isfinite(raw):
        return _NAN_F
    return BLUME_RAW_WEIGHT * raw + BLUME_MARKET_WEIGHT


def _t_critical_95(dof: int) -> float:
    """Two-sided 95 % Student-t critical value (Cornish-Fisher expansion of the normal quantile; no SciPy)."""
    if dof <= 0:
        return _NAN_F
    z = 1.959963984540054
    return float(z + (z ** 3 + z) / (4.0 * dof) + (5.0 * z ** 5 + 16.0 * z ** 3 + 3.0 * z) / (96.0 * dof ** 2))


def _empty_beta_stats() -> dict:
    return {"beta": _NAN_F, "raw_regression_beta": _NAN_F, "blume_adjusted_beta": _NAN_F, "n_obs": 0,
            "r_squared": _NAN_F, "market_variance": _NAN_F, "std_error": _NAN_F, "ci_95_low": _NAN_F,
            "ci_95_high": _NAN_F, "std_error_blume": _NAN_F, "ci_95_low_blume": _NAN_F,
            "ci_95_high_blume": _NAN_F, "benchmark_ticker": None, "ok": False, "reason": ""}


def compute_regression_beta(stock_close: Any, market_close: Any, *,
                            min_observations: int = BETA_MIN_OBSERVATIONS,
                            max_weeks: int = BETA_LOOKBACK_WEEKS,
                            benchmark: str = BETA_MARKET_SYMBOL) -> dict:
    """OLS regression beta from weekly adjusted closes:  beta = Cov(R_i, R_m) / Var(R_m), with full diagnostics.

    Both price series are put on a common weekly (Friday) grid, inner-joined, converted to simple weekly
    returns and truncated to the latest ``max_weeks`` (2 years).  Sample (ddof = 1) covariance / variance.
    v3.0: the residual standard error of the slope, its two-sided 95 % confidence interval (Student-t, n - 2 degrees
    of freedom) and R^2 are reported alongside the Blume-adjusted beta.

    Returns:
        ``{"beta", "raw_regression_beta", "blume_adjusted_beta", "n_obs", "r_squared", "market_variance",
        "std_error", "ci_95_low", "ci_95_high", "std_error_blume", "ci_95_low_blume", "ci_95_high_blume",
        "benchmark_ticker", "ok", "reason"}``.  ``beta`` / ``raw_regression_beta`` is the raw OLS slope and
        ``blume_adjusted_beta`` its Blume shrinkage ``2/3 x raw + 1/3``; ``std_error`` / ``ci_95_*`` describe the RAW
        slope and ``*_blume`` the same quantities after the (linear) Blume transform.  ``ok`` is False (all numbers
        NaN) when fewer than ``min_observations`` overlapping returns exist, ``Var(R_m) <= 1e-12`` or the
        statistics are not finite.  Never raises.
    """
    out = _empty_beta_stats()
    try:
        joined = pd.concat([_weekly_close(stock_close).rename("stock"),
                            _weekly_close(market_close).rename("market")], axis=1, join="inner").dropna()
        returns = joined.tail(int(max_weeks) + 1).pct_change().dropna()
    except Exception as exc:  # noqa: BLE001 - malformed input must degrade, never crash
        out["reason"] = f"price series could not be aligned ({type(exc).__name__})"
        return out
    n = int(len(returns))
    out["n_obs"] = n
    if n < int(min_observations):
        out["reason"] = f"only {n} overlapping weekly observations (< {int(min_observations)} required)"
        return out
    r_i, r_m = returns["stock"].to_numpy(dtype=float), returns["market"].to_numpy(dtype=float)
    var_m = float(np.var(r_m, ddof=1))
    out["market_variance"] = var_m
    if not math.isfinite(var_m) or var_m <= BETA_MIN_MARKET_VARIANCE:
        out["reason"] = f"market return variance {var_m:.3e} <= {BETA_MIN_MARKET_VARIANCE:.0e}"
        return out
    cov = float(np.cov(r_i, r_m, ddof=1)[0, 1])
    beta = cov / var_m
    var_i = float(np.var(r_i, ddof=1))
    r2 = (cov * cov) / (var_i * var_m) if var_i > 0.0 else 0.0
    sxx = float(np.sum((r_m - r_m.mean()) ** 2))
    alpha = float(r_i.mean() - beta * r_m.mean())
    residuals = r_i - alpha - beta * r_m
    dof = n - 2
    se = float(math.sqrt(max(float(np.sum(residuals ** 2)) / dof, 0.0) / sxx)) if dof > 0 and sxx > 0.0 else _NAN_F
    if not (math.isfinite(beta) and math.isfinite(r2) and math.isfinite(se)):
        out["reason"] = "regression statistics are not finite"
        return out
    t_crit = _t_critical_95(dof)
    lo, hi = beta - t_crit * se, beta + t_crit * se
    out.update({
        "beta": float(beta), "raw_regression_beta": float(beta),
        "blume_adjusted_beta": compute_blume_adjusted_beta(float(beta)),
        "r_squared": float(min(max(r2, 0.0), 1.0)), "std_error": se, "ci_95_low": float(lo), "ci_95_high": float(hi),
        "std_error_blume": BLUME_RAW_WEIGHT * se,
        "ci_95_low_blume": compute_blume_adjusted_beta(float(lo)),
        "ci_95_high_blume": compute_blume_adjusted_beta(float(hi)),
        "benchmark_ticker": str(benchmark), "ok": True,
        "reason": f"Cov/Var over {n} weekly returns vs {benchmark}"})
    return out


_NAN_F: float = float("nan")


def _download_weekly_adjclose(symbol: str) -> pd.Series:
    """Download 2 years of weekly adjusted closes for ``symbol`` from Yahoo Finance (network; may raise)."""
    import yfinance as yf  # lazy: the module must import (and tests must run) without it

    history = yf.Ticker(symbol).history(period="2y", interval="1wk", auto_adjust=True,
                                        timeout=BETA_DOWNLOAD_TIMEOUT_S)
    if history is None or getattr(history, "empty", True) or "Close" not in history:
        raise ValueError(f"no weekly price history returned for {symbol}")
    return history["Close"]


def _download_with_retry(fetch: Any, symbol: str, timeout_s: float, retries: int,
                         backoff_s: float) -> tuple[Any, int, str]:
    """``(series, attempts, reason)``: retry an empty / failed weekly download; ``series`` is None on failure.

    A missing ``yfinance`` install (ImportError) is not retried.  Every attempt runs under its own hard timeout.
    """
    attempts, reason = 0, ""
    for attempt in range(1, max(int(retries), 1) + 1):
        attempts = attempt
        try:
            series = _call_with_timeout(lambda: fetch(symbol), timeout_s)
            if series is None or getattr(series, "empty", False) or len(series) == 0:
                raise ValueError(f"no weekly price history returned for {symbol}")
            return series, attempts, ""
        except ImportError as exc:
            return None, attempts, f"download failed ({type(exc).__name__}: {str(exc)[:120]})"
        except BaseException as exc:  # noqa: BLE001 - offline / SSL / rate limit / timeout / empty history
            reason = f"download failed ({type(exc).__name__}: {str(exc)[:120]})"
            if attempt < int(retries) and backoff_s > 0.0:
                time.sleep(backoff_s * attempt)
    return None, attempts, reason


def fetch_regression_beta(symbol: str, *, downloader: Any = None,
                          timeout_s: float = BETA_DOWNLOAD_TIMEOUT_S,
                          benchmarks: Sequence[str] = BETA_BENCHMARKS,
                          retries: int = BETA_DOWNLOAD_RETRIES,
                          retry_backoff_s: float = BETA_RETRY_BACKOFF_S,
                          bo_fallback: bool = True) -> dict:
    """2-year weekly regression beta of ``symbol`` against the Nifty 500 (``^CRSLDX``), falling back to ``^NSEI``.

    ``downloader(symbol) -> pd.Series`` of weekly adjusted closes defaults to the Yahoo download; it is
    injectable so the whole path can be exercised offline.  The stock download and EACH benchmark download run under
    their own hard ``timeout_s`` wall-clock cap, and every failure mode (no ``yfinance``, offline, SSL-blocked,
    rate-limited, empty / short / constant series, non-positive beta) returns ``ok=False`` with a ``reason`` instead
    of raising.  The benchmarks are tried in order; the first usable (``ok`` and beta > 0) regression wins.

: an EMPTY or failed weekly download is retried (``retries`` attempts with a linear back-off), and when a
    ``.NS`` symbol still yields no usable regression the ``.BO`` listing of the same company is tried
    (``bo_fallback``; ``bo_fallback_used`` / ``ticker_used`` / ``download_attempts`` report what happened) so beta
    downloads no longer fail silently on a thin or empty NSE weekly history.

    Returns:
        ``{"beta", "raw_regression_beta", "blume_adjusted_beta", "n_obs", "r_squared", "std_error", "ci_95_low",
        "ci_95_high", "std_error_blume", "ci_95_low_blume", "ci_95_high_blume", "benchmark_ticker",
        "benchmark_fallback_used", "benchmark_attempts", "market_variance", "ok", "reason", "source",
        "ticker_used", "bo_fallback_used", "download_attempts"}`` where ``source`` is ``"nse_regression_2y"`` on
        success and ``"bottom_up_fallback"`` otherwise (the caller must then use the sector bottom-up beta -- never a
        silent 1.0).  On success the market beta to use is ``blume_adjusted_beta`` (``beta`` stays the raw slope).
    """
    fetch = downloader or _download_weekly_adjclose
    bench_list = [str(b) for b in benchmarks] or [BETA_FALLBACK_SYMBOL]
    candidates = [str(symbol)]
    if bo_fallback and str(symbol).upper().endswith(".NS"):
        candidates.append(str(symbol)[:-3] + ".BO")
    benchmark_cache: dict[str, tuple[Any, int, str]] = {}
    all_attempts: list[dict] = []
    reasons: list[str] = []
    download_attempts: dict[str, int] = {}
    final = _empty_beta_stats()
    final.update(source="bottom_up_fallback", benchmark_fallback_used=False, benchmark_attempts=all_attempts,
                 ticker_used=None, bo_fallback_used=False, download_attempts=download_attempts)

    for position, candidate in enumerate(candidates):
        stock, n_tries, stock_reason = _download_with_retry(fetch, candidate, timeout_s, retries, retry_backoff_s)
        download_attempts[candidate] = n_tries
        if stock is None:
            reasons.append(stock_reason)
            continue
        attempts: list[dict] = []
        chosen: dict | None = None
        last_trial = _empty_beta_stats()
        for rank, bench in enumerate(bench_list):
            try:
                if bench not in benchmark_cache:
                    benchmark_cache[bench] = _download_with_retry(fetch, bench, timeout_s, retries, retry_backoff_s)
                market, _, market_reason = benchmark_cache[bench]
                if market is None:
                    raise RuntimeError(market_reason)
                trial = compute_regression_beta(stock, market, benchmark=bench)
            except BaseException as exc:  # noqa: BLE001
                trial = _empty_beta_stats()
                trial["reason"] = (str(exc) if str(exc).startswith("download failed")
                                   else f"download failed ({type(exc).__name__}: {str(exc)[:120]})")
            if trial["ok"] and not trial["beta"] > 0.0:
                trial.update(ok=False, reason=f"non-positive regression beta ({trial['beta']:.3f})")
            attempts.append({"benchmark": bench, "ok": bool(trial["ok"]), "reason": str(trial["reason"]),
                             "n_obs": int(trial["n_obs"])})
            if trial["ok"]:
                chosen = trial
                chosen["benchmark_fallback_used"] = rank > 0
                break
            last_trial = trial
        all_attempts.extend(attempts)
        if chosen is not None:
            chosen.update(source="nse_regression_2y", benchmark_attempts=all_attempts, ticker_used=candidate,
                          bo_fallback_used=position > 0, download_attempts=download_attempts)
            if position > 0:
                chosen["reason"] = (f"{chosen['reason']} [{candidate} used: {candidates[0]} returned no usable "
                                    f"weekly history]")
            return chosen
        reasons.append(attempts[0]["reason"] if len(attempts) == 1 else
                       "; ".join(f"{a['benchmark']}: {a['reason']}" for a in attempts))
        final = {**last_trial, **{k: final[k] for k in ("source", "benchmark_fallback_used", "benchmark_attempts",
                                                        "ticker_used", "bo_fallback_used", "download_attempts")}}
    final["reason"] = reasons[0] if len(reasons) == 1 else "; ".join(
        f"{c}: {r}" for c, r in zip(candidates, reasons)) if reasons else final.get("reason", "")
    final.update(ok=False, source="bottom_up_fallback", benchmark_ticker=None, benchmark_fallback_used=False,
                 benchmark_attempts=all_attempts, ticker_used=None, bo_fallback_used=False,
                 download_attempts=download_attempts)
    return final


def compute_bottom_up_beta(sector: str, industry: str, debt_cr: float, market_cap_cr: float,
                           tax_rate: float | None = None) -> dict:
    """Sector (sub-sector) unlevered beta re-levered with Hamada: beta_L = beta_U x (1 + (1 - t) x D/E).

    Banks / NBFCs are not re-levered (debt is their raw material).  Returns ``{"beta", "unlevered_beta",
    "sector"}``.
    """
    label = resolve_sector_label(sector, industry)
    unlevered = float(get_sector_benchmarks(label)["unlevered_beta"])
    tax = float(INDIA_MACRO_DEFAULTS["marginal_corporate_tax_rate"]) if tax_rate is None else float(tax_rate)
    if label == "Banking/NBFC" or market_cap_cr <= 0:
        levered = unlevered
    else:
        levered = unlevered * (1.0 + (1.0 - tax) * max(float(debt_cr), 0.0) / float(market_cap_cr))
    return {"beta": float(levered), "unlevered_beta": unlevered, "sector": label}


def _resolve_beta(*, symbol: str, sector: str, industry: str, df: pd.DataFrame, market_cap_cr: float,
                  user_beta: float | None, fetch: bool, downloader: Any,
                  warnings: list[str]) -> tuple[float, str, str, dict]:
    """Pick the beta: user value (> 0) > Blume-adjusted 2-year NSE regression > bottom-up sector beta.

    ``user_beta`` of ``None`` / ``0.0`` means *auto* (v2.2): it never hijacks the regression or bottom-up beta, so a
    UI default can no longer masquerade as a ``user_override`` of 1.00x.  The regression beta used is the
    Blume-adjusted ``2/3 x raw + 1/3``; both values are recorded in ``diagnostics``
    (``raw_regression_beta`` / ``blume_adjusted_beta``).  Never a silent 1.0.

    Returns ``(beta, beta_source, lineage_tag, diagnostics)``.
    """
    user = _safe_float(user_beta)
    if user is not None and user > 0.0:
        return float(user), "user_override", TAG_USER_INPUT, {
            **_empty_beta_stats(), "reason": "caller-supplied beta", "ok": True}
    diagnostics: dict[str, Any] = {}
    base = _valid_nse_symbol(symbol)
    if not fetch:
        reason = "regression disabled by caller (fetch_beta=False)"
    elif base is None:
        reason = f"'{symbol}' is not a valid NSE symbol for the ^NSEI regression"
    else:
        diagnostics = fetch_regression_beta(f"{base}.NS", downloader=downloader)
        if diagnostics["ok"]:
            raw = float(diagnostics["raw_regression_beta"])
            blume = float(diagnostics["blume_adjusted_beta"])
            bench_used = diagnostics.get("benchmark_ticker") or BETA_MARKET_SYMBOL
            note = (f" (the {BETA_PRIMARY_SYMBOL} series was unavailable)"
                    if diagnostics.get("benchmark_fallback_used") else "")
            used_symbol = diagnostics.get("ticker_used") or f"{base}.NS"
            if diagnostics.get("bo_fallback_used"):
                note += f" ({base}.NS returned no usable weekly history; the .BO listing {used_symbol} was used)"
            warnings.append(
                f"beta: raw 2-year weekly regression beta {raw:.3f} of {used_symbol} vs {bench_used}{note} "
                f"({diagnostics['n_obs']} observations, R^2 {diagnostics['r_squared']:.2f}, SE "
                f"{diagnostics['std_error']:.3f}, 95% CI {diagnostics['ci_95_low']:.2f}-{diagnostics['ci_95_high']:.2f}); "
                f"Blume-adjusted (2/3 x raw + 1/3) = {blume:.3f} is used as the market beta.")
            return blume, "nse_regression_2y", TAG_BETA_REGRESSION, diagnostics
        reason = str(diagnostics["reason"])
    last = df.iloc[-1]
    bottom_up = compute_bottom_up_beta(sector, industry, float(last["total_debt"] + last["lease_liabilities"]),
                                       float(market_cap_cr))
    warnings.append(
        f"beta: 2-year NSE regression unavailable ({reason}); using the {bottom_up['sector']} bottom-up beta "
        f"{bottom_up['beta']:.3f} (unlevered {bottom_up['unlevered_beta']:.2f}, re-levered at the latest D/E). "
        "beta_source = 'bottom_up_fallback'; this is NOT a silent 1.0.")
    diagnostics = {**_empty_beta_stats(), **diagnostics, "ok": False, "reason": reason,
                   "unlevered_beta": bottom_up["unlevered_beta"], "bottom_up_sector": bottom_up["sector"]}
    return bottom_up["beta"], "bottom_up_fallback", TAG_BETA_BOTTOM_UP, diagnostics


def _detect_nci_leakage(df: pd.DataFrame, sector_label: str, warnings: list[str]) -> dict:
    """Programmatic minority-interest detector (only when no minority interest is reported).

    Leakage_t = EBT_t - Tax_t - NetIncome_t.  When it exceeds the materiality guard (0.5 % of |net income|) in
    >= 3 historical years, NCI is suspected and its market value is ESTIMATED as
    ``latest NCI profit x sector median P/E`` (the midpoint of the sector's P/E band).  The estimate is a
    recommendation for human review; it is never written into ``minority_interest``.  v2.2: ``dcf_engine`` deducts
    it in the EV-to-equity bridge by default (``DCFAssumptions.auto_estimate_nci``) and tags it
    ``TAG_ESTIMATED_NCI``.
    """
    out: dict[str, Any] = {"estimated_minority_interest_cr": 0.0, "leak_years": [], "latest_nci_profit_cr": 0.0,
                           "pe_used": _NAN_F, "detected": False}
    if float(df["minority_interest"].iloc[-1]) > 0.0:
        return out
    leak = (df["ebt"] - df["tax_expense"] - df["net_income"]).astype(float)
    guard = (NCI_LEAK_MIN_PCT_OF_NI * df["net_income"].abs()).clip(lower=1e-9)
    years = [y for y in df.index if float(leak[y]) > float(guard[y])]
    if len(years) < NCI_MIN_LEAK_YEARS:
        return out
    low, high = get_sector_multiples(sector_label)["pe_range"]
    pe = 0.5 * (float(low) + float(high))
    latest_profit = float(leak[years[-1]])
    estimate = latest_profit * pe
    out.update({"estimated_minority_interest_cr": estimate, "leak_years": years,
                "latest_nci_profit_cr": latest_profit, "pe_used": pe, "detected": True})
    warnings.append(
        f"minority_interest: none reported, but EBT - Tax - Net Income > 0 in {len(years)} years {years} "
        f"(latest {years[-1]}: {latest_profit:,.1f} INR Cr). Estimated NCI value = {latest_profit:,.1f} x sector "
        f"median P/E {pe:.1f} = {estimate:,.0f} INR Cr {TAG_ESTIMATED_NCI}; deducted in the equity bridge by "
        "default (auto_estimate_nci) unless a manual override is set.")
    return out


def _capex_anomaly_years(values: pd.DataFrame, tags: pd.DataFrame, warnings: list[str]) -> list[str]:
    """Years with revenue > 0 and capex <= 0 (demerger / disposal artifacts of derived capex)."""
    mask = (values["revenue"] > 0.0) & (values["capex"] <= 0.0)
    years = [str(y) for y in values.index[mask]]
    if years:
        sources = sorted({str(tags.loc[y, "capex"]) for y in years})
        warnings.append(
            f"capex: <= 0 in {years} while revenue > 0 (source {sources}); typical of demergers / asset disposals "
            "on the change-in-Net-Block derivation. These years are excluded from the incremental "
            "sales-to-capital estimate.")
    return years


def _compute_working_capital_days(*, index: pd.Index, revenue: pd.Series, receivables: pd.Series | None,
                                  inventory: pd.Series | None, payables: pd.Series | None,
                                  cogs: pd.Series | None, sector_label: str,
                                  warnings: list[str]) -> tuple[dict[str, float], dict[str, str]]:
    """Latest-year DSO / DIO / DPO from the balance sheet; the sector benchmark only for a missing row.

        DSO = Receivables / Revenue x 365
        DIO = Inventory / COGS x 365      (Revenue when no COGS proxy is available)
        DPO = Accounts Payable / COGS x 365 (Revenue when no COGS proxy is available)

    Each component is resolved independently, so a missing payables row never zeroes DIO / DPO or collapses
    working capital into DSO.  Days are clamped to [0, 730].

    Returns:
        ``(values, sources)`` with keys ``dso_days, dio_days, dpo_days``; sources are ``"historical"`` or
        ``"sector_benchmark"``.
    """
    bench = get_sector_benchmarks(sector_label)
    rev = revenue.reindex(index).astype(float)
    cost = rev.copy()
    if cogs is not None:
        aligned_cogs = cogs.reindex(index).astype(float)
        cost = aligned_cogs.where(aligned_cogs > 0.0, rev)

    def latest_days(balance: pd.Series | None, denominator: pd.Series) -> float | None:
        if balance is None:
            return None
        days = balance.reindex(index).astype(float) / denominator.where(denominator > 0.0) * 365.0
        days = days[np.isfinite(days) & (days >= 0.0)]
        return None if days.empty else float(min(days.iloc[-1], WC_DAYS_MAX))

    measured = {"dso_days": latest_days(receivables, rev), "dio_days": latest_days(inventory, cost),
                "dpo_days": latest_days(payables, cost)}
    values: dict[str, float] = {}
    sources: dict[str, str] = {}
    for key, value in measured.items():
        if value is None:
            values[key], sources[key] = float(bench[key]), "sector_benchmark"
        else:
            values[key], sources[key] = value, "historical"
    fallback = [k for k, v in sources.items() if v == "sector_benchmark"]
    warnings.append(
        f"working capital days: DSO {values['dso_days']:.1f}, DIO {values['dio_days']:.1f}, DPO "
        f"{values['dpo_days']:.1f} (latest FY {index[-1]})"
        + (f"; {fallback} taken from the {bench['sector']} sector benchmark because the row is not disclosed."
           if fallback else "; all three measured from the balance sheet."))
    return values, sources


def _ingestion_flags_v21(*, archetype: str, capex_years: list[str], nci: dict, leases_imputed_zero: bool,
                         beta_source: str, beta_diagnostics: dict, source_name: str) -> list[dict]:
    """Structured v2.1 ingestion flags (appended to ``preflight_flags``)."""
    financial = archetype == "financial_services"
    flags: list[dict] = []
    if capex_years:
        flags.append(_flag(
            "INFO" if financial else "WARN", "CAPEX_NONPOSITIVE_ANOMALY",
            f"CapEx <= 0 in {capex_years} although revenue > 0 (demerger / disposal artifact of derived capex).",
            "Those years are excluded from the incremental sales-to-capital estimate; verify capex in the "
            "Annual Report cash-flow statement."))
    if nci["detected"]:
        flags.append(_flag(
            "WARN", "NCI_PROFIT_LEAKAGE",
            f"EBT - Tax - Net Income > 0 in {len(nci['leak_years'])} years {nci['leak_years']} with no minority "
            f"interest reported; estimated NCI value {nci['estimated_minority_interest_cr']:,.0f} INR Cr "
            f"({nci['latest_nci_profit_cr']:,.1f} x P/E {nci['pe_used']:.1f}).",
            "Stored as estimated_minority_interest_cr and deducted in the EV-to-equity bridge by default "
            f"(auto_estimate_nci = True, tagged {TAG_ESTIMATED_NCI}); the balance-sheet minority interest "
            "is left untouched. Verify the NCI line in the filing."))
    if leases_imputed_zero and not financial:
        screener = source_name == "Screener.in"
        flags.append(_flag(
            "WARN", "LEASES_IMPUTED_ZERO",
            f"Lease liabilities are not disclosed in the {source_name} export; kept at 0.0 INR Cr.",
            "Any Ind AS 116 liability is already inside Borrowings, so it is still deducted once; check the "
            "Annual Report only to show the split." if screener else
            "Verify the Ind AS 116 lease liability in the Annual Report before relying on EV."))
    if beta_source == "bottom_up_fallback":
        flags.append(_flag(
            "WARN", "BETA_BOTTOM_UP_FALLBACK",
            f"2-year NSE regression beta unavailable ({beta_diagnostics.get('reason', 'unknown reason')}).",
            "Sector bottom-up beta used (beta_source = 'bottom_up_fallback'); never a silent 1.0."))
    return flags


# --------------------------------------------------------------------------- #
# Dividends (positive magnitude, INR Cr)
# --------------------------------------------------------------------------- #
def _build_dividends(
    index: pd.Index, direct: pd.Series | None, payout_ratio: float | None,
    net_income: pd.Series, source_tag: str, warnings: list[str],
) -> tuple[pd.Series, str]:
    """Build the ``dividends_paid`` column and its lineage tag.

    Priority per year: (1) the source's reported dividend row (absolute value),
    (2) LATEST year only: ``payout_ratio x net_income`` tagged ``[DERIVED]``,
    (3) ``0.0`` tagged ``[IMPUTED ZERO]``.  Every derivation / imputation is
    logged in ``warnings``.

    Returns:
        ``(series on index, combined lineage tag)``.
    """
    out = pd.Series(np.nan, index=index, dtype=float)
    tags = pd.Series("", index=index, dtype=object)
    if direct is not None:
        aligned = direct.reindex(index).abs()
        mask = aligned.notna()
        out[mask] = aligned[mask]
        tags[mask] = source_tag
    latest = index[-1]
    if (pd.isna(out[latest]) and payout_ratio is not None and payout_ratio >= 0.0
            and float(net_income[latest]) > 0.0):
        out[latest] = float(payout_ratio) * float(net_income[latest])
        tags[latest] = TAG_DERIVED
        warnings.append(
            f"dividends_paid: {latest} derived as payout ratio ({payout_ratio:.1%}) x net income.")
    gaps = out.isna()
    if gaps.any():
        out[gaps] = 0.0
        tags[gaps] = TAG_IMPUTED_ZERO
        warnings.append(
            f"dividends_paid: no data for {list(index[gaps])}; imputed 0.0 INR Cr.")
    return out, _combine_tags(tags)


# --------------------------------------------------------------------------- #
# Pre-flight guardrails (Layer 2): archetype classification + data sanity flags
# --------------------------------------------------------------------------- #
_FINANCIAL_KEYWORDS: tuple[str, ...] = (
    "bank", "nbfc", "financ", "insurance", "lending", "credit", "gold loan",
    "housing finance", "hfc", "microfinance", "asset management", "capital markets",
    "brokerage", "mortgage",
)
_CYCLICAL_SECTORS: tuple[str, ...] = (
    "Metals & Mining", "Oil & Gas", "Cement", "Chemicals", "Real Estate",
)
_CYCLICAL_KEYWORDS: tuple[str, ...] = (
    "commodit", "steel", "mining", "aluminium", "aluminum", "copper", "zinc", "coal",
    "cement", "petroleum", "refin", "chemical", "fertili", "real estate", "realty",
)
MIN_SALES_TO_CAPITAL: float = 0.25
SHARE_STALENESS_TOLERANCE: float = 0.10
FINANCIAL_DEBT_TO_EQUITY: float = 2.0


def _flag(severity: str, code: str, message: str, action_taken: str) -> dict:
    """Build one pre-flight flag record."""
    if severity not in ("INFO", "WARN", "CRITICAL"):
        raise ValueError(f"Unknown severity {severity!r}.")
    return {"severity": severity, "code": code, "message": message, "action_taken": action_taken}


def _keyword_hit(text: str, keywords: tuple[str, ...]) -> str | None:
    """First keyword matching at a word start in ``text`` (lower-case), else None."""
    for keyword in keywords:
        if re.search(r"\b" + re.escape(keyword), text):
            return keyword
    return None


def _latest_capital_metrics(df: pd.DataFrame) -> dict[str, float]:
    """Latest-year revenue, EBIT, equity, debt (incl. leases), invested capital (ex non-operating
    investments), D/E, S/C."""
    last = df.iloc[-1]
    revenue, ebit = float(last["revenue"]), float(last["ebit"])
    equity = float(last["total_equity"])
    debt = float(last["total_debt"] + last["lease_liabilities"])
    non_op = float(last["non_operating_investments"]) if "non_operating_investments" in df.columns else 0.0
    invested = equity + debt - float(last["cash_and_equivalents"]) - non_op
    return {
        "revenue": revenue, "ebit": ebit, "equity": equity, "debt": debt,
        "invested_capital": invested,
        "debt_to_equity": (debt / equity) if equity > 0 else (math.inf if debt > 0 else 0.0),
        "sales_to_capital": (revenue / invested) if invested > 0 else math.nan,
    }


def classify_archetype(sector: str, df: pd.DataFrame, industry: str = "") -> tuple[str, str]:
    """Classify a company into a valuation archetype.

    Rules, evaluated in this order:
        1. ``financial_services``: sector / industry text matches Banking, NBFC,
           Insurance, Financial Services, Gold Loans, HFC ... keywords (or the
           Damodaran sector resolves to ``Banking/NBFC``), OR the accounting
           signature ``EBIT > Revenue`` together with debt/equity >= 2.0.
        2. ``cyclical``: Metals & Mining, Oil & Gas, Cement, Commodities,
           Chemicals, Real Estate (via the Damodaran sector resolver or keywords).
        3. ``high_growth_loss_making``: latest EBIT <= 0 AND latest revenue
           growth > 0.
        4. ``standard_corporate``: everything else.

    Args:
        sector: Sector label (Yahoo / Screener / user supplied).
        df: Historical DataFrame (needs revenue, ebit, equity, debt, lease, cash).
        industry: Optional industry label (Yahoo ``industry``).

    Returns:
        ``(archetype, human-readable reason)``.
    """
    text = re.sub(r"\s+", " ", f"{sector} {industry}".strip().lower())
    m = _latest_capital_metrics(df)

    keyword = _keyword_hit(text, _FINANCIAL_KEYWORDS)
    canonical = {get_sector_benchmarks(x)["sector"] for x in (sector, industry, f"{sector} {industry}")
                 if x and x.strip()}
    if keyword or "Banking/NBFC" in canonical:
        hit = f"keyword '{keyword}'" if keyword else "Damodaran sector 'Banking/NBFC'"
        return "financial_services", f"sector/industry '{sector} / {industry}' matched {hit}"
    if m["revenue"] > 0 and m["ebit"] > m["revenue"] and m["debt_to_equity"] >= FINANCIAL_DEBT_TO_EQUITY:
        return "financial_services", (
            f"accounting signature: EBIT ({m['ebit']:,.0f}) > revenue ({m['revenue']:,.0f}) with "
            f"debt/equity {m['debt_to_equity']:.1f}x (debt is raw material, not financing)")

    cyc_hit = next((c for c in canonical if c in _CYCLICAL_SECTORS), None)
    cyc_kw = _keyword_hit(text, _CYCLICAL_KEYWORDS)
    if cyc_hit or cyc_kw:
        hit = f"Damodaran sector '{cyc_hit}'" if cyc_hit else f"keyword '{cyc_kw}'"
        return "cyclical", f"sector/industry '{sector} / {industry}' matched {hit}"

    if len(df) >= 2 and m["ebit"] <= 0.0 and float(df["revenue"].iloc[-1]) > float(df["revenue"].iloc[-2]):
        return "high_growth_loss_making", (
            f"latest EBIT {m['ebit']:,.0f} Cr <= 0 with positive revenue growth "
            f"({float(df['revenue'].iloc[-1]) / max(float(df['revenue'].iloc[-2]), 1e-9) - 1.0:+.1%})")
    return "standard_corporate", "no financial / cyclical / loss-making signature detected"


def run_preflight(
    *, ticker: str, sector: str, industry: str, df: pd.DataFrame, lineage: dict[str, str],
    diluted_shares_cr: float, market_cap_cr: float, current_price: float,
    explicit_archetype: str | None = None,
) -> tuple[str, list[dict]]:
    """Classify the company and run the data-sanity guardrails.

    Checks (each yields a flag only when triggered):
        ``EBIT_GT_REVENUE``            CRITICAL  latest EBIT > revenue (NBFC / bank artifact)
        ``SALES_TO_CAPITAL_LOW``       WARN      revenue / invested capital < 0.25x
        ``INVESTED_CAPITAL_NONPOSITIVE`` WARN    book invested capital <= 0
        ``NEGATIVE_BOOK_EQUITY``       CRITICAL  latest total_equity <= 0
        ``NEGATIVE_INTEREST_COVERAGE`` WARN      EBIT < 0 while interest > 0
        ``SHARE_COUNT_MISSING``        CRITICAL  share count missing / non-positive
        ``SHARE_COUNT_STALE``          WARN      share count differs > 10 % from market cap / price
        ``ZERO_CASH_FLOW_ROWS``        WARN      capex / depreciation / change_in_nwc all zero or
                                                 imputed zero in the latest year (INFO for financials)
        ``DIVIDENDS_IMPUTED_ZERO``     INFO      no dividend data at all
    An ``ARCHETYPE_CLASSIFIED`` INFO flag always records the routing evidence.

    Args:
        ticker, sector, industry: Identity / classification inputs.
        df: Historical DataFrame (15 required columns + ``dividends_paid``).
        lineage: Lineage map (inspects ``diluted_shares_cr`` and column tags).
        diluted_shares_cr, market_cap_cr, current_price: Scalars for share checks.
        explicit_archetype: Caller-supplied archetype (skips auto-classification).

    Returns:
        ``(archetype, flags)`` where each flag is ``{"severity", "code",
        "message", "action_taken"}``.
    """
    if explicit_archetype is not None:
        archetype, reason = explicit_archetype, "archetype supplied explicitly by caller"
    else:
        archetype, reason = classify_archetype(sector, df, industry)
    financial = archetype == "financial_services"
    m = _latest_capital_metrics(df)
    flags: list[dict] = [_flag(
        "INFO", "ARCHETYPE_CLASSIFIED", f"{ticker} classified as '{archetype}': {reason}.",
        {"financial_services": "Router will use the Excess Return (Residual Income) model; WACC, "
                               "enterprise value, debt subtraction and NWC are bypassed.",
         "cyclical": "Router will use cycle-normalised FCFF (multi-year average margin and "
                     "sales-to-capital).",
         "high_growth_loss_making": "Router will use convergence FCFF (sector-benchmark target "
                                    "margin, NOL-sheltered early taxes).",
         "standard_corporate": "Router will use the standard FCFF + WACC engine."}[archetype])]

    # --- EBIT > Revenue ------------------------------------------------------ #
    if (m["revenue"] > 0 and m["ebit"] > m["revenue"]) or (m["revenue"] <= 0 < m["ebit"]):
        years = [y for y in df.index if df.loc[y, "revenue"] > 0 and df.loc[y, "ebit"] > df.loc[y, "revenue"]]
        margin = m["ebit"] / m["revenue"] if m["revenue"] > 0 else math.inf
        flags.append(_flag(
            "CRITICAL", "EBIT_GT_REVENUE",
            f"Latest EBIT ({m['ebit']:,.0f} Cr) exceeds revenue ({m['revenue']:,.0f} Cr): implied EBIT "
            f"margin {margin:.0%}. Breach years: {years}. Typical for NBFCs / banks where interest "
            "expense is a cost of goods, not financing.",
            "Archetype forced to 'financial_services'; FCFF bypassed in favour of Excess Return."
            if financial else
            "FCFF margins are unreliable; review the source data or set model_override='excess_return'."))

    # --- Sales-to-capital ----------------------------------------------------- #
    if m["invested_capital"] <= 0:
        flags.append(_flag(
            "WARN", "INVESTED_CAPITAL_NONPOSITIVE",
            f"Book invested capital (equity + debt + leases - cash - non-operating investments) is "
            f"{m['invested_capital']:,.0f} Cr (<= 0).",
            "Equity-based model used; FCFF fallback would use revenue / sales-to-capital."
            if financial else "FCFF engine falls back to revenue / sales-to-capital for base capital."))
    elif m["sales_to_capital"] < MIN_SALES_TO_CAPITAL:
        flags.append(_flag(
            "WARN", "SALES_TO_CAPITAL_LOW",
            f"Sales-to-capital is {m['sales_to_capital']:.2f}x (< {MIN_SALES_TO_CAPITAL:.2f}x): "
            "signals a financial balance sheet or extreme capital intensity.",
            "Consistent with the financial_services archetype; reinvestment is modelled via ROE / payout."
            if financial else
            "FCFF reinvestment would be overstated; review capital intensity or use model_override."))

    # --- Equity / coverage ------------------------------------------------------- #
    if m["equity"] <= 0:
        flags.append(_flag(
            "CRITICAL", "NEGATIVE_BOOK_EQUITY",
            f"Latest book equity is {m['equity']:,.0f} Cr (<= 0).",
            "Excess Return model is undefined on non-positive book value; its 'Book Value > 0' "
            "governance check will FAIL. Review the data or value with FCFF."))
    last = df.iloc[-1]
    if float(last["ebit"]) < 0 and float(last["interest_expense"]) > 0:
        icr = float(last["ebit"]) / float(last["interest_expense"])
        flags.append(_flag(
            "WARN", "NEGATIVE_INTEREST_COVERAGE",
            f"Interest coverage is {icr:.2f}x (EBIT {float(last['ebit']):,.0f} Cr vs interest "
            f"{float(last['interest_expense']):,.0f} Cr).",
            "Synthetic rating falls to the distressed bucket; cost of debt will be punitive."))

    # --- Share count ---------------------------------------------------------------- #
    shares = float(diluted_shares_cr) if diluted_shares_cr is not None else math.nan
    if not math.isfinite(shares) or shares <= 0:
        flags.append(_flag(
            "CRITICAL", "SHARE_COUNT_MISSING", f"Diluted share count is missing or non-positive ({diluted_shares_cr}).",
            "Per-share value cannot be computed reliably; supply a share count before using the output."))
    else:
        implied = (market_cap_cr / current_price) if (current_price and current_price > 0 and market_cap_cr) else math.nan
        share_tag = lineage.get("diluted_shares_cr", "")
        if math.isfinite(implied) and implied > 0 and abs(shares / implied - 1.0) > SHARE_STALENESS_TOLERANCE:
            flags.append(_flag(
                "WARN", "SHARE_COUNT_STALE",
                f"Diluted shares {shares:,.2f} Cr differ {shares / implied - 1.0:+.1%} from market cap / "
                f"price ({implied:,.2f} Cr): the count may be stale (buyback, split, bonus or average-vs-spot).",
                "Used as supplied; verify the latest share count."))
        elif "DERIVED" in share_tag:
            flags.append(_flag(
                "INFO", "SHARE_COUNT_DERIVED", f"Share count was derived ({share_tag}).",
                "Used as derived."))

    # --- Zero cash-flow rows ------------------------------------------------------------- #
    cash_cols = ("capex", "depreciation", "change_in_nwc")
    all_zero = [c for c in cash_cols if bool((df[c] == 0.0).all())]
    latest_imputed = [c for c in cash_cols if c not in all_zero and float(last[c]) == 0.0
                      and "IMPUTED ZERO" in lineage.get(c, "")]
    if all_zero or latest_imputed:
        cols = all_zero + latest_imputed
        flags.append(_flag(
            "INFO" if financial else "WARN", "ZERO_CASH_FLOW_ROWS",
            f"Cash-flow rows are zero / imputed-zero: {cols}.",
            "Not used by the Excess Return model." if financial else
            "FCFF reinvestment history is understated; sales-to-capital falls back to the sector benchmark."))

    # --- v3.0: sudden single-year debt jump (possible Ind AS 116 lease reclassification) ------------- #
    if len(df) >= 2:
        prior_debt, latest_debt = float(df["total_debt"].iloc[-2]), float(df["total_debt"].iloc[-1])
        delta_debt = latest_debt - prior_debt
        if latest_debt > DEBT_JUMP_MULTIPLE * prior_debt and delta_debt > DEBT_JUMP_MIN_DELTA_CR:
            leases = float(last["lease_liabilities"])
            head = (f"Borrowings jumped from {prior_debt:,.0f} Cr to {latest_debt:,.0f} Cr (+{delta_debt:,.0f} Cr, "
                    f"{latest_debt / prior_debt:.1f}x)" if prior_debt > 0.0 else
                    f"Borrowings jumped from 0 to {latest_debt:,.0f} Cr (+{delta_debt:,.0f} Cr)")
            netted = "total_borrowings_incl_leases_cr" in lineage
            if netted:
                tail = f"; lease liabilities of {leases:,.0f} Cr are already netted out of this debt figure."
            elif leases > 0.0:
                tail = f"; separately reported lease liabilities are {leases:,.0f} Cr, so leases may be counted twice."
            else:
                tail = "; a lease liability may have been reclassified into Borrowings."
            flags.append(_flag(
                "WARN" if (leases > 0.0 and not netted) else "INFO", "DEBT_JUMP_POSSIBLE_LEASE_RECLASS",
                head + tail, "Verify the borrowings note for new debt or a restatement before relying on net debt."))

    # --- Dividends -------------------------------------------------------------------------- #
    if "dividends_paid" in df.columns and bool((df["dividends_paid"] == 0.0).all()) \
            and "IMPUTED ZERO" in lineage.get("dividends_paid", ""):
        flags.append(_flag(
            "INFO", "DIVIDENDS_IMPUTED_ZERO", "No dividend data available; dividends_paid imputed as 0.0.",
            "Excess Return initial payout falls back to the sustainable terminal payout."))
    return archetype, flags


# --------------------------------------------------------------------------- #
# Yahoo Finance
# --------------------------------------------------------------------------- #
_CASH_ALIASES = [
    "Cash Cash Equivalents And Short Term Investments",
    "Cash And Cash Equivalents",
    "Cash Financial",
]
# Long-term investments only: short-term investments are already inside the cash alias above.
_NON_OP_YF_ALIASES = ["Investments And Advances", "Long Term Investments", "Long Term Equity Investment",
                      "Investmentin Financial Assets"]
_RECEIVABLES_YF = ["Receivables", "Accounts Receivable", "Gross Accounts Receivable"]
_PAYABLES_YF = ["Accounts Payable", "Payables"]


def _normalise_ticker(ticker: str, warnings: list[str]) -> str:
    """Upper-case the ticker and append '.NS' when no .NS/.BO suffix exists."""
    symbol = sanitize_ticker(ticker).upper()
    if not symbol:
        raise ValueError("ticker must be a non-empty string.")
    if not symbol.endswith((".NS", ".BO")):
        symbol += ".NS"
        warnings.append(f"Ticker '{ticker}' had no exchange suffix; '.NS' appended -> {symbol}.")
    return symbol


def _pick_row(df: pd.DataFrame, aliases: list[str]) -> pd.Series | None:
    """Return the first row whose label matches an alias (case-insensitive)."""
    if df is None or df.empty:
        return None
    for alias in aliases:
        target = _norm(alias)
        for label in df.index:
            if _norm(label) == target:
                row = df.loc[label]
                if isinstance(row, pd.DataFrame):
                    row = row.iloc[0]
                return pd.to_numeric(row, errors="coerce")
    return None


def _aligned(df: pd.DataFrame, aliases: list[str], index: pd.Index) -> pd.Series:
    """Like ``_pick_row`` but always returns a float Series on ``index`` (NaN if absent)."""
    row = _pick_row(df, aliases)
    if row is None:
        return pd.Series(np.nan, index=index, dtype=float)
    return row.reindex(index)


def _relabel_yf(df: pd.DataFrame | None) -> pd.DataFrame:
    """Sort a Yahoo statement by date, relabel columns as FY labels, convert INR -> INR Cr."""
    if df is None or df.empty:
        return pd.DataFrame()
    out = df.loc[:, sorted(df.columns)].copy()
    out.columns = [_fy_label(c) for c in out.columns]
    out = out.loc[:, ~out.columns.duplicated(keep="last")]
    return out.apply(pd.to_numeric, errors="coerce") / CRORE


def _yf_price(tk: Any, info: dict) -> float | None:
    """Best-effort latest price: info fields -> fast_info -> 5-day history."""
    for key in ("currentPrice", "regularMarketPrice", "previousClose"):
        price = _safe_float(info.get(key))
        if price and price > 0:
            return price
    try:
        price = _safe_float(tk.fast_info["last_price"])
        if price and price > 0:
            return price
    except Exception:
        pass
    try:
        closes = tk.history(period="5d")["Close"].dropna()
        if not closes.empty:
            return float(closes.iloc[-1])
    except Exception:
        pass
    return None


def _balance_sheet_nwc_delta(bs: pd.DataFrame) -> pd.Series | None:
    """Year-over-year change in non-cash working capital from a Yahoo balance sheet.

    NWC = (Current Assets - Cash) - (Current Liabilities - Current Debt).
    Returns None when current assets / liabilities are unavailable.  The first
    column has no prior year, so its delta is NaN.
    """
    current_assets = _pick_row(bs, ["Current Assets"])
    current_liabs = _pick_row(bs, ["Current Liabilities"])
    if current_assets is None or current_liabs is None:
        return None
    cash = _pick_row(bs, _CASH_ALIASES)
    cur_debt = _pick_row(bs, ["Current Debt And Capital Lease Obligation", "Current Debt"])
    cash = cash.fillna(0.0) if cash is not None else 0.0
    cur_debt = cur_debt.fillna(0.0) if cur_debt is not None else 0.0
    nwc = (current_assets - cash) - (current_liabs - cur_debt)
    return nwc.diff()


def fetch_from_yfinance(ticker: str, lookback_years: int = 4, *, beta: float | None = None,
                        fetch_beta: bool = True) -> CompanyFinancials:
    """Pull annual statements from Yahoo Finance and normalise to INR Crores.

    Steps: append '.NS' if no suffix -> download income / balance / cash-flow
    statements -> relabel period ends as FY labels -> convert raw INR to INR Cr
    (``/ 1e7``) -> fill the 15 columns, deriving what Yahoo omits -> enforce
    positive capex / interest / depreciation -> log everything.

    Definitions applied:
        * ebit    = Yahoo "Operating Income" (falls back to the "EBIT" row, then
                    EBT + interest).  ebitda = ebit + depreciation (derived).
        * total_debt = Yahoo "Total Debt" MINUS lease liabilities (Yahoo's total
                    includes leases; the contract keeps them separate).
        * change_in_nwc = -(cash-flow "Change In Working Capital"), falling back
                    to the balance-sheet delta of non-cash working capital.
        * dividends_paid = |cash-flow "Cash Dividends Paid"|; latest year falls
                    back to ``payoutRatio x net income``; else 0.0 ("[IMPUTED ZERO]").

    Yahoo typically serves only 4-5 annual periods; if fewer than
    ``lookback_years`` exist a warning is logged.

    v2.1: ``beta`` is the 2-year weekly regression vs ``^NSEI`` (see :func:`fetch_regression_beta`), NOT Yahoo's
    ``info['beta']``; on failure the sector bottom-up beta is used and ``beta_source = "bottom_up_fallback"``.
    ``capex`` is Yahoo's ``Capital Expenditure`` row (derived only for years it omits, with a <= 0 anomaly
    guard); ``non_operating_investments`` = ``Investments And Advances``; DSO / DIO / DPO come from the
    Receivables / Inventory / Accounts Payable rows over ``Cost Of Revenue``.  Statements are annual, so
    ``quarterly_balance_sheet_available`` is False.

    Args:
        ticker: e.g. "ITC", "ITC.NS" or "500875.BO".
        lookback_years: Desired history length, clamped to [3, 10].
        beta: Optional caller-supplied beta (> 0) -> ``beta_source = "user_override"``.
        fetch_beta: ``False`` skips the regression download (offline runs) and uses the bottom-up beta.

    Returns:
        A validated ``CompanyFinancials``.

    Raises:
        DataIngestionError: Yahoo returned no usable statements / price, or
            revenue / EBIT could not be obtained.  Callers should surface the error
            and let the user retry or upload a Screener.in export.
    """
    import yfinance as yf  # imported lazily so the module loads without it

    warnings: list[str] = []
    symbol = _normalise_ticker(ticker, warnings)
    lookback = _clamp_lookback(lookback_years, warnings)

    tk = yf.Ticker(symbol)
    try:
        raw_income = tk.financials
        income = _relabel_yf(raw_income)
        balance = _relabel_yf(tk.balance_sheet)
        cashflow = _relabel_yf(tk.cashflow)
    except Exception as exc:  # network / parsing / rate limit
        raise DataIngestionError(f"Yahoo Finance request failed for {symbol}: {exc}") from exc
    if income.empty:
        raise DataIngestionError(f"Yahoo Finance returned no income statement for {symbol}.")
    try:
        info = dict(tk.info or {})
    except Exception:
        info = {}
        warnings.append("Yahoo 'info' endpoint unavailable; scalar fields use fallbacks.")

    warnings.append("Converted raw INR statement values to INR Crore (value / 1e7).")
    if str(info.get("financialCurrency", "INR")).upper() != "INR":
        warnings.append(
            f"financialCurrency is {info.get('financialCurrency')}, not INR; "
            "figures were divided by 1e7 but NOT FX-converted."
        )

    years = list(income.columns)[-lookback:]
    if len(years) < lookback:
        warnings.append(
            f"Yahoo provided only {len(years)} annual periods; requested {lookback}."
        )
    values, tags = _new_frames(years)
    idx = values.index

    # --- Income statement -------------------------------------------------- #
    _fill_direct(values, tags, "revenue", _pick_row(income, ["Total Revenue", "Operating Revenue"]),
                 TAG_YFINANCE, warnings, "Total Revenue / Operating Revenue")
    _fill_direct(values, tags, "interest_expense",
                 _pick_row(income, ["Interest Expense", "Interest Expense Non Operating"]),
                 TAG_YFINANCE, warnings, "Interest Expense")
    _fill_direct(values, tags, "ebt", _pick_row(income, ["Pretax Income"]),
                 TAG_YFINANCE, warnings, "Pretax Income")
    _fill_direct(values, tags, "tax_expense", _pick_row(income, ["Tax Provision"]),
                 TAG_YFINANCE, warnings, "Tax Provision")
    _fill_direct(values, tags, "net_income",
                 _pick_row(income, ["Net Income", "Net Income Common Stockholders"]),
                 TAG_YFINANCE, warnings, "Net Income")

    # --- Depreciation (income statement, then cash flow) -------------------- #
    _fill_direct(values, tags, "depreciation", _pick_row(income, [
        "Reconciled Depreciation", "Depreciation And Amortization In Income Statement",
        "Depreciation Amortization Depletion Income Statement"]),
        TAG_YFINANCE, [], "income statement")
    _fill_direct(values, tags, "depreciation", _pick_row(cashflow, [
        "Depreciation And Amortization", "Depreciation Amortization Depletion"]),
        TAG_YFINANCE, warnings, "Depreciation rows in income statement / cash flow")

    # --- EBIT / EBITDA ------------------------------------------------------ #
    _fill_direct(values, tags, "ebit", _pick_row(income, ["Operating Income"]),
                 TAG_YFINANCE, warnings, "Operating Income")
    _fill_derived(values, tags, "ebit", _pick_row(income, ["EBIT"]), warnings,
                  "Yahoo 'EBIT' row (includes non-operating income)")
    _fill_derived(values, tags, "ebit", values["ebt"] + values["interest_expense"], warnings,
                  "EBT + interest expense")
    _fill_derived(values, tags, "ebitda", values["ebit"] + values["depreciation"], warnings,
                  "ebit + depreciation")
    _fill_direct(values, tags, "ebitda", _pick_row(income, ["EBITDA", "Normalized EBITDA"]),
                 TAG_YFINANCE, warnings, "EBITDA")
    _fill_derived(values, tags, "depreciation", values["ebitda"] - values["ebit"], warnings,
                  "ebitda - ebit")
    _fill_derived(values, tags, "ebit", values["ebitda"] - values["depreciation"], warnings,
                  "ebitda - depreciation")

    # --- EBT / tax / net income gap-fillers --------------------------------- #
    _fill_derived(values, tags, "ebt", values["ebit"] - values["interest_expense"], warnings,
                  "ebit - interest expense (other income unavailable)")
    _fill_derived(values, tags, "tax_expense", values["ebt"] - values["net_income"], warnings,
                  "ebt - net_income")
    _fill_derived(values, tags, "net_income", values["ebt"] - values["tax_expense"], warnings,
                  "ebt - tax_expense")

    # --- Balance sheet ------------------------------------------------------ #
    _fill_direct(values, tags, "total_debt", _pick_row(balance, ["Total Debt"]),
                 TAG_YFINANCE, warnings, "Total Debt")
    long_debt = _aligned(balance, ["Long Term Debt"], idx)
    cur_debt = _aligned(balance, ["Current Debt"], idx)
    _fill_derived(values, tags, "total_debt", long_debt.add(cur_debt, fill_value=np.nan)
                  if long_debt.notna().any() else None, warnings, "Long Term Debt + Current Debt")

    _fill_direct(values, tags, "lease_liabilities", _pick_row(balance, ["Capital Lease Obligations"]),
                 TAG_YFINANCE, warnings, "Capital Lease Obligations")
    lt_lease = _aligned(balance, ["Long Term Capital Lease Obligation"], idx)
    cur_lease = _aligned(balance, ["Current Capital Lease Obligation"], idx)
    _fill_derived(values, tags, "lease_liabilities",
                  (lt_lease.fillna(0.0) + cur_lease.fillna(0.0)).where(lt_lease.notna() | cur_lease.notna()),
                  warnings, "long-term + current lease obligations")

    # Yahoo's Total Debt already contains leases; the LT + current debt fallback does not.
    lease_info = _net_leases_from_borrowings(
        values, tags, tags["total_debt"] == TAG_YFINANCE, warnings, "Yahoo Total Debt")

    _fill_direct(values, tags, "cash_and_equivalents", _pick_row(balance, _CASH_ALIASES),
                 TAG_YFINANCE, warnings, "Cash And Cash Equivalents (+ short-term investments)")
    _fill_direct(values, tags, "minority_interest", _pick_row(balance, ["Minority Interest"]),
                 TAG_YFINANCE, warnings, "Minority Interest")
    _fill_direct(values, tags, "total_equity",
                 _pick_row(balance, ["Stockholders Equity", "Common Stock Equity"]),
                 TAG_YFINANCE, warnings, "Stockholders Equity")

    # --- Cash flow: capex and working capital ------------------------------- #
    capex_row = _pick_row(cashflow, ["Capital Expenditure"])
    _fill_direct(values, tags, "capex", capex_row, TAG_YFINANCE, warnings, "Capital Expenditure")
    _fill_derived(values, tags, "capex",
                  _aligned(cashflow, ["Purchase Of PPE"], idx).abs(), warnings, "|Purchase Of PPE|")
    net_ppe = _pick_row(balance, ["Net PPE"])
    if net_ppe is not None:
        _fill_derived(values, tags, "capex",
                      (net_ppe.diff().reindex(idx) + values["depreciation"]).clip(lower=0.0),
                      warnings, "change in Net PPE + depreciation")

    nwc_cash_flow = _pick_row(cashflow, ["Change In Working Capital"])
    _fill_direct(values, tags, "change_in_nwc",
                 None if nwc_cash_flow is None else -nwc_cash_flow,
                 TAG_YFINANCE, warnings, "Change In Working Capital (sign flipped: + = cash absorbed)")
    nwc_delta = _balance_sheet_nwc_delta(balance)
    if nwc_delta is not None:
        _fill_derived(values, tags, "change_in_nwc", nwc_delta, warnings,
                      "balance-sheet delta of non-cash working capital")

    # --- Finalise the 15 columns -------------------------------------------- #
    if values[["revenue", "ebit"]].isna().any().any():
        raise DataIngestionError(
            f"Revenue or EBIT unavailable for {symbol}; refusing to impute core fields."
        )
    _impute_zero(values, tags, warnings)
    _enforce_positive(values, warnings)

    # --- Dividends (cash-flow row, else payout ratio x net income, else 0) ----- #
    dividends, dividends_tag = _build_dividends(
        idx, _pick_row(cashflow, ["Cash Dividends Paid", "Common Stock Dividend Paid",
                                  "Cash Dividends Paid Common Stock"]),
        _safe_float(info.get("payoutRatio")), values["net_income"], TAG_YFINANCE, warnings)
    values["dividends_paid"] = dividends

    # --- Scalars ------------------------------------------------------------- #
    price = _yf_price(tk, info)
    if price is None:
        raise DataIngestionError(f"No share price available for {symbol}.")

    shares_cr, shares_tag = None, TAG_YFINANCE
    diluted = _pick_row(income, ["Diluted Average Shares"])
    if diluted is not None and diluted.dropna().size:
        shares_cr = float(diluted.dropna().iloc[-1])
    elif _safe_float(info.get("sharesOutstanding")):
        shares_cr = float(info["sharesOutstanding"]) / CRORE
        warnings.append("diluted_shares_cr: 'Diluted Average Shares' missing; used sharesOutstanding.")
    else:
        ordinary = _pick_row(balance, ["Ordinary Shares Number"])
        if ordinary is not None and ordinary.dropna().size:
            shares_cr = float(ordinary.dropna().iloc[-1])
            warnings.append("diluted_shares_cr: used balance-sheet 'Ordinary Shares Number'.")

    market_cap_raw = _safe_float(info.get("marketCap"))
    if market_cap_raw:
        market_cap_cr, mcap_tag = market_cap_raw / CRORE, TAG_YFINANCE
        warnings.append("market_cap_cr: converted from raw INR to INR Cr (/ 1e7).")
    elif shares_cr:
        market_cap_cr, mcap_tag = price * shares_cr, TAG_DERIVED
        warnings.append("market_cap_cr: derived as price x diluted shares.")
    else:
        raise DataIngestionError(f"Neither market cap nor share count available for {symbol}.")
    if shares_cr is None:
        shares_cr, shares_tag = market_cap_cr / price, TAG_DERIVED
        warnings.append("diluted_shares_cr: derived as market cap / price.")

    name = info.get("longName") or info.get("shortName") or symbol
    name_tag = TAG_YFINANCE if (info.get("longName") or info.get("shortName")) else TAG_DERIVED
    sector = info.get("sector") or "Diversified"
    sector_tag = TAG_YFINANCE if info.get("sector") else TAG_IMPUTED_DEFAULT
    if not info.get("sector"):
        warnings.append("sector: not provided by Yahoo; defaulted to 'Diversified'.")

    # --: dilution bridge, forensic series, minority interest ------------------------------- #
    basic_row = _pick_row(income, ["Basic Average Shares"])
    basic_avg = None if basic_row is None or basic_row.dropna().empty else float(basic_row.dropna().iloc[-1])
    outstanding = _safe_float(info.get("sharesOutstanding"))
    basic_shares = outstanding / CRORE if outstanding else (basic_avg or float(shares_cr))
    esop_net = 0.0
    if basic_avg is not None and diluted is not None and diluted.dropna().size:
        esop_net = max(float(diluted.dropna().iloc[-1]) - basic_avg, 0.0)
    forensic = {
        "receivables_series": _series_dict(
            _pick_row(balance, ["Accounts Receivable", "Gross Accounts Receivable", "Receivables"]), years),
        "dividends_paid_series": _series_dict(_pick_row(cashflow, [
            "Cash Dividends Paid", "Common Stock Dividend Paid", "Cash Dividends Paid Common Stock"]),
            years, positive=True),
        "cfo_series": _series_dict(_pick_row(cashflow, [
            "Operating Cash Flow", "Cash Flow From Continuing Operating Activities"]), years),
        "capex_series": _series_dict(
            capex_row if capex_row is not None else _pick_row(cashflow, ["Purchase Of PPE"]),
            years, positive=True),
        "debt_flow_series": _series_dict(_net_debt_flow(
            _pick_row(cashflow, ["Net Issuance Payments Of Debt"]), _pick_row(cashflow, ["Issuance Of Debt"]),
            _pick_row(cashflow, ["Repayment Of Debt"])), years),
    }
    mi_row = _pick_row(income, ["Minority Interests"])
    mi_pat = None if mi_row is None else _safe_float(mi_row.get(years[-1]))

    # --- v2.1: non-operating investments, leases metadata, WC days, capex / NCI guards, beta ----- #
    industry = _clean_industry_text(info.get("industry"))
    sector_label = resolve_sector_label(str(sector), industry)
    non_op, non_op_tag = _build_balance_series(
        idx, _pick_row(balance, _NON_OP_YF_ALIASES), TAG_YFINANCE, warnings, "non_operating_investments")
    values["non_operating_investments"] = non_op
    leases_imputed_zero = bool((tags["lease_liabilities"] == TAG_IMPUTED_ZERO).all())
    if leases_imputed_zero:
        warnings.append("lease_liabilities: no lease row in the Yahoo balance sheet; kept at 0.0 INR Cr "
                        "(verify the Ind AS 116 liability in the Annual Report).")
    wc_values, wc_sources = _compute_working_capital_days(
        index=idx, revenue=values["revenue"], receivables=_pick_row(balance, _RECEIVABLES_YF),
        inventory=_pick_row(balance, ["Inventory"]), payables=_pick_row(balance, _PAYABLES_YF),
        cogs=_pick_row(income, ["Cost Of Revenue"]), sector_label=sector_label, warnings=warnings)
    cogs_pct = _cogs_ratio(_pick_row(income, ["Cost Of Revenue"]), values["revenue"], idx)
    capex_years = _capex_anomaly_years(values, tags, warnings)
    nci = _detect_nci_leakage(values, sector_label, warnings)
    beta_value, beta_source, beta_tag, beta_diag = _resolve_beta(
        symbol=symbol, sector=str(sector), industry=industry, df=values, market_cap_cr=float(market_cap_cr),
        user_beta=beta, fetch=fetch_beta, downloader=None, warnings=warnings)
    # --- v3.0: TTM run-rate, 52-week range, fixed-asset base for the anomaly scan ---------------------- #
    try:
        fy_dates = pd.to_datetime(list(raw_income.columns), errors="coerce")
        latest_fy_end = fy_dates.max() if len(fy_dates) and not pd.isna(fy_dates.max()) else None
    except Exception:  # noqa: BLE001
        latest_fy_end = None
    ttm = _yf_ttm(tk, latest_fy_end)
    wk_low, wk_high = _week_52_range(info.get("fiftyTwoWeekLow"), info.get("fiftyTwoWeekHigh"))
    net_ppe_row = _pick_row(balance, ["Net PPE"])
    fixed_assets = None if net_ppe_row is None else net_ppe_row.reindex(idx).astype(float)

    lineage = {
        "ticker": TAG_DERIVED, "company_name": name_tag, "sector": sector_tag,
        "currency": TAG_DERIVED, "data_source": TAG_DERIVED,
        "current_price": TAG_YFINANCE, "diluted_shares_cr": shares_tag,
        "market_cap_cr": mcap_tag, "beta": beta_tag, "historical_years": TAG_DERIVED,
        "non_operating_investments_cr": non_op_tag,
        "estimated_minority_interest_cr": TAG_DERIVED if nci["detected"] else TAG_IMPUTED_ZERO,
        "dso_days": TAG_YFINANCE if wc_sources["dso_days"] == "historical" else TAG_SECTOR_BENCHMARK,
        "dio_days": TAG_YFINANCE if wc_sources["dio_days"] == "historical" else TAG_SECTOR_BENCHMARK,
        "dpo_days": TAG_YFINANCE if wc_sources["dpo_days"] == "historical" else TAG_SECTOR_BENCHMARK,
    }
    lineage.update(_lineage_from_tags(tags))
    lineage["dividends_paid"] = dividends_tag
    lineage["non_operating_investments"] = non_op_tag

    if mi_pat is not None:
        mi_pat = abs(mi_pat)
        lineage["minority_interest_pat_cr"] = TAG_YFINANCE
    elif nci["detected"] and nci["leak_years"][-1] == years[-1]:
        mi_pat = float(nci["latest_nci_profit_cr"])
        lineage["minority_interest_pat_cr"] = TAG_DERIVED
    if lease_info["note"]:
        lineage["lease_adjustment"] = lease_info["note"]
    if lease_info["lease_deducted_from_borrowings"]:
        lineage["total_borrowings_incl_leases_cr"] = TAG_YFINANCE
    try:
        bs_dates = pd.to_datetime(list(tk.balance_sheet.columns), errors="coerce")
        bs_date = None if pd.isna(bs_dates.max()) else bs_dates.max().date().isoformat()
    except Exception:  # noqa: BLE001 - the date is informational only
        bs_date = None
    if bs_date:
        lineage["bs_anchor_date"] = f"{bs_date} (fiscal year-end balance sheet)"

    frame = values[ALL_COLUMNS].copy()
    latest_row = frame.iloc[-1]
    # --: with a TTM anchor, the latest QUARTERLY balance sheet (``.NS`` then ``.BO``) replaces the stale FY one --- #
    latest_bs: dict[str, Any] = {
        "latest_bs_date": bs_date, "latest_bs_borrowings_cr": lease_info["fy_borrowings_cr"],
        "latest_bs_cash_cr": float(latest_row["cash_and_equivalents"]),
        "latest_bs_investments_cr": float(latest_row["non_operating_investments"]),
        "latest_bs_equity_cr": float(latest_row["total_equity"])}
    interim_source = ""
    if ttm["ttm_available"] and latest_fy_end is not None:
        try:
            quarterly = getattr(tk, "quarterly_balance_sheet", None)
            used_symbol = symbol
            if quarterly is None or getattr(quarterly, "empty", True):
                for alt in _yf_symbol_candidates(symbol)[1:]:
                    alt_frame = getattr(yf.Ticker(alt), "quarterly_balance_sheet", None)
                    if alt_frame is not None and not getattr(alt_frame, "empty", True):
                        quarterly, used_symbol = alt_frame, alt
                        break
            fallback = _interim_from_quarterly(
                quarterly, latest_fy_end, ttm.get("ttm_period_end"),
                fy_investments=float(latest_row["non_operating_investments"]),
                fy_cash=float(latest_row["cash_and_equivalents"]))
        except Exception as exc:  # noqa: BLE001 - optional enrichment
            fallback, used_symbol = None, symbol
            warnings.append(f"yahoo quarterly balance sheet unavailable ({type(exc).__name__}); FY balances kept.")
        if fallback is not None:
            latest_bs = fallback
            interim_source = f"Yahoo Finance quarterly balance sheet ({used_symbol})"
            lineage["bs_anchor_date"] = f"{fallback['latest_bs_date']} (interim balance sheet {TAG_YFINANCE})"
            warnings.append(f"interim balance sheet {fallback['latest_bs_date']} (TTM period end "
                            f"{ttm.get('ttm_period_end')}) feeds the valuation bridge; annual history stays "
                            "fiscal-year aligned.")
    archetype, flags = run_preflight(
        ticker=symbol, sector=str(sector), industry=industry, df=frame,
        lineage=lineage, diluted_shares_cr=float(shares_cr), market_cap_cr=float(market_cap_cr),
        current_price=float(price))
    flags.extend(_lease_flags(lease_info))
    flags.extend(_ingestion_flags_v21(
        archetype=archetype, capex_years=capex_years, nci=nci, leases_imputed_zero=leases_imputed_zero,
        beta_source=beta_source, beta_diagnostics=beta_diag, source_name="Yahoo Finance"))
    return CompanyFinancials(
        ticker=symbol, company_name=str(name), sector=str(sector), currency="INR Cr",
        data_source="Yahoo Finance", current_price=float(price),
        diluted_shares_cr=float(shares_cr), market_cap_cr=float(market_cap_cr),
        beta=float(beta_value), historical_years=list(years),
        historical_df=frame, lineage=lineage, warnings=warnings,
        archetype=archetype, preflight_flags=flags,
        industry=industry, industry_key=sector_label, granular_industry=industry,
        balance_sheet_source=interim_source, beta_source=beta_source, beta_diagnostics=beta_diag,
        non_operating_investments_cr=float(non_op.iloc[-1]),
        estimated_minority_interest_cr=float(nci["estimated_minority_interest_cr"]),
        nci_leakage_years=list(nci["leak_years"]), leases_imputed_zero=leases_imputed_zero,
        capex_anomaly_years=capex_years, dso_days=wc_values["dso_days"], dio_days=wc_values["dio_days"],
        dpo_days=wc_values["dpo_days"], working_capital_days_source=wc_sources,
        quarterly_balance_sheet_available=False,
        ttm_revenue_cr=ttm["ttm_revenue_cr"], ttm_ebit_cr=ttm["ttm_ebit_cr"], ttm_available=bool(ttm["ttm_available"]),
        ttm_period_end=ttm.get("ttm_period_end"), **_ttm_extra_fields(ttm), cogs_pct_revenue=cogs_pct, week_52_low=wk_low, week_52_high=wk_high, net_fixed_assets=fixed_assets,
        total_borrowings_incl_leases_cr=lease_info["total_borrowings_incl_leases_cr"],
        lease_deducted_from_borrowings=lease_info["lease_deducted_from_borrowings"],
        lease_exceeds_borrowings=lease_info["lease_exceeds_borrowings"],
        fy_borrowings_cr=lease_info["fy_borrowings_cr"],
        minority_interest_pat_cr=float(mi_pat or 0.0), basic_shares_cr=float(basic_shares),
        esop_tsm_net_shares_cr=float(esop_net), **latest_bs, **forensic,
    )


# --------------------------------------------------------------------------- #
# Screener.in Excel
# --------------------------------------------------------------------------- #
_SCREENER_HEADERS = {"meta", "profit & loss", "quarters", "balance sheet", "cash flow",
                     "derived", "price"}


def _split_screener_sections(raw: pd.DataFrame) -> tuple[dict[str, Any], dict[str, pd.DataFrame]]:
    """Split the raw 'Data Sheet' into (meta dict, {section name: rows}).

    Section headers are rows whose first cell (upper/lower-case, trailing ':'
    ignored) is one of META, PROFIT & LOSS, QUARTERS, BALANCE SHEET, CASH FLOW,
    DERIVED, PRICE.  Meta = every label/value pair above 'PROFIT & LOSS'.
    """
    labels = raw.iloc[:, 0].map(lambda v: _norm(v).rstrip(":").strip())
    header_rows = [(i, lab) for i, lab in enumerate(labels) if lab in _SCREENER_HEADERS]
    sections: dict[str, pd.DataFrame] = {}
    for n, (start, name) in enumerate(header_rows):
        end = header_rows[n + 1][0] if n + 1 < len(header_rows) else len(raw)
        sections.setdefault(name, raw.iloc[start + 1:end])
    pl_start = next((i for i, lab in header_rows if lab == "profit & loss"), len(raw))
    meta: dict[str, Any] = {}
    for i in range(pl_start):
        key = _norm(raw.iloc[i, 0])
        if key and key.rstrip(":") not in _SCREENER_HEADERS and raw.shape[1] > 1:
            meta[key] = raw.iloc[i, 1]
    return meta, sections


def _screener_block(section: pd.DataFrame | None,
                    annual_end: pd.Timestamp | None = None) -> dict[str, pd.Series]:
    """Convert one section into {normalised label: Series indexed by FY label (oldest->newest)}.

    The section's 'Report Date' row supplies the period-end dates.  With ``annual_end`` (latest P&L fiscal
    year-end) newer interim columns are dropped, and a fiscal-year-end month column wins any FY-label clash.
    """
    if section is None or section.empty:
        return {}
    labels = section.iloc[:, 0].map(_norm)
    date_rows = labels[labels == "report date"]
    if date_rows.empty:
        return {}
    dates = pd.to_datetime(section.loc[date_rows.index[0]].iloc[1:], errors="coerce")
    columns = [i for i, d in enumerate(dates) if pd.notna(d)]
    if annual_end is not None:
        limit = annual_end + pd.Timedelta(days=INTERIM_MIN_DAYS)
        columns = sorted((i for i in columns if dates.iloc[i] <= limit),
                         key=lambda i: (dates.iloc[i].month == annual_end.month, dates.iloc[i]))
    fy_labels = [_fy_label(dates.iloc[i]) for i in columns]
    block: dict[str, pd.Series] = {}
    for row_index, label in labels.items():
        if not label or label == "report date" or label in block:
            continue
        numbers = pd.to_numeric(section.loc[row_index].iloc[1:].iloc[columns], errors="coerce")
        series = pd.Series(numbers.to_numpy(dtype=float), index=fy_labels)
        series = series[~series.index.duplicated(keep="last")]
        block[label] = series.sort_index(key=lambda s: s.map(_fy_number))
    return block


def _pick_block(block: dict[str, pd.Series], aliases: list[str]) -> pd.Series | None:
    """Return the first block series whose label matches an alias (case-insensitive)."""
    for alias in aliases:
        if _norm(alias) in block:
            return block[_norm(alias)]
    return None


def _period_date(value: Any) -> pd.Timestamp | None:
    """A header cell as a period-end date; numbers and free text are never treated as dates."""
    if isinstance(value, (date, datetime)):
        return None if pd.isna(value) else pd.Timestamp(value)
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%b-%y", "%b %y", "%b-%Y", "%b %Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y"):
            try:
                parsed = pd.Timestamp(datetime.strptime(text, fmt))
            except ValueError:
                continue
            return parsed + pd.offsets.MonthEnd(0) if "%d" not in fmt else parsed
    return None


def _dated_rows(frame: pd.DataFrame | None) -> dict[str, pd.Series]:
    """``{label: Series indexed by period-end date}`` from a balance-sheet block or tab."""
    if frame is None or frame.empty or frame.shape[1] < 2:
        return {}
    for position in range(len(frame)):
        parsed = [_period_date(v) for v in frame.iloc[position, 1:]]
        label = _norm(frame.iloc[position, 0])
        if sum(d is not None for d in parsed) >= 2 or (label == "report date" and any(parsed)):
            break
    else:
        return {}
    columns = [i for i, d in enumerate(parsed) if d is not None]
    index = pd.DatetimeIndex([parsed[i] for i in columns])
    rows: dict[str, pd.Series] = {}
    for offset in range(position + 1, len(frame)):
        name = _norm(frame.iloc[offset, 0])
        if name and name not in rows:
            numbers = pd.to_numeric(frame.iloc[offset, 1:].iloc[columns], errors="coerce")
            series = pd.Series(numbers.to_numpy(dtype=float), index=index)
            rows[name] = series[~series.index.duplicated(keep="last")]
    return rows


def _find_interim_column(sources: Sequence[dict[str, pd.Series]], annual_end: pd.Timestamp | None
                         ) -> tuple[pd.Timestamp | None, dict[str, float]]:
    """Newest balance-sheet column strictly after the latest fiscal year-end that actually holds data."""
    if annual_end is None:
        return None, {}
    core = ("borrowings", "reserves", "equity share capital", "investments")
    for rows in sources:
        dates = sorted({d for series in rows.values() for d in series.index}, reverse=True)
        for when in dates:
            if not INTERIM_MIN_DAYS < (when - annual_end).days <= INTERIM_MAX_DAYS:
                continue
            column = {name: float(series[when]) for name, series in rows.items()
                      if when in series.index and pd.notna(series[when])}
            if any(name in column for name in core):
                return when, column
    return None, {}


# --------------------------------------------------------------------------- #
# helpers: balance-sheet labels, granular industry, Yahoo interim balance sheet
# --------------------------------------------------------------------------- #
def format_balance_sheet_basis(date_iso: str, interim: bool) -> tuple[str, str]:
    """``(ISO date, display label)`` such as ``("2026-09-30", "H1 Interim (30 Sep 2026)")``.

    The label is for humans (Excel, PDFs, UI); it is never a raw enum string like ``fy_annual``.
    """
    try:
        when = pd.Timestamp(date_iso)
        if pd.isna(when):
            raise ValueError
    except (TypeError, ValueError):
        return str(date_iso or ""), ("Interim" if interim else "FY Annual")
    text = f"{when.day} {when.strftime('%b %Y')}"
    if not interim:
        return when.date().isoformat(), f"FY Annual ({text})"
    prefix = {9: "H1 Interim", 12: "9M Interim", 6: "Q1 Interim"}.get(when.month, "Interim")
    return when.date().isoformat(), f"{prefix} ({text})"


_INDUSTRY_META_KEYS: tuple[str, ...] = (
    "industry", "basic industry", "sub industry", "sub-industry", "sub sector", "sub-sector",
    "industry group", "broad industry", "sector", "broad sector", "sector / industry", "sector/industry")
_INDUSTRY_PATH_SPLIT = re.compile(r"\s*(?:>|\u00bb|\u203a|\||\u2192|->)\s*")
_INDUSTRY_CELL = re.compile(r"^\s*(?:broad\s+|basic\s+|sub[\s-]*)?(sector|industry)(?:\s+group)?\s*[:\-]\s*(.+?)\s*$",
                            re.IGNORECASE)


def _clean_industry_text(value: Any) -> str:
    """Tidy a Screener / Yahoo sector or industry string (entities, whitespace, stray separators)."""
    text = _meta_text(value)
    if not text or text.lower() in {"nan", "none", "n/a", "na", "-", "--"}:
        return ""
    text = text.replace("&amp;", "&").replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text).strip(" -:;,|>")
    return text


def _industry_pieces(text: str) -> list[str]:
    """Split a ``Sector > Industry > Sub-industry`` breadcrumb into cleaned pieces (single string -> one piece)."""
    pieces = [_clean_industry_text(part) for part in _INDUSTRY_PATH_SPLIT.split(_clean_industry_text(text))]
    return [part for part in pieces if part]


def _extract_granular_industry(meta: dict[str, Any], raw: pd.DataFrame | None = None,
                               tabs: dict[str, pd.DataFrame] | None = None) -> dict[str, str]:
    """Pull Screener's sector / industry strings out of the workbook (never raises).

    Looks at (1) the META label / value pairs, (2) ``Sector: ...`` / ``Industry: ...`` style cells in the first rows
    of the Data Sheet and of the optional tabs.  A breadcrumb such as ``FMCG > Diversified FMCG > Cigarettes`` is
    split; the MOST SPECIFIC piece is the granular industry and the first piece the sector.

    Returns ``{"granular": str, "sector": str}`` (both ``""`` when nothing usable was found).
    """
    candidates: list[tuple[str, str]] = []        # (kind, text) in priority order
    try:
        for key, value in meta.items():
            name = _norm(key).rstrip(":").strip()
            if name in _INDUSTRY_META_KEYS:
                kind = "industry" if "industry" in name or name.startswith("sub") else "sector"
                text = _clean_industry_text(value)
                if text:
                    candidates.append((kind, text))
        frames = [frame for frame in [raw, *(tabs or {}).values()] if frame is not None and not frame.empty]
        for frame in frames:
            for _, row_values in frame.head(40).iterrows():
                cells = [_clean_industry_text(v) for v in row_values.tolist()[:4]]
                for cell in cells:
                    hit = _INDUSTRY_CELL.match(cell) if cell else None
                    if hit:
                        candidates.append((hit.group(1).lower(), _clean_industry_text(hit.group(2))))
    except Exception:  # noqa: BLE001 - an optional label must never block the ingestion
        return {"granular": "", "sector": ""}
    sector_text = next((t for k, t in candidates if k == "sector"), "")
    industry_text = next((t for k, t in candidates if k == "industry"), "")
    best = industry_text or sector_text
    pieces = _industry_pieces(best) if best else []
    granular = pieces[-1] if pieces else ""
    sector_piece = (_industry_pieces(sector_text) or [""])[0] if sector_text else (pieces[0] if pieces else "")
    return {"granular": granular, "sector": sector_piece}


def _yf_symbol_candidates(symbol: str) -> list[str]:
    """``ITC`` / ``ITC.NS`` -> ``["ITC.NS", "ITC.BO"]``; an explicit ``.BO`` stays ``[symbol]`` first, ``.NS`` second."""
    base = str(symbol or "").strip().upper()
    if not base:
        return []
    if base.endswith(".BO"):
        return [base, base[:-3] + ".NS"]
    if base.endswith(".NS"):
        return [base, base[:-3] + ".BO"]
    return [base + ".NS", base + ".BO"]


def _fetch_yf_enrichment(symbol: str) -> dict[str, Any]:
    """Network (may raise): Yahoo ``info`` sector / industry and the quarterly balance sheet, ``.NS`` then ``.BO``."""
    import yfinance as yf  # lazy: the module must import without it

    out: dict[str, Any] = {"symbol": "", "industry": "", "sector": "", "quarterly_balance_sheet": None}
    for candidate in _yf_symbol_candidates(symbol):
        tk = yf.Ticker(candidate)
        try:
            info = dict(tk.info or {})
        except Exception:  # noqa: BLE001
            info = {}
        try:
            frame = tk.quarterly_balance_sheet
        except Exception:  # noqa: BLE001
            frame = None
        has_frame = frame is not None and not getattr(frame, "empty", True)
        if has_frame or info.get("industry") or info.get("sector"):
            out.update(symbol=candidate, industry=_clean_industry_text(info.get("industry")),
                       sector=_clean_industry_text(info.get("sector")),
                       quarterly_balance_sheet=frame if has_frame else None)
            if has_frame:
                break
    return out


def _interim_from_quarterly(frame: pd.DataFrame | None, annual_end: Any, ttm_period_end: Any = None, *,
                            fy_investments: float | None = None, fy_cash: float | None = None,
                            financial: bool = False) -> dict[str, Any] | None:
    """Convert a Yahoo ``quarterly_balance_sheet`` (raw INR) into ``latest_bs_*`` scalars (INR Cr), or ``None``.

    Picks the newest column strictly inside the interim window (``INTERIM_MIN_DAYS`` .. ``INTERIM_MAX_DAYS`` after the
    fiscal year-end); a column within ``INTERIM_TTM_TOLERANCE_DAYS`` of the TTM period end wins when one exists, so the
    balance sheet matches the TTM P&L date.  ``latest_bs_borrowings_cr`` is Yahoo ``Total Debt`` (includes Ind AS 116
    leases, like Screener ``Borrowings``); the engine nets disclosed leases out exactly once.  Returns ``None`` unless
    borrowings and cash are usable and investments are usable (a blank is valid only when the FY value was nil).
    """
    if frame is None or getattr(frame, "empty", True) or annual_end is None:
        return None
    try:
        end = pd.Timestamp(annual_end)
        columns = [(pd.Timestamp(c), c) for c in frame.columns if not pd.isna(pd.to_datetime(c, errors="coerce"))]
    except Exception:  # noqa: BLE001
        return None
    window = sorted([(ts, col) for ts, col in columns
                     if INTERIM_MIN_DAYS < (ts - end).days <= INTERIM_MAX_DAYS], key=lambda item: item[0])
    if not window:
        return None
    chosen_ts, chosen_col = window[-1]
    ttm_end = None if ttm_period_end in (None, "") else pd.Timestamp(ttm_period_end)
    if ttm_end is not None:
        near = [(ts, col) for ts, col in window if abs((ts - ttm_end).days) <= INTERIM_TTM_TOLERANCE_DAYS]
        if near:
            chosen_ts, chosen_col = near[-1]
    column = frame[[chosen_col]]
    column = column.apply(pd.to_numeric, errors="coerce") / CRORE
    column.columns = ["value"]

    def pick(aliases: list[str]) -> float | None:
        row = _pick_row(column.rename(columns={"value": 0}), aliases)
        if row is None or row.dropna().empty:
            return None
        return float(row.dropna().iloc[0])

    lease = pick(["Capital Lease Obligations"])
    if lease is None:
        lt_lease, cur_lease = pick(["Long Term Capital Lease Obligation"]), pick(["Current Capital Lease Obligation"])
        lease = None if lt_lease is None and cur_lease is None else (lt_lease or 0.0) + (cur_lease or 0.0)
    borrowings = pick(["Total Debt"])
    if borrowings is None:
        long_debt, cur_debt = pick(["Long Term Debt"]), pick(["Current Debt"])
        if long_debt is not None or cur_debt is not None:
            borrowings = (long_debt or 0.0) + (cur_debt or 0.0) + (lease or 0.0)
    cash = pick(_CASH_ALIASES)
    investments = pick(_NON_OP_YF_ALIASES)
    if investments is None and fy_investments == 0.0:
        investments = 0.0
    equity = pick(["Stockholders Equity", "Common Stock Equity"])
    minority = pick(["Minority Interest"])
    result: dict[str, Any] = {
        "latest_bs_date": chosen_ts.date().isoformat(), "latest_bs_is_interim": True,
        "latest_bs_borrowings_cr": borrowings if borrowings is not None and borrowings >= 0.0 else None,
        "latest_bs_cash_cr": cash if cash is not None and cash >= 0.0 else None,
        "latest_bs_investments_cr": investments if investments is not None and investments >= 0.0 else None,
        "latest_bs_equity_cr": equity,
        "latest_bs_lease_liabilities_cr": lease if lease is not None and lease >= 0.0 else None,
        "latest_bs_minority_interest_cr": minority if minority is not None and minority >= 0.0 else None,
    }
    if financial:
        if result["latest_bs_equity_cr"] is None or float(result["latest_bs_equity_cr"]) <= 0.0:
            return None
    elif None in (result["latest_bs_borrowings_cr"], result["latest_bs_cash_cr"], result["latest_bs_investments_cr"]):
        return None
    return result


def _has_banking_layout(frames: Sequence[pd.DataFrame]) -> bool:
    """True when any column-A label is specific to Screener's Bank / NBFC template."""
    return any(_norm(value).rstrip(" +:") in BANKING_LAYOUT_LABELS
               for frame in frames if frame is not None and not frame.empty for value in frame.iloc[:, 0])


def _read_optional_tabs(data: bytes) -> dict[str, pd.DataFrame]:
    """The formula-driven 'Balance Sheet' / 'Profit & Loss' tabs when readable (never raises)."""
    tabs: dict[str, pd.DataFrame] = {}
    try:
        engine = "xlrd" if data.startswith(_XLS_MAGIC) else "openpyxl"
        workbook = pd.ExcelFile(io.BytesIO(data), engine=engine)
        for name in workbook.sheet_names:
            if _norm(name) in ("balance sheet", "profit & loss"):
                tabs[_norm(name)] = workbook.parse(name, header=None)
    except Exception:  # noqa: BLE001 - optional evidence only
        return tabs
    return tabs


_TTM_EXTRA_KEYS: tuple[str, ...] = (
    "ttm_depreciation_cr", "ttm_ebitda_cr", "ttm_interest_cr", "ttm_net_income_cr", "ttm_prior_revenue_cr",
    "latest_quarter_revenue_cr", "prior_year_quarter_revenue_cr")


def _empty_ttm() -> dict:
    return {"ttm_revenue_cr": None, "ttm_ebit_cr": None, "ttm_available": False, "ttm_period_end": None,
            "ttm_reason": "no quarterly data", **{key: None for key in _TTM_EXTRA_KEYS}}


def _ttm_extra_fields(ttm: dict) -> dict[str, float | None]:
    """The TTM extras of a ``_parse_screener_ttm`` / ``_yf_ttm`` record as ``CompanyFinancials`` kwargs."""
    return {key: ttm.get(key) for key in _TTM_EXTRA_KEYS}


def _ttm_extras(sales: pd.Series, last4: pd.Index, ebit_ttm: float | None, *, dep: pd.Series | None,
                interest: pd.Series | None, net_profit: pd.Series | None) -> dict[str, float | None]:
    """TTM depreciation / EBITDA / interest / net income, the TTM one year earlier and the latest-quarter YoY pair.

    All series share one date index and one unit (INR Cr).  A component is ``None`` unless all four quarters exist.
    ``ttm_prior_revenue_cr`` needs eight consecutive quarters; ``prior_year_quarter_revenue_cr`` is the quarter ending
    350-380 days before the newest quarter.
    """
    def window_sum(series: pd.Series | None, index: pd.Index) -> float | None:
        if series is None:
            return None
        window = series.reindex(index)
        return float(window.sum()) if window.notna().all() else None

    dep_ttm = window_sum(dep, last4)
    out: dict[str, float | None] = {
        "ttm_depreciation_cr": dep_ttm,
        "ttm_ebitda_cr": (ebit_ttm + dep_ttm) if (ebit_ttm is not None and dep_ttm is not None) else None,
        "ttm_interest_cr": window_sum(interest, last4),
        "ttm_net_income_cr": window_sum(net_profit, last4),
        "ttm_prior_revenue_cr": None, "latest_quarter_revenue_cr": float(sales.loc[last4[-1]]),
        "prior_year_quarter_revenue_cr": None}
    position = list(sales.index).index(last4[-1])
    if position >= 2 * TTM_MIN_QUARTERS - 1:
        prior = sales.index[position - 2 * TTM_MIN_QUARTERS + 1: position - TTM_MIN_QUARTERS + 1]
        gaps = np.diff(prior.values).astype("timedelta64[D]").astype(float)
        end_gap = (pd.Timestamp(last4[-1]) - pd.Timestamp(prior[-1])).days
        if len(prior) == TTM_MIN_QUARTERS and np.all((gaps >= 60.0) & (gaps <= 130.0)) and 330 <= end_gap + 0 <= 400 \
                and sales.reindex(prior).notna().all():
            out["ttm_prior_revenue_cr"] = float(sales.loc[prior].sum())
    newest = pd.Timestamp(last4[-1])
    for ts, value in sales.items():
        if 350 <= (newest - pd.Timestamp(ts)).days <= 380 and pd.notna(value) and float(value) > 0.0:
            out["prior_year_quarter_revenue_cr"] = float(value)
    return out


def _cogs_ratio(cogs: pd.Series | None, revenue: pd.Series, index: pd.Index) -> float | None:
    """Latest-FY COGS / revenue, or ``None`` when COGS is undisclosed or implausible (<= 0 or > 1.5x revenue)."""
    if cogs is None:
        return None
    try:
        cost = float(cogs.reindex(index).astype(float).iloc[-1])
        rev = float(revenue.reindex(index).astype(float).iloc[-1])
    except (IndexError, TypeError, ValueError):
        return None
    if not (math.isfinite(cost) and math.isfinite(rev)) or rev <= 0.0 or cost <= 0.0 or cost > 1.5 * rev:
        return None
    return cost / rev


def _screener_dates(section: pd.DataFrame | None) -> pd.DatetimeIndex:
    """Period-end dates of a Screener section's 'Report Date' row (empty when absent)."""
    if section is None or section.empty:
        return pd.DatetimeIndex([])
    labels = section.iloc[:, 0].map(_norm)
    rows = labels[labels == "report date"]
    if rows.empty:
        return pd.DatetimeIndex([])
    dates = pd.to_datetime(section.loc[rows.index[0]].iloc[1:], errors="coerce").dropna()
    return pd.DatetimeIndex(dates).sort_values()


def _parse_screener_ttm(quarters: pd.DataFrame | None, latest_fy_end: pd.Timestamp | None) -> dict:
    """Trailing-twelve-month revenue / EBIT from the Screener 'QUARTERS' block (None / False when unusable).

    The last four consecutive quarters (gaps of 2-4 months) are summed: ``Sales`` for revenue and
    ``Profit before tax + Interest - Other Income`` for EBIT (the same definition as the annual EBIT), falling back to
    ``Operating Profit - Depreciation``.  The TTM is only flagged ``ttm_available`` when the newest quarter ends
    AFTER the latest fiscal year-end (otherwise it carries no information beyond the annual column).
    """
    out = _empty_ttm()
    if quarters is None or quarters.empty:
        return out
    labels = quarters.iloc[:, 0].map(_norm)
    date_rows = labels[labels == "report date"]
    if date_rows.empty:
        out["ttm_reason"] = "quarters block has no Report Date row"
        return out
    dates = pd.to_datetime(quarters.loc[date_rows.index[0]].iloc[1:], errors="coerce")
    valid = dates.notna()

    def series(aliases: list[str]) -> pd.Series | None:
        for alias in aliases:
            hit = labels[labels == _norm(alias)]
            if not hit.empty:
                values = pd.to_numeric(quarters.loc[hit.index[0]].iloc[1:][valid], errors="coerce")
                out_s = pd.Series(values.to_numpy(dtype=float), index=pd.DatetimeIndex(dates[valid]))
                out_s = out_s[~out_s.index.duplicated(keep="last")].sort_index()
                return out_s
        return None

    sales = series(["Sales", "Revenue"])
    if sales is None:
        out["ttm_reason"] = "quarters block has no Sales row"
        return out
    sales = sales.dropna()
    if len(sales) < TTM_MIN_QUARTERS:
        out["ttm_reason"] = f"only {len(sales)} quarters available"
        return out
    last4 = sales.index[-TTM_MIN_QUARTERS:]
    gaps = np.diff(last4.values).astype("timedelta64[D]").astype(float)
    if not np.all((gaps >= 60.0) & (gaps <= 130.0)):
        out["ttm_reason"] = "the last four quarters are not consecutive"
        return out
    pbt, interest, other = series(["Profit before tax"]), series(["Interest"]), series(["Other Income"])
    op_profit, dep = series(["Operating Profit"]), series(["Depreciation"])
    ebit_q: pd.Series | None = None
    if pbt is not None and interest is not None:
        ebit_q = pbt + interest - (other.reindex(pbt.index).fillna(0.0) if other is not None else 0.0)
    elif op_profit is not None:
        ebit_q = op_profit - (dep.reindex(op_profit.index).fillna(0.0) if dep is not None else 0.0)
    rev_ttm = float(sales.loc[last4].sum())
    ebit_ttm = None
    if ebit_q is not None:
        window = ebit_q.reindex(last4)
        if window.notna().all():
            ebit_ttm = float(window.sum())
    newest = pd.Timestamp(last4[-1])
    fresh = latest_fy_end is None or newest > pd.Timestamp(latest_fy_end) + pd.Timedelta(days=45)
    out.update({"ttm_revenue_cr": rev_ttm, "ttm_ebit_cr": ebit_ttm, "ttm_period_end": newest.date().isoformat(),
                "ttm_available": bool(fresh and ebit_ttm is not None and rev_ttm > 0.0),
                "ttm_reason": ("ok" if fresh else "newest quarter coincides with the latest fiscal year-end")
                if ebit_ttm is not None else "EBIT components missing from the quarters block"})
    out.update(_ttm_extras(sales, last4, ebit_ttm, dep=dep, interest=interest, net_profit=series(["Net profit"])))
    return out


def _yf_ttm(tk: Any, latest_fy_end: Any = None) -> dict:
    """TTM revenue / EBIT (INR Cr) from Yahoo quarterly statements; every failure -> the empty record."""
    out = _empty_ttm()
    try:
        frame = getattr(tk, "quarterly_financials", None)
        if frame is None or getattr(frame, "empty", True):
            frame = getattr(tk, "quarterly_income_stmt", None)
        if frame is None or getattr(frame, "empty", True):
            return out
        frame = frame.loc[:, sorted(frame.columns)]
        rev = _pick_row(frame, ["Total Revenue", "Operating Revenue"])
        ebit = _pick_row(frame, ["Operating Income", "EBIT"])
        if rev is None:
            return out
        rev = rev.dropna()
        if len(rev) < TTM_MIN_QUARTERS:
            out["ttm_reason"] = f"only {len(rev)} quarters available"
            return out
        last4 = rev.index[-TTM_MIN_QUARTERS:]
        rev_ttm = float(rev.loc[last4].sum()) / CRORE
        ebit_ttm = (float(ebit.reindex(last4).sum()) / CRORE
                    if ebit is not None and ebit.reindex(last4).notna().all() else None)
        newest = pd.Timestamp(last4[-1])
        fresh = latest_fy_end is None or newest > pd.Timestamp(latest_fy_end) + pd.Timedelta(days=45)
        out.update({"ttm_revenue_cr": rev_ttm, "ttm_ebit_cr": ebit_ttm, "ttm_period_end": newest.date().isoformat(),
                    "ttm_available": bool(fresh and ebit_ttm is not None and rev_ttm > 0.0),
                    "ttm_reason": "ok" if fresh else "newest quarter coincides with the latest fiscal year-end"})

        def cr(row: pd.Series | None) -> pd.Series | None:
            return None if row is None else row.astype(float) / CRORE

        try:
            out.update(_ttm_extras(
                rev.astype(float) / CRORE, last4, ebit_ttm,
                dep=cr(_pick_row(frame, ["Reconciled Depreciation", "Depreciation And Amortization In Income Statement",
                                         "Depreciation Amortization Depletion Income Statement"])),
                interest=cr(_pick_row(frame, ["Interest Expense", "Interest Expense Non Operating"])),
                net_profit=cr(_pick_row(frame, ["Net Income", "Net Income Common Stockholders"]))))
        except Exception:  # noqa: BLE001 - extras are optional
            pass
    except Exception as exc:  # noqa: BLE001 - optional enrichment must never sink the ingestion
        out["ttm_reason"] = f"Yahoo quarterly statements unavailable ({type(exc).__name__})"
    return out


def _week_52_range(low: Any, high: Any) -> tuple[float | None, float | None]:
    """Validated (low, high) pair: both positive and ``low <= high``, else ``(None, None)``."""
    lo, hi = _safe_float(low), _safe_float(high)
    if lo is None or hi is None or lo <= 0.0 or hi <= 0.0 or lo > hi:
        return None, None
    return float(lo), float(hi)


def _ticker_from_source(file_or_path: Any) -> str:
    """Guess a ticker from a file name ('ITC.xlsx' -> 'ITC', 'ITC (1).xlsx' -> 'ITC'); else 'SCREENER_UPLOAD'."""
    name = file_or_path if isinstance(file_or_path, (str, Path)) else getattr(file_or_path, "name", "")
    stem = sanitize_ticker(Path(str(name)).stem).upper() if name else ""
    return stem or "SCREENER_UPLOAD"


def _meta_text(value: Any) -> str:
    """Clean META cell text: '' for None / NaN / blank, else the stripped string."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    return str(value).strip()


_XLSX_MAGIC: bytes = b"PK\x03\x04"
_XLS_MAGIC: bytes = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def _source_bytes(file_or_path: Any) -> bytes:
    """Read the whole workbook into memory from a path, bytes, BytesIO or UploadedFile.

    File-like objects are rewound first, so a Streamlit rerun that already
    consumed the pointer can never produce an empty read.
    """
    try:
        if isinstance(file_or_path, (str, Path)):
            return Path(file_or_path).read_bytes()
        if isinstance(file_or_path, (bytes, bytearray)):
            return bytes(file_or_path)
        if hasattr(file_or_path, "getvalue"):
            data = file_or_path.getvalue()
        elif hasattr(file_or_path, "read"):
            if hasattr(file_or_path, "seek"):
                file_or_path.seek(0)
            data = file_or_path.read()
        else:
            raise TypeError(f"unsupported source type {type(file_or_path).__name__}")
    except Exception as exc:
        raise DataIngestionError(f"Could not read the Screener file: {exc}") from exc
    return data.encode("utf-8") if isinstance(data, str) else bytes(data)


def _read_screener_raw(file_or_path: Any) -> pd.DataFrame:
    """Open a Screener.in export and return its raw 'Data Sheet' (header=None).

    Handles .xlsx (openpyxl) and, when ``xlrd`` is installed, legacy .xls.  The
    content is sniffed by magic bytes (not the file extension), so a renamed,
    truncated, empty or HTML (e.g. login page) download produces a clear
    ``DataIngestionError`` instead of a ``BadZipFile`` / ``EmptyDataError`` crash.
    """
    data = _source_bytes(file_or_path)
    if not data.strip():
        raise DataIngestionError(
            "The uploaded file is empty (0 bytes). On Screener.in click 'Export to Excel' again and "
            "upload the downloaded file.")
    if data.startswith(_XLSX_MAGIC):
        engine = "openpyxl"
    elif data.startswith(_XLS_MAGIC):
        engine = "xlrd"
    else:
        head = data[:300].lstrip().lower()
        if head.startswith((b"<!doctype", b"<html", b"<?xml", b"<head", b"<body")):
            raise DataIngestionError(
                "The uploaded file is a web page, not an Excel workbook (often a Screener.in login page). "
                "Log in to Screener.in, click 'Export to Excel' and upload the downloaded .xlsx file.")
        raise DataIngestionError(
            "The uploaded file is not a valid Excel workbook (.xlsx). Upload the file exactly as "
            "downloaded from Screener.in's 'Export to Excel' button.")

    try:
        workbook = pd.ExcelFile(io.BytesIO(data), engine=engine)
    except ImportError as exc:
        raise DataIngestionError(
            "This is a legacy .xls workbook, which needs the optional 'xlrd' package "
            "(pip install xlrd). Alternatively re-save it as .xlsx and upload again.") from exc
    except zipfile.BadZipFile as exc:
        raise DataIngestionError(
            "The Excel file is corrupt or incomplete (bad ZIP structure). Download it again from "
            "Screener.in and re-upload.") from exc
    except Exception as exc:
        raise DataIngestionError(
            f"Could not open the Excel workbook ({type(exc).__name__}). The file looks corrupt or is not "
            "a Screener.in export; download it again and re-upload.") from exc

    sheet = next((n for n in workbook.sheet_names if _norm(n) == "data sheet"), None)
    if sheet is None:
        raise DataIngestionError(
            f"'Data Sheet' tab not found (found: {workbook.sheet_names}). This does not look like a "
            "Screener.in 'Export to Excel' workbook.")
    try:
        raw = workbook.parse(sheet, header=None)
    except Exception as exc:
        raise DataIngestionError(f"Could not read the 'Data Sheet' tab ({type(exc).__name__}): {exc}") from exc
    if raw.empty or raw.shape[1] < 2:
        raise DataIngestionError("The 'Data Sheet' tab is empty; this is not a complete Screener.in export.")
    return raw


def parse_screener_excel(
    file_or_path: Any, lookback_years: int = 10, *,
    ticker: str | None = None, sector: str | None = None, beta: float | None = None,
    company_name: str | None = None, fetch_beta: bool = True, enrichment_fetcher: Any = None,
) -> CompanyFinancials:
    """Parse a Screener.in 'Export to Excel' workbook ('Data Sheet' tab).

    Reads the META block (name, current price, market cap, share count) and the
    PROFIT & LOSS, BALANCE SHEET and CASH FLOW blocks (all already in INR Cr),
    slices the newest ``lookback_years`` (clamped to [3, 10]) and returns them
    oldest -> newest.  Labels are matched case-insensitively.

    Mapping / derivations (Screener has no EBIT, EBITDA, capex or NWC rows):
        * ebitda = PBT + Interest + Depreciation - Other Income
        * ebit   = ebitda - Depreciation
        * total_equity = Equity Share Capital + Reserves
        * capex  = change in Net Block + change in CWIP + Depreciation (>= 0);
                   oldest sheet year falls back to |Cash from Investing|
        * change_in_nwc = change in [(Other Assets - Cash & Bank) - Other Liabilities]
        * dividends_paid = "Dividend Amount" row when present, else 0.0 (logged)
        * lease_liabilities, minority_interest: taken from the sheet when a row exists, else 0.0 (logged;
          ``leases_imputed_zero`` is set and the NCI-leakage detector runs)
        * total_debt = Borrowings - lease_liabilities (Screener Borrowings include Ind AS 116 leases)

    v2.1 additions: capex prefers the direct ``Fixed assets purchased`` row (when the export carries it) over the
    Net Block derivation (whose <= 0 years are flagged and excluded from sales-to-capital);
    ``Investments`` -> ``non_operating_investments``; DSO / DIO / DPO from ``Receivables`` / ``Inventory`` /
    payables rows (COGS proxy = Raw Material Cost + Power and Fuel + Other Mfr. Exp, else revenue); ``beta`` is the
    caller value (``user_override``), else the 2-year NSE regression, else the sector bottom-up beta -- never a
    silent 1.0.  ``fetch_beta=False`` skips the download.

    Robustness: the source is read fully into memory and sniffed by content
    (.xlsx via openpyxl, legacy .xls via xlrd when installed), so a Streamlit
    ``UploadedFile``, a ``BytesIO`` whose pointer was already consumed, a path or raw
    bytes all work.  Every failure mode (empty, HTML, corrupt, wrong workbook,
    missing blocks) is reported as a ``DataIngestionError`` with a user-facing message.

    Args:
        file_or_path: Path, bytes, file object, BytesIO or Streamlit UploadedFile.
        lookback_years: Years requested, clamped to [3, 10].
        ticker: Optional symbol; defaults to the file name stem.
        sector: Optional sector label; defaults to "Diversified".
        beta: Optional beta (> 0) -> ``beta_source = "user_override"``; otherwise regression / bottom-up.
        fetch_beta: ``False`` skips the regression download (offline) and uses the bottom-up beta.  It also disables
            the optional Yahoo lookups for the interim balance sheet and the industry label.
        enrichment_fetcher: Optional ``callable(symbol) -> {"symbol", "industry", "sector",
            "quarterly_balance_sheet"}`` replacing the Yahoo lookup (offline tests / custom data); supplying it
            enables the lookup even when ``fetch_beta`` is ``False``.
        company_name: Optional display name used only when the sheet's META
            'Company Name' cell is blank (e.g. the name picked in the NSE selector).

    Returns:
        A validated ``CompanyFinancials`` with ``data_source="Screener.in"``.

    Raises:
        DataIngestionError: unreadable / corrupt / non-Screener workbook, or
            missing Sales / price / market-cap data.
    """
    warnings: list[str] = []
    lookback = _clamp_lookback(lookback_years, warnings)
    data = _source_bytes(file_or_path)       # read once: some streams cannot be re-read
    raw = _read_screener_raw(data)
    try:
        return _build_screener_company(
            raw, file_or_path, lookback, warnings, tabs=_read_optional_tabs(data),
            ticker=ticker, sector=sector, beta=beta, company_name=company_name, fetch_beta=fetch_beta,
            enrichment_fetcher=enrichment_fetcher)
    except DataIngestionError:
        raise
    except Exception as exc:  # any shape surprise inside a non-standard workbook
        raise DataIngestionError(
            f"The workbook could not be interpreted as a Screener.in export "
            f"({type(exc).__name__}: {exc}). Download a fresh 'Export to Excel' file and retry.") from exc


def _build_screener_company(
    raw: pd.DataFrame, file_or_path: Any, lookback: int, warnings: list[str], *,
    ticker: str | None, sector: str | None, beta: float | None, company_name: str | None,
    fetch_beta: bool = True, tabs: dict[str, pd.DataFrame] | None = None, enrichment_fetcher: Any = None,
) -> CompanyFinancials:
    """Turn a raw Screener 'Data Sheet' into a validated ``CompanyFinancials``."""
    meta, sections = _split_screener_sections(raw)
    if "profit & loss" not in sections:
        raise DataIngestionError("'Data Sheet' has no PROFIT & LOSS block; this does not look like a "
                                 "Screener.in 'Export to Excel' workbook.")
    tabs = tabs or {}
    pl_dates = _screener_dates(sections.get("profit & loss"))
    annual_end = pl_dates.max() if len(pl_dates) else None
    pl = _screener_block(sections.get("profit & loss"))
    bs = _screener_block(sections.get("balance sheet"), annual_end)
    cf = _screener_block(sections.get("cash flow"), annual_end)
    banking = _has_banking_layout([raw, *tabs.values()])

    sales = _pick_block(pl, ["Sales", "Revenue", "Interest Earned", "Revenue from operations"])
    if sales is None or sales.dropna().empty:
        raise DataIngestionError("Profit & Loss 'Sales' row not found in Data Sheet.")
    all_years = list(sales.dropna().index)
    years = all_years[-lookback:]
    if len(years) < lookback:
        warnings.append(f"Sheet holds only {len(years)} fiscal years; requested {lookback}.")
    tag = f"[SCREENER.IN {years[0]}-{years[-1]}]"
    values, tags = _new_frames(years)
    idx = values.index
    all_idx = pd.Index(all_years)

    def row(block: dict[str, pd.Series], aliases: list[str]) -> pd.Series:
        """Aligned (full-history) series; NaN when the row is absent."""
        found = _pick_block(block, aliases)
        return pd.Series(np.nan, index=all_idx, dtype=float) if found is None else found.reindex(all_idx)

    # --- Direct mappings ----------------------------------------------------- #
    _fill_direct(values, tags, "revenue", sales, tag, warnings, "Sales")
    _fill_direct(values, tags, "depreciation", _pick_block(pl, ["Depreciation"]), tag, warnings, "Depreciation")
    _fill_direct(values, tags, "interest_expense", _pick_block(pl, ["Interest"]), tag, warnings, "Interest")
    _fill_direct(values, tags, "ebt", _pick_block(pl, ["Profit before tax"]), tag, warnings, "Profit before tax")
    _fill_direct(values, tags, "tax_expense", _pick_block(pl, ["Tax"]), tag, warnings, "Tax")
    _fill_direct(values, tags, "net_income", _pick_block(pl, ["Net profit"]), tag, warnings, "Net profit")
    _fill_direct(values, tags, "total_debt", _pick_block(bs, ["Borrowings"]), tag, warnings, "Borrowings")
    _fill_direct(values, tags, "cash_and_equivalents", _pick_block(bs, ["Cash & Bank", "Cash and Bank"]),
                 tag, warnings, "Cash & Bank")
    _fill_direct(values, tags, "lease_liabilities", _pick_block(bs, ["Lease Liabilities"]),
                 tag, [], "Lease Liabilities")
    _fill_direct(values, tags, "minority_interest", _pick_block(bs, ["Minority Interest"]),
                 tag, [], "Minority Interest")

    # --- Derived: equity, EBITDA, EBIT ------------------------------------- #
    equity = row(bs, ["Equity Share Capital"]) + row(bs, ["Reserves"])
    _fill_derived(values, tags, "total_equity", equity, warnings, "Equity Share Capital + Reserves")

    other_income = row(pl, ["Other Income"])
    if other_income.isna().all():
        warnings.append("Other Income row missing; EBITDA/EBIT may include non-operating income.")
    ebitda_full = (row(pl, ["Profit before tax"]) + row(pl, ["Interest"]) + row(pl, ["Depreciation"])
                   - other_income.fillna(0.0))
    _fill_derived(values, tags, "ebitda", ebitda_full, warnings,
                  "PBT + Interest + Depreciation - Other Income")
    _fill_derived(values, tags, "ebit", ebitda_full - row(pl, ["Depreciation"]), warnings,
                  "EBITDA - Depreciation")

    # --- Capex: direct 'Fixed assets purchased' first, then derivation ---------- #
    fixed_assets_purchased = _pick_block(cf, ["Fixed assets purchased", "Purchase of fixed assets"])
    if fixed_assets_purchased is not None:
        _fill_direct(values, tags, "capex", fixed_assets_purchased, tag, [], "Fixed assets purchased")
        warnings.append("capex: direct 'Fixed assets purchased' cash-flow row used (cash outflow -> magnitude).")
    net_block = row(bs, ["Net Block"])
    cwip = row(bs, ["Capital Work in Progress", "CWIP"]).fillna(0.0)
    capex_full = net_block.diff() + cwip.diff() + row(pl, ["Depreciation"])
    if (capex_full.reindex(idx) < 0).any():
        warnings.append("capex: negative implied capex (asset disposals) floored at 0.")
    _fill_derived(values, tags, "capex", capex_full.clip(lower=0.0), warnings,
                  "change in Net Block + change in CWIP + Depreciation")
    _fill_derived(values, tags, "capex", (-row(cf, ["Cash from Investing Activity"])).clip(lower=0.0),
                  warnings, "|Cash from Investing Activity| (no prior-year balance sheet)")

    # --- Derived: change in NWC ---------------------------------------------- #
    nwc = (row(bs, ["Other Assets"]) - row(bs, ["Cash & Bank", "Cash and Bank"]).fillna(0.0)
           - row(bs, ["Other Liabilities"]))
    _fill_derived(values, tags, "change_in_nwc", nwc.diff(), warnings,
                  "change in (Other Assets - Cash & Bank - Other Liabilities)")

    # --- Documented structural gaps ------------------------------------------ #
    if tags["lease_liabilities"].eq("").all():
        warnings.append("lease_liabilities: not reported separately by Screener (any Ind AS 116 liability is "
                        "already inside Borrowings); set to 0.0 and flagged leases_imputed_zero.")
    if tags["minority_interest"].eq("").all():
        warnings.append("minority_interest: not in Screener Data Sheet; set to 0.0 (NCI-leakage detector runs).")

    _impute_zero(values, tags, warnings)
    _enforce_positive(values, warnings)
    lease_info = _net_leases_from_borrowings(
        values, tags, tags["total_debt"] == tag, warnings, "Screener Borrowings")

    dividends, dividends_tag = _build_dividends(
        idx, _pick_block(pl, ["Dividend Amount", "Dividend"]), None, values["net_income"], tag, warnings)
    values["dividends_paid"] = dividends

    # --- Scalars ---------------------------------------------------------------- #
    price = _safe_float(meta.get("current price"))
    market_cap = _safe_float(meta.get("market capitalization"))
    if not price or price <= 0:
        raise DataIngestionError("'Current Price' missing from Screener META block.")
    if not market_cap or market_cap <= 0:
        raise DataIngestionError("'Market Capitalization' missing from Screener META block.")

    implied_shares = market_cap / price
    shares = _safe_float(meta.get("number of shares"))
    shares_tag = tag
    if shares and shares > 1e6:
        shares /= CRORE
        warnings.append("diluted_shares_cr: META share count was absolute; converted to Crores.")
    if not shares or abs(shares / implied_shares - 1.0) > 0.25:
        if shares:
            warnings.append("diluted_shares_cr: META share count inconsistent with market cap / "
                            "price; used market cap / price.")
        else:
            warnings.append("diluted_shares_cr: META share count missing; used market cap / price.")
        shares, shares_tag = implied_shares, TAG_DERIVED
    warnings.append("Screener provides basic (not diluted) shares; used as diluted_shares_cr.")

    symbol = ((sanitize_ticker(ticker) if ticker else "") or _ticker_from_source(file_or_path)).strip().upper()
    meta_name = _meta_text(meta.get("company name"))
    if meta_name:
        name, name_tag = meta_name, tag
    elif company_name and company_name.strip():
        name, name_tag = company_name.strip(), TAG_DERIVED
        warnings.append("company_name: META 'Company Name' blank; used the selected NSE company name.")
    else:
        name, name_tag = symbol, TAG_DERIVED

    # --: optional Yahoo enrichment (interim balance sheet / industry label), fetched at most once ---- #
    fetch_enrichment = bool(fetch_beta or enrichment_fetcher is not None)
    enrich_cache: dict[str, Any] = {}

    def _enrichment() -> dict[str, Any]:
        if "value" not in enrich_cache:
            base_symbol = _valid_nse_symbol(symbol)
            fetcher = enrichment_fetcher or _fetch_yf_enrichment
            try:
                if base_symbol is None:
                    raise ValueError(f"'{symbol}' is not a valid NSE symbol")
                enrich_cache["value"] = _call_with_timeout(lambda: fetcher(base_symbol), ENRICHMENT_TIMEOUT_S) or {}
            except BaseException as exc:  # noqa: BLE001 - optional enrichment must never sink the ingestion
                enrich_cache["value"] = {}
                warnings.append(f"yahoo enrichment unavailable ({type(exc).__name__}: {str(exc)[:100]}).")
        return enrich_cache["value"]

    industry_info = _extract_granular_industry(meta, raw, tabs)
    if sector:
        sector_value, sector_tag = sector, TAG_DERIVED
    elif banking:
        sector_value, sector_tag = "Banking/NBFC", TAG_DERIVED
        warnings.append("sector: Bank / NBFC statement layout detected; set to 'Banking/NBFC'.")
    elif industry_info["sector"] or industry_info["granular"]:
        sector_value, sector_tag = industry_info["sector"] or industry_info["granular"], TAG_DERIVED
        warnings.append(f"sector: taken from the Screener export ('{sector_value}').")
    else:
        sector_value, sector_tag = "Diversified", TAG_IMPUTED_DEFAULT
        warnings.append("sector: not in Screener export; defaulted to 'Diversified'.")
    # --- v2.1: non-operating investments, leases metadata, WC days, capex / NCI guards, beta ----- #
    industry = industry_info["granular"]
    sector_label = resolve_sector_label(sector_value, industry)
    if sector_label == "Diversified" and fetch_enrichment:
        # Nothing in the workbook resolved to a granular sector: ask Yahoo for its sector / industry labels.
        fetched = _enrichment()
        yf_industry, yf_sector = _clean_industry_text(fetched.get("industry")), _clean_industry_text(fetched.get("sector"))
        if yf_industry or yf_sector:
            industry = industry or yf_industry
            if sector_tag == TAG_IMPUTED_DEFAULT and yf_sector:
                sector_value, sector_tag = yf_sector, TAG_DERIVED
            sector_label = resolve_sector_label(sector_value, industry)
            warnings.append(f"industry: Yahoo labels used ('{yf_sector}' / '{yf_industry}') -> {sector_label}.")
    if sector_label == "Diversified" and not industry:
        _sym_root = re.sub(r"\.(?:NS|BO)$", "", str(symbol or "").strip().upper())
        _FALLBACK_INDUSTRY = {
            "ITC": "Tobacco", "GODFRYPHLP": "Tobacco", "VSTIND": "Tobacco",
            "RELIANCE": "Oil & Gas", "ONGC": "Oil & Gas", "BPCL": "Oil & Gas", "IOC": "Oil & Gas",
            "TCS": "IT Services", "INFY": "IT Services", "WIPRO": "IT Services", "HCLTECH": "IT Services", "TECHM": "IT Services",
            "HINDUNILVR": "FMCG", "NESTLEIND": "FMCG", "BRITANNIA": "FMCG", "DABUR": "FMCG", "MARICO": "FMCG", "TATACONSUM": "FMCG",
            "LT": "Infrastructure", "SUNPHARMA": "Pharmaceuticals", "DRREDDY": "Pharmaceuticals", "CIPLA": "Pharmaceuticals",
            "TATASTEEL": "Metals & Mining", "HINDALCO": "Metals & Mining", "JSWSTEEL": "Metals & Mining", "VEDL": "Metals & Mining",
            "ULTRACEMCO": "Cement", "AMBUJACEM": "Cement", "SHREECEM": "Cement",
            "MARUTI": "Automobiles", "M&M": "Automobiles", "TATAMOTORS": "Automobiles", "BAJAJ-AUTO": "Automobiles",
            "BHARTIARTL": "Telecom", "ASIANPAINT": "Chemicals", "PIDILITIND": "Chemicals",
            "TITAN": "Consumer Discretionary", "TRENT": "Retail", "NTPC": "Power/Utilities", "POWERGRID": "Power/Utilities",
            "HDFCBANK": "Banking/NBFC", "ICICIBANK": "Banking/NBFC", "SBIN": "Banking/NBFC", "KOTAKBANK": "Banking/NBFC",
            "AXISBANK": "Banking/NBFC", "INDUSINDBK": "Banking/NBFC", "BANKBARODA": "Banking/NBFC", "PNB": "Banking/NBFC",
            "CANBK": "Banking/NBFC", "FEDERALBNK": "Banking/NBFC", "IDFCFIRSTB": "Banking/NBFC", "BANDHANBNK": "Banking/NBFC",
            "BAJFINANCE": "Banking/NBFC", "BAJAJFINSV": "Banking/NBFC",
        }
        _nm_up = str(company_name or meta.get("Company Name") or "").upper()
        if _sym_root in _FALLBACK_INDUSTRY:
            industry = _FALLBACK_INDUSTRY[_sym_root]
            sector_label = resolve_sector_label(sector_value, industry)
            if sector_tag == TAG_IMPUTED_DEFAULT and sector_label != "Diversified":
                sector_value, sector_tag = sector_label, TAG_DERIVED
            warnings.append(f"industry: Screener & Yahoo labels unavailable; mapped {_sym_root} -> {sector_label}.")
        elif any(k in _nm_up for k in (" BANK", "FINSERV", "FINANCE LTD", "NBFC", "HOUSING FIN")):
            industry = "Banking/NBFC"
            sector_value, sector_tag = "Banking/NBFC", TAG_DERIVED
            sector_label = "Banking/NBFC"
            warnings.append(f"sector: bank/NBFC keyword detected in company name '{_nm_up}'; set to 'Banking/NBFC'.")
    if not industry and sector_value and sector_value != "Diversified":
        industry = _clean_industry_text(sector_value)
    non_op, non_op_tag = _build_balance_series(
        idx, _pick_block(bs, ["Investments"]), tag, warnings, "non_operating_investments")
    values["non_operating_investments"] = non_op
    leases_imputed_zero = bool((tags["lease_liabilities"] == TAG_IMPUTED_ZERO).all())

    def _cost_part(label: str) -> pd.Series | None:
        found = _pick_block(pl, [label])
        return None if found is None else found.reindex(all_idx).fillna(0.0)

    cogs_parts = [part for part in (_cost_part("Raw Material Cost"), _cost_part("Power and Fuel"),
                                    _cost_part("Other Mfr. Exp")) if part is not None]
    cogs_proxy = sum(cogs_parts[1:], cogs_parts[0]) if (cogs_parts and _cost_part("Raw Material Cost")
                                                         is not None) else None
    wc_values, wc_sources = _compute_working_capital_days(
        index=idx, revenue=values["revenue"], receivables=_pick_block(bs, ["Receivables"]),
        inventory=_pick_block(bs, ["Inventory"]),
        payables=_pick_block(bs, ["Trade Payables", "Accounts Payable", "Payables"]),
        cogs=cogs_proxy, sector_label=sector_label, warnings=warnings)
    cogs_pct = _cogs_ratio(cogs_proxy, values["revenue"], idx)
    capex_years = _capex_anomaly_years(values, tags, warnings)
    nci = _detect_nci_leakage(values, sector_label, warnings)
    beta_value, beta_source, beta_tag, beta_diag = _resolve_beta(
        symbol=symbol, sector=sector_value, industry=industry, df=values, market_cap_cr=float(market_cap),
        user_beta=beta, fetch=fetch_beta, downloader=None, warnings=warnings)
    # --- v3.0: TTM run-rate (QUARTERS block), 52-week range (META, when present), fixed-asset base ------ #
    ttm = _parse_screener_ttm(sections.get("quarters"), annual_end)
    if ttm["ttm_available"]:
        warnings.append(f"ttm: trailing four quarters to {ttm['ttm_period_end']} -> revenue "
                        f"{ttm['ttm_revenue_cr']:,.0f} Cr, EBIT {ttm['ttm_ebit_cr']:,.0f} Cr.")
    wk_low, wk_high = _week_52_range(
        next((meta[k] for k in meta if _norm(k) in ("52 week low", "52w low", "52 weeks low", "low 52 week")), None),
        next((meta[k] for k in meta if _norm(k) in ("52 week high", "52w high", "52 weeks high", "high 52 week")), None))
    fixed_assets = (net_block.reindex(idx).astype(float) + cwip.reindex(idx).astype(float)
                    if not net_block.isna().all() else None)

    lineage = {
        "ticker": TAG_DERIVED, "company_name": name_tag, "sector": sector_tag,
        "currency": TAG_DERIVED, "data_source": TAG_DERIVED,
        "current_price": tag, "diluted_shares_cr": shares_tag, "market_cap_cr": tag,
        "beta": beta_tag, "historical_years": TAG_DERIVED,
        "non_operating_investments_cr": non_op_tag,
        "estimated_minority_interest_cr": TAG_DERIVED if nci["detected"] else TAG_IMPUTED_ZERO,
        "dso_days": tag if wc_sources["dso_days"] == "historical" else TAG_SECTOR_BENCHMARK,
        "dio_days": tag if wc_sources["dio_days"] == "historical" else TAG_SECTOR_BENCHMARK,
        "dpo_days": tag if wc_sources["dpo_days"] == "historical" else TAG_SECTOR_BENCHMARK,
    }
    lineage.update(_lineage_from_tags(tags))
    lineage["dividends_paid"] = dividends_tag
    lineage["non_operating_investments"] = non_op_tag

    # --: latest balance sheet (interim stays outside the annual frame) --------------------- #
    last_year = years[-1]
    fy_cash = float(values.loc[last_year, "cash_and_equivalents"])
    fy_investments = float(non_op.iloc[-1])
    fy_equity = float(values.loc[last_year, "total_equity"])
    fy_borrowings = lease_info["fy_borrowings_cr"]
    latest_bs: dict[str, Any] = {
        "latest_bs_date": None if annual_end is None else annual_end.date().isoformat(),
        "latest_bs_is_interim": False, "latest_bs_borrowings_cr": fy_borrowings,
        "latest_bs_cash_cr": fy_cash, "latest_bs_investments_cr": fy_investments,
        "latest_bs_equity_cr": fy_equity}
    when, column = _find_interim_column(
        [_dated_rows(sections.get("balance sheet")), _dated_rows(tabs.get("balance sheet"))], annual_end)
    interim_source = ""
    if when is not None:
        def interim_value(fy_value: float | None, *aliases: str) -> float | None:
            for alias in aliases:
                if alias in column:
                    return column[alias] if column[alias] >= 0.0 else None
            return 0.0 if fy_value == 0.0 else None     # a blank cell is valid only when FY was also nil

        share_capital = next((column[k] for k in ("equity share capital", "equity capital", "share capital")
                              if k in column), None)
        reserves = column.get("reserves")
        latest_bs = {
            "latest_bs_date": when.date().isoformat(), "latest_bs_is_interim": True,
            "latest_bs_borrowings_cr": interim_value(fy_borrowings, "borrowings"),
            "latest_bs_cash_cr": interim_value(fy_cash, "cash & bank", "cash and bank"),
            "latest_bs_investments_cr": interim_value(fy_investments, "investments"),
            "latest_bs_equity_cr": (None if share_capital is None or reserves is None
                                    else share_capital + reserves),
            "latest_bs_lease_liabilities_cr": column.get("lease liabilities"),
            "latest_bs_minority_interest_cr": column.get("minority interest")}
        if banking:
            missing = (["Book Equity (Share Capital + Reserves)"]
                       if (latest_bs["latest_bs_equity_cr"] is None or float(latest_bs["latest_bs_equity_cr"]) <= 0.0)
                       else [])
        else:
            missing = [label for key, label in (("latest_bs_borrowings_cr", "Borrowings"),
                                                ("latest_bs_cash_cr", "Cash & Bank"),
                                                ("latest_bs_investments_cr", "Investments"))
                       if latest_bs[key] is None]
        if missing:
            warnings.append(f"interim balance sheet {when.date()}: {missing} not usable; the valuation bridge "
                            f"stays on {last_year} to avoid mixing dates.")
            lineage["bs_anchor_date"] = f"{annual_end.date()} ({last_year}; interim {when.date()} incomplete)"
        else:
            interim_source = "Screener interim balance sheet"
            warnings.append(f"interim balance sheet {when.date()} available for the valuation bridge; annual "
                            f"history stays fiscal-year aligned through {last_year}.")
            lineage["bs_anchor_date"] = f"{when.date()} (interim balance sheet {tag})"
    elif annual_end is not None:
        lineage["bs_anchor_date"] = f"{annual_end.date()} (fiscal year-end balance sheet)"

    # --: Screener lacks a usable interim column but a TTM anchor exists -> Yahoo quarterly balance sheet --- #
    if not interim_source and ttm["ttm_available"] and fetch_enrichment and annual_end is not None:
        fetched = _enrichment()
        fallback = None
        try:
            fallback = _interim_from_quarterly(
                fetched.get("quarterly_balance_sheet"), annual_end, ttm.get("ttm_period_end"),
                fy_investments=fy_investments, fy_cash=fy_cash, financial=banking)
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"yahoo quarterly balance sheet could not be read ({type(exc).__name__}).")
        if fallback is not None:
            latest_bs = fallback
            interim_source = f"Yahoo Finance quarterly balance sheet ({fetched.get('symbol') or symbol})"
            lineage["bs_anchor_date"] = f"{fallback['latest_bs_date']} (interim balance sheet {TAG_YFINANCE})"
            warnings.append(
                f"interim balance sheet: Screener has no usable interim column; the Yahoo quarterly balance sheet "
                f"dated {fallback['latest_bs_date']} (TTM period end {ttm.get('ttm_period_end')}) feeds cash, "
                "investments and debt in the valuation bridge (Yahoo cash includes short-term investments).")
        else:
            warnings.append("interim balance sheet: neither Screener nor Yahoo supplied a usable column for the TTM "
                            "date; the bridge stays on the fiscal year-end balance sheet.")
    if interim_source and ttm.get("ttm_period_end"):
        try:
            gap_days = abs((pd.Timestamp(latest_bs["latest_bs_date"]) - pd.Timestamp(ttm["ttm_period_end"])).days)
            if gap_days > 45:
                warnings.append(f"interim balance sheet {latest_bs['latest_bs_date']} is {gap_days} days from the "
                                f"TTM period end {ttm['ttm_period_end']}; dates are not aligned.")
        except (TypeError, ValueError):
            pass

    # --: forensic series, minority interest, lease lineage --------------------------------- #
    dividends_row = _pick_block(cf, ["Dividends paid", "Dividend paid"])
    if dividends_row is None:
        dividends_row = _pick_block(pl, ["Dividend Amount", "Dividend"])
    forensic = {
        "receivables_series": _series_dict(
            _pick_block(bs, ["Receivables", "Trade Receivables", "Debtors"]), years),
        "dividends_paid_series": _series_dict(dividends_row, years, positive=True),
        "cfo_series": _series_dict(
            _pick_block(cf, ["Cash from Operating Activity", "Cash from Operating Activities"]), years),
        "capex_series": _series_dict(fixed_assets_purchased, years, positive=True),
        "debt_flow_series": _series_dict(_net_debt_flow(
            _pick_block(cf, ["Net borrowings", "Net proceeds from borrowings"]),
            _pick_block(cf, ["Proceeds from borrowings"]), _pick_block(cf, ["Repayment of borrowings"])), years),
    }
    mi_row = _pick_block(pl, ["Minority Interest", "Minority share", "Profit attributable to minority",
                              "Non-controlling interest", "Non controlling interest"])
    mi_pat = None if mi_row is None else _safe_float(mi_row.get(last_year))
    if mi_pat is not None:
        mi_pat = abs(mi_pat)
        lineage["minority_interest_pat_cr"] = tag
    elif nci["detected"] and nci["leak_years"][-1] == last_year:
        mi_pat = float(nci["latest_nci_profit_cr"])
        lineage["minority_interest_pat_cr"] = TAG_DERIVED
    if lease_info["note"]:
        lineage["lease_adjustment"] = lease_info["note"]
    if lease_info["lease_deducted_from_borrowings"]:
        lineage["total_borrowings_incl_leases_cr"] = tag

    frame = values[ALL_COLUMNS].copy()
    archetype, flags = run_preflight(
        ticker=symbol, sector=sector_value, industry=industry, df=frame,
        lineage=lineage, diluted_shares_cr=float(shares), market_cap_cr=float(market_cap),
        current_price=float(price), explicit_archetype="financial_services" if banking else None)
    flags.extend(_lease_flags(lease_info))
    flags.extend(_ingestion_flags_v21(
        archetype=archetype, capex_years=capex_years, nci=nci, leases_imputed_zero=leases_imputed_zero,
        beta_source=beta_source, beta_diagnostics=beta_diag, source_name="Screener.in"))
    return CompanyFinancials(
        ticker=symbol, company_name=name, sector=sector_value, currency="INR Cr",
        data_source="Screener.in", current_price=price, diluted_shares_cr=float(shares),
        market_cap_cr=market_cap, beta=float(beta_value), historical_years=list(years),
        historical_df=frame, lineage=lineage, warnings=warnings,
        archetype=archetype, preflight_flags=flags,
        industry=industry, industry_key=sector_label, granular_industry=industry,
        balance_sheet_source=interim_source, beta_source=beta_source, beta_diagnostics=beta_diag,
        non_operating_investments_cr=float(non_op.iloc[-1]),
        estimated_minority_interest_cr=float(nci["estimated_minority_interest_cr"]),
        nci_leakage_years=list(nci["leak_years"]), leases_imputed_zero=leases_imputed_zero,
        capex_anomaly_years=capex_years, dso_days=wc_values["dso_days"], dio_days=wc_values["dio_days"],
        dpo_days=wc_values["dpo_days"], working_capital_days_source=wc_sources,
        quarterly_balance_sheet_available=False,
        ttm_revenue_cr=ttm["ttm_revenue_cr"], ttm_ebit_cr=ttm["ttm_ebit_cr"], ttm_available=bool(ttm["ttm_available"]),
        ttm_period_end=ttm.get("ttm_period_end"), **_ttm_extra_fields(ttm), cogs_pct_revenue=cogs_pct, week_52_low=wk_low, week_52_high=wk_high, net_fixed_assets=fixed_assets,
        total_borrowings_incl_leases_cr=lease_info["total_borrowings_incl_leases_cr"],
        lease_deducted_from_borrowings=lease_info["lease_deducted_from_borrowings"],
        lease_exceeds_borrowings=lease_info["lease_exceeds_borrowings"],
        fy_borrowings_cr=fy_borrowings, minority_interest_pat_cr=float(mi_pat or 0.0),
        has_banking_layout=banking, basic_shares_cr=float(shares), **latest_bs, **forensic,
    )


# --------------------------------------------------------------------------- #
# NSE master ticker directory (UI company selector)
# --------------------------------------------------------------------------- #
NSE_EQUITY_URL: str = "https://archives.nseindia.com/content/equities/EQUITY_L.csv"
NSE_LOCAL_CSV: Path = Path(__file__).resolve().parent / "EQUITY_L.csv"
_NSE_TIMEOUT_S: float = 5.0
_NSE_LIVE_TTL_S: float = 6 * 3600.0       # refresh the official list every 6 hours
_NSE_FALLBACK_TTL_S: float = 600.0        # when NSE is unreachable, retry after 10 minutes
_NSE_MIN_LIVE_ROWS: int = 500             # sanity floor for a genuine EQUITY_L.csv
_NSE_SERIES: frozenset[str] = frozenset({"EQ", "BE"})
_NSE_HEADERS: dict[str, str] = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
    "Accept": "text/csv,text/plain,*/*",
    "Referer": "https://www.nseindia.com/",
}

# Built-in offline fallback: Nifty 100 / Midcap leaders as (NSE symbol, company name).
_NSE_FALLBACK: tuple[tuple[str, str], ...] = (
    ("RELIANCE", "Reliance Industries Limited"), ("TCS", "Tata Consultancy Services Limited"),
    ("HDFCBANK", "HDFC Bank Limited"), ("ICICIBANK", "ICICI Bank Limited"),
    ("INFY", "Infosys Limited"), ("ITC", "ITC Limited"), ("SBIN", "State Bank of India"),
    ("BHARTIARTL", "Bharti Airtel Limited"), ("HINDUNILVR", "Hindustan Unilever Limited"),
    ("LT", "Larsen & Toubro Limited"), ("KOTAKBANK", "Kotak Mahindra Bank Limited"),
    ("AXISBANK", "Axis Bank Limited"), ("BAJFINANCE", "Bajaj Finance Limited"),
    ("BAJAJFINSV", "Bajaj Finserv Limited"), ("ASIANPAINT", "Asian Paints Limited"),
    ("MARUTI", "Maruti Suzuki India Limited"), ("TITAN", "Titan Company Limited"),
    ("SUNPHARMA", "Sun Pharmaceutical Industries Limited"), ("ULTRACEMCO", "UltraTech Cement Limited"),
    ("NESTLEIND", "Nestle India Limited"), ("WIPRO", "Wipro Limited"),
    ("HCLTECH", "HCL Technologies Limited"), ("TECHM", "Tech Mahindra Limited"),
    ("POWERGRID", "Power Grid Corporation of India Limited"), ("NTPC", "NTPC Limited"),
    ("ONGC", "Oil & Natural Gas Corporation Limited"), ("COALINDIA", "Coal India Limited"),
    ("TATASTEEL", "Tata Steel Limited"), ("JSWSTEEL", "JSW Steel Limited"),
    ("HINDALCO", "Hindalco Industries Limited"), ("ADANIENT", "Adani Enterprises Limited"),
    ("ADANIPORTS", "Adani Ports and Special Economic Zone Limited"),
    ("ADANIPOWER", "Adani Power Limited"), ("ADANIGREEN", "Adani Green Energy Limited"),
    ("M&M", "Mahindra & Mahindra Limited"), ("BAJAJ-AUTO", "Bajaj Auto Limited"),
    ("EICHERMOT", "Eicher Motors Limited"), ("HEROMOTOCO", "Hero MotoCorp Limited"),
    ("TVSMOTOR", "TVS Motor Company Limited"), ("DRREDDY", "Dr. Reddy's Laboratories Limited"),
    ("CIPLA", "Cipla Limited"), ("DIVISLAB", "Divi's Laboratories Limited"),
    ("APOLLOHOSP", "Apollo Hospitals Enterprise Limited"), ("LUPIN", "Lupin Limited"),
    ("TORNTPHARM", "Torrent Pharmaceuticals Limited"), ("ZYDUSLIFE", "Zydus Lifesciences Limited"),
    ("AUROPHARMA", "Aurobindo Pharma Limited"), ("BRITANNIA", "Britannia Industries Limited"),
    ("TATACONSUM", "Tata Consumer Products Limited"), ("DABUR", "Dabur India Limited"),
    ("GODREJCP", "Godrej Consumer Products Limited"), ("MARICO", "Marico Limited"),
    ("COLPAL", "Colgate Palmolive (India) Limited"), ("VBL", "Varun Beverages Limited"),
    ("UNITDSPR", "United Spirits Limited"), ("INDUSINDBK", "IndusInd Bank Limited"),
    ("PNB", "Punjab National Bank"), ("BANKBARODA", "Bank of Baroda"), ("CANBK", "Canara Bank"),
    ("UNIONBANK", "Union Bank of India"), ("IDFCFIRSTB", "IDFC First Bank Limited"),
    ("FEDERALBNK", "The Federal Bank Limited"), ("AUBANK", "AU Small Finance Bank Limited"),
    ("BANDHANBNK", "Bandhan Bank Limited"), ("YESBANK", "Yes Bank Limited"),
    ("MUTHOOTFIN", "Muthoot Finance Limited"), ("MANAPPURAM", "Manappuram Finance Limited"),
    ("CHOLAFIN", "Cholamandalam Investment and Finance Company Limited"),
    ("SHRIRAMFIN", "Shriram Finance Limited"), ("SBICARD", "SBI Cards and Payment Services Limited"),
    ("SBILIFE", "SBI Life Insurance Company Limited"), ("HDFCLIFE", "HDFC Life Insurance Company Limited"),
    ("ICICIGI", "ICICI Lombard General Insurance Company Limited"),
    ("ICICIPRULI", "ICICI Prudential Life Insurance Company Limited"),
    ("LICI", "Life Insurance Corporation of India"), ("HDFCAMC", "HDFC Asset Management Company Limited"),
    ("BAJAJHLDNG", "Bajaj Holdings & Investment Limited"), ("PFC", "Power Finance Corporation Limited"),
    ("RECLTD", "REC Limited"), ("IRFC", "Indian Railway Finance Corporation Limited"),
    ("JIOFIN", "Jio Financial Services Limited"), ("ETERNAL", "Eternal Limited (Zomato)"),
    ("NYKAA", "FSN E-Commerce Ventures Limited (Nykaa)"), ("PAYTM", "One 97 Communications Limited (Paytm)"),
    ("POLICYBZR", "PB Fintech Limited (PolicyBazaar)"), ("SWIGGY", "Swiggy Limited"),
    ("DMART", "Avenue Supermarts Limited"), ("TRENT", "Trent Limited"),
    ("INDIGO", "InterGlobe Aviation Limited (IndiGo)"),
    ("IRCTC", "Indian Railway Catering And Tourism Corporation Limited"),
    ("HAL", "Hindustan Aeronautics Limited"), ("BEL", "Bharat Electronics Limited"),
    ("BHEL", "Bharat Heavy Electricals Limited"), ("SIEMENS", "Siemens Limited"),
    ("ABB", "ABB India Limited"), ("HAVELLS", "Havells India Limited"),
    ("POLYCAB", "Polycab India Limited"), ("CGPOWER", "CG Power and Industrial Solutions Limited"),
    ("DIXON", "Dixon Technologies (India) Limited"), ("VEDL", "Vedanta Limited"),
    ("NMDC", "NMDC Limited"), ("SAIL", "Steel Authority of India Limited"),
    ("JINDALSTEL", "Jindal Steel & Power Limited"), ("HINDCOPPER", "Hindustan Copper Limited"),
    ("GRASIM", "Grasim Industries Limited"), ("SHREECEM", "Shree Cement Limited"),
    ("AMBUJACEM", "Ambuja Cements Limited"), ("ACC", "ACC Limited"), ("DLF", "DLF Limited"),
    ("GODREJPROP", "Godrej Properties Limited"), ("LODHA", "Macrotech Developers Limited (Lodha)"),
    ("OBEROIRLTY", "Oberoi Realty Limited"), ("BPCL", "Bharat Petroleum Corporation Limited"),
    ("IOC", "Indian Oil Corporation Limited"), ("GAIL", "GAIL (India) Limited"),
    ("HINDPETRO", "Hindustan Petroleum Corporation Limited"), ("PETRONET", "Petronet LNG Limited"),
    ("TATAPOWER", "Tata Power Company Limited"), ("JSWENERGY", "JSW Energy Limited"),
    ("NHPC", "NHPC Limited"), ("TORNTPOWER", "Torrent Power Limited"),
    ("PIDILITIND", "Pidilite Industries Limited"), ("BERGEPAINT", "Berger Paints India Limited"),
    ("PAGEIND", "Page Industries Limited"), ("JUBLFOOD", "Jubilant Foodworks Limited"),
    ("MPHASIS", "Mphasis Limited"), ("LTIM", "LTIMindtree Limited"),
    ("PERSISTENT", "Persistent Systems Limited"), ("COFORGE", "Coforge Limited"),
    ("TATAELXSI", "Tata Elxsi Limited"), ("NAUKRI", "Info Edge (India) Limited"),
    ("BOSCHLTD", "Bosch Limited"), ("MRF", "MRF Limited"), ("ASHOKLEY", "Ashok Leyland Limited"),
    ("BHARATFORG", "Bharat Forge Limited"), ("MOTHERSON", "Samvardhana Motherson International Limited"),
    ("SRF", "SRF Limited"), ("UPL", "UPL Limited"), ("PIIND", "PI Industries Limited"),
    ("ASTRAL", "Astral Limited"), ("INDHOTEL", "The Indian Hotels Company Limited"),
    ("MAXHEALTH", "Max Healthcare Institute Limited"), ("FORTIS", "Fortis Healthcare Limited"),
    ("IDEA", "Vodafone Idea Limited"), ("INDUSTOWER", "Indus Towers Limited"),
    ("HYUNDAI", "Hyundai Motor India Limited"),
)

_NSE_LOCK = threading.Lock()
_NSE_STATE: dict[str, Any] = {"rows": None, "expires": 0.0, "live": False}


def _nse_row(symbol: str, name: str) -> dict[str, str]:
    """One directory record: symbol, name, Yahoo ticker and the selector label."""
    return {"symbol": symbol, "name": name, "yf_ticker": f"{symbol}.NS", "label": f"{symbol} \u2014 {name}"}


def screener_company_url(symbol: str, consolidated: bool = True) -> str:
    """Direct Screener.in company page for an NSE symbol (URL-safe, e.g. 'M&M')."""
    slug = quote(str(symbol).strip().upper(), safe="&-_")
    return f"https://www.screener.in/company/{slug}/" + ("consolidated/" if consolidated else "")


def screener_consolidated_url(ticker: str) -> str:
    """``https://www.screener.in/company/{CLEAN}/consolidated/`` with any ``.NS`` / ``.BO`` suffix removed."""
    clean = re.sub(r"\.(NS|BO)$", "", sanitize_ticker(ticker).upper())
    if not clean:
        raise ValueError("ticker must be a non-empty string.")
    return screener_company_url(clean, consolidated=True)


def _fallback_nse_rows() -> list[dict[str, str]]:
    return [_nse_row(sym, nm) for sym, nm in sorted(_NSE_FALLBACK)]


def _parse_nse_csv_text(text: str) -> list[dict[str, str]]:
    """Parse raw EQUITY_L.csv text (EQ / BE series) into sorted directory rows."""
    rows: dict[str, dict[str, str]] = {}
    for record in csv.DictReader(io.StringIO(text)):
        clean = {str(k).strip().upper(): str(v or "").strip() for k, v in record.items() if k is not None}
        symbol, name = clean.get("SYMBOL", ""), re.sub(r"\s+", " ", clean.get("NAME OF COMPANY", ""))
        if symbol and name and clean.get("SERIES", "EQ").upper() in _NSE_SERIES:
            rows.setdefault(symbol, _nse_row(symbol, name))
    if len(rows) < _NSE_MIN_LIVE_ROWS:
        raise ValueError(f"NSE list looks incomplete ({len(rows)} rows)")
    return [rows[key] for key in sorted(rows)]


def _load_local_nse_rows() -> list[dict[str, str]] | None:
    """Read local EQUITY_L.csv (next to ingest.py or in CWD) if present and valid."""
    for path in (NSE_LOCAL_CSV, Path("EQUITY_L.csv")):
        if path.is_file():
            try:
                text = path.read_text(encoding="utf-8-sig", errors="replace")
                return _parse_nse_csv_text(text)
            except Exception:
                continue
    return None


def _fetch_nse_rows() -> list[dict[str, str]]:
    """Download and parse NSE's EQUITY_L.csv (EQ / BE series).  Raises on any failure."""
    request = urllib.request.Request(NSE_EQUITY_URL, headers=_NSE_HEADERS)
    with urllib.request.urlopen(request, timeout=_NSE_TIMEOUT_S) as response:  # noqa: S310 (fixed https URL)
        text = response.read().decode("utf-8-sig", errors="replace")
    return _parse_nse_csv_text(text)


def load_nse_equity_list() -> list[dict[str, str]]:
    """Return the NSE equity directory for the company selector.

    Each record is ``{"symbol": "ITC", "name": "ITC Limited", "yf_ticker": "ITC.NS",
    "label": "ITC \u2014 ITC Limited"}``, sorted by symbol.

    Priority:
        1. Local ``EQUITY_L.csv`` bundled alongside ``ingest.py`` (or in CWD):
           instant, reliable on Streamlit Cloud even when NSE blocks cloud IPs.
        2. Live pull of NSE's official master file (5 s timeout, browser headers).
        3. Built-in list of 140+ Nifty 100 / Midcap leaders if both fail.

    The result is cached in-process (6 h after a local/live load, 10 min after a
    fallback so a transient outage self-heals); repeated Streamlit reruns are a
    dictionary lookup.  Treat the returned list as read-only.
    """
    now = time.monotonic()
    with _NSE_LOCK:
        if _NSE_STATE["rows"] is not None and now < _NSE_STATE["expires"]:
            return _NSE_STATE["rows"]
        local_rows = _load_local_nse_rows()
        if local_rows is not None:
            rows, live = local_rows, True
        else:
            try:
                rows, live = _fetch_nse_rows(), True
            except Exception:  # offline, blocked, timeout, schema drift
                rows, live = _fallback_nse_rows(), False
        _NSE_STATE.update(rows=rows, live=live,
                          expires=now + (_NSE_LIVE_TTL_S if live else _NSE_FALLBACK_TTL_S))
        return rows


# --------------------------------------------------------------------------- #
# Cross-source reconciliation audit (Screener.in vs Yahoo Finance)
# --------------------------------------------------------------------------- #
RECON_VARIANCE_THRESHOLD_PCT: float = 5.0
RECON_TIMEOUT_S: float = 12.0
_NSE_SYMBOL_RE = re.compile(r"[A-Z0-9][A-Z0-9&\-]{0,19}")


def _valid_nse_symbol(ticker: Any) -> str | None:
    """Return the bare NSE symbol (no suffix) for a plausible NSE ticker, else ``None``.

    Accepts ``"ITC"``, ``"ITC.NS"``, ``"M&M"``, ``"BAJAJ-AUTO.NS"``; rejects BSE
    (``.BO``) codes, numeric scrip codes, empty / non-string input and anything
    that is not a plain upper-case NSE symbol.
    """
    if not isinstance(ticker, str):
        return None
    symbol = sanitize_ticker(ticker).upper()
    if symbol.endswith(".NS"):
        symbol = symbol[:-3]
    if not symbol or symbol.isdigit() or not _NSE_SYMBOL_RE.fullmatch(symbol):
        return None
    return symbol


def _call_with_timeout(func: Any, timeout_s: float) -> Any:
    """Run ``func()`` in a daemon thread; return its result or raise on timeout / error.

    A hung network call can never block the caller beyond ``timeout_s`` (the
    abandoned daemon thread dies with the interpreter).
    """
    box: dict[str, Any] = {}

    def _runner() -> None:
        try:
            box["value"] = func()
        except BaseException as exc:  # noqa: BLE001 - surfaced to the caller below
            box["error"] = exc

    worker = threading.Thread(target=_runner, daemon=True)
    worker.start()
    worker.join(timeout_s)
    if worker.is_alive():
        raise TimeoutError(f"call exceeded {timeout_s:.1f}s")
    if "error" in box:
        raise box["error"]
    return box.get("value")


def _latest_yf_value(frame: pd.DataFrame | None, aliases: list[str]) -> tuple[float | None, str | None]:
    """Latest non-NaN value (INR Cr) and its FY label from a raw Yahoo statement."""
    if frame is None or getattr(frame, "empty", True):
        return None, None
    relabelled = _relabel_yf(frame)
    row = _pick_row(relabelled, aliases)
    if row is None:
        return None, None
    row = row.dropna()
    if row.empty:
        return None, None
    return float(row.iloc[-1]), str(row.index[-1])


def _fetch_yf_reconciliation_inputs(symbol: str) -> dict[str, Any]:
    """Fetch the four Yahoo metrics (INR Cr) for one ``SYMBOL.NS`` ticker.

    Returns a dict with keys ``revenue, net_income, total_debt, market_cap`` (each
    ``float | None``) and ``fiscal_year`` (label of the income-statement column).
    """
    import yfinance as yf  # lazy: the module must import without it

    tk = yf.Ticker(symbol)
    income = tk.financials
    balance = tk.balance_sheet

    revenue, fy_label = _latest_yf_value(income, ["Total Revenue", "Operating Revenue"])
    net_income, _ = _latest_yf_value(income, ["Net Income", "Net Income Common Stockholders"])
    total_debt, _ = _latest_yf_value(balance, ["Total Debt"])
    debt_incl_leases = total_debt
    leases, _ = _latest_yf_value(balance, ["Capital Lease Obligations"])
    if total_debt is not None and leases is not None and leases > 0:
        total_debt = max(total_debt - leases, 0.0)   # contract: total_debt EXCLUDES leases

    market_cap: float | None = None
    try:
        market_cap = _safe_float(tk.fast_info["market_cap"])
    except Exception:
        market_cap = None
    if not market_cap or market_cap <= 0:
        try:
            market_cap = _safe_float(dict(tk.info or {}).get("marketCap"))
        except Exception:
            market_cap = None
    return {
        "revenue": revenue, "net_income": net_income, "total_debt": total_debt,
        "total_debt_incl_leases": debt_incl_leases,
        "market_cap": (market_cap / CRORE) if market_cap and market_cap > 0 else None,
        "fiscal_year": fy_label,
    }


def _variance_pct(screener_val: float, yf_val: float) -> float:
    """Absolute variance of Screener vs Yahoo, in percent of Yahoo's value."""
    if yf_val == 0.0:
        return 0.0 if screener_val == 0.0 else math.inf
    return abs(screener_val - yf_val) / abs(yf_val) * 100.0


def reconcile_screener_with_yfinance(company: CompanyFinancials) -> list[dict]:
    """Cross-check a Screener.in dataset against Yahoo Finance (latest fiscal year).

    Runs ONLY when ``company.data_source == "Screener.in"`` and ``company.ticker``
    is a valid NSE symbol; otherwise returns ``[]``.  Compares Revenue, Net
    Income, Total Debt (ex-leases) and Market Cap (all INR Cr).  A metric whose
    variance exceeds 5 % is ``WARN``, otherwise ``PASS``.  Metrics Yahoo cannot
    supply are omitted (no false alarms).

    The call is crash-proof: a missing ``yfinance`` install, no network, rate
    limiting, schema changes, a malformed frame or a hung request (hard timeout
    of ``RECON_TIMEOUT_S`` seconds) all yield ``[]`` rather than an exception.

    Args:
        company: A ``CompanyFinancials`` (typically from ``parse_screener_excel``).

    Returns:
        List of ``{"metric", "screener_val", "yf_val", "variance_pct", "status",
        "note"}`` rows.  ``variance_pct`` is in percent (``7.3`` == 7.3 %).
        ``note`` records the fiscal-year basis and flags a period mismatch
        between the two sources (a likely cause of apparent variance).
    """
    try:
        if getattr(company, "data_source", None) != "Screener.in":
            return []
        base = _valid_nse_symbol(getattr(company, "ticker", None))
        if base is None:
            return []
        symbol = f"{base}.NS"
        yf_data = _call_with_timeout(lambda: _fetch_yf_reconciliation_inputs(symbol), RECON_TIMEOUT_S)
        if not isinstance(yf_data, dict):
            return []

        last = company.historical_df.iloc[-1]
        screener_fy = str(company.historical_years[-1])
        yf_fy = yf_data.get("fiscal_year")
        period_note = (f"Screener {screener_fy} vs Yahoo {yf_fy}" if yf_fy else f"Screener {screener_fy}")
        if yf_fy and yf_fy != screener_fy:
            period_note += " (FISCAL-YEAR MISMATCH: variance may reflect different periods)"

        # Compare like with like: combined borrowings when Yahoo supplies them, else debt ex-leases.
        debt_val, debt_yf = float(last["total_debt"]), yf_data.get("total_debt")
        debt_basis = "latest-FY balance sheet, leases excluded"
        if yf_data.get("total_debt_incl_leases") is not None:
            debt_val += float(last["lease_liabilities"])
            if company.lease_exceeds_borrowings:
                debt_val = float(company.total_borrowings_incl_leases_cr)
            debt_yf, debt_basis = yf_data["total_debt_incl_leases"], "latest-FY borrowings including leases"

        pairs = [
            ("Revenue", float(last["revenue"]), yf_data.get("revenue"), "latest-FY income statement"),
            ("Net Income", float(last["net_income"]), yf_data.get("net_income"), "latest-FY income statement"),
            ("Total Debt", debt_val, debt_yf, debt_basis),
            ("Market Cap", float(company.market_cap_cr), yf_data.get("market_cap"), "live market capitalisation"),
        ]
        rows: list[dict] = []
        for metric, screener_val, yf_val, basis in pairs:
            if yf_val is None or not math.isfinite(float(yf_val)) or not math.isfinite(screener_val):
                continue
            variance = _variance_pct(screener_val, float(yf_val))
            status = "WARN" if variance > RECON_VARIANCE_THRESHOLD_PCT else "PASS"
            rows.append({
                "metric": metric, "screener_val": screener_val, "yf_val": float(yf_val),
                "variance_pct": variance, "status": status,
                "note": (f"{basis}; {period_note}; variance {variance:.2f}% vs "
                         f"{RECON_VARIANCE_THRESHOLD_PCT:.0f}% tolerance."),
            })
        return rows
    except Exception:  # noqa: BLE001 - offline / rate-limited / malformed data must never crash a run
        return []


# --------------------------------------------------------------------------- #
# v2.2: optional Yahoo enrichment of the lease liability (Screener exports omit it)
# --------------------------------------------------------------------------- #
YF_LEASE_ALIASES: list[str] = ["Capital Lease Obligations"]
_BSE_SYMBOL_RE = re.compile(r"[A-Z0-9][A-Z0-9&\-]{0,19}")


def _yahoo_lease_symbol(ticker: Any) -> str | None:
    """Yahoo symbol (``SYMBOL.NS`` / ``CODE.BO``) for a valid NSE or BSE ticker, else ``None``.

    ``"ITC"`` / ``"ITC.NS"`` / ``"ITC (1)"`` -> ``"ITC.NS"``; ``"500875.BO"`` is kept as is; empty, non-string and
    otherwise implausible values return ``None`` (no network call is ever made for them).
    """
    nse = _valid_nse_symbol(ticker)
    if nse is not None:
        return f"{nse}.NS"
    if isinstance(ticker, str):
        text = sanitize_ticker(ticker).upper()
        if text.endswith(".BO") and _BSE_SYMBOL_RE.fullmatch(text[:-3]):
            return text
    return None


def _fetch_yf_lease_obligation(symbol: str) -> dict[str, Any]:
    """Latest Yahoo ``Capital Lease Obligations`` (INR Cr) and its fiscal-year label for one Yahoo ticker.

    Network call (lazy ``yfinance`` import); returns ``{"lease_cr": float | None, "fiscal_year": str | None}``.
    """
    import yfinance as yf  # lazy: the module must import without it

    value, fiscal_year = _latest_yf_value(yf.Ticker(symbol).balance_sheet, YF_LEASE_ALIASES)
    return {"lease_cr": value, "fiscal_year": fiscal_year}


def enrich_lease_liabilities_from_yfinance(company: CompanyFinancials) -> tuple[CompanyFinancials, dict]:
    """Optionally fill a 0.0 lease placeholder from Yahoo's ``Capital Lease Obligations`` (never raises).

    Runs only when the latest ``lease_liabilities`` is 0.0 AND flagged ``leases_imputed_zero`` (i.e. the Screener
    export did not carry a ``Lease Liabilities`` row), the company is not a financial-services archetype and a
    valid NSE / BSE ticker exists.  The Yahoo call is wrapped in the ``RECON_TIMEOUT_S`` wall-clock cap, so a hung or
    offline request degrades to "keep 0.0 and keep the HIGH Analyst Review lease flag".  Only the latest fiscal year
    is filled (Yahoo's statement periods rarely align with earlier Screener years).

    Returns:
        ``(company, report)``.  ``company`` is a NEW validated ``CompanyFinancials`` when a value was applied
        (``leases_imputed_zero`` cleared, ``LEASES_IMPUTED_ZERO`` pre-flight flag replaced by an INFO record,
        lineage tagged ``[YFINANCE LIVE]``), otherwise the unchanged input.  ``report`` is
        ``{"applied": bool, "symbol": str | None, "lease_cr": float, "fiscal_year": str | None, "reason": str}``.
    """
    report: dict[str, Any] = {"applied": False, "symbol": None, "lease_cr": 0.0, "fiscal_year": None, "reason": ""}
    try:
        if getattr(company, "archetype", "") == "financial_services":
            report["reason"] = "financial-services archetype: lease liabilities are not part of the equity model"
            return company, report
        if float(company.historical_df["lease_liabilities"].iloc[-1]) != 0.0 or not company.leases_imputed_zero:
            report["reason"] = "lease liabilities already reported; no enrichment needed"
            return company, report
        symbol = _yahoo_lease_symbol(getattr(company, "ticker", None))
        report["symbol"] = symbol
        if symbol is None:
            report["reason"] = "no valid NSE / BSE ticker for the Yahoo lease lookup"
            return company, report
        data = _call_with_timeout(lambda: _fetch_yf_lease_obligation(symbol), RECON_TIMEOUT_S)
        lease = _safe_float(data.get("lease_cr")) if isinstance(data, dict) else None
        if lease is None or not math.isfinite(lease) or lease <= 0.0:
            report["reason"] = "Yahoo reports no Capital Lease Obligations; kept at 0.0 INR Cr"
            return company, report
        frame = company.historical_df.copy()
        frame.loc[frame.index[-1], "lease_liabilities"] = float(lease)
        fiscal_year = data.get("fiscal_year")
        # Screener Borrowings / Yahoo Total Debt already hold this lease: move it, do not add it.
        combined = float(frame["total_debt"].iloc[-1])
        includes_leases = (company.data_source == "Screener.in"
                           or TAG_YFINANCE in company.lineage.get("total_debt", ""))
        lease_updates: dict[str, Any] = {}
        netted_flags: list[dict] = []
        lineage = dict(company.lineage)
        lineage["lease_liabilities"] = f"{TAG_YFINANCE} (latest FY only)"
        warnings = list(company.warnings) + [
            f"lease_liabilities: {float(lease):,.1f} INR Cr from Yahoo 'Capital Lease Obligations' "
            f"({fiscal_year or 'latest FY'}, {symbol}) replaces the 0.0 placeholder for the latest year; earlier "
            "years remain undisclosed (0.0)."]
        if includes_leases:
            debt = max(0.0, combined - float(lease))
            frame.loc[frame.index[-1], "total_debt"] = debt
            note = (f"{frame.index[-1]}: lease {float(lease):,.0f} Cr netted from borrowings {combined:,.0f} Cr; "
                    f"debt ex-leases {debt:,.0f} Cr")
            lease_updates = {"total_borrowings_incl_leases_cr": combined, "lease_deducted_from_borrowings": True,
                             "lease_exceeds_borrowings": bool(lease > combined),
                             "fy_borrowings_cr": combined}
            netted_flags = _lease_flags({**lease_updates, "note": note})
            lineage["total_debt"] = f"{company.lineage.get('total_debt', '')}+{TAG_DERIVED}".strip("+")
            lineage["total_borrowings_incl_leases_cr"] = company.lineage.get("total_debt", TAG_DERIVED)
            lineage["lease_adjustment"] = note
            warnings.append(f"total_debt: {note} (no double count).")
        flags = [f for f in company.preflight_flags if f.get("code") != "LEASES_IMPUTED_ZERO"] + netted_flags
        flags.append(_flag(
            "INFO", "LEASES_YAHOO_ENRICHED",
            f"Lease liabilities {float(lease):,.1f} INR Cr taken from Yahoo Capital Lease Obligations "
            f"({fiscal_year or 'latest FY'}); the Screener export did not disclose them.",
            "Tie the figure to the Ind AS 116 lease note in the Annual Report."))
        updated = replace(company, historical_df=frame, lineage=lineage, warnings=warnings,
                          preflight_flags=flags, leases_imputed_zero=False, **lease_updates)
        report.update(applied=True, lease_cr=float(lease), fiscal_year=fiscal_year,
                      reason="Yahoo Capital Lease Obligations applied to the latest fiscal year")
        return updated, report
    except Exception as exc:  # noqa: BLE001 - offline / timeout / schema drift must never crash a run
        report["reason"] = f"Yahoo lease lookup unavailable ({type(exc).__name__}); kept at 0.0 INR Cr"
        return company, report


# --------------------------------------------------------------------------- #
# v3.0 optional live peer multiples
# --------------------------------------------------------------------------- #
def _fetch_peer_info(symbol: str) -> dict:
    """Yahoo ``info`` fields needed for peer multiples (network; may raise)."""
    import yfinance as yf  # lazy: the module must import (and tests must run) without it

    info = dict(yf.Ticker(symbol).info or {})
    return {"ev_ebitda": info.get("enterpriseToEbitda"), "pe": info.get("trailingPE"),
            "pb": info.get("priceToBook")}


def _band(values: list[float]) -> dict | None:
    if not values:
        return None
    arr = np.asarray(values, dtype=float)
    return {"median": float(np.median(arr)), "min": float(arr.min()), "max": float(arr.max()), "n": int(arr.size)}


def fetch_live_peer_multiples(tickers: list[str], *, fetcher: Any = None,
                              timeout_s: float = PEER_FETCH_TIMEOUT_S) -> dict | None:
    """Live peer EV/EBITDA, P/E and P/B bands (median + min / max) from Yahoo Finance; ``None`` offline.

    Each ticker (``"ITC"`` -> ``"ITC.NS"``) is looked up under a hard ``timeout_s`` wall-clock cap; a peer that
    fails, times out or reports a non-positive / non-finite multiple simply drops out of that multiple's band.
    ``fetcher(symbol) -> {"ev_ebitda", "pe", "pb"}`` is injectable so the path can be exercised offline.

    Returns:
        ``{"ev_ebitda": {median, min, max, n} | None, "pe": ..., "pb": ..., "tickers_used": [...],
        "tickers_requested": [...], "source": "[YFINANCE LIVE PEERS]"}`` or ``None`` when no peer produced any
        usable multiple (offline, rate-limited, empty / invalid input).  Never raises.
    """
    try:
        requested = [str(t) for t in (tickers or []) if isinstance(t, str) and t.strip()]
        if not requested:
            return None
        get = fetcher or _fetch_peer_info
        buckets: dict[str, list[float]] = {"ev_ebitda": [], "pe": [], "pb": []}
        used: list[str] = []
        for raw in requested:
            symbol = _normalise_ticker(raw, [])
            try:
                row = _call_with_timeout(lambda sym=symbol: get(sym), timeout_s)
            except BaseException:  # noqa: BLE001 - offline / rate limit / timeout / ImportError
                continue
            got = False
            for key in buckets:
                value = _safe_float((row or {}).get(key))
                if value is not None and math.isfinite(value) and value > 0.0:
                    buckets[key].append(float(value))
                    got = True
            if got:
                used.append(symbol)
        if not used:
            return None
        return {"ev_ebitda": _band(buckets["ev_ebitda"]), "pe": _band(buckets["pe"]), "pb": _band(buckets["pb"]),
                "tickers_used": used, "tickers_requested": [_normalise_ticker(t, []) for t in requested],
                "source": TAG_PEER_LIVE}
    except BaseException:  # noqa: BLE001 - an optional helper must fail safe
        return None


# --------------------------------------------------------------------------- #
# offline demo / golden-reference fixtures (synthetic and anonymised)
# --------------------------------------------------------------------------- #
SAMPLE_COMPANIES: dict[str, dict[str, str]] = {
    "sample_conglomerate": {
        "name": "Sample Conglomerate Ltd",
        "subtitle": "Consumer, agri and packaging group with large treasury investments",
        "archetype": "standard_corporate"},
    "sample_bank": {
        "name": "Sample Private Bank Ltd",
        "subtitle": "Private-sector bank valued on excess returns",
        "archetype": "financial_services"},
    "sample_cyclical": {
        "name": "Sample Steel Ltd",
        "subtitle": "Metals cyclical with volatile margins and lumpy CapEx",
        "archetype": "cyclical"},
}
_SAMPLE_YEARS: tuple[str, ...] = tuple(f"FY{n}" for n in range(17, 27))


def _assemble_sample(sample_id: str, *, ticker: str, sector: str, industry: str, data: dict[str, Sequence[float]],
                     price: float, shares: float, beta: float, extra: dict[str, Any]) -> CompanyFinancials:
    """Build one fixture from annual arrays.  ``borrowings`` includes leases, as Screener reports it."""
    index = pd.Index(_SAMPLE_YEARS, name="fiscal_year")
    raw = pd.DataFrame(data, index=index, dtype=float).round(1)
    combined = raw.pop("borrowings")
    frame = raw.copy()
    frame["total_debt"] = (combined - frame["lease_liabilities"]).clip(lower=0.0)
    frame["ebitda"] = frame["ebit"] + frame["depreciation"]
    frame = frame[ALL_COLUMNS]
    latest = frame.iloc[-1]
    leased = bool(latest["lease_liabilities"] > 0.0)
    lineage = {key: TAG_SAMPLE for key in (*SCALAR_LINEAGE_FIELDS, *ALL_COLUMNS)}
    lineage["bs_anchor_date"] = f"{extra.get('latest_bs_date', '2026-03-31')} {TAG_SAMPLE}"
    fields: dict[str, Any] = {
        "latest_bs_date": "2026-03-31", "latest_bs_borrowings_cr": float(combined.iloc[-1]),
        "latest_bs_cash_cr": float(latest["cash_and_equivalents"]),
        "latest_bs_investments_cr": float(latest["non_operating_investments"]),
        "latest_bs_equity_cr": float(latest["total_equity"]),
    }
    fields.update(extra)
    return CompanyFinancials(
        ticker=ticker, company_name=SAMPLE_COMPANIES[sample_id]["name"], sector=sector, industry=industry,
        data_source="MANTIS Sample", current_price=price, diluted_shares_cr=shares, basic_shares_cr=shares,
        market_cap_cr=price * shares, beta=beta, historical_years=list(index), historical_df=frame,
        lineage=lineage, warnings=["Synthetic, anonymised demo fixture; not a real company."],
        fy_borrowings_cr=float(combined.iloc[-1]),
        total_borrowings_incl_leases_cr=float(combined.iloc[-1]) if leased else 0.0,
        lease_deducted_from_borrowings=leased, dividends_paid_series=_series_dict(
            frame["dividends_paid"], index, positive=True), **fields)


def _sample_conglomerate() -> CompanyFinancials:
    revenue = np.array([42000, 44500, 49000, 50500, 49500, 60500, 70500, 71000, 75000, 80000], dtype=float)
    ebit = revenue * np.array([0.300, 0.308, 0.316, 0.312, 0.286, 0.295, 0.308, 0.318, 0.300, 0.292])
    interest = np.array([50, 55, 60, 70, 65, 60, 65, 70, 80, 90], dtype=float)
    ebt = ebit - interest + revenue * 0.032
    tax = ebt * 0.2517
    minority_pat = (ebt - tax) * 0.02
    net_income = ebt - tax - minority_pat
    capex = revenue * np.array([0.055, 0.060, 0.052, 0.048, 0.035, 0.040, 0.038, 0.045, 0.048, 0.050])
    leases = [0, 0, 0, 420, 450, 500, 560, 620, 700, 760]
    minority_bs = [240, 270, 300, 340, 370, 400, 450, 500, 1200, 1350]
    data = {
        "revenue": revenue, "ebit": ebit, "depreciation": revenue * 0.028, "interest_expense": interest,
        "tax_expense": tax, "ebt": ebt, "net_income": net_income,
        "borrowings": [300, 320, 350, 760, 800, 900, 1000, 1100, 2300, 2400], "lease_liabilities": leases,
        "cash_and_equivalents": [3000, 3300, 4000, 5200, 6100, 5400, 6000, 6800, 7400, 8200],
        "minority_interest": minority_bs,
        "total_equity": [46000, 51000, 58000, 64000, 59000, 61000, 67000, 73000, 70000, 76000],
        "capex": capex, "change_in_nwc": revenue * 0.006, "dividends_paid": net_income * 0.75,
        "non_operating_investments": [24000, 28000, 33000, 36000, 40000, 42000, 46000, 52000, 56000, 62000],
    }
    ttm_revenue = 82500.0
    years = list(_SAMPLE_YEARS)
    return _assemble_sample(
        "sample_conglomerate", ticker="SAMPLE_CONGLOMERATE", sector="Diversified", industry="Conglomerate",
        data=data, price=405.0, shares=1250.0, beta=0.80, extra={
            "ttm_revenue_cr": ttm_revenue, "ttm_ebit_cr": ttm_revenue * 0.262, "ttm_available": True,
            "ttm_period_end": "2026-09-30", "week_52_low": 372.0, "week_52_high": 495.0,
            "latest_bs_date": "2026-09-30", "latest_bs_is_interim": True,
            "latest_bs_borrowings_cr": 1650.0, "latest_bs_cash_cr": 7600.0,
            "latest_bs_investments_cr": 63500.0, "latest_bs_equity_cr": 79500.0,
            "latest_bs_lease_liabilities_cr": 780.0, "latest_bs_minority_interest_cr": 1420.0,
            "minority_interest_pat_cr": round(float(minority_pat[-1]), 1),
            "esop_tsm_net_shares_cr": 4.5,
            "receivables_series": dict(zip(years, np.round(revenue * 0.05, 1).tolist())),
            "cfo_series": dict(zip(years, np.round(net_income * 0.98, 1).tolist())),
            "capex_series": dict(zip(years, np.round(capex, 1).tolist())),
            "debt_flow_series": dict(zip(years, [10, 20, 30, -10, 40, 100, 100, 100, 1200, 100])),
            "dso_days": 18.3, "dio_days": 62.0, "dpo_days": 38.0,
        })


def _sample_bank() -> CompanyFinancials:
    equity = np.array([38000, 43500, 50000, 58500, 70000, 81000, 93500, 109000, 126500, 146000], dtype=float)
    net_income = np.array([5900, 6600, 7600, 9100, 9800, 13200, 15800, 19000, 21500, 24200], dtype=float)
    revenue = np.array([31000, 35500, 42000, 50500, 52000, 56000, 67000, 87000, 103000, 114000], dtype=float)
    interest = revenue * np.array([0.50, 0.49, 0.50, 0.51, 0.45, 0.41, 0.43, 0.48, 0.50, 0.50])
    ebt = net_income / 0.7483
    zeros = np.zeros(10)
    data = {
        "revenue": revenue, "ebit": ebt + interest - revenue * 0.20, "depreciation": revenue * 0.018,
        "interest_expense": interest, "tax_expense": ebt - net_income, "ebt": ebt, "net_income": net_income,
        "borrowings": equity * 0.85, "lease_liabilities": zeros,
        "cash_and_equivalents": equity * 0.60, "minority_interest": zeros, "total_equity": equity,
        "capex": revenue * 0.025, "change_in_nwc": zeros, "dividends_paid": net_income * 0.18,
        "non_operating_investments": zeros,     # bank investments are operating (SLR) assets
    }
    return _assemble_sample(
        "sample_bank", ticker="SAMPLE_BANK", sector="Banking/NBFC", industry="Private Sector Bank",
        data=data, price=640.0, shares=560.0, beta=0.95, extra={
            "has_banking_layout": True, "week_52_low": 548.0, "week_52_high": 735.0,
            "cfo_series": dict(zip(_SAMPLE_YEARS, np.round(net_income * 1.1, 1).tolist())),
        })


def _sample_cyclical() -> CompanyFinancials:
    revenue = np.array([30000, 36000, 43000, 39000, 34000, 52000, 68000, 61000, 58000, 63000], dtype=float)
    ebit = revenue * np.array([0.08, 0.15, 0.20, 0.09, 0.05, 0.22, 0.27, 0.10, 0.08, 0.14])
    borrowings = np.array([24000, 23000, 22000, 25500, 27000, 21000, 17000, 20500, 23000, 22000], dtype=float)
    interest = borrowings * 0.085
    ebt = ebit - interest + revenue * 0.01
    tax = np.where(ebt > 0.0, ebt * 0.2517, 0.0)
    net_income = ebt - tax
    capex = np.array([2600, 3100, 5200, 6900, 3200, 2800, 5400, 8400, 7600, 5900], dtype=float)
    dividends = np.where(net_income > 0.0, net_income * 0.18, 0.0)
    data = {
        "revenue": revenue, "ebit": ebit, "depreciation": revenue * 0.05, "interest_expense": interest,
        "tax_expense": tax, "ebt": ebt, "net_income": net_income, "borrowings": borrowings,
        "lease_liabilities": [0, 0, 0, 800, 850, 900, 950, 1050, 1150, 1200],
        "cash_and_equivalents": [2200, 2800, 4200, 2600, 3100, 5800, 7400, 4900, 3900, 4600],
        "minority_interest": np.zeros(10),
        "total_equity": [27000, 29500, 34500, 35000, 34000, 41000, 52000, 53500, 54000, 57500],
        "capex": capex, "change_in_nwc": np.diff(revenue, prepend=28000.0) * 0.08,
        "dividends_paid": dividends,
        "non_operating_investments": [1200, 1300, 1600, 1400, 1500, 2100, 2600, 2400, 2300, 2500],
    }
    years = list(_SAMPLE_YEARS)
    return _assemble_sample(
        "sample_cyclical", ticker="SAMPLE_CYCLICAL", sector="Metals & Mining", industry="Steel",
        data=data, price=540.0, shares=100.0, beta=1.25, extra={
            "ttm_revenue_cr": 64500.0, "ttm_ebit_cr": 9350.0, "ttm_available": True,
            "ttm_period_end": "2026-09-30", "week_52_low": 415.0, "week_52_high": 668.0,
            "receivables_series": dict(zip(years, np.round(revenue * 0.08, 1).tolist())),
            "cfo_series": dict(zip(years, np.round(net_income + revenue * 0.045, 1).tolist())),
            "capex_series": dict(zip(years, capex.tolist())),
            "debt_flow_series": dict(zip(years, np.diff(borrowings, prepend=23500.0).tolist())),
            "dso_days": 29.2, "dio_days": 78.0, "dpo_days": 62.0,
        })


_SAMPLE_BUILDERS = {"sample_conglomerate": _sample_conglomerate, "sample_bank": _sample_bank,
                    "sample_cyclical": _sample_cyclical}


def load_sample_company(sample_id: str) -> CompanyFinancials:
    """Return a fresh, deterministic, offline demo company (see ``SAMPLE_COMPANIES``).

    Raises:
        ValueError: unknown ``sample_id``.
    """
    builder = _SAMPLE_BUILDERS.get(str(sample_id))
    if builder is None:
        raise ValueError(f"Unknown sample_id {sample_id!r}; choose one of {sorted(SAMPLE_COMPANIES)}.")
    return builder()


__all__ = [
    "CompanyFinancials", "DataIngestionError", "REQUIRED_COLUMNS", "OPTIONAL_COLUMNS",
    "ALL_COLUMNS", "ARCHETYPES", "SCALAR_LINEAGE_FIELDS",
    "fetch_from_yfinance", "parse_screener_excel",
    "load_nse_equity_list", "screener_company_url", "screener_consolidated_url",
    "SAMPLE_COMPANIES", "load_sample_company", "TAG_SAMPLE",
    "classify_archetype", "run_preflight",
    "reconcile_screener_with_yfinance", "RECON_VARIANCE_THRESHOLD_PCT",
    "enrich_lease_liabilities_from_yfinance", "sanitize_ticker", "compute_blume_adjusted_beta",
    "TAG_ESTIMATED_NCI",
    "BETA_SOURCES", "BETA_MIN_OBSERVATIONS", "compute_regression_beta", "fetch_regression_beta",
    "compute_bottom_up_beta", "compute_invested_capital_series",
    "BETA_PRIMARY_SYMBOL", "BETA_FALLBACK_SYMBOL", "compute_total_invested_capital_series",
    "compute_operating_invested_capital_series", "compute_dual_invested_capital", "detect_anomalous_years",
    "fetch_live_peer_multiples", "format_balance_sheet_basis",
]


# --------------------------------------------------------------------------- #
# Verification
# --------------------------------------------------------------------------- #
if __name__ == "__main__":
    import json

    import damodaran_data as dd

    try:
        company = fetch_from_yfinance("ITC.NS")
        print("Live Yahoo Finance pull succeeded.")
    except Exception as error:  # offline, rate-limited, or schema change
        raise SystemExit(f"Live pull failed ({type(error).__name__}: {error}); "
                         "re-run when Yahoo Finance is reachable.")

    df = company.historical_df
    assert set(ALL_COLUMNS) <= set(df.columns), "Missing required columns"
    assert company.historical_years == sorted(company.historical_years, key=_fy_number), \
        "historical_years not sorted oldest -> newest"
    assert (df["capex"] >= 0).all(), "capex must be non-negative"
    assert (df["dividends_paid"] >= 0).all(), "dividends_paid must be non-negative"
    assert "dividends_paid" in company.lineage and company.archetype in ARCHETYPES

    print("\n=== COMPANY SUMMARY ===")
    print(f"{company.company_name} ({company.ticker}) | source: {company.data_source}")
    print(f"Sector: {company.sector} | Price: INR {company.current_price:,.2f} | "
          f"Diluted shares: {company.diluted_shares_cr:,.2f} Cr | "
          f"Market cap: INR {company.market_cap_cr:,.0f} Cr | Beta: {company.beta:.2f}")
    print(f"Years: {company.historical_years}")
    print(f"Archetype: {company.archetype}")

    print("\n=== HISTORICAL DATA (INR Crore) ===")
    print(df.to_string(float_format=lambda v: f"{v:,.1f}"))

    latest = df.iloc[-1]
    icr = dd.compute_icr(latest["ebit"], latest["interest_expense"])
    print("\n=== SYNTHETIC CREDIT RATING ===")
    print(dd.get_synthetic_credit_spread(icr, company.market_cap_cr))

    print("\n=== LINEAGE ===")
    print(json.dumps(company.lineage, indent=2))
    print("\n=== PRE-FLIGHT FLAGS ===")
    for f in company.preflight_flags:
        print(f"- [{f['severity']}] {f['code']}: {f['message']} -> {f['action_taken']}")
    print("\n=== WARNINGS ===")
    for message in company.warnings:
        print(f"- {message}")

    # --- Layer 2 guardrail checks on synthetic toy frames ----------------------- #
    _toy_years = ["FY22", "FY23", "FY24", "FY25", "FY26"]

    def _toy(sector: str, ebit: list[float], revenue: list[float], equity: float = 1000.0) -> CompanyFinancials:
        n = len(revenue)
        toy = pd.DataFrame({c: [0.0] * n for c in ALL_COLUMNS},
                           index=pd.Index(_toy_years[-n:], name="fiscal_year"))
        toy["revenue"], toy["ebit"], toy["total_equity"] = revenue, ebit, equity
        toy["ebitda"], toy["interest_expense"] = ebit, 10.0
        lin = {k: TAG_YFINANCE for k in [*SCALAR_LINEAGE_FIELDS, *ALL_COLUMNS]}
        lin["dividends_paid"] = TAG_IMPUTED_ZERO
        return CompanyFinancials(
            ticker="TOY.NS", company_name="Toy", sector=sector, data_source="Yahoo Finance",
            current_price=100.0, diluted_shares_cr=10.0, market_cap_cr=1000.0, beta=1.0,
            historical_years=list(toy.index), historical_df=toy, lineage=lin)

    assert _toy("Basic Materials", [50, 60, 70], [500, 600, 700]).archetype == "cyclical"
    assert _toy("Consumer Cyclical", [-50, -30, -10], [100, 150, 220]).archetype == "high_growth_loss_making"
    neg = _toy("Industrials", [50, 60, 70], [500, 600, 700], equity=-5.0)
    assert any(f["code"] == "NEGATIVE_BOOK_EQUITY" for f in neg.preflight_flags)
    icr = _toy("Industrials", [-20, -30, -10], [500, 450, 400])
    assert any(f["code"] == "NEGATIVE_INTEREST_COVERAGE" for f in icr.preflight_flags)
    assert any(f["code"] == "ZERO_CASH_FLOW_ROWS" for f in icr.preflight_flags)
    assert any(f["code"] == "DIVIDENDS_IMPUTED_ZERO" for f in icr.preflight_flags)
    print("\nAll verification assertions passed.")