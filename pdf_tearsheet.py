"""
pdf_tearsheet.py
================
Engineered by Dinu Denny Culas

MANTIS: one-page **Investment Committee (IC) Valuation Tear Sheet** (PDF).

Pure Python (``reportlab`` only, no browser, no fonts to install).  A crisp monochrome institutional layout:
masthead (version stamp, ``truth_hash``, verification badge, valuation / macro as-of dates, governance badge and, when AI
overrides are active, the ``ENGINE: AI-AUGMENTED (N OVERRIDES APPLIED)`` badge), notice bands (TTM regime shift,
triangulation warning, verification failure), KPI strip, valuation summary with the EV-to-equity bridge (or the Excess Return /
book-value bridge on the lender route), a vector valuation football field, the terminal-ROIC strip, the Reverse DCF box,
key operating drivers, the Monte Carlo block, the four-scenario table, a Peer / DDM cross-check and key risks box, the
Analyst Judgment Queue and the verbatim short disclaimer in the footer.

Public API
----------
``build_ic_tearsheet_pdf(result, ai_audit_log=None, *, truth_obj=None, verification=None) -> bytes``
    ``result``         the ``dcf_engine.DCFResult`` of ``run_dcf_valuation``.
    ``ai_audit_log``   optional AI-override audit log (dict or object).  Optional ``ai_role_banner`` and
                       ``rejected_claims_count`` are read with safe lookups.
    ``truth_obj``      optional ``truth_object.TruthObject``.  When given, ``truth_hash``,
                       ``valuation_date``, ``route``, ``share_bridge``, ``triangulation`` and ``governance`` are read from
                       it, so the sheet matches the Excel workbook and the research report one to one.  Without it the
                       sheet falls back to ``result`` / ``company`` exactly as before.
    ``verification``   optional dict returned by ``truth_object.verify_report_accuracy``.  If it is omitted while
                       ``truth_obj`` is given, the gate is run internally.

Number conventions
------------------
``*_pct`` fields of the TruthObject are percent points; WACC, margins and growth are decimals.  Negative amounts always print
in accounting form, ``(213)``, through the single helper :func:`_fmt_inr`; a missing value prints ``N/A``.

Self-test
---------
``python pdf_tearsheet.py`` renders FCFF, stack, conglomerate, lender, AI-overlay and failed-verification sheets, and
asserts one A4 page, zero text collisions, zero orphaned parentheses and correct stamps.
"""
from __future__ import annotations

import datetime as _dt
import io
import math
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas as _canvas
from reportlab.platypus import Flowable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from damodaran_data import MACRO_DATA_AS_OF
from dcf_engine import FOOTBALL_FIELD_KEYS, TAG_AI_OVERRIDE, DCFResult
from ingest import TAG_ESTIMATED_NCI
from truth_object import (BADGE_FAILED, BADGE_VERIFIED, TruthObject,
                          verify_report_accuracy)

__all__ = ["build_ic_tearsheet_pdf", "SHORT_DISCLAIMER", "layout_collisions", "_fmt_inr"]

_NB = "\u00a0"
BADGE_NOT_RUN: str = "VERIFICATION NOT RUN"
CANONICAL_BADGE: str = "100% MATH VERIFIED (DETERMINISTIC)"
_NO_CLAIMS_PREFIX = "No claims supplied"


def _short_disclaimer(version: str = "") -> str:
    """``version`` is accepted for call compatibility and never printed."""
    return ("MANTIS - Engineered independently by Dinu Denny Culas. Strictly for educational & analytical "
            "simulation; NOT SEBI-registered investment advice or a buy/sell recommendation. For Indian equities, Screener.in "
            "data is more accurate than Yahoo Finance; verify all figures against audited filings. "
            "Provided \"as-is\" with zero liability.")


# Verbatim institutional short disclaimer; the AI suffix is appended when active.
SHORT_DISCLAIMER: str = _short_disclaimer()
AI_DISCLAIMER_SUFFIX: str = " AI-Augmented Mode active - probabilistic LLM overrides applied; verify cited sources."

# --------------------------------------------------------------------------- #
# Palette: strictly monochrome
# --------------------------------------------------------------------------- #
INK = colors.HexColor("#0B0B0D")
GRAPHITE = colors.HexColor("#3A3A40")
MUTED = colors.HexColor("#6E6E76")
RULE = colors.HexColor("#C9C9CF")
PANEL = colors.HexColor("#F2F2F4")
PANEL_DARK = colors.HexColor("#E3E3E7")
WHITE = colors.white

_FONT, _FONT_B, _FONT_I = "Helvetica", "Helvetica-Bold", "Helvetica-Oblique"

_MODEL_LABEL = {
    "fcff": "FCFF DCF (WACC)",
    "normalized_fcff": "Normalised FCFF DCF (cyclical)",
    "convergence_fcff": "Convergence FCFF DCF (high growth / loss-making)",
    "excess_return": "Excess Return (residual income)",
}
_BETA_SOURCE_LABEL = {
    "nse_regression_2y": "2Y NSE regression",
    "bottom_up_fallback": "Bottom-up sub-sector",
    "user_override": "Analyst override",
}
_ALIGNMENT_LABEL = {
    "stub_period": "Stub-period discounting",
    "annual_accreted": "FY-end accreted",
    "whole_year": "Whole-year timing",
}
_DRIVER_LABEL = {
    "initial_rev_growth": ("Year-1 revenue growth", "pct"),
    "target_ebit_margin": ("Target EBIT margin", "pct"),
    "sales_to_capital_ratio": ("Sales-to-capital", "x"),
    "terminal_growth": ("Terminal growth", "pct"),
    "wacc": ("WACC", "pct"),
    "initial_roe": ("Initial ROE", "pct"),
    "terminal_roe": ("Terminal ROE", "pct"),
    "cost_of_equity": ("Cost of equity", "pct"),
}
_SCENARIOS = ("Bear", "Base", "Bull", "Regulatory/Macro Shock")
_SCENARIO_SHORT = {"Regulatory/Macro Shock": "REG./MACRO SHOCK"}
_RD_DRIVER_LABEL = {
    "initial_rev_growth": "Year-1 revenue growth", "initial_revenue_growth": "Year-1 revenue growth",
    "terminal_roe": "Terminal ROE", "terminal_roic": "Terminal ROIC", "wacc": "WACC", "equity_irr": "Equity IRR",
}
_BASIS_LABEL = {"interim_bs_date": "interim balance sheet", "fy_end": "fiscal year-end"}

# Result key -> TruthObject key (bridge section); the TruthObject only fills what the result leaves empty.
_BRIDGE_MAP = {
    "enterprise_value": "operating_ev_cr", "less_total_debt": "debt_ex_leases_cr",
    "less_lease_liabilities": "lease_liabilities_cr", "plus_cash": "cash_cr",
    "plus_non_operating_investments": "non_op_investments_cr", "less_minority_interest": "minority_interest_cr",
    "less_preferred_stock": "preferred_stock_cr", "less_unfunded_pension": "unfunded_pension_cr",
    "less_options": "employee_options_cr", "equity_value_fy_end": "equity_value_pre_roll_forward_cr",
    "accretion_factor": "accretion_factor", "accretion_years": "accretion_years",
    "interim_dividends_deducted": "interim_dividends_deducted_cr", "equity_value": "equity_value_cr",
    "current_price": "current_price", "book_value_equity": "book_value_equity_cr",
    "pv_excess_returns": "pv_excess_returns_cr", "pv_terminal_excess_return": "pv_terminal_excess_return_cr",
}


# --------------------------------------------------------------------------- #
# Number formatting (hand-grouped: independent of any locale)
# --------------------------------------------------------------------------- #
def _f(x: Any) -> float | None:
    """A finite float, or None (never raises)."""
    if x is None or isinstance(x, bool):
        return None
    try:
        v = float(x)
    except (TypeError, ValueError):
        return None
    return v if math.isfinite(v) else None


def _finite(x: Any) -> bool:
    return _f(x) is not None


def _group(v: float, dp: int = 0) -> str:
    """``1234567.891`` -> ``'1,234,568'`` (comma thousands separator, a dot only for decimals)."""
    neg = v < 0
    body = f"{abs(v):.{dp}f}"
    whole, _, frac = body.partition(".")
    out = ""
    while len(whole) > 3:
        out = "," + whole[-3:] + out
        whole = whole[:-3]
    out = whole + out + ("." + frac if frac else "")
    return "-" + out if neg else out


def _fmt_inr(val: float | None, decimals: int = 0) -> str:
    """The single accounting formatter.  ``-213`` -> ``(213)``, never ``213()``; ``None`` -> ``N/A``.

    A negative value that rounds to zero prints as plain zero, so ``(0)`` can never appear.
    """
    v = _f(val)
    if v is None:
        return "N/A"
    body = _group(abs(v), max(int(decimals), 0))
    if float(body.replace(",", "")) == 0.0:
        return body
    return f"({body})" if v < 0 else body


def _inr(x: Any, dp: int = 2) -> str:
    """Per-share price, ``INR 1,234.56`` (non-breaking space), negatives ``INR (12.00)``."""
    return f"INR{_NB}{_fmt_inr(x, dp)}" if _finite(x) else "N/A"


def _cr(x: Any) -> str:
    """INR Crore amount: accounting negatives, a dash for a true zero, ``N/A`` for a missing value."""
    v = _f(x)
    if v is None:
        return "N/A"
    return "-" if abs(v) < 0.5 else _fmt_inr(v, 0)


def _num(x: Any, dp: int = 2) -> str:
    return _fmt_inr(x, dp)


def _pct(x: Any, dp: int = 1, signed: bool = False) -> str:
    """Decimal rate -> percent text.  Negatives print as ``(12.3%)``; ``signed`` puts ``+`` on positives."""
    v = _f(x)
    if v is None:
        return "N/A"
    v *= 100.0
    body = _group(abs(v), dp)
    if float(body.replace(",", "")) == 0.0:
        return f"{body}%"
    if v < 0:
        return f"({body}%)"
    return f"{'+' if signed else ''}{body}%"


def _pp(x: Any, dp: int = 1, signed: bool = False) -> str:
    """Percent-point value (TruthObject ``*_pct`` fields) -> percent text."""
    v = _f(x)
    return "N/A" if v is None else _pct(v / 100.0, dp, signed)


def _fmt_driver(value: Any, kind: str) -> str:
    return _pct(value, 2) if kind == "pct" else (f"{_fmt_inr(value, 2)}x" if _finite(value) else "N/A")


def _neg(x: Any) -> float | None:
    v = _f(x)
    return None if v is None else -abs(v)


def _signed(br: dict, key: str, sign: int) -> str:
    v = _f(br.get(key))
    return _cr(None if v is None else sign * v)


# --------------------------------------------------------------------------- #
# Copy scrub and text safety
# --------------------------------------------------------------------------- #
def _keep_case(word: str) -> Any:
    return lambda m: (word[0].upper() if m.group(0)[0].isupper() else word[0]) + word[1:]


_ROUTE_MODEL = {"fcff": "FCFF DCF", "icff": "FCFF DCF", "normalized_fcff": "Normalised FCFF DCF",
                "convergence_fcff": "Convergence FCFF DCF", "excess_return": "Excess Return"}
_ROUTE_RE = re.compile(
    r"""['"]?\b(standard[ _]corporate|financial[ _]services|cyclical(?:[ _]corporate)?|high[ _]growth|conglomerate)\b['"]?"""
    r"""\s*(?:-+>|=>|>)\s*['"]?\b(normalized_fcff|convergence_fcff|excess_return|fcff|icff)\b['"]?""", re.I)


def _route_name(m: "re.Match[str]") -> str:
    return f"{m.group(1).replace('_', ' ').title()} \u2014 {_ROUTE_MODEL[m.group(2).lower()]}"


_SCRUBS: list[tuple[re.Pattern[str], Any]] = [
    (_ROUTE_RE, _route_name),                                                        # raw route strings
    (re.compile(r"\bwaming|\bwarming(?=\(s\)|s\b)", re.I), _keep_case("warning")),
    (re.compile(r"\+(\d[\d,]*(?:\.\d+)?)\s*\(%\)"), r"+\1%"),                        # "+4.0(%)"
    (re.compile(r"\((\d[\d,]*(?:\.\d+)?)\)\s*\(%\)"), r"(\1%)"),                      # "(13.5)(%)"
    (re.compile(r"-?\b(\d[\d,]*(?:\.\d+)?)\s*\(%\)"), r"(\1%)"),                      # "13.5(%)"
    (re.compile(r"(?<=INR[ \u00a0])(\(?[1-9]\d{0,2})\.(\d{3})(?![\d.])"), r"\1,\2"),       # "INR 181.746"
    (re.compile(r"\b([1-9]\d{0,2})\.(\d{3})(?=[ \u00a0]+Cr\b(?![ \u00a0]+shares))"), r"\1,\2"),
    (re.compile(r"(?<=\bCr[ \u00a0])(\(?[1-9]\d{0,2})\.(\d{3})(?![\d.x%])"), r"\1,\2"),     # "INR Cr 274.852"
    (re.compile(r"\b([1-9]\d{0,2})\.(\d{3})(?=[ \u00a0]+crores?\b)", re.I), r"\1,\2"),
    (re.compile(r"\bSales\s*-*\s*to\s*-*\s*capital\b", re.I), _keep_case("sales-to-capital")),
    (re.compile(r"\b([A-Za-z]{4,})(?:\s+\1\b)+", re.I), r"\1"),                      # "revenue revenue growth"
    (re.compile(r"\bis current price\b", re.I), "vs current price"),
    (re.compile(r"\bfillings\b", re.I), _keep_case("filings")),
    (re.compile(r"\b[Ii]cff\b"), "fcff"),
    (re.compile(r"\bICFF\b"), "FCFF"),
    (re.compile(r"(adj\.)(?=[A-Za-z])"), r"\1, "),                                  # "cash-adj.blended"
    (re.compile(r"\s*\(\s*\)"), ""),                                                # "213()" and "( )"
    (re.compile(r"\(\s*,\s*"), "("),                                                # "(, x)"
    (re.compile(r",\s*\)"), ")"),                                                   # "(x, )"
    (re.compile(r",\s*,+"), ","),
    (re.compile(r"\s+([,;])"), r"\1"),
    (re.compile(r"(?<=[A-Za-z])-{2,}(?=[A-Za-z])"), "-"),
    (re.compile(r"[ \t]{2,}"), " "),
]

_CHAR_MAP = {
    "\u20b9": "INR ", "\u2192": "->", "\u2264": "<=", "\u2265": ">=", "\u2212": "-", "\u2018": "'", "\u2019": "'",
    "\u201c": '"', "\u201d": '"', "\u00b2": "2", "\u00b1": "+/-", "\u2248": "~", "\u2260": "!=", "\u00d7": "x",
    "\u2013": "-", "\u2014": "-", "\u2011": "-", "\u2022": "-",
}


def _scrub(text: str) -> str:
    for pat, rep in _SCRUBS:
        text = pat.sub(rep, text)
    return text.strip()


def _plain(s: Any) -> str:
    """Scrubbed, WinAnsi-safe plain text (for canvas drawing); no markup escaping."""
    out = str(s)
    for a, b in _CHAR_MAP.items():
        out = out.replace(a, b)
    out = "".join(ch if ch.encode("cp1252", "ignore") else (unicodedata.normalize("NFKD", ch).encode("ascii", "ignore").decode() or "?")
                  for ch in out)
    out = out.encode("cp1252", "replace").decode("cp1252")
    return _scrub(out)


def _glue(text: str) -> str:
    """Keep short parentheticals such as ``(INR Cr)`` on one line (non-breaking spaces inside the brackets)."""
    return re.sub(r"\(([^()]{1,24})\)", lambda m: "(" + m.group(1).replace(" ", _NB) + ")", text)


def _txt(s: Any) -> str:
    """Make text safe for the built-in Helvetica and for reportlab's mini-markup."""
    return _glue(_plain(s)).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _parse_date(raw: Any) -> _dt.date | None:
    if raw is None or raw == "":
        return None
    if isinstance(raw, _dt.datetime):
        return raw.date()
    if isinstance(raw, _dt.date):
        return raw
    try:
        return _dt.date.fromisoformat(str(raw)[:10])
    except ValueError:
        return None


def _dmy(d: _dt.date) -> str:
    return d.strftime("%d %b %Y")


# --------------------------------------------------------------------------- #
# Context: every value the sheet prints, resolved once (TruthObject first, result as fallback)
# --------------------------------------------------------------------------- #
@dataclass
class _Ctx:
    res: DCFResult
    br: dict
    truth_hash: str | None
    valuation_date: _dt.date
    macro_date: _dt.date
    route_id: str
    route_label: str
    lender: bool
    share_bridge: dict
    triangulation: dict
    gov_status: str
    gov_passed: int
    gov_total: int
    gov_checks: list
    verification: dict | None
    verified: bool | None
    badge: str
    ver_notes: list = field(default_factory=list)
    ttm_active: bool = False
    ttm_bps: float | None = None
    anchor_date: _dt.date | None = None
    anchor_basis: str = "fy_end"
    tv_share_pp: float | None = None
    ai_active: bool = False
    ai_n: int = 0
    ai_banner: str = ""
    rejected_claims: int | None = None

    @property
    def stamp(self) -> str:
        return f"MANTIS | {self.truth_hash or 'TRUTH-N/A'} | {self.badge}"


def _safe_attr(obj: Any, name: str, default: Any = None) -> Any:
    """``getattr`` for objects, ``.get`` for dicts, ``default`` for anything missing or None."""
    if obj is None:
        return default
    val = getattr(obj, name, None)
    if val is None and isinstance(obj, dict):
        val = obj.get(name)
    return default if val is None else val


def _ai_state(res: DCFResult, log: Any) -> tuple[bool, int]:
    """``(AI overrides active?, number of overrides applied)`` from the audit log and / or the lineage tags."""
    n = 0
    if log is not None and hasattr(log, "model_dump"):
        log = log.model_dump()
    if log is not None:
        applied = (_safe_attr(log, "applied_fields", None) or _safe_attr(log, "overrides", None)
                   or _safe_attr(log, "proposed_overrides", None) or [])
        if isinstance(applied, (list, tuple, set)):
            n = len(set(str(x.get("field", x)) if isinstance(x, dict) else str(x) for x in applied))
    tagged = {k for k, t in (res.assumptions.assumption_lineage or {}).items() if t == TAG_AI_OVERRIDE}
    tagged |= {k for k, t in (res.company.lineage or {}).items() if t == TAG_AI_OVERRIDE}
    n = max(n, len(tagged))
    return n > 0, n


def _merged_bridge(res: DCFResult, truth_obj: TruthObject | None) -> dict:
    """The engine bridge, with any missing / None entry filled from the TruthObject bridge."""
    br = dict(res.equity_bridge or {})
    if truth_obj is None:
        return br
    tb, tv = truth_obj.bridge or {}, truth_obj.valuation or {}
    for rkey, tkey in _BRIDGE_MAP.items():
        if br.get(rkey) is None and tb.get(tkey) is not None:
            br[rkey] = tb[tkey]
    if br.get("pv_explicit_fcff") is None and tv.get("pv_fcff_cr") is not None:
        br["pv_explicit_fcff"] = tv["pv_fcff_cr"]
    if br.get("pv_terminal_value") is None and tv.get("pv_tv_cr") is not None:
        br["pv_terminal_value"] = tv["pv_tv_cr"]
    if br.get("intrinsic_price") is None and tv.get("intrinsic_price") is not None:
        br["intrinsic_price"] = tv["intrinsic_price"]
    return br


def _resolve_verification(truth_obj: TruthObject | None, verification: dict | None) -> dict | None:
    if verification is not None:
        return dict(verification)
    if truth_obj is None:
        return None
    try:
        return dict(verify_report_accuracy(truth_obj))
    except Exception as exc:                                              # the gate itself failing is a failed gate
        return {"verified": False, "badge": BADGE_FAILED, "truth_hash": truth_obj.truth_hash, "checks_run": 0,
                "errors": [f"Verification gate raised {type(exc).__name__}."], "warnings": []}


def _build_ctx(res: DCFResult, truth_obj: TruthObject | None, verification: dict | None, ai_log: Any) -> _Ctx:
    if not isinstance(res, DCFResult):
        raise TypeError("result must be a dcf_engine.DCFResult")
    if truth_obj is not None:
        if not isinstance(truth_obj, TruthObject):
            raise TypeError("truth_obj must be a truth_object.TruthObject")
        t_ticker = str((truth_obj.company_meta or {}).get("ticker", "") or "")
        if t_ticker and t_ticker != str(res.company.ticker):
            raise ValueError(f"Stale TruthObject: it describes {t_ticker}, not {res.company.ticker}.")
    tv: dict = dict(truth_obj.valuation) if truth_obj is not None else {}
    a = res.assumptions
    br = _merged_bridge(res, truth_obj)

    vdate = (_parse_date(truth_obj.valuation_date) if truth_obj is not None else None) \
        or _parse_date(getattr(res, "valuation_date_used", None)) or _parse_date(getattr(a, "valuation_date", None)) \
        or _dt.date.today()
    mdate = _parse_date(tv.get("macro_as_of")) or _parse_date(getattr(res, "macro_as_of", None)) \
        or _parse_date(getattr(a, "macro_as_of", None)) or _parse_date(MACRO_DATA_AS_OF) or vdate

    route = dict(truth_obj.route) if truth_obj is not None else {}
    route_id = str(route.get("route_id") or "")
    route_label = str(route.get("label") or route.get("route_label") or route.get("name")
                      or (route_id.replace("_", " ").title() if route_id else ""))
    lender = (res.model_type == "excess_return" or route_id == "financial_services"
              or str(br.get("bridge_type") or "") == "equity_direct")

    sb = dict((truth_obj.share_bridge if truth_obj is not None else None) or getattr(res, "share_bridge", None) or {})
    if not sb:
        sb = {"basic_shares_cr": br.get("basic_shares_cr"), "esop_tsm_net_shares_cr": br.get("tsm_dilution_shares_cr"),
              "warrants_convertibles_cr": 0.0,
              "fully_diluted_shares_cr": br.get("fully_diluted_shares_cr", br.get("diluted_shares_cr")),
              "dilution_pct": None}
    triang = dict(truth_obj.triangulation) if truth_obj is not None else {}

    if truth_obj is not None and truth_obj.governance:
        g = truth_obj.governance
        gov_status, gov_checks = str(g.get("status", "PASS")).upper(), list(g.get("checks") or [])
        gov_passed, gov_total = int(g.get("passed", 0) or 0), int(g.get("total", len(gov_checks)) or 0)
    else:
        gov_checks = list(res.audit_checks or [])
        gov_status = str(res.audit_status).upper()
        gov_passed = sum(1 for c in gov_checks if c.get("status") == "PASS")
        gov_total = len(gov_checks)

    if route_id == "conglomerate":                                      # same rule as the workbook (check #28)
        from excel_builder import ensure_sotp_check
        for extra in ensure_sotp_check(gov_checks, res, truth_obj)[len(gov_checks):]:
            gov_checks.append(extra)
            gov_total += 1
            gov_passed += extra["status"] == "PASS"
            if extra["status"] == "FAIL" or (extra["status"] == "WARN" and gov_status == "PASS"):
                gov_status = extra["status"]

    ver = _resolve_verification(truth_obj, verification)
    notes: list[str] = []
    verified: bool | None = None
    if ver is not None:
        verified = bool(ver.get("verified", ver.get("badge") in (BADGE_VERIFIED, CANONICAL_BADGE)))
        notes += [str(e) for e in (ver.get("errors") or [])]
        if truth_obj is not None:
            vh = ver.get("truth_hash")
            if vh and str(vh) != truth_obj.truth_hash:
                verified = False
                notes.append("Verification result belongs to a different truth_hash.")
            p_res, p_truth = _f(br.get("intrinsic_price")), _f(tv.get("intrinsic_price"))
            if p_res is not None and p_truth is not None and abs(p_res - p_truth) > max(0.01, 1e-6 * abs(p_truth)):
                verified = False
                notes.append("Result and TruthObject intrinsic prices differ; rebuild the TruthObject from this result.")
    ok_badge = str(getattr(truth_obj, "canonical_badge", None) or CANONICAL_BADGE)
    badge = BADGE_NOT_RUN if verified is None else (ok_badge if verified else BADGE_FAILED)
    truth_hash = truth_obj.truth_hash if truth_obj is not None else (str(ver["truth_hash"]) if ver and ver.get("truth_hash") else None)

    if truth_obj is not None:
        ttm_active, ttm_bps = bool(tv.get("ttm_shock_auto_triggered")), _f(tv.get("ttm_shock_bps"))
        anchor = _parse_date(tv.get("roll_forward_anchor_date")) or _parse_date(getattr(res, "roll_forward_anchor_date", None))
        basis = str(tv.get("roll_forward_basis") or getattr(res, "roll_forward_basis", "") or "fy_end")
    else:
        ttm_active, ttm_bps = bool(getattr(res, "ttm_shock_auto_triggered", False)), _f(getattr(res, "ttm_shock_bps", None))
        anchor = _parse_date(getattr(res, "roll_forward_anchor_date", None)) or _parse_date(br.get("roll_forward_anchor_date"))
        basis = str(getattr(res, "roll_forward_basis", "") or br.get("roll_forward_basis") or "fy_end")

    tv_share = _f(tv.get("tv_share_pct"))
    if tv_share is None and not lender:
        ev, pv_tv = _f(br.get("enterprise_value")), _f(br.get("pv_terminal_value"))
        if ev is not None and pv_tv is not None and ev > 0:
            tv_share = 100.0 * pv_tv / ev

    ai_active, ai_n = _ai_state(res, ai_log)
    rej = _safe_attr(ai_log, "rejected_claims_count", None)
    try:
        rej = None if rej is None else int(rej)
    except (TypeError, ValueError):
        rej = None
    return _Ctx(res=res, br=br, truth_hash=truth_hash, valuation_date=vdate, macro_date=mdate,
                route_id=route_id, route_label=route_label, lender=lender, share_bridge=sb, triangulation=triang,
                gov_status=gov_status, gov_passed=gov_passed, gov_total=gov_total, gov_checks=gov_checks,
                verification=ver, verified=verified, badge=badge, ver_notes=notes, ttm_active=ttm_active,
                ttm_bps=ttm_bps, anchor_date=anchor, anchor_basis=basis, tv_share_pp=tv_share, ai_active=ai_active,
                ai_n=ai_n, ai_banner=str(_safe_attr(ai_log, "ai_role_banner", "") or ""), rejected_claims=rej)


# --------------------------------------------------------------------------- #
# Styles
# --------------------------------------------------------------------------- #
def _styles(k: float) -> dict[str, ParagraphStyle]:
    def ps(name: str, size: float, font: str = _FONT, color: Any = INK, align: int = TA_LEFT, lead: float | None = None,
           **kw: Any) -> ParagraphStyle:
        # splitLongWords=0: an unbreakable token such as "(1,234)" is never split into "(1,234" and ")"
        return ParagraphStyle(name, fontName=font, fontSize=size * k, leading=(lead or size * 1.22) * k, textColor=color,
                              alignment=align, splitLongWords=0, **kw)

    return {
        "title": ps("title", 12.0, _FONT_B, INK, lead=14.6),
        "sub": ps("sub", 7.8, _FONT, GRAPHITE, lead=9.6),
        "sub_r": ps("sub_r", 6.6, _FONT_B, GRAPHITE, TA_CENTER, lead=8.0),
        "sec": ps("sec", 7.2, _FONT_B, WHITE, lead=8.8),
        "cell": ps("cell", 7.3, _FONT, INK, lead=9.0),
        "cell_b": ps("cell_b", 7.3, _FONT_B, INK, lead=9.0),
        "cell_r": ps("cell_r", 7.3, _FONT, INK, TA_RIGHT, lead=9.0),
        "cell_rb": ps("cell_rb", 7.3, _FONT_B, INK, TA_RIGHT, lead=9.0),
        "cell_m": ps("cell_m", 6.6, _FONT, MUTED, lead=8.0),
        "kpi_l": ps("kpi_l", 5.9, _FONT_B, MUTED, TA_CENTER, lead=7.0),
        "kpi_v": ps("kpi_v", 10.6, _FONT_B, INK, TA_CENTER, lead=12.6),
        "kpi_v2": ps("kpi_v2", 9.2, _FONT_B, INK, TA_CENTER, lead=11.2),
        "kpi_s": ps("kpi_s", 5.9, _FONT, MUTED, TA_CENTER, lead=7.0),
        "hdr_c": ps("hdr_c", 6.9, _FONT_B, INK, TA_CENTER, lead=8.4),
        "badge": ps("badge", 7.4, _FONT_B, WHITE, TA_CENTER, lead=9.0),
        "note": ps("note", 6.4, _FONT_I, MUTED, lead=7.8),
        "note_c": ps("note_c", 5.9, _FONT_I, MUTED, TA_CENTER, lead=7.0),
        "box": ps("box", 7.1, _FONT, INK, lead=8.8),
        "box_s": ps("box_s", 6.7, _FONT, INK, lead=8.2),
    }


def _section(label: str, width: float, st: dict[str, ParagraphStyle]) -> Table:
    t = Table([[Paragraph(_txt(label), st["sec"])]], colWidths=[width])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), INK), ("LEFTPADDING", (0, 0), (-1, -1), 5),
                           ("TOPPADDING", (0, 0), (-1, -1), 2.0), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.0)]))
    return t


# --------------------------------------------------------------------------- #
# Masthead, badges, notices
# --------------------------------------------------------------------------- #
def _badge(text: str, st: dict[str, ParagraphStyle], width: float, status: str = "PASS") -> Table:
    status = str(status).upper()
    t = Table([[Paragraph(_txt(text), st["badge"])]], colWidths=[width])
    if status == "PASS":
        style = [("BACKGROUND", (0, 0), (-1, -1), INK)]
    elif status == "WARN":
        style = [("BACKGROUND", (0, 0), (-1, -1), MUTED)]
    else:                                   # FAIL: outlined, unmistakable even in greyscale print
        style = [("BACKGROUND", (0, 0), (-1, -1), GRAPHITE), ("BOX", (0, 0), (-1, -1), 1.6, INK),
                 ("LINEBELOW", (0, 0), (-1, -1), 2.2, INK)]
    t.setStyle(TableStyle(style + [("TOPPADDING", (0, 0), (-1, -1), 3.0), ("BOTTOMPADDING", (0, 0), (-1, -1), 3.0)]))
    return t


def _ai_badge(n: int, st: dict[str, ParagraphStyle], width: float) -> Table:
    t = Table([[Paragraph(_txt(f"ENGINE: AI-AUGMENTED ({n} OVERRIDES APPLIED)"), st["badge"])]], colWidths=[width])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), INK), ("BOX", (0, 0), (-1, -1), 1.8, GRAPHITE),
                           ("TOPPADDING", (0, 0), (-1, -1), 3.0), ("BOTTOMPADDING", (0, 0), (-1, -1), 3.0)]))
    return t


def _beta_label(res: DCFResult) -> str:
    wb = res.wacc_breakdown or {}
    code = str(wb.get("beta_source_code", ""))
    label = _BETA_SOURCE_LABEL.get(code, code or "N/A")
    extras = []
    if (wb.get("operating_beta_adjustment") or {}).get("applied"):
        extras.append("cash-adj.")
    if (wb.get("beta_blend") or {}).get("applied"):
        extras.append("blended")
    return label + (f" ({', '.join(extras)})" if extras else "")


_PCT_ABOVE_HEAD, _PCT_ABOVE_TAIL = "% of trials above price", "(model-conditional)"
_PCT_ABOVE_LABEL = f"{_PCT_ABOVE_HEAD} {_PCT_ABOVE_TAIL}"


def _fit_size(text: str, font: str, size: float, avail: float) -> float:
    """Largest font size (<= ``size``) at which ``text`` fits ``avail`` points on one line."""
    width = stringWidth(text, font, size)
    return size if width <= avail else size * avail / width * 0.995


def _masthead(ctx: _Ctx, st: dict[str, ParagraphStyle], width: float) -> Table:
    res = ctx.res
    co = res.company
    age = (ctx.valuation_date - ctx.macro_date).days
    model = _MODEL_LABEL.get(res.model_type, res.model_type)
    timing = _ALIGNMENT_LABEL.get(res.temporal_alignment, res.temporal_alignment)
    if ctx.anchor_basis == "interim_bs_date" and res.temporal_alignment != "stub_period":
        timing = "Interim BS accreted"
    route_part = f"Route: {_txt(ctx.route_label)}  |  " if ctx.route_label else ""
    left = [Paragraph("MANTIS | IC VALUATION TEAR SHEET", st["title"]),
            Spacer(1, 1.5),
            Paragraph(f"<b>{_txt(co.company_name)}</b>  |  {_txt(co.ticker)}  |  {_txt(co.industry_key or co.sector)}", st["sub"]),
            Paragraph(f"Valuation as-of: <b>{_txt(_dmy(ctx.valuation_date))}</b>  |  "
                      f"Macro data as-of: <b>{_txt(_dmy(ctx.macro_date))}</b> ({age} d)", st["sub"]),
            Paragraph(f"{route_part}Model: {_txt(model)}  |  Timing: {_txt(timing)}", st["sub"]),
            Paragraph(f"Data: {_txt(co.data_source)}  |  Beta: {_txt(_beta_label(res))}", st["sub"])]
    badge_w = 68 * mm
    ver_status = "WARN" if ctx.verified is None else ("PASS" if ctx.verified else "FAIL")
    right: list[Any] = [_badge(f"GOVERNANCE: {ctx.gov_status}", st, badge_w, ctx.gov_status),
                        Spacer(1, 3), _badge(ctx.badge, st, badge_w, ver_status),
                        Spacer(1, 2), Paragraph(_txt(f"{ctx.truth_hash or 'TRUTH-N/A'}  |  MANTIS"), st["sub_r"])]
    if ctx.ai_active:
        right += [Spacer(1, 3), _ai_badge(ctx.ai_n, st, badge_w)]
        if ctx.ai_banner:
            right += [Spacer(1, 1.5), Paragraph(_txt(ctx.ai_banner[:150]), st["note_c"])]
    t = Table([[left, right]], colWidths=[width - badge_w - 4, badge_w + 4])
    t.setStyle(TableStyle([("VALIGN", (0, 0), (0, 0), "TOP"), ("VALIGN", (1, 0), (1, 0), "MIDDLE"),
                           ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (0, 0), 10),
                           ("RIGHTPADDING", (1, 0), (1, 0), 0),
                           ("LINEBELOW", (0, 0), (-1, 0), 1.4, INK), ("BOTTOMPADDING", (0, 0), (-1, -1), 5)]))
    return t


def _notices(ctx: _Ctx) -> list[tuple[str, str]]:
    """(bold lead, text) pairs for the notice bands: verification failure, TTM regime shift, triangulation."""
    out: list[tuple[str, str]] = []
    if ctx.verified is False:
        why = "; ".join(ctx.ver_notes[:2]) if ctx.ver_notes else "see the verification report"
        out.append(("VERIFICATION FAILED:", f"do not circulate this sheet until resolved. {why}"))
    if ctx.ttm_active:
        bps = ctx.ttm_bps
        move = "" if bps is None else f" The EBIT margin shifted {_group(abs(bps), 0)} bps {'higher' if bps >= 0 else 'lower'} than the latest fiscal year."
        out.append(("TTM REGIME SHIFT AUTO-TRIGGERED:", f"the trailing-twelve-month anchor is switched on.{move}"))
    tri = ctx.triangulation
    if tri and tri.get("triggered"):
        out.append(("TRIANGULATION WARNING:", str(tri.get("message") or "DCF diverges from the supplied benchmark.")))
    return out


def _notice_box(items: list[tuple[str, str]], st: dict[str, ParagraphStyle], width: float) -> Table:
    data = [[Paragraph(f"<b>{_txt(lead)}</b> {_txt(body)}", st["box_s"])] for lead, body in items]
    t = Table(data, colWidths=[width])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), PANEL_DARK), ("BOX", (0, 0), (-1, -1), 1.0, INK),
                           ("LINEBELOW", (0, 0), (-1, -2), 0.3, RULE), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                           ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                           ("TOPPADDING", (0, 0), (-1, -1), 2.0), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.0)]))
    return t


# --------------------------------------------------------------------------- #
# KPI strip
# --------------------------------------------------------------------------- #
def _kpi_strip(ctx: _Ctx, st: dict[str, ParagraphStyle], width: float, k: float) -> Table:
    res, br = ctx.res, ctx.br
    wb, mc = res.wacc_breakdown or {}, res.monte_carlo
    rate_label, rate_val = ("COST OF EQUITY (Ke)", wb.get("cost_of_equity")) if ctx.lender else ("WACC", wb.get("wacc"))
    ke_sub = "" if ctx.lender else f"Ke {_pct(wb.get('cost_of_equity'), 2)}"
    pct_above = (mc.get("pct_trials_above_price", mc.get("prob_undervalued")) if mc else None)
    n_trials = _f(mc.get("n_trials")) if mc else None
    cards = [
        ("CURRENT PRICE", _inr(br.get("current_price")), ""),
        ("INTRINSIC VALUE", _inr(br.get("intrinsic_price")), "per share"),
        ("INTRINSIC VALUE IN 12M", _inr(res.forward_target_price_12m), f"exp. DPS {_inr(res.expected_dps_next_12m)}"),
        ("UPSIDE / (DOWNSIDE)", _pct(br.get("upside_pct"), 1, signed=True), "vs current price"),
        (rate_label, _pct(rate_val, 2), ke_sub),
        ("MONTE CARLO P50", _inr(mc.get("p50")) if mc else "N/A",
         f"P10 {_num(mc.get('p10'), 0)} / P90 {_num(mc.get('p90'), 0)}" if mc else ""),
        (_PCT_ABOVE_LABEL, _pct(pct_above, 0) if mc else "N/A",
         f"{_group(n_trials, 0)} trials" if n_trials is not None else ""),
    ]
    weights = [1.12, 1.14, 1.22, 0.92, 0.86, 1.12, 1.02]
    cws = [width * w / sum(weights) for w in weights]
    row = []
    for (lab, val, sub), cw in zip(cards, cws):
        avail = cw - 7.0
        size = 10.6 * k
        pv = _plain(val)
        while size > 6.8 and stringWidth(pv, _FONT_B, size) > avail:      # auto-fit: a value never wraps
            size -= 0.25
        vst = ParagraphStyle("kv", parent=st["kpi_v"], fontSize=size, leading=size * 1.2, wordWrap="LTR", splitLongWords=0)
        label = Paragraph(_txt(lab), st["kpi_l"])
        if lab == _PCT_ABOVE_LABEL:          # two deliberate lines, each shrunk to fit: never a mid-phrase wrap
            base = st["kpi_l"]
            fs = _fit_size(_PCT_ABOVE_HEAD, base.fontName, base.fontSize, avail)
            label = Paragraph(_txt(_PCT_ABOVE_HEAD).replace(" ", _NB) + "<br/>" + _txt(_PCT_ABOVE_TAIL),
                              ParagraphStyle("kpi_pct", parent=base, fontSize=fs))
        row.append([label, Paragraph(_txt(val), vst), Paragraph(_txt(sub), st["kpi_s"])])
    t = Table([row], colWidths=cws)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), PANEL), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEABOVE", (0, 0), (-1, 0), 1.6, INK), ("LINEBELOW", (0, 0), (-1, 0), 0.5, RULE),
        ("LINEAFTER", (0, 0), (-2, 0), 0.5, RULE),
        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 2), ("RIGHTPADDING", (0, 0), (-1, -1), 2)]))
    return t


# --------------------------------------------------------------------------- #
# Bridge (EV-to-equity, or Excess Return / book value on the lender route)
# --------------------------------------------------------------------------- #
def _accretion_rows(ctx: _Ctx) -> list[tuple[str, str, bool]]:
    """Anchor-date -> valuation-date roll-forward lines (only when the engine accreted the equity value)."""
    br = ctx.br
    years = _f(br.get("accretion_years")) or 0.0
    if years <= 0.0:
        return []
    interim = ctx.anchor_basis == "interim_bs_date"
    where = "balance-sheet date" if interim else "fiscal year-end"
    name = "BS-date accretion factor" if interim else "Accretion factor"
    factor = _f(br.get("accretion_factor"))
    return [(f"Equity value at {where}", _cr(br.get("equity_value_fy_end")), False),
            (f"{name} (1 + Ke)^{years:.3f}", f"x{factor:.4f}" if factor is not None else "N/A", False),
            ("Less: interim dividends (actual / pro-rata)", _cr(_neg(br.get("interim_dividends_deducted"))), False)]


def _share_rows(ctx: _Ctx) -> list[tuple[str, str, bool]]:
    sb, br = ctx.share_bridge, ctx.br
    basic = sb.get("basic_shares_cr", br.get("basic_shares_cr"))
    esop = sb.get("esop_tsm_net_shares_cr", br.get("tsm_dilution_shares_cr"))
    warrants = _f(sb.get("warrants_convertibles_cr"))
    fd = sb.get("fully_diluted_shares_cr", br.get("fully_diluted_shares_cr", br.get("diluted_shares_cr")))
    rows = [("Basic shares (Cr)", _num(basic, 2), False),
            ("Plus: ESOP dilution, Treasury Stock Method (Cr)", _num(esop if esop is not None else 0.0, 3), False)]
    if warrants is not None and warrants > 0.0:
        rows.append(("Plus: warrants / convertibles (Cr)", _num(warrants, 3), False))
    rows.append(("Fully diluted shares (Cr)", _num(fd, 2), False))
    dil = _f(sb.get("dilution_pct"))
    if dil is not None and dil > 0.0:
        rows.append(("Dilution vs basic shares", _pp(dil, 2), False))
    return rows


def _bridge_rows(ctx: _Ctx) -> list[tuple[str, str, bool]]:
    """(label, value, emphasised) rows of the valuation summary / equity bridge."""
    br, res = ctx.br, ctx.res
    tv = res.terminal_value_breakdown or {}
    rows: list[tuple[str, str, bool]] = []
    if ctx.lender:
        rows += [("Enterprise value / FCFF (not applicable to lenders)", "N/A", False),
                 ("Book value of equity (BV0)", _cr(br.get("book_value_equity")), False),
                 ("Plus: PV of explicit excess returns", _cr(br.get("pv_excess_returns")), False),
                 ("Plus: PV of terminal excess return", _cr(br.get("pv_terminal_excess_return")), False),
                 ("Less: employee options", _cr(_neg(br.get("less_options"))), False)]
    else:
        nonop_label = "Plus: non-operating investments"
        if (_f(br.get("non_op_haircut_cr")) or 0.0) > 0.0:
            nonop_label += f" (net of {(_f(br.get('non_op_haircut_pct')) or 0.0) * 100:.0f}% haircut)"
        mi_label = "Less: minority interest"
        if br.get("minority_interest_estimated"):
            mi_label += f" {br.get('minority_interest_tag') or TAG_ESTIMATED_NCI}"
        rows += [("PV of explicit FCFF", _cr(br.get("pv_explicit_fcff")), False),
                 ("PV of terminal value", _cr(br.get("pv_terminal_value")), False),
                 ("Enterprise value (INR Cr)", _cr(br.get("enterprise_value")), True),
                 ("Less: total debt", _signed(br, "less_total_debt", -1), False),
                 ("Less: lease liabilities", _signed(br, "less_lease_liabilities", -1), False),
                 (mi_label, _signed(br, "less_minority_interest", -1), False),
                 ("Plus: cash & equivalents", _signed(br, "plus_cash", 1), False),
                 ("Less: employee options", _signed(br, "less_options", -1), False),
                 (nonop_label, _signed(br, "plus_non_operating_investments", 1), False),
                 ("Less: preferred stock", _signed(br, "less_preferred_stock", -1), False),
                 ("Less: unfunded pension", _signed(br, "less_unfunded_pension", -1), False)]
    rows += _accretion_rows(ctx)
    rows.append(("Equity value (INR Cr)", _cr(br.get("equity_value")), True))
    if ctx.anchor_date is not None:
        rows.append((f"Roll-forward anchor: {_BASIS_LABEL.get(ctx.anchor_basis, ctx.anchor_basis)}", _dmy(ctx.anchor_date), False))
    rows += _share_rows(ctx)
    rows.append(("Intrinsic value per share", _inr(br.get("intrinsic_price")), True))
    if ctx.lender:
        rows.append(("Implied price-to-book", f"{_num(br.get('price_to_book'), 2)}x" if _finite(br.get("price_to_book")) else "N/A", False))
    else:
        if ctx.tv_share_pp is not None:
            rows.append(("Terminal value as % of EV", _pp(ctx.tv_share_pp, 1), False))
        if _finite(tv.get("implied_exit_ev_ebitda")):
            rows.append(("Implied exit EV/EBITDA", f"{_num(tv.get('implied_exit_ev_ebitda'), 1)}x", False))
    return rows


def _kv_table(rows: list[tuple[str, str, bool]], st: dict[str, ParagraphStyle], width: float, split: float = 0.66) -> Table:
    """Label / value table.  The value column is sized from the widest unbreakable value token, so a closing
    parenthesis can never be pushed onto a line of its own."""
    fs = st["cell_r"].fontSize
    need = 0.0
    for _, val, em in rows:
        pv = _plain(val)
        widest = max((stringWidth(tok.replace("\u00a0", "\u00a0"), _FONT_B if em else _FONT, fs) for tok in pv.split(" ")), default=0.0)
        need = max(need, widest)
    val_w = min(max(width * (1.0 - split), need + 12.0), width * 0.56)
    lab_w = width - val_w
    def label(lab: str, em: bool) -> Paragraph:
        style = st["cell_b" if em else "cell"]
        if lab == _PCT_ABOVE_LABEL:                                   # one line, shrunk to the column
            size = _fit_size(lab, style.fontName, style.fontSize, lab_w - 9.0)
            style = ParagraphStyle("cell_pct", parent=style, fontSize=size)
            return Paragraph(_txt(lab).replace(" ", _NB), style)
        return Paragraph(_txt(lab), style)

    data = [[label(lab, em), Paragraph(_txt(val), st["cell_rb" if em else "cell_r"])] for lab, val, em in rows]
    t = Table(data, colWidths=[lab_w, val_w])
    style: list[Any] = [("LINEBELOW", (0, 0), (-1, -1), 0.3, RULE), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("TOPPADDING", (0, 0), (-1, -1), 1.4), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.4),
                        ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4)]
    for i, (_, _, em) in enumerate(rows):
        if em:
            style += [("BACKGROUND", (0, i), (-1, i), PANEL_DARK), ("LINEABOVE", (0, i), (-1, i), 0.8, INK)]
    t.setStyle(TableStyle(style))
    return t


# --------------------------------------------------------------------------- #
# Reverse DCF, drivers, Monte Carlo, scenarios
# --------------------------------------------------------------------------- #
def _reverse_box(ctx: _Ctx, st: dict[str, ParagraphStyle], width: float) -> Table:
    res = ctx.res
    rd = res.reverse_dcf
    ke = (res.wacc_breakdown or {}).get("cost_of_equity")
    if not rd:
        t = Table([[[Paragraph("Reverse DCF was not computed for this run.", st["note"])]]], colWidths=[width])
    else:
        name = _RD_DRIVER_LABEL.get(str(rd.get("driver_name")), str(rd.get("driver_name", "driver")).replace("_", " ").capitalize())
        _drv = str(rd.get("driver_name") or "")
        _bracketed = bool(((rd.get("solved") or {}).get(_drv) or {}).get("bracketed", rd.get("converged", True)))
        spread = _f(rd.get("spread_bps")) if _bracketed else None
        implied_txt = _pct(rd.get("implied_value"), 2) if _bracketed else "N/A"
        spread_txt = "N/A" if spread is None else f"{'+' if spread > 0 else ''}{_fmt_inr(spread, 0)} bps"
        cells = [
            [Paragraph(f"MARKET-IMPLIED {_txt(name).upper()}", st["kpi_l"]), Paragraph("YOUR MODEL", st["kpi_l"]),
             Paragraph("SPREAD", st["kpi_l"])],
            [Paragraph(_txt(implied_txt), st["kpi_v"]), Paragraph(_pct(rd.get("model_value"), 2), st["kpi_v"]),
             Paragraph(_txt(spread_txt), st["kpi_v2"])],
        ]
        top = Table(cells, colWidths=[width * 0.36, width * 0.28, width * 0.36])
        top.setStyle(TableStyle([("LINEAFTER", (0, 0), (-2, -1), 0.4, RULE), ("TOPPADDING", (0, 0), (-1, -1), 2),
                                 ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]))
        items: list[tuple[str, Any]] = []
        for key, lab in (("implied_target_ebit_margin", "Target margin"), ("implied_wacc", "WACC"),
                         ("implied_equity_irr", "Equity IRR"), ("implied_rev_growth", "Y1 growth"),
                         ("implied_terminal_roic", "Term. ROIC"), ("implied_terminal_roe", "Term. ROE")):
            if _finite(rd.get(key)):
                items.append((lab, rd.get(key)))
        exp = None
        if items:
            exp = Table([[Paragraph(_txt(lab.upper()), st["kpi_l"]) for lab, _ in items],
                         [Paragraph(_txt(_pct(v, 2)), st["kpi_v2"]) for _, v in items]],
                        colWidths=[(width - 10) / len(items)] * len(items))
            exp.setStyle(TableStyle([("TOPPADDING", (0, 0), (-1, -1), 1), ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
                                     ("LINEABOVE", (0, 0), (-1, 0), 0.3, RULE)]))
        interp = Paragraph(_txt(rd.get("interpretation", "")), st["box_s"])
        lat = rd.get("latest_actual_growth", res.latest_actual_growth)
        conv = "" if rd.get("converged") else (" (outside search bounds)" if not _bracketed else " (closest value inside the search bounds shown)")
        irr_txt = ""
        if _finite(rd.get("implied_equity_irr")):
            irr_txt = f" Implied equity IRR {_pct(rd.get('implied_equity_irr'), 2)} vs model Ke {_pct(ke, 2)}."
        lat_txt = f" Latest actual growth {_pct(lat, 1)}." if _finite(lat) else ""
        foot = f"Solved at {_inr(rd.get('current_price'))} with all other drivers at base case.{irr_txt}{lat_txt}{conv}"
        body: list[list[Any]] = [[top]] + ([[exp]] if exp is not None else []) + [[interp], [Paragraph(_txt(foot), st["note"])]]
        t = Table(body, colWidths=[width])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), PANEL), ("BOX", (0, 0), (-1, -1), 0.8, INK),
                           ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                           ("TOPPADDING", (0, 0), (-1, -1), 2.2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2)]))
    return t


def _driver_rows(ctx: _Ctx) -> list[tuple[str, str, bool]]:
    res = ctx.res
    base = res.scenarios.get("Base", {}).get("drivers", {}) if res.scenarios else {}
    rows: list[tuple[str, str, bool]] = []
    for key, (label, kind) in _DRIVER_LABEL.items():
        if key in base:
            rows.append((label, _fmt_driver(base[key], kind), False))
    a, wb = res.assumptions, res.wacc_breakdown or {}
    rows.append(("Forecast horizon", f"{int(a.forecast_years)} years", False))
    if ctx.lender:
        rows.append(("Discount rate", f"Ke {_pct(wb.get('cost_of_equity'), 2)}", False))
    else:
        rows.append(("Tax rate (marginal / effective)", _pct(wb.get("tax_rate"), 1), False))
        rows.append(("Terminal method", str(a.terminal_method).replace("_", " ").title(), False))
        if getattr(a, "operating_mode", "") == "bottom_up_ib":
            rows.append(("Operating mode", "IB bottom-up (DSO/DIO/DPO, capex split)", False))
    rows.append(("Stub-period discounting", "On" if a.use_stub_period else "Off", False))
    rows.append(("Beta source", _beta_label(res), False))
    esg = _f(getattr(a, "esg_exclusion_premium_bps", 0.0)) or 0.0
    if esg > 0.0:
        rows.append(("ESG / exclusion premium on Ke", f"+{_group(esg, 0)} bps", False))
    if not ctx.lender:
        tv = res.terminal_value_breakdown or {}
        src_ = "faded" if tv.get("terminal_roic_source") == "faded_competitive_advantage" else "analyst"
        rows.append((f"Terminal ROIC ({src_})", f"{_pct(tv.get('terminal_roic_used'), 2)}  (Yr-N {_pct(tv.get('roic_year_n'), 1)})", False))
        sf = tv.get("s2c_fade") or {}
        if sf.get("applied"):
            rows.append(("Sales-to-capital fade (Yr 6-10)", f"{_num(sf.get('s2c_start'), 2)}x -> {_num(sf.get('s2c_target'), 2)}x", False))
        if _finite(tv.get("terminal_fcff_cliff_pct")):
            rows.append(("Terminal FCFF cliff vs Yr-N", _pct(tv.get("terminal_fcff_cliff_pct"), 1, signed=True), False))
    acc = _f(res.accretion_factor)
    if acc is not None and acc != 1.0:
        label = "BS-date accretion factor" if ctx.anchor_basis == "interim_bs_date" else "FY-end accretion factor"
        rows.append((label, f"x{acc:.4f}", False))
    return rows


def _mc_rows(res: DCFResult) -> list[tuple[str, str, bool]]:
    mc = res.monte_carlo
    if not mc:
        return [("Monte Carlo", "not computed", False)]
    pct_above = mc.get("pct_trials_above_price", mc.get("prob_undervalued"))
    sd = _f(mc.get("wacc_sd"))
    rows = [("WACC / Ke noise (std. dev.)", f"{_group(sd * 1e4, 0)} bp" if sd is not None else "N/A", False),
            ("P10 / P25", f"{_num(mc.get('p10'), 1)} / {_num(mc.get('p25'), 1)}", False),
            ("P50 median", _inr(mc.get("p50")), True),
            ("P75 / P90", f"{_num(mc.get('p75'), 1)} / {_num(mc.get('p90'), 1)}", False),
            ("Mean / std. dev.", f"{_num(mc.get('mean'), 1)} / {_num(mc.get('std'), 1)}", False),
            (_PCT_ABOVE_LABEL, _pct(pct_above, 0), True)]
    jp = _f(mc.get("jump_prob"))
    if jp is not None and jp > 0:
        rows.insert(1, ("Regulatory jump shock (prob. / trials)",
                        f"{_pct(jp, 0)} / {_group(_f(mc.get('n_jump_trials')) or 0, 0)}", False))
    return rows


def _scenario_table(ctx: _Ctx, st: dict[str, ParagraphStyle], width: float) -> Table:
    res = ctx.res
    sc = res.scenarios or {}
    names = [n for n in _SCENARIOS if n in sc]
    drv_keys = (["initial_roe", "terminal_roe", "terminal_growth", "cost_of_equity"] if ctx.lender else
                ["initial_rev_growth", "target_ebit_margin", "sales_to_capital_ratio", "terminal_growth", "wacc"])
    head = [Paragraph("Scenario", st["hdr_c"])] + [Paragraph(_SCENARIO_SHORT.get(n, n.upper()), st["hdr_c"]) for n in names]
    data: list[list[Any]] = [head]
    value_texts: list[str] = []

    def add(label: str, style_l: str, texts: list[str], style_v: str) -> None:
        value_texts.extend(texts)
        data.append([Paragraph(_txt(label), st[style_l])] + [Paragraph(_txt(t), st[style_v]) for t in texts])

    add("Probability", "cell", [_pct(sc[n].get("probability"), 0) for n in names], "cell_r")
    add("Intrinsic value per share", "cell_b", [_inr(sc[n].get("intrinsic_price")) for n in names], "cell_rb")
    add("Upside / (downside) vs price", "cell", [_pct(sc[n].get("upside_pct"), 1, signed=True) for n in names], "cell_r")
    add("Equity value (INR Cr)", "cell", [_cr(sc[n].get("equity_value")) for n in names], "cell_r")
    for key in drv_keys:
        if names and all(key in sc[n].get("drivers", {}) for n in names):
            label, kind = _DRIVER_LABEL[key]
            add(label, "cell", [_fmt_driver(sc[n]["drivers"][key], kind) for n in names], "cell_r")
    pw = _f(res.probability_weighted_price)
    cur = _f(ctx.br.get("current_price"))
    if pw is not None and cur is not None and cur > 0:
        pw_txt = f"PROBABILITY-WEIGHTED VALUE:  {_inr(pw)}  |  {_pct(pw / cur - 1.0, 1, signed=True)} vs current price"
    else:
        pw_txt = f"PROBABILITY-WEIGHTED VALUE:  {_inr(pw)}"
    ncol = len(names) + 1
    data.append([Paragraph(_txt(pw_txt), st["cell_b"])] + [""] * (ncol - 1))
    fs = st["cell_rb"].fontSize
    need = max((stringWidth(_plain(v), _FONT_B, fs) for v in value_texts), default=40.0) + 10.0
    n = max(len(names), 1)
    col_w = max((width - width * 0.30) / n, need)
    first = max(width - n * col_w, width * 0.18)
    col_w = (width - first) / n
    t = Table(data, colWidths=[first] + [col_w] * len(names))
    last = len(data) - 1
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), PANEL_DARK), ("LINEBELOW", (0, 0), (-1, 0), 0.8, INK),
                           ("LINEBELOW", (0, 1), (-1, -1), 0.3, RULE), ("BACKGROUND", (0, 2), (-1, 2), PANEL),
                           ("SPAN", (0, last), (-1, last)), ("BACKGROUND", (0, last), (-1, last), PANEL_DARK),
                           ("LINEABOVE", (0, last), (-1, last), 0.8, INK),
                           ("TOPPADDING", (0, 0), (-1, -1), 1.6), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.6),
                           ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                           ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    return t


# --------------------------------------------------------------------------- #
# Football field, terminal-ROIC strip, cross-check, judgment queue, audit line
# --------------------------------------------------------------------------- #
class _FootballField(Flowable):
    """Compact vector valuation football field: low-high bars, point marker, current-price tick, price axis."""

    def __init__(self, rows: list[tuple[str, float, float, float]], price: float, width: float, k: float) -> None:
        super().__init__()
        self.rows, self.price, self.width, self.k = rows, price, width, k
        self.row_h = 9.2 * k
        self.top, self.axis_h = 10.0 * k, 11.0 * k
        self.height = self.top + len(rows) * self.row_h + self.axis_h

    def wrap(self, availWidth: float, availHeight: float) -> tuple[float, float]:   # noqa: N802
        return self.width, self.height

    def draw(self) -> None:
        c, k = self.canv, self.k
        label_w, range_w = self.width * 0.285, self.width * 0.165
        x0, x1 = label_w + range_w + 4, self.width - 14
        lows = [r[1] for r in self.rows] + [self.price]
        highs = [r[3] for r in self.rows] + [self.price]
        lo, hi = min(lows), max(highs)
        pad = (hi - lo) * 0.06 or 1.0
        lo, hi = max(0.0, lo - pad), hi + pad
        sx = lambda v: x0 + (v - lo) / (hi - lo) * (x1 - x0)     # noqa: E731
        y_top = self.height - self.top
        c.saveState()
        c.setLineWidth(0.3)
        c.setStrokeColor(RULE)
        ticks = 4
        for i in range(ticks + 1):
            v = lo + (hi - lo) * i / ticks
            xx = sx(v)
            c.line(xx, self.axis_h - 1, xx, y_top)
            c.setFillColor(MUTED)
            c.setFont(_FONT, 5.6 * k)
            c.drawCentredString(xx, self.axis_h - 8.2 * k, _group(v, 0))
        for i, (lab, low, point, high) in enumerate(self.rows):
            y = y_top - (i + 1) * self.row_h
            c.setFillColor(INK)
            c.setFont(_FONT, 6.6 * k)
            c.drawString(0, y + 2.4 * k, _plain(lab))
            c.setFillColor(MUTED)
            c.setFont(_FONT, 6.2 * k)
            c.drawRightString(label_w + range_w, y + 2.4 * k, f"{_group(low, 0)} - {_group(high, 0)}")
            c.setFillColor(PANEL_DARK)
            c.setStrokeColor(GRAPHITE)
            c.setLineWidth(0.4)
            c.rect(sx(low), y + 1.6 * k, max(sx(high) - sx(low), 0.8), self.row_h - 3.6 * k, fill=1, stroke=1)
            c.setFillColor(INK)
            c.setStrokeColor(INK)
            c.rect(sx(point) - 0.9, y + 0.9 * k, 1.8, self.row_h - 2.2 * k, fill=1, stroke=0)
        xp = sx(self.price)
        c.setStrokeColor(INK)
        c.setLineWidth(1.0)
        c.setDash(2, 1.5)
        c.line(xp, self.axis_h - 1, xp, y_top + 1.5)
        c.setDash()
        c.setFillColor(INK)
        c.setFont(_FONT_B, 6.0 * k)
        c.drawCentredString(xp, y_top + 3.4 * k, f"Price {_group(self.price, 2)}")
        c.restoreState()


def _football_rows(ctx: _Ctx) -> list[tuple[str, float, float, float]]:
    ffr = ctx.res.football_field_ranges or {}
    names = {"52_week_range": "52-week range",
             "gordon_dcf": "Excess-return DCF" if ctx.lender else "Gordon DCF (WACC/g)",
             "exit_multiple_dcf": "Exit multiple DCF (+/-2x)", "peer_comps_band": "Peer comps band",
             "ddm_value": "DDM (Ke +/-100 bp)", "sotp_range": "Sum-of-the-parts"}
    rows = []
    for key in FOOTBALL_FIELD_KEYS:
        rec = ffr.get(key)
        if rec and all(_finite(rec.get(x)) for x in ("low", "point", "high")):
            rows.append((names.get(key, key), float(rec["low"]), float(rec["point"]), float(rec["high"])))
    return rows


def _roic_strip(ctx: _Ctx, st: dict[str, ParagraphStyle], width: float) -> Table | None:
    sens = ctx.res.terminal_roic_sensitivity
    if not sens:
        return None
    order = [("12%", "ROIC 12%"), ("15%", "ROIC 15%"), ("20%", "ROIC 20%"), ("25%", "ROIC 25%"), ("WACC", "ROIC = WACC")]
    present = [(key, lab) for key, lab in order if key in sens]
    if not present:
        return None
    base = _f(ctx.br.get("intrinsic_price"))
    first = width * 0.15
    col_w = (width - first) / len(present)
    labels = [lab.upper().replace(" ", _NB) for _, lab in present]
    base_style = st["hdr_c"]
    widest = max(stringWidth(t.replace(_NB, " "), base_style.fontName, base_style.fontSize) for t in labels)
    fit = min(1.0, (col_w - 3.0) / widest) if widest else 1.0
    hdr = ParagraphStyle("roic_hdr", parent=base_style, fontSize=base_style.fontSize * fit, splitLongWords=0)
    head = [Paragraph("Terminal ROIC", st["hdr_c"])] + [Paragraph(t, hdr) for t in labels]
    vals = [Paragraph("Value / share", st["cell_b"])] + [Paragraph(_txt(_inr(sens[key])), st["cell_rb"]) for key, _ in present]
    dlt = [Paragraph("vs base case", st["cell"])] + [
        Paragraph(_txt(_pct(float(sens[key]) / base - 1.0, 1, signed=True) if _finite(sens[key]) and base else "N/A"), st["cell_r"])
        for key, _ in present]
    t = Table([head, vals, dlt], colWidths=[first] + [col_w] * len(present))
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), PANEL_DARK), ("LINEBELOW", (0, 0), (-1, 0), 0.8, INK),
                           ("LINEBELOW", (0, 1), (-1, -1), 0.3, RULE), ("BACKGROUND", (0, 1), (-1, 1), PANEL),
                           ("TOPPADDING", (0, 0), (-1, -1), 1.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5),
                           ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                           ("LEFTPADDING", (1, 0), (-1, 0), 1), ("RIGHTPADDING", (1, 0), (-1, 0), 1),
                           ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    return t


def _driver_name(raw: Any) -> str:
    s = str(raw or "driver").replace("_", " ").strip()
    return s[:1].upper() + s[1:]


def _crosscheck_box(ctx: _Ctx, st: dict[str, ParagraphStyle], width: float) -> Table:
    """Compact Peer / DDM cross-check and key-risks box (3-5 dense lines)."""
    res = ctx.res
    lines: list[tuple[str, str]] = []
    ffr = res.football_field_ranges or {}
    peer = ffr.get("peer_comps_band")
    price = _f(ctx.br.get("intrinsic_price"))
    if peer and all(_finite(peer.get(x)) for x in ("low", "point", "high")) and price is not None:
        pos = "inside" if peer["low"] <= price <= peer["high"] else ("above" if price > peer["high"] else "below")
        lines.append(("Peer comps:", f"{_inr(peer['low'], 0)} - {_inr(peer['high'], 0)} (mid {_inr(peer['point'], 0)}; "
                                     f"{peer.get('basis', 'sector band')}); intrinsic value sits {pos} the band."))
    ddm = res.ddm_crosscheck
    if ddm and _finite(ddm.get("ddm_value")):
        flag = f" FLAG: {ddm['flag_text']}" if ddm.get("flag") and ddm.get("flag_text") else ""
        if ddm.get("method") == "two_stage_ddm":
            _tp = _f((res.terminal_value_breakdown or {}).get("terminal_payout_ratio"))
            _tp_txt = f"terminal payout {_pct(_tp, 1)}" if _tp is not None else f"g {_pct(ddm.get('g'), 2)}"
            lines.append(("2-Stage DDM:", f"{_inr(ddm.get('ddm_value'))} (explicit dividends + {_tp_txt}); "
                                          f"{_pct(ddm.get('premium_vs_intrinsic'), 1, signed=True)} vs intrinsic; dividends are "
                                          f"{_pct(ddm.get('payout_vs_fcff_ratio'), 0)} of Year-1 {str(ddm.get('payout_basis', 'cash flow')).replace('_', ' ')}.{flag}"))
        else:
            lines.append(("DDM:", f"{_inr(ddm.get('ddm_value'))} = D1 {_inr(ddm.get('d1'))} / (Ke {_pct(ddm.get('ke'), 2)} - g {_pct(ddm.get('g'), 2)}); "
                                  f"{_pct(ddm.get('premium_vs_intrinsic'), 1, signed=True)} vs intrinsic; dividends are "
                                  f"{_pct(ddm.get('payout_vs_fcff_ratio'), 0)} of Year-1 {str(ddm.get('payout_basis', 'cash flow')).replace('_', ' ')}.{flag}"))
    sotp = res.sotp_summary
    if sotp and _finite(sotp.get("sotp_price")):
        lines.append(("SOTP:", f"{_inr(sotp.get('sotp_price'), 0)} ({_inr(sotp.get('price_low'), 0)} - {_inr(sotp.get('price_high'), 0)}); "
                              f"segment EBIT coverage {_pct(sotp.get('ebit_coverage_pct'), 0)}."))
    risks: list[str] = []
    torn = res.tornado_sensitivity or []
    if torn and _finite(torn[0].get("swing")):
        risks.append(f"largest one-way swing: {_driver_name(torn[0].get('driver'))} (INR {_fmt_inr(torn[0].get('swing'), 0)})")
    if not ctx.lender and ctx.tv_share_pp is not None:
        risks.append(f"terminal value = {_pp(ctx.tv_share_pp, 0)} of EV")
    flagged = [c for c in ctx.gov_checks if c.get("status") in ("WARN", "FAIL")]
    if flagged:
        risks.append("flagged: " + "; ".join(str(c.get("check_name", "")) for c in flagged[:3])
                     + (f" (+{len(flagged) - 3})" if len(flagged) > 3 else ""))
    low_debt = (res.wacc_breakdown or {}).get("low_debt_weight_note")
    if low_debt:
        risks.append(str(low_debt))
    if risks:
        lines.append(("Key risks:", "; ".join(risks) + "."))
    if not lines:
        lines = [("", "No peer, DDM or SOTP cross-check is available for this run.")]
    paras = [Paragraph((f"<b>{_txt(lead)}</b> " if lead else "") + _txt(body), st["box_s"]) for lead, body in lines]
    t = Table([[p] for p in paras], colWidths=[width])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), PANEL), ("BOX", (0, 0), (-1, -1), 0.8, INK),
                           ("LINEBELOW", (0, 0), (-1, -2), 0.3, RULE), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                           ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                           ("TOPPADDING", (0, 0), (-1, -1), 2.0), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.0)]))
    return t


def _queue_box(ctx: _Ctx, st: dict[str, ParagraphStyle], width: float) -> Table:
    """Analyst Judgment Queue: top 3 human-review flags (HIGH first) with the exact analyst action."""
    notes = list(getattr(ctx.res, "assumption_audit_notes", []) or [])
    high = [n for n in notes if n.get("human_review") == "HIGH"]
    medium = [n for n in notes if n.get("human_review") == "MEDIUM"]
    picks = (high + medium)[:3]
    if not picks:
        t = Table([[Paragraph("No HIGH or MEDIUM review flags: every driver is market-anchored or history-backed.", st["note"])]],
                  colWidths=[width])
    else:
        data = []
        for rec in picks:
            tag = "HIGH" if rec.get("human_review") == "HIGH" else "MEDIUM"
            sign = str(rec.get("signoff_status", "") or "")
            left = [Paragraph(f"<b>{_txt(tag)}</b>  {_txt(rec.get('parameter', ''))}" + (f"  [{_txt(sign)}]" if sign else ""), st["cell"]),
                    Paragraph(_txt(rec.get("value_display", "")), st["cell_m"])]
            data.append([left, Paragraph(_txt(rec.get("analyst_action", "")), st["box_s"])])
        t = Table(data, colWidths=[width * 0.27, width * 0.73])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), PANEL), ("BOX", (0, 0), (-1, -1), 0.8, INK),
                           ("LINEBELOW", (0, 0), (-1, -2), 0.3, RULE), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                           ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                           ("TOPPADDING", (0, 0), (-1, -1), 2.0), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.0)]))
    return t


def _audit_line(ctx: _Ctx, st: dict[str, ParagraphStyle]) -> Paragraph:
    flagged = [c for c in ctx.gov_checks if c.get("status") in ("WARN", "FAIL")]
    text = f"Governance: {ctx.gov_passed} of {ctx.gov_total} audit checks pass."
    if flagged:
        names = "; ".join(f"{c.get('status')}: {c.get('check_name')}" for c in flagged[:4])
        more = f" (+{len(flagged) - 4} more)" if len(flagged) > 4 else ""
        text += f"  Flagged: {names}{more}."
    ver = ctx.verification
    if ver is not None and ver.get("checks_run") is not None:
        text += (f"  Verification: {ver.get('checks_run')} accuracy checks, {len(ver.get('errors') or [])} error(s), "
                 f"{sum(not str(w).startswith(_NO_CLAIMS_PREFIX) for w in ver.get('warnings') or [])} warning(s).")
    tri = ctx.triangulation
    if tri and tri.get("available") and not tri.get("triggered") and tri.get("message"):
        text += f"  Triangulation: {tri['message']}"
    if ctx.rejected_claims is not None:
        text += f"  AI gatekeeper rejected {ctx.rejected_claims} claim(s)."
    return Paragraph(_txt(text), st["note"])


# --------------------------------------------------------------------------- #
# Page furniture
# --------------------------------------------------------------------------- #
class _CountingCanvas(_canvas.Canvas):
    """Canvas that exposes how many pages were produced (to enforce the 1-page guarantee)."""

    pages_started = 0

    def showPage(self) -> None:  # noqa: N802 (reportlab API)
        type(self).pages_started += 1
        super().showPage()


def _make_furniture(ctx: _Ctx) -> Any:
    def _furniture(canvas_: Any, doc: Any) -> None:
        w, _h = A4
        text = _short_disclaimer() + (AI_DISCLAIMER_SUFFIX if ctx.ai_active else "")
        lines = simpleSplit(_plain(text), _FONT, 5.7, w - doc.leftMargin - doc.rightMargin)
        canvas_.saveState()
        canvas_.setStrokeColor(RULE)
        canvas_.setLineWidth(0.5)
        canvas_.line(doc.leftMargin, 21 * mm, w - doc.rightMargin, 21 * mm)
        canvas_.setFillColor(MUTED)
        canvas_.setFont(_FONT_B, 6.6)
        canvas_.drawCentredString(w / 2, 17.8 * mm, _plain(f"{ctx.stamp} | ENGINEERED BY DINU DENNY CULAS"))
        canvas_.setFont(_FONT, 5.7)
        y = 14.6 * mm
        for ln in lines[:4]:
            canvas_.drawCentredString(w / 2, y, ln)
            y -= 2.55 * mm
        canvas_.setFont(_FONT, 5.5)
        canvas_.drawCentredString(w / 2, y - 0.4 * mm,
                                  "Cost-of-capital and country-risk inputs follow the framework of Prof. Aswath Damodaran.")
        canvas_.restoreState()
    return _furniture


# --------------------------------------------------------------------------- #
# Assembly
# --------------------------------------------------------------------------- #
def _render(ctx: _Ctx, k: float) -> tuple[bytes, int]:
    st = _styles(k)
    res = ctx.res
    buf = io.BytesIO()
    margin = 11 * mm
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=margin, rightMargin=margin, topMargin=9 * mm, bottomMargin=24 * mm,
                            title=f"MANTIS IC Tear Sheet - {res.company.company_name}", author="Dinu Denny Culas",
                            subject=f"IC valuation tear sheet: {res.company.ticker} | {ctx.truth_hash or 'TRUTH-N/A'}",
                            creator="MANTIS - Engineered by Dinu Denny Culas")
    width = A4[0] - 2 * margin
    gap = 5 * mm
    left_w = width * 0.53
    right_w = width - left_w - gap

    bridge_title = ("VALUATION SUMMARY & EXCESS RETURN / BOOK-VALUE BRIDGE" if ctx.lender
                    else "VALUATION SUMMARY & EV-TO-EQUITY BRIDGE")
    ff_rows = _football_rows(ctx)
    price = _f(ctx.br.get("current_price")) or 0.0
    left: list[Any] = [_section(bridge_title, left_w, st), _kv_table(_bridge_rows(ctx), st, left_w)]
    if ff_rows:
        left += [Spacer(1, 4 * k), _section("VALUATION FOOTBALL FIELD (INR / SHARE)", left_w, st),
                 Spacer(1, 2 * k), _FootballField(ff_rows, price, left_w, k)]
    strip = _roic_strip(ctx, st, left_w)
    if strip is not None:
        left += [Spacer(1, 3 * k), _section("TERMINAL ROIC STRIP: VALUE / SHARE AT THE BASE WACC", left_w, st), strip]
    right = [_section("REVERSE DCF: MARKET-IMPLIED EXPECTATIONS", right_w, st), _reverse_box(ctx, st, right_w),
             Spacer(1, 4 * k),
             _section("KEY OPERATING DRIVERS (BASE CASE)", right_w, st), _kv_table(_driver_rows(ctx), st, right_w),
             Spacer(1, 4 * k),
             _section("MONTE CARLO VALUATION DISTRIBUTION (INR / SHARE)", right_w, st), _kv_table(_mc_rows(res), st, right_w, 0.70)]
    two_col = Table([[left, "", right]], colWidths=[left_w, gap, right_w])
    two_col.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                 ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0),
                                 ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))

    story: list[Any] = [_masthead(ctx, st, width), Spacer(1, 5 * k), _kpi_strip(ctx, st, width, k), Spacer(1, 4 * k)]
    notes = _notices(ctx)
    if notes:
        story += [_notice_box(notes, st, width), Spacer(1, 4 * k)]
    else:
        story += [Spacer(1, 2 * k)]
    import re as _re
    _rr = str(res.routing_reason or "")
    _rr = _re.sub(r"sector/industry '([^']+) / \1'", r"sector/industry '\1'", _rr, flags=_re.IGNORECASE)
    route_note = (f"Route: {ctx.route_label}. " if ctx.route_label else "") + f"Routing: {_rr}"
    story += [
        two_col, Spacer(1, 6 * k),
        _section("SCENARIO ANALYSIS: BEAR / BASE / BULL / REGULATORY-MACRO SHOCK + PROBABILITY-WEIGHTED VALUE", width, st),
        _scenario_table(ctx, st, width), Spacer(1, 5 * k),
        _section("PEER / DDM CROSS-CHECK & KEY RISKS", width, st), _crosscheck_box(ctx, st, width), Spacer(1, 5 * k),
        _section("ANALYST JUDGMENT QUEUE (TOP 3 HUMAN-REVIEW FLAGS)", width, st), _queue_box(ctx, st, width), Spacer(1, 3 * k),
        _audit_line(ctx, st),
        Paragraph(_txt(route_note), st["note"]),
    ]
    _CountingCanvas.pages_started = 0
    furniture = _make_furniture(ctx)
    doc.build(story, onFirstPage=furniture, onLaterPages=furniture, canvasmaker=_CountingCanvas)
    return buf.getvalue(), _CountingCanvas.pages_started


def build_ic_tearsheet_pdf(result: DCFResult, ai_audit_log: dict | None = None, *,
                           truth_obj: TruthObject | None = None, verification: dict | None = None) -> bytes:
    """Render the one-page IC tear sheet for ``result`` and return the PDF bytes.

    Args:
        result: the ``dcf_engine.DCFResult`` of ``run_dcf_valuation``.
        ai_audit_log: optional AI-override audit log (same object as ``excel_builder.build_dcf_excel(..., ai_audit_log=)``).
            With AI overrides active the header carries ``ENGINE: AI-AUGMENTED (N OVERRIDES APPLIED)`` and the footer
            disclaimer gains the AI-Augmented suffix.  Optional ``ai_role_banner`` and ``rejected_claims_count`` are shown
            when present.
        truth_obj: optional ``truth_object.TruthObject``; the single source of ``truth_hash``, version, valuation date,
            route, share bridge, triangulation and governance.  Without it the sheet uses ``result`` / ``company``.
        verification: optional ``truth_object.verify_report_accuracy`` output.  Computed internally when ``truth_obj`` is
            given and this is omitted.  Neither given: the header shows ``VERIFICATION NOT RUN``.

    Raises:
        TypeError: ``result`` is not a ``DCFResult`` or ``truth_obj`` is not a ``TruthObject``.
        ValueError: ``truth_obj`` describes a different ticker than ``result``.
    """
    ctx = _build_ctx(result, truth_obj, verification, ai_audit_log)
    data = b""
    for k in (1.0, 0.97, 0.94, 0.91, 0.88, 0.85, 0.82, 0.79, 0.76, 0.73, 0.70, 0.67, 0.64):
        data, pages = _render(ctx, k)
        if pages <= 1:
            return data
    return data                                                # pragma: no cover - 0.64x always fits


# --------------------------------------------------------------------------- #
# Layout verification (one A4 page, zero overlapping text, nothing rotated or off-page, no orphaned brackets)
# --------------------------------------------------------------------------- #
def layout_collisions(pdf_bytes: bytes, tolerance_pt: float = 0.6) -> list[str]:
    """Return human-readable layout problems of a rendered tear sheet (empty list = clean).

    Checks with ``pdfplumber``: exactly one A4 page; no rotated glyphs; no word past the page edges; no two words whose
    boxes overlap by more than ``tolerance_pt`` in both directions; and no orphaned parenthesis (on any single text line the
    running bracket depth never goes negative, and ``()`` never appears).
    """
    import pdfplumber  # lazy: only needed for verification

    problems: list[str] = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        if len(pdf.pages) != 1:
            problems.append(f"expected 1 page, got {len(pdf.pages)}")
        for page_no, page in enumerate(pdf.pages, start=1):
            if abs(float(page.width) - A4[0]) > 1.0 or abs(float(page.height) - A4[1]) > 1.0:
                problems.append(f"page {page_no}: not A4 ({page.width:.0f} x {page.height:.0f} pt)")
            rotated = [c for c in page.chars if not c.get("upright", True)]
            if rotated:
                problems.append(f"page {page_no}: {len(rotated)} rotated glyphs (e.g. {rotated[0]['text']!r})")
            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
            for w in words:
                if w["x0"] < 0 or w["top"] < 0 or w["x1"] > page.width + 0.5 or w["bottom"] > page.height + 0.5:
                    problems.append(f"page {page_no}: word {w['text']!r} outside the page")
            baselines: dict[tuple[float, float], list[dict]] = {}
            for ch in page.chars:                   # one group per baseline and font size (a single cell line)
                baselines.setdefault((round(float(ch["bottom"]), 1), round(float(ch["size"]), 1)), []).append(ch)
            for group in baselines.values():
                group.sort(key=lambda ch: ch["x0"])
                line_text = "".join(ch["text"] for ch in group)
                depth = 0
                for glyph in line_text:
                    depth += 1 if glyph == "(" else (-1 if glyph == ")" else 0)
                    if depth < 0:
                        problems.append(f"page {page_no}: orphaned closing parenthesis in {line_text[:60]!r}")
                        break
                if "()" in line_text:
                    problems.append(f"page {page_no}: empty parentheses in {line_text[:60]!r}")
            for i, a in enumerate(words):
                for b in words[i + 1:]:
                    ox = min(a["x1"], b["x1"]) - max(a["x0"], b["x0"])
                    oy = min(a["bottom"], b["bottom"]) - max(a["top"], b["top"])
                    if ox > tolerance_pt and oy > tolerance_pt:
                        problems.append(f"page {page_no}: {a['text']!r} overlaps {b['text']!r}")
    return problems


# --------------------------------------------------------------------------- #
# Self-test
# --------------------------------------------------------------------------- #
def _page_text(pdf_bytes: bytes) -> tuple[str, list[str]]:
    """``(whitespace-normalised full text, per-line texts)`` of the single page (pdfplumber)."""
    import pdfplumber

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        page = pdf.pages[0]
        lines = [ln["text"].replace("\u00a0", " ") for ln in page.extract_text_lines(layout=False, strip=True)]
    return re.sub(r"\s+", " ", " ".join(lines).replace("\u00a0", " ")), lines


_BANNED_COPY = ("Salesto--capital", "waming", "warming(s)", "(%)", "MANTIS v", "revenue revenue", "is current price", "fillings", "Icff", "()", ", )", "adj.blended")


def _verify(res: DCFResult, pdf: bytes, tag: str, *, truth_obj: TruthObject | None = None, expect_badge: str | None = None,
            ai_n: int = 0, lender: bool = False) -> None:
    """Hard assertions on one rendered sheet: 1 A4 page, 0 collisions, copy scrub, number formats, stamps."""
    problems = layout_collisions(pdf)
    assert not problems, (tag, problems[:5])
    full, lines = _page_text(pdf)
    for bad in _BANNED_COPY:
        assert bad not in full, (tag, f"banned copy {bad!r} present")
    assert "\u2014" not in full, (tag, "em dash in rendered copy")
    for ln in lines:                    # no currency-looking value (>= 4 integer digits) printed with a bare decimal point
        assert not re.search(r"(?<![\d,.])\d{4,}\.\d{3}(?!\d)", ln), (tag, ln)
        assert not re.search(r"\d\(\)", ln), (tag, ln)
    br = res.equity_bridge
    for want in (_inr(br.get("current_price")), _inr(br.get("intrinsic_price"))):
        assert any(want.replace("\u00a0", " ") in ln for ln in lines), (tag, f"KPI value {want!r} wrapped or missing")
    for needle in ("MANTIS | IC VALUATION TEAR SHEET", "Valuation as-of", "Macro data as-of", "INTRINSIC VALUE IN 12M",
                   "% of trials above price (model-conditional)", "PEER / DDM CROSS-CHECK & KEY RISKS",
                   "PROBABILITY-WEIGHTED VALUE", "Fully diluted shares (Cr)", "DINU DENNY CULAS"):
        assert needle in full or needle.upper() in full.upper(), (tag, f"missing {needle!r}")
    if truth_obj is not None:
        assert truth_obj.truth_hash in full, (tag, "truth_hash not stamped")
    if expect_badge is not None:
        assert expect_badge in full, (tag, f"badge {expect_badge!r} missing")
    if lender:
        assert "Book value of equity (BV0)" in full and "EXCESS RETURN / BOOK-VALUE BRIDGE" in full, (tag, "lender bridge missing")
        assert "Enterprise value (INR Cr)" not in full, (tag, "EV bridge row leaked onto the lender sheet")
    disclaimer = re.sub(r"\s+", " ", _short_disclaimer() + (AI_DISCLAIMER_SUFFIX if ai_n else ""))
    assert disclaimer in full, (tag, "short disclaimer missing / altered in the footer")
    assert (f"ENGINE: AI-AUGMENTED ({ai_n} OVERRIDES APPLIED)" in full) == bool(ai_n), (tag, "AI badge expectation")


if __name__ == "__main__":
    from dataclasses import replace

    import excel_builder as _eb
    from dcf_engine import build_default_assumptions, run_dcf_valuation
    from truth_object import build_truth_object

    # formatter contract
    assert _fmt_inr(-213) == "(213)" and _fmt_inr(213) == "213" and _fmt_inr(None) == "N/A"
    assert _fmt_inr(-1234.5, 1) == "(1,234.5)" and _fmt_inr(-0.2) == "0" and _fmt_inr(float("nan")) == "N/A"
    assert _cr(-213.4) == "(213)" and _inr(-12) == f"INR{_NB}(12.00)" and _pct(-0.123, 1) == "(12.3%)"
    # copy scrub
    assert _plain("2 waming(s)") == "2 warning(s)" and _plain("+4.0(%)") == "+4.0%"
    assert _plain("17.6(%)") == "(17.6%)" and _plain("INR 274.852") == "INR 274,852"
    assert _plain("Salesto--capital") == "Sales-to-capital"
    assert _plain("revenue revenue growth") == "revenue growth"
    assert _plain("+4% is current price") == "+4% vs current price"
    assert _plain("audited fillings") == "audited filings" and _plain("Year-1 Icff") == "Year-1 fcff"
    assert _plain("Beta (cash-adj.blended, )") == "Beta (cash-adj., blended)" and _plain("213()") == "213"

    v3kw = dict(esg_exclusion_premium_bps=150.0, non_op_investments_haircut_pct=0.2, nci_valuation_basis="market_value",
                use_ttm_anchor=True, actual_interim_dividends_cr=4000.0, use_stub_period=False)
    cases: list[tuple[str, Any, dict, bool]] = [
        ("FCFF", _eb._synthetic_company("fcff"), dict(esop_options_cr=25.0, esop_strike_price=150.0, non_operating_investments_cr=4000.0,
                                                      preferred_stock_cr=500.0, unfunded_pension_cr=300.0), False),
        ("FCFF_V4", _eb._synthetic_company("v3stack"), v3kw, False),
        ("FCFF_SOTP", _eb._synthetic_company("conglomerate"), dict(segment_inputs=[
            {"name": "Cigarettes", "revenue_cr": 45000.0, "ebit_cr": 20000.0, "sector": "FMCG", "ev_ebitda_multiple": 16.0},
            {"name": "Hotels", "revenue_cr": 10000.0, "ebit_cr": 2500.0, "sector": "Hospitality"}]), False),
        ("FCFF_6DIGIT", replace(_eb._synthetic_company("fcff"), current_price=123456.78, market_cap_cr=525000.0), {}, False),
        ("LENDER", _eb._synthetic_company("er"), dict(esop_options_cr=2.0, esop_strike_price=300.0), True),
    ]
    for tag, co, extra, is_lender in cases:
        asm = replace(build_default_assumptions(co), **extra)
        res = run_dcf_valuation(co, asm, include_simulations=True)
        tobj = build_truth_object(co, asm, res)
        pdf = build_ic_tearsheet_pdf(res, truth_obj=tobj)                       # verification computed internally
        with open(f"{tag}_IC_TearSheet_Test.pdf", "wb") as fh:
            fh.write(pdf)
        assert pdf[:5] == b"%PDF-", "not a PDF"
        try:
            _verify(res, pdf, tag, truth_obj=tobj, expect_badge=CANONICAL_BADGE, lender=is_lender)
            legacy = build_ic_tearsheet_pdf(res)                                # backward compatible call
            _verify(res, legacy, tag + "_LEGACY", expect_badge=BADGE_NOT_RUN, lender=is_lender)
        except ImportError:                                                     # pdfplumber is optional (verification only)
            print(f"{tag}: wrote {len(pdf):,} bytes; layout check skipped (pdfplumber not installed)")
            continue
        print(f"{tag}: 1 A4 page, 0 collisions, 0 orphaned brackets, {tobj.truth_hash} stamped, legacy call OK")
        if tag == "FCFF":                                                       # failed gate must be unmistakable
            bad = build_ic_tearsheet_pdf(res, truth_obj=tobj, verification={
                "verified": False, "badge": BADGE_FAILED, "truth_hash": tobj.truth_hash, "checks_run": 7,
                "errors": ["The bridge items do not add up to equity value."], "warnings": []})
            _verify(res, bad, "FCFF_FAILED", truth_obj=tobj, expect_badge=BADGE_FAILED)
            print("FCFF_FAILED: VERIFICATION FAILED badge and notice rendered")
    ai_res, ai_log = _eb._ai_fixture(_eb._synthetic_company("fcff"))
    pdf = build_ic_tearsheet_pdf(ai_res, ai_log)
    _verify(ai_res, pdf, "FCFF_AI", ai_n=len(set(ai_log["applied_fields"])))
    print("FCFF_AI: AI badge and AI disclaimer verified")
    res = run_dcf_valuation(_eb._synthetic_company("fcff"), include_simulations=False)
    assert build_ic_tearsheet_pdf(res)[:5] == b"%PDF-"
    print("\nALL MANTIS TEAR SHEETS: 1 A4 PAGE, ZERO TEXT COLLISIONS, ZERO ORPHANED PARENTHESES")
