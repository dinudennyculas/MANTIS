"""
pdf_research_report.py
======================
MANTIS, engineered by Dinu Denny Culas.

Publishing layer for the Initiation of Coverage research report.  It compiles a locked
``TruthObject``, an optional deterministic ``narrative`` dict and the static PNG figures from
``research_charts`` into two matching deliverables:

    build_research_report_pdf   6-page editorial PDF (A4), MANTIS Research Day Mode
    build_research_report_md    Markdown research memo carrying the same numbers

Design rules
------------
* One report model.  Every number, table and sentence is formatted once in ``_build_model``;
  the PDF and the Markdown memo are two renderers of that single model, so they cannot drift.
* Numbers come only from the TruthObject.  Narrative text is used only when the narrative is
  stamped with the same ``truth_hash``; otherwise (or when a section is empty, or when it quotes a
  rejected claim) that section falls back to deterministic text built from the TruthObject.
* The verification badge is never stronger than the evidence: a stale or missing verification
  result is recomputed, a result stamped for another run is ignored and a failure is shown as one.
* Zero-AI: text is generated in Python.  Narrative drafted by a model is never printed.
* The EV to equity bridge table and waterfall chart are built from one list of steps.
* Table text is never cut off; long cells wrap and an over-full page shrinks to fit.
* Exactly six pages.  Each page is a fixed-height frame whose content shrinks to fit, and table
  rows that would not fit are capped (the Markdown memo carries every row).
* Pure and offline.  No network, no clock reads and an invariant PDF document id, so the same
  inputs give the same bytes.
* Built-in PDF fonts only (Times and Helvetica), so all text is passed through a Latin-1 safe
  filter.  No em or en dashes are ever emitted.

Unit conventions (inherited from ``truth_object``): ``*_cr`` is INR Crores, ``*_pct`` is percent
points, rates without a suffix (wacc, terminal_roic, margins, growth) are decimals.
"""

from __future__ import annotations

import io
import math
import os
import re
import struct
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any
from xml.sax.saxutils import escape as _xml_escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.platypus import (BaseDocTemplate, Frame, Image, KeepInFrame, PageBreak, PageTemplate,
                                Paragraph, Spacer, Table, TableStyle)
from reportlab.platypus.flowables import HRFlowable

import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter, MaxNLocator

from research_charts import (AXIS_LINE as CH_AXIS, BADGE_NOT_RUN, CREDIT_LINE, CRIMSON as CH_CRIMSON,
                             EMERALD as CH_EMERALD, INK as CH_INK, PAPER as CH_PAPER, SLATE as CH_SLATE,
                             _company_name, _editorial_footer, _editorial_header, _fmt_cr, _new_figure,
                             _render_guard, _save_png, _stamp, _style_axes,
                             render_capital_allocation_png, render_hist_forecast_seam_png,
                             render_sotp_stack_png)
from research_narrative import (CFI_NOTE, SECTION_KEYS, anomaly_profile, beta_profile, build_sections,
                                dedupe_reasons, dedupe_repeats, display_text, fix_benchmark_copy,
                                governance_checks, judgment_rows, sort_by_priority, strip_version_tags,
                                uses_exceed_cfo, valuation_ranges, verifier_claims)
from truth_object import (ALLOCATION_KEYS, BADGE_FAILED, CASH_CONVERSION_FLOOR,
                          CONTINGENT_REVIEW_PCT, DIVIDEND_COVERAGE_LIMIT_PCT, RECEIVABLES_SPREAD_LIMIT,
                          RPT_REVIEW_PCT, TRIANGULATION_GAP_LIMIT_PCT, TV_SHARE_HIGH_PCT, TruthObject,
                          verify_report_accuracy)

try:  # SOTP parsing is shared with the chart so the table and the figure always agree
    from research_charts import (_ASSOCIATE_KEYS, _TREASURY_KEYS, _find_cr as _chart_find_cr,
                                 _market_cap_cr as _chart_market_cap_cr,
                                 _parse_segments as _chart_parse_segments)
except ImportError:  # pragma: no cover - only if the chart module changes its private helpers
    _ASSOCIATE_KEYS = ("net_associates_cr",)
    _TREASURY_KEYS = ("liquid_treasury_cr",)
    _chart_find_cr = None
    _chart_market_cap_cr = None
    _chart_parse_segments = None

__all__ = ["build_research_report_pdf", "build_research_report_md", "BADGE_DETERMINISTIC"]

TOTAL_PAGES = 6
BADGE_DETERMINISTIC = "100% MATH VERIFIED (DETERMINISTIC)"

# --------------------------------------------------------------------------- #
# Palette and page geometry (MANTIS Research Day Mode)
# --------------------------------------------------------------------------- #
PAPER_HEX, CARD_HEX, HAIR_HEX, AXIS_HEX = "#FAF9F6", "#FFFFFF", "#E4E4E7", "#A1A1AA"
INK_HEX, MUTED_HEX, CRIMSON_HEX = "#18181B", "#52525B", "#991B1B"
EMERALD_HEX, AMBER_HEX, SLATE_HEX = "#166534", "#B45309", "#334155"

PAPER, CARD, HAIRLINE = (colors.HexColor(h) for h in (PAPER_HEX, CARD_HEX, HAIR_HEX))
AXIS, INK, MUTED, CRIMSON = (colors.HexColor(h) for h in (AXIS_HEX, INK_HEX, MUTED_HEX, CRIMSON_HEX))
EMERALD, AMBER, SLATE = (colors.HexColor(h) for h in (EMERALD_HEX, AMBER_HEX, SLATE_HEX))

PAGE_W, PAGE_H = A4
MARGIN_X, MARGIN_TOP, MARGIN_BOTTOM = 40.0, 58.0, 46.0
FRAME_W = PAGE_W - 2 * MARGIN_X
FRAME_H = PAGE_H - MARGIN_TOP - MARGIN_BOTTOM

_TONES: dict[str, str] = {
    "PASS": EMERALD_HEX, "OK": EMERALD_HEX, "WITHIN": EMERALD_HEX,
    "WARN": AMBER_HEX, "MEDIUM": AMBER_HEX, "REVIEW": AMBER_HEX,
    "FAIL": CRIMSON_HEX, "FLAG": CRIMSON_HEX, "HIGH": CRIMSON_HEX, "BREACHED": CRIMSON_HEX,
    "LOW": SLATE_HEX,
}
_BADGE_HEX = {"ok": EMERALD_HEX, "partial": AMBER_HEX, "fail": CRIMSON_HEX, "idle": AXIS_HEX}

_SECTION_KEYS = SECTION_KEYS
_MODEL_LABELS = {
    "fcff": "FCFF DCF",
    "excess_return": "Excess Return",
    "normalized_fcff": "Normalized FCFF",
    "convergence_fcff": "Convergence FCFF",
}
# Character budgets per page, trimmed only at paragraph boundaries (the Markdown memo is uncapped)
_PDF_LIMITS = {"executive_thesis": 1700, "financial_quality_analysis": 1900, "valuation_framing": 1900,
               "risks_and_governance": 1300}
_PROVENANCE = "Generated in Python from the locked TruthObject."
_DISCLAIMER = ("Educational valuation project. This document is not investment advice and is not "
               "a recommendation to buy, hold or sell any security.")


# --------------------------------------------------------------------------- #
# Text safety and number formatting
# --------------------------------------------------------------------------- #
_PUNCT = {
    "\u2014": "-", "\u2013": "-", "\u2212": "-", "\u2018": "'", "\u2019": "'", "\u201c": '"',
    "\u201d": '"', "\u2026": "...", "\u00a0": " ", "\u2009": " ", "\u202f": " ", "\u2022": "-",
    "\u2192": "to", "\u2265": ">=", "\u2264": "<=", "\u20b9": "INR ",
}
_PUNCT_RE = re.compile("|".join(re.escape(k) for k in _PUNCT))


def _punct(text: str) -> str:
    return strip_version_tags(_PUNCT_RE.sub(lambda m: _PUNCT[m.group(0)], text))


def _txt(value: Any, default: str = "") -> str:
    """Single-line display text: no em or en dashes, collapsed whitespace."""
    if value is None:
        return default
    text = " ".join(_punct(str(value)).split())
    return text or default


def _block(value: Any) -> str:
    """Multi-line display text: paragraphs are kept, spacing inside lines is collapsed."""
    if value is None:
        return ""
    lines = [" ".join(line.split()) for line in _punct(str(value)).replace("\r\n", "\n").split("\n")]
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lines)).strip()


def _pdf_safe(text: str) -> str:
    """The standard PDF fonts only cover Latin-1; anything else becomes '?'."""
    return text.encode("cp1252", "replace").decode("cp1252")


def _p(value: Any) -> str:
    """Escaped, font-safe text for a ReportLab Paragraph."""
    return _xml_escape(_pdf_safe(_txt(value)))


def _num(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _sec(obj: Any, name: str) -> Any:
    value = getattr(obj, name, None)
    return value if hasattr(value, "get") else {}


def _cr(value: Any) -> str:
    """Whole INR Cr, thousands separators, accounting parentheses for negatives."""
    number = _num(value)
    if number is None:
        return "n/a"
    rounded = int(round(abs(number)))
    text = f"{rounded:,}"
    return f"({text})" if number < 0 and rounded else text


def _inr(value: Any) -> str:
    number = _num(value)
    return "n/a" if number is None else f"INR {_cr(number)} Cr"


def _price(value: Any) -> str:
    number = _num(value)
    return "n/a" if number is None else f"{number:,.2f}"


def _inr_price(value: Any) -> str:
    number = _num(value)
    return "n/a" if number is None else f"INR {number:,.2f}"


def _rate(value: Any, decimals: int = 1) -> str:
    """A decimal rate (0.125) as a percent string."""
    number = _num(value)
    return "n/a" if number is None else f"{100.0 * number:,.{decimals}f}%"


def _pp(value: Any, decimals: int = 1) -> str:
    """A percent-point value (12.5) as a percent string."""
    number = _num(value)
    return "n/a" if number is None else f"{number:,.{decimals}f}%"


def _mult(value: Any, decimals: int = 2) -> str:
    number = _num(value)
    return "n/a" if number is None else f"{number:,.{decimals}f}x"


def _bps(value: Any) -> str:
    number = _num(value)
    return "n/a" if number is None else f"{number:+,.0f} bps"


def _shares(value: Any) -> str:
    number = _num(value)
    return "n/a" if number is None else f"{number:,.4f}"


def _route_name(route: Any) -> str:
    for key in ("display_name", "route_name", "label", "name", "title"):
        text = _txt(route.get(key))
        if text:
            return text
    route_id = _txt(route.get("route_id"))
    return route_id.replace("_", " ").title() if route_id else "Unrouted"


def _confidence_level(valuation: Any) -> str:
    raw = valuation.get("dcf_confidence")
    if hasattr(raw, "get"):
        raw = raw.get("level") or raw.get("label") or raw.get("rating")
    tokens = re.findall(r"[A-Z]+", str(raw or "").upper())
    return tokens[0] if tokens and tokens[0] in ("HIGH", "MEDIUM", "LOW") else "N/A"


def _first_num(item: Any, keys: tuple[str, ...]) -> float | None:
    for key in keys:
        value = _num(item.get(key))
        if value is not None:
            return value
    return None


# --------------------------------------------------------------------------- #
# The report model (single source for the PDF and the Markdown memo)
# --------------------------------------------------------------------------- #
@dataclass
class _Table:
    title: str
    header: list[str]
    rows: list[list[str]]
    weights: list[float]
    aligns: list[str]
    tone_col: int | None = None
    bold_rows: tuple[int, ...] = ()
    note: str = ""


@dataclass
class _Model:
    company: str = ""
    ticker: str = ""
    sector: str = ""
    route_name: str = ""
    model_label: str = ""
    lender: bool = False
    valuation_date: str = ""
    truth_hash: str = ""
    digest: str = ""
    badge_text: str = BADGE_NOT_RUN
    badge_state: str = "idle"
    verification: dict = field(default_factory=dict)
    mode_label: str = "DETERMINISTIC"
    figure_count: int = 0
    narrative_present: bool = False
    narrative_ok: bool = False
    narrative_issues: list[str] = field(default_factory=list)
    headline: list[tuple[str, str, str | None]] = field(default_factory=list)
    key_data: list[tuple[str, str]] = field(default_factory=list)
    sections: dict[str, str] = field(default_factory=dict)
    provenance: dict[str, str] = field(default_factory=dict)
    tables: dict[str, _Table | None] = field(default_factory=dict)
    flags: list[str] = field(default_factory=list)
    notes: dict[str, str] = field(default_factory=dict)
    validated: list[dict] = field(default_factory=list)
    ar_claims: list[dict] = field(default_factory=list)
    rejected: list[dict] = field(default_factory=list)
    ledger: dict = field(default_factory=dict)
    include_rejected: bool = True
    sotp_summary: list[str] = field(default_factory=list)
    pdf_notes: list[str] = field(default_factory=list)


def _badge_state(truth_obj: Any, verification: Any) -> tuple[str, str]:
    if not hasattr(verification, "get") or "verified" not in verification:
        return BADGE_NOT_RUN, "idle"
    stamped = verification.get("truth_hash")
    if stamped and stamped != getattr(truth_obj, "truth_hash", None):
        return BADGE_NOT_RUN, "idle"
    if not verification.get("verified"):
        return BADGE_FAILED, "fail"
    return BADGE_DETERMINISTIC, "ok"


def _resolve_verification(truth_obj: Any, verification: Any, claims: list[dict] | None,
                          rejected: list[dict] | None) -> dict:
    """Use the caller's result only if it belongs to this run; otherwise recompute."""
    if (hasattr(verification, "get") and "verified" in verification
            and verification.get("truth_hash") in (None, truth_obj.truth_hash)):
        return dict(verification)
    try:
        return verify_report_accuracy(truth_obj, claims, rejected)
    except Exception as exc:  # a malformed object must still produce a report that says so
        return {"verified": False, "badge": BADGE_FAILED, "truth_hash": truth_obj.truth_hash,
                "checks_run": 0, "errors": [f"Verification could not run: {_txt(exc)}"],
                "warnings": []}


def _read_narrative(truth_obj: Any, narrative: Any) -> dict[str, Any]:
    """Validate the narrative envelope; never trust one stamped for another run."""
    info: dict[str, Any] = {"present": False, "ok": False, "issues": [], "sections": {}, "validated": [],
                            "ar_claims": [], "rejected": [], "ledger": {}}
    if not isinstance(narrative, dict):
        return info
    info["present"] = True
    stamped = _txt(narrative.get("truth_hash"))
    if stamped != truth_obj.truth_hash:
        info["issues"].append(f"Narrative truth_hash {stamped or 'missing'} does not match report hash "
                              f"{truth_obj.truth_hash}; deterministic text was used instead.")
        return info
    if _txt(narrative.get("mode")) == "ai_verified":
        info["issues"].append("A model-drafted narrative was supplied; deterministic text was used instead.")
        return info
    info["ok"] = True
    sections = narrative.get("sections")
    info["sections"] = {k: _block(v) for k, v in sections.items()} if isinstance(sections, dict) else {}
    if "key_risks_and_catalysts" in info["sections"]:
        info["sections"].setdefault("risks_and_governance", info["sections"].pop("key_risks_and_catalysts"))
    info["validated"] = [c for c in narrative.get("validated_claims") or [] if isinstance(c, dict)]
    info["rejected"] = [c for c in narrative.get("rejected_claims") or [] if isinstance(c, dict)]
    info["ar_claims"] = [c for c in narrative.get("ar_claims") or [] if isinstance(c, dict)]
    ledger = narrative.get("ai_ledger")
    info["ledger"] = ledger if isinstance(ledger, dict) else {}
    return info


# ---- tables ---------------------------------------------------------------- #
def _forensics_table(f: Any, anomaly: dict) -> _Table:
    applicable = bool(f.get("applicable", True))
    amounts = f.get("capital_allocation_amounts_cr") or {}
    if not applicable:
        rows = [
            ["CFO / EBITDA & Cash Built", "N/A", "Lender balance sheet", "N/A"],
            ["Recommended lender screens", "NIM, GNPA, NNPA, Tier-1 CAR", "Banking & NBFC", "N/A"],
            ["Contingent liabilities / net worth", _pp(f.get("contingent_to_networth_pct")),
             f"<= {CONTINGENT_REVIEW_PCT:.0f}% (review)",
             "REVIEW" if (_num(f.get("contingent_to_networth_pct")) is not None and _num(f.get("contingent_to_networth_pct")) > CONTINGENT_REVIEW_PCT) else "N/A"],
            ["Related-party transactions / revenue", _pp(f.get("rpt_to_rev_pct")),
             f"<= {RPT_REVIEW_PCT:.0f}% (review)",
             "REVIEW" if (_num(f.get("rpt_to_rev_pct")) is not None and _num(f.get("rpt_to_rev_pct")) > RPT_REVIEW_PCT) else "N/A"],
        ]
        note = dedupe_repeats(_txt(f.get("applicability_note")) or "EBITDA and corporate cash-flow conversion screens do not apply to lenders.")
        return _Table("Earnings quality screens", ["Test", "Value", "Screen", "Status"], rows,
                      [3.2, 1.7, 1.9, 0.9], ["l", "r", "l", "l"], tone_col=3, note=note)

    def years(key: str) -> str:
        n = len(f.get(key) or [])
        return f" ({n} yrs)" if n else ""

    def status(flagged: bool, value: Any, review: bool = False) -> str:
        if not applicable or _num(value) is None:
            return "N/A"
        return ("REVIEW" if review else "FLAG") if flagged else "OK"

    to_ebitda, to_pat = f.get("cfo_to_ebitda_5y"), f.get("cfo_to_pat_5y")
    spread = _num(f.get("receivables_vs_rev_growth_spread_3y"))
    spread_bps = None if spread is None else spread * 1e4
    div = f.get("dividend_to_y1_fcff_pct")
    cont, rpt = f.get("contingent_to_networth_pct"), f.get("rpt_to_rev_pct")
    gap = _num(amounts.get("funding_gap"))
    has_years = bool(f.get("capital_allocation_years"))
    rows = [
        ["CFO / EBITDA, cumulative", _mult(to_ebitda) + years("cfo_to_ebitda_years"), "Informational",
         "N/A" if _num(to_ebitda) is None else "OK"],
        ["CFO / PAT, cumulative", _mult(to_pat) + years("cfo_to_pat_years"),
         f">= {CASH_CONVERSION_FLOOR:.2f}x", status(bool(f.get("low_cash_conversion_flag")), to_pat)],
        ["Receivables CAGR less revenue CAGR, 3y", _bps(spread_bps),
         f"<= {RECEIVABLES_SPREAD_LIMIT * 1e4:,.0f} bps",
         status(bool(f.get("receivables_red_flag")), spread)],
        ["Dividends / Year-1 FCFF", _pp(div), f"<= {DIVIDEND_COVERAGE_LIMIT_PCT:.0f}%",
         "FLAG" if bool(f.get("dividend_coverage_flag")) and applicable
         else status(False, div)],
        ["Contingent liabilities / net worth", _pp(cont), f"<= {CONTINGENT_REVIEW_PCT:.0f}% (review)",
         status(_num(cont) is not None and _num(cont) > CONTINGENT_REVIEW_PCT, cont, review=True)],
        ["Related-party transactions / revenue", _pp(rpt), f"<= {RPT_REVIEW_PCT:.0f}% (review)",
         status(_num(rpt) is not None and _num(rpt) > RPT_REVIEW_PCT, rpt, review=True)],
        ["Capital uses above operating cash flow", _inr(gap) if has_years else "n/a", "None expected",
         "N/A" if not (applicable and has_years) else ("FLAG" if (gap or 0.0) > 0.0 else "OK")],
    ]
    excluded = f"ex {', '.join(anomaly['years'])}" if anomaly["years"] else "anomaly-adjusted"
    adjusted = anomaly["cfo_pat_adj"]
    if adjusted is not None:
        rows.insert(2, [f"CFO / PAT, cumulative, {excluded}", _mult(adjusted), f">= {CASH_CONVERSION_FLOOR:.2f}x",
                        status(adjusted < CASH_CONVERSION_FLOOR, adjusted)])
    if anomaly["capex_adj"] is not None:
        rows.append([f"Cumulative CapEx, {excluded}", _inr(anomaly["capex_adj"]),
                     f"Reported {_inr(anomaly['capex'])}", "N/A"])
    notes = [_txt(f.get("applicability_note"))]
    if anomaly["years"] and adjusted is None and anomaly["capex_adj"] is None:
        notes.append(f"{', '.join(anomaly['years'])} flagged as anomalous; no adjusted figures were supplied, "
                     "so values are as reported.")
    if applicable and uses_exceed_cfo(f):
        notes.append(CFI_NOTE)
    return _Table("Earnings quality screens", ["Test", "Value", "Screen", "Status"], rows,
                  [3.2, 1.7, 1.9, 0.9], ["l", "r", "l", "l"], tone_col=3,
                  note=dedupe_repeats(" ".join(dedupe_reasons(n for n in notes if n))))


def _allocation_table(f: Any) -> _Table | None:
    scorecard = f.get("capital_allocation_scorecard") or {}
    amounts = f.get("capital_allocation_amounts_cr") or {}
    basis = _txt(f.get("capital_allocation_basis"), "unavailable")
    if basis == "unavailable" or not any(_num(scorecard.get(k)) for k in ALLOCATION_KEYS):
        return None
    cfo, capex = _num(amounts.get("cfo")), _num(amounts.get("capex"))
    dividends, paydown = _num(amounts.get("dividends")), _num(amounts.get("debt_paydown"))
    built = None if None in (cfo, capex, dividends, paydown) else max(cfo - capex - dividends - paydown, 0.0)
    by_key = {"CapEx": capex, "Dividends/Buybacks": dividends, "Debt Paydown": paydown, "Cash Built": built}
    rows = [[key, _pp(scorecard.get(key)), _cr(by_key[key])] for key in ALLOCATION_KEYS]
    rows.append(["Operating cash flow (cumulative)", "", _cr(cfo)])
    years = [str(y) for y in f.get("capital_allocation_years") or []]
    span = f"{years[0]} to {years[-1]}" if len(years) > 1 else (years[0] if years else "")
    base = "share of total uses (uses exceeded CFO)" if basis == "share_of_total_uses" else "share of CFO"
    return _Table("Capital allocation", ["Use of cash", "Share", "INR Cr"], rows, [2.6, 0.9, 1.2],
                  ["l", "r", "r"], bold_rows=(len(rows) - 1,),
                  note=f"Basis: {base}" + (f", {span}." if span else "."))


def _bridge_steps(val: Any, br: Any) -> list[tuple[str, str, str, float]]:
    """``(table label, chart label, kind, signed value)`` from enterprise value to equity value."""
    def v(key: str) -> float:
        return _num(br.get(key)) or 0.0

    ev = _num(br.get("operating_ev_cr"))
    ev = ev if ev is not None else _num(val.get("enterprise_value_cr"))
    equity = _num(br.get("equity_value_cr"))
    if ev is None or equity is None:
        return []
    debt = _num(br.get("debt_ex_leases_cr"))
    if debt is None:
        debt = v("debt_incl_leases_cr") - v("lease_liabilities_cr")
    steps = [("Operating enterprise value", "Operating\nEV", "total", ev),
             ("Plus: cash", "Cash", "delta", v("cash_cr")),
             ("Plus: non-operating investments", "Non-op\ninvest-\nments", "delta", v("non_op_investments_cr")),
             ("Less: debt excluding leases", "Debt ex\nleases", "delta", -debt),
             ("Less: lease liabilities", "Lease\nliabilities", "delta", -v("lease_liabilities_cr")),
             ("Less: minority interest", "Minority\ninterest", "delta", -v("minority_interest_cr"))]
    if v("preferred_stock_cr"):
        steps.append(("Less: preferred stock", "Preferred\nstock", "delta", -v("preferred_stock_cr")))
    if v("unfunded_pension_cr"):
        steps.append(("Less: unfunded pension", "Unfunded\npension", "delta", -v("unfunded_pension_cr")))
    steps.append(("Less: employee options", "Employee\noptions", "delta", -v("employee_options_cr")))

    before = _num(br.get("equity_value_pre_roll_forward_cr"))
    rolled = before is not None and (v("accretion_years") > 0.0 or abs(equity - before) > 0.5)
    target = before if rolled else equity
    residual = target - sum(step[3] for step in steps)
    if abs(residual) > 0.5:  # never hide a difference inside another bar
        steps.append(("Other bridge adjustments", "Other\nadjust-\nments", "delta", residual))
    if rolled:
        steps.append(("Equity value at balance sheet date", "Equity at\nbalance\nsheet", "total", before))
        steps.append(("Net roll-forward / accretion", "Net roll-\nforward /\naccretion", "delta",
                      equity - before))
    steps.append(("Equity value", "Equity\nvalue", "total", equity))
    return steps


_MONTHS = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
_ANCHOR_DATE_KEYS = ("balance_sheet_date", "valuation_anchor_date", "anchor_date", "balance_sheet_as_of",
                     "balance_sheet_anchor_date", "bs_date")


def _parse_date(value: Any) -> date | None:
    if isinstance(value, date):
        return value
    text = _txt(value)
    iso = re.search(r"\d{4}-\d{2}-\d{2}", text)
    for candidate, fmt in ((iso.group(0) if iso else "", "%Y-%m-%d"), (text, "%d %b %Y"), (text, "%d-%b-%Y"),
                           (text, "%d/%m/%Y"), (text, "%d-%m-%Y")):
        try:
            return datetime.strptime(candidate, fmt).date()
        except ValueError:
            continue
    return None


def _anchor_note(br: Any, others: tuple[Any, ...]) -> str:
    """Reader-facing balance sheet anchor.  A date is printed only when the record holds one."""
    raw = _txt(br.get("valuation_anchor"))
    kind = raw.lower()
    if "annual" not in kind and "interim" not in kind:
        return display_text(raw)
    found = next((d for node in (br, *others) for key in _ANCHOR_DATE_KEYS
                  if (d := _parse_date(node.get(key))) is not None), None) or _parse_date(raw)
    if "annual" in kind:
        label = "FY Annual"
    else:  # April to March fiscal year
        label = {6: "Q1 Interim", 9: "H1 Interim", 12: "9M Interim"}.get(found.month if found else 0, "Interim")
    when = f" ({found.day:02d} {_MONTHS[found.month - 1]} {found.year})" if found else ""
    return f"Balance sheet anchor: {label}{when}"


def _bridge_table(val: Any, br: Any, sb: Any, lender: bool, date_sources: tuple[Any, ...] = ()) -> _Table:
    rows: list[list[str]] = []
    bold: list[int] = []

    def add(label: str, value: str, strong: bool = False) -> None:
        if strong:
            bold.append(len(rows))
        rows.append([label, value])

    def signed(label: str, value: float) -> str:
        return _cr(value if value else 0.0) if label.startswith(("Less", "Net")) else _cr(value)

    accreted = (_num(br.get("accretion_years")) or 0.0) > 0.0
    if lender:
        add("Book value of equity", _cr(br.get("book_value_equity_cr")))
        add("PV of excess returns", _cr(br.get("pv_excess_returns_cr")))
        add("PV of terminal excess return", _cr(br.get("pv_terminal_excess_return_cr")))
        options = _num(br.get("employee_options_cr"))
        add("Less: employee options", "n/a" if options is None else _cr(-options if options else 0.0))
        before, after = _num(br.get("equity_value_pre_roll_forward_cr")), _num(br.get("equity_value_cr"))
        if accreted and before is not None and after is not None:
            add("Equity value at balance sheet date", _cr(before), True)
            add("Net roll-forward / accretion", _cr(after - before))
        add("Equity value", _cr(br.get("equity_value_cr")), True)
    else:
        add("PV of explicit FCFF", _cr(val.get("pv_fcff_cr")))
        add("PV of terminal value", _cr(val.get("pv_tv_cr")))
        for label, _, kind, value in _bridge_steps(val, br):
            if label == "Net roll-forward / accretion":
                add("Accretion factor", f"{_num(br.get('accretion_factor')) or 0.0:.4f}")
            add(label, signed(label, value), kind == "total")
            if label == "Net roll-forward / accretion" and _num(br.get("interim_dividends_deducted_cr")) is not None:
                add("Of which: interim dividends deducted", _cr(-_num(br.get("interim_dividends_deducted_cr"))))
    add("Fully diluted shares (Cr)", _shares(sb.get("fully_diluted_shares_cr")))
    add("Intrinsic value per share (INR)", _price(val.get("intrinsic_price")), True)
    note = ("Excess Return route: enterprise value is not defined for a lender." if lender
            else _anchor_note(br, date_sources))
    title = "Excess return bridge, INR Cr" if lender else "Enterprise value to equity value, INR Cr"
    return _Table(title, ["Line item", "INR Cr"], rows, [3.2, 1.3],
                  ["l", "r"], bold_rows=tuple(bold), note=note)


def _er_waterfall_steps(val: Any, br: Any) -> list[tuple[str, str, str, float]]:
    """``(table label, chart label, kind, signed value)`` from BV0 to Equity Value on Excess Return."""
    bv0 = _num(br.get("book_value_equity_cr"))
    if bv0 is None:
        bv0 = _num(br.get("book_value_equity")) or 0.0
    pv_exp = _num(br.get("pv_excess_returns_cr"))
    if pv_exp is None:
        pv_exp = _num(br.get("pv_explicit_excess_returns_cr"))
    if pv_exp is None:
        pv_exp = _num(br.get("pv_explicit_fcff_cr")) or 0.0
    pv_tv = _num(br.get("pv_terminal_excess_return_cr"))
    if pv_tv is None:
        pv_tv = _num(br.get("pv_tv_cr")) or 0.0
    opt = _num(br.get("less_options_cr"))
    if opt is None:
        opt = _num(br.get("less_options")) or 0.0
    eq_pre = bv0 + pv_exp + pv_tv - opt
    eq_final = _num(br.get("equity_value_cr"))
    if eq_final is None:
        eq_final = eq_pre
    steps: list[tuple[str, str, str, float]] = [
        ("Starting book equity (BV0)", "BV0", "total", bv0),
        ("PV of explicit excess returns", "+PV Exp. ER", "step", pv_exp),
        ("PV of terminal excess return", "+PV Term. ER", "step", pv_tv),
    ]
    if abs(opt) > 1e-6:
        steps.append(("Less employee options", "-Options", "step", -abs(opt)))
    net_rf = eq_final - eq_pre
    if abs(net_rf) > 1e-6:
        steps.append(("Net roll-forward & interim div.", "Roll-fwd", "step", net_rf))
    steps.append(("Equity value", "Equity\nvalue", "total", eq_final))
    return steps


@_render_guard
def _render_bridge_waterfall_png(truth_obj: Any, *, dpi: int = 200) -> bytes | None:
    """Waterfall chart from EV to equity (corporate) or BV0 to equity (Excess Return lender)."""
    route, val = _sec(truth_obj, "route"), _sec(truth_obj, "valuation")
    is_lender = str(route.get("route_id", "")) == "financial_services" or val.get("model_type") == "excess_return"
    br = _sec(truth_obj, "bridge")
    steps = _er_waterfall_steps(val, br) if is_lender else _bridge_steps(val, br)
    if not steps:
        return None
    dpi = max(72, min(int(dpi), 600))

    bars: list[tuple[str, str, float, float, float, float, str]] = []
    running = 0.0
    for _, label, kind, value in steps:
        start, end = (0.0, value) if kind == "total" else (running, running + value)
        running = end
        color = ((CH_INK if label.startswith("Equity\nvalue") else CH_SLATE) if kind == "total"
                 else (CH_EMERALD if value >= 0 else CH_CRIMSON))
        bars.append((label, kind, value, min(start, end), max(start, end), end, color))
    lo, hi = min(min(b[3] for b in bars), 0.0), max(b[4] for b in bars)
    span = (hi - lo) or 1.0

    fig = None
    try:
        fig = _new_figure(7.0, 3.8, dpi, CH_PAPER)
        ax = fig.add_axes([0.095, 0.21, 0.885, 0.59])
        _style_axes(ax)
        for x, (_, kind, value, low, high, end, color) in enumerate(bars):
            ax.bar(x, max(high - low, span * 0.006), bottom=low, width=0.62, color=color, linewidth=0, zorder=3)
            ax.annotate(_fmt_cr(value), (x, high), xytext=(0, 3), textcoords="offset points", ha="center",
                        va="bottom", fontsize=6.6, fontweight="bold",
                        color=CH_INK if kind == "total" else color, zorder=6)
            if x < len(bars) - 1:
                ax.plot([x + 0.31, x + 0.69], [end, end], color=CH_AXIS, linewidth=0.7,
                        linestyle=(0, (3, 2)), zorder=2)
        ax.set_xlim(-0.6, len(bars) - 0.4)
        ax.set_ylim(lo - (0.08 * span if lo < 0 else 0.0), hi + 0.13 * span)
        ax.set_xticks(range(len(bars)))
        ax.set_xticklabels([b[0] for b in bars], fontsize=6.0, linespacing=1.2)
        ax.yaxis.set_major_locator(MaxNLocator(nbins=5, steps=[1, 2, 2.5, 5, 10]))
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _p: _fmt_cr(v)))
        if lo < 0:
            ax.axhline(0.0, color=CH_AXIS, linewidth=0.7, zorder=2)
        name = _company_name(truth_obj)
        w_title = (f"{name}: book equity to equity value" if is_lender else f"{name}: enterprise value to equity value") if name else (
            "Book equity to equity value" if is_lender else "Enterprise value to equity value")
        _editorial_header(
            fig, w_title,
            f"INR Cr  |  Valuation date {_txt(getattr(truth_obj, 'valuation_date', ''), 'n/a')}  |  "
            f"Equity value INR {_fmt_cr(steps[-1][3])} Cr")
        _editorial_footer(fig, ["Each bar matches one line of the bridge table."], _stamp(truth_obj))
        return _save_png(fig, dpi)
    finally:
        if fig is not None:
            plt.close(fig)


def _wacc_table(val: Any, asm: Any, lender: bool, beta_label: str) -> _Table:
    rows: list[list[str]] = []
    if not lender:
        rows.append(["WACC", _rate(val.get("wacc"), 2)])
    rows.append(["Cost of equity", _rate(val.get("cost_of_equity"), 2)])
    rows.append(["Levered beta", beta_label or "n/a"])
    if not lender:
        rows.append(["Pre-tax cost of debt", _rate(asm.get("pretax_cost_of_debt"), 2)])
        wd, we = _num(asm.get("weight_debt")), _num(asm.get("weight_equity"))
        rows.append(["Debt / equity weights", "n/a" if wd is None or we is None
                     else f"{100 * wd:.1f}% / {100 * we:.1f}%"])
    rows.append(["India 10Y G-Sec", _rate(asm.get("india_10y_gsec"), 2)])
    rows.append(["Mature market ERP", _rate(asm.get("mature_market_erp"), 2)])
    rows.append(["India country risk premium", _rate(asm.get("india_crp"), 2)])
    rows.append(["Terminal growth", _rate(asm.get("terminal_growth"), 2)])
    rows.append(["Terminal ROE" if lender else "Terminal ROIC", _rate(val.get("terminal_roic"), 1)])
    return _Table("Discount rate and terminal build", ["Input", "Value"], rows, [2.7, 1.8], ["l", "r"])


def _share_table(sb: Any) -> _Table:
    rows = [["Basic shares", _shares(sb.get("basic_shares_cr"))],
            ["ESOP net shares (treasury method)", _shares(sb.get("esop_tsm_net_shares_cr"))],
            ["Warrants and convertibles", _shares(sb.get("warrants_convertibles_cr"))],
            ["Fully diluted shares", _shares(sb.get("fully_diluted_shares_cr"))]]
    return _Table("Share bridge, Cr shares", ["Component", "Cr shares"], rows, [2.9, 1.6], ["l", "r"],
                  bold_rows=(3,))


_ASSUMPTION_ROWS = (
    ("Explicit forecast years", "forecast_years", "int", False),
    ("Year-1 revenue growth", "initial_rev_growth", "pct", False),
    ("Terminal growth", "terminal_growth", "pct2", None),
    ("Target EBIT margin", "target_ebit_margin", "pct", False),
    ("Margin convergence year", "margin_convergence_year", "int", False),
    ("Sales-to-capital ratio", "sales_to_capital_ratio", "x", False),
    ("Initial ROE", "initial_roe", "pct", True),
    ("Terminal ROE", "terminal_roe", "pct", True),
    ("Terminal ROE spread", "terminal_roe_spread", "pct", True),
    ("Initial payout ratio", "initial_payout_ratio", "pct", True),
    ("Initial tax rate", "initial_tax_rate", "pct", None),
    ("Marginal tax rate", "marginal_tax_rate", "pct", None),
    ("Terminal method", "terminal_method", "text", None),
    ("Mid-year convention", "mid_year_convention", "bool", None),
    ("TTM anchor", "use_ttm_anchor", "bool", False),
    ("Stub period", "use_stub_period", "bool", None),
    ("NOL carryforward", "use_nol_carryforward", "bool", False),
    ("Macro data as of", "macro_as_of", "text", None),
)


def _lineage_text(raw: Any) -> str:
    if hasattr(raw, "get"):
        for key in ("source", "basis", "origin", "label", "note", "reason"):
            if _txt(raw.get(key)):
                return display_text(_txt(raw.get(key)))
        return ""
    return display_text(_txt(raw)) if isinstance(raw, str) else ""


def _assumptions_table(asm: Any, lender: bool) -> _Table:
    lineage = asm.get("lineage") if hasattr(asm.get("lineage"), "get") else {}
    rows: list[list[str]] = []
    for label, key, kind, lender_only in _ASSUMPTION_ROWS:
        if lender_only is True and not lender:
            continue
        if lender_only is False and lender:
            continue
        raw = asm.get(key)
        if raw is None:
            continue
        if kind == "pct":
            value = _rate(raw, 1)
        elif kind == "pct2":
            value = _rate(raw, 2)
        elif kind == "x":
            value = _mult(raw)
        elif kind == "int":
            number = _num(raw)
            value = "n/a" if number is None else f"{number:.0f}"
        elif kind == "bool":
            value = "Yes" if raw else "No"
        else:
            value = display_text(_txt(raw))
            value = value[:1].upper() + value[1:]
        rows.append([label, value, _lineage_text(lineage.get(key))])
    mismatches = [display_text(k) for k in asm.get("caller_mismatches") or []]
    note = ("Supplied assumptions differ from those the engine used: " + ", ".join(mismatches) + "."
            if mismatches else "")
    return _Table("Valuation assumptions the engine used", ["Driver", "Value", "Basis"], rows,
                  [2.4, 1.3, 3.6], ["l", "r", "l"], note=note)


def _football_table(data: dict) -> _Table | None:
    found = list(valuation_ranges(data).items())
    if not found:
        return None
    _val = data.get("valuation") if isinstance(data.get("valuation"), dict) else {}
    _rt = data.get("sector_route") if isinstance(data.get("sector_route"), dict) else (
        data.get("route") if isinstance(data.get("route"), dict) else {})
    _is_er = str(_rt.get("route_id", "")) == "financial_services" or _val.get("model_type") == "excess_return"

    def _mlbl(name: str) -> str:
        return "Excess Return (Ke / g)" if (name == "gordon_dcf" and _is_er) else display_text(name)

    rows = [[_mlbl(name), _price(lo), _price(hi)] for name, (lo, hi) in found[:7]]
    return _Table("Valuation ranges, INR per share", ["Method", "Low", "High"], rows, [2.6, 1.0, 1.0],
                  ["l", "r", "r"])


def _curve_table(curve: Any, lender: bool) -> _Table | None:
    points = [(_num(p[0]), _num(p[1])) for p in curve or [] if isinstance(p, (list, tuple)) and len(p) >= 2]
    points = [(r, v) for r, v in points if r is not None and v is not None]
    if len(points) < 2:
        return None
    if len(points) > 9:
        step = (len(points) - 1) / 8.0
        points = [points[int(round(i * step))] for i in range(9)]
    rows = [[_rate(r, 2), _price(v)] for r, v in points]
    label = "Cost of equity" if lender else "WACC"
    return _Table(f"Value per share against {label.lower()}", [label, "INR per share"], rows, [1.5, 1.5],
                  ["l", "r"], note="Base terminal growth column of the engine sensitivity grid.")


def _triangulation(tri: Any, data: dict) -> tuple[_Table | None, str]:
    comps = [c for c in tri.get("comparisons") or [] if hasattr(c, "get")]
    message = fix_benchmark_copy(display_text(_txt(tri.get("message"))), data)
    if not comps:
        return None, message
    rows = []
    for c in comps:
        gap = _num(c.get("signed_gap_pct"))
        rows.append([_txt(c.get("benchmark_name"), "Benchmark"), _price(c.get("benchmark_price")),
                     "n/a" if gap is None else f"{gap:+,.1f}%", "BREACHED" if c.get("breached") else "WITHIN"])
    return (_Table("Triangulation against benchmarks", ["Benchmark", "INR", "DCF vs bench.", "Gap test"], rows,
                   [2.0, 0.9, 1.1, 1.0], ["l", "r", "r", "l"], tone_col=3,
                   note=f"Review prompt at a gap above {TRIANGULATION_GAP_LIMIT_PCT:.0f}%."), message)


def _judgment_table(matrix: list[dict]) -> _Table | None:
    rows = [[_txt(r.get("chance_to_change"), "n/a"), _txt(r.get("item")), _txt(r.get("current_value")),
             _txt(r.get("why_it_may_change")), _txt(r.get("user_insight_needed"))]
            for r in sort_by_priority(matrix)]
    if not rows:
        return None
    return _Table("Human judgment priority matrix", ["Priority", "Driver", "Current", "Why it may change",
                                                      "Analyst insight needed"], rows,
                  [0.85, 1.35, 1.45, 2.5, 2.25], ["l", "l", "l", "l", "l"], tone_col=0)


def _governance_table(gov: Any, rows_in: list[dict]) -> _Table | None:
    order = {"FAIL": 0, "WARN": 1, "PASS": 2}
    checks = sorted(rows_in, key=lambda c: order.get(str(c.get("status")), 3))
    if not checks:
        return None
    rows = [[_txt(c.get("check_name")), _txt(c.get("status"), "n/a").upper(), _txt(c.get("detail"))]
            for c in checks]
    summary = (f"{gov.get('passed', 0)} of {gov.get('total', 0)} checks passed, "
               f"{gov.get('warned', 0)} warned, {gov.get('failed', 0)} failed.")
    return _Table("Model governance checks", ["Check", "Status", "Detail"], rows, [2.0, 0.7, 4.7],
                  ["l", "l", "l"], tone_col=1, note=summary)


def _sotp_parts(truth_obj: Any) -> tuple[list[tuple[str, float]], float | None]:
    """Components in the same order and with the same values as the SOTP chart."""
    sotp = getattr(truth_obj, "sotp", None)
    if sotp is None or not hasattr(sotp, "get") or _chart_parse_segments is None:
        return [], None
    parts = sorted(_chart_parse_segments(sotp), key=lambda s: -s[1])
    assoc = _chart_find_cr(sotp, _ASSOCIATE_KEYS) if _chart_find_cr else None
    treasury = _chart_find_cr(sotp, _TREASURY_KEYS) if _chart_find_cr else None
    if assoc is not None:
        parts.append(("Net associates", assoc))
    if treasury is not None:
        parts.append(("Liquid treasury", treasury))
    parts = [p for p in parts if abs(p[1]) > 0]
    market_cap = _chart_market_cap_cr(truth_obj) if _chart_market_cap_cr else None
    return parts, market_cap


def _sotp_table(truth_obj: Any) -> tuple[_Table | None, list[str]]:
    parts, market_cap = _sotp_parts(truth_obj)
    if not parts:
        return None, []
    total = sum(v for _, v in parts)
    rows = [[name, _cr(value)] for name, value in parts]
    rows.append(["Components total", _cr(total)])
    summary = [f"Sum of the parts: {_inr(total)}."]
    if market_cap:
        rows.append(["Current market cap", _cr(market_cap)])
        summary.append(f"Current market cap: {_inr(market_cap)}, so the components sum to "
                       f"{100.0 * (total / market_cap - 1.0):+,.1f}% against market cap.")
    sotp_price = _num(getattr(truth_obj, "sotp", {}).get("sotp_value_per_share"))
    if sotp_price is not None:
        summary.append(f"SOTP value per share: {_inr_price(sotp_price)}.")
    return (_Table("Sum of the parts, INR Cr", ["Component", "INR Cr"], rows, [3.2, 1.3], ["l", "r"],
                   bold_rows=(len(parts),)), summary)


# ---- model assembly ---------------------------------------------------------- #
def _build_model(truth_obj: TruthObject, narrative: Any, verification: Any,
                 include_rejected: bool) -> _Model:
    meta, route, val = _sec(truth_obj, "company_meta"), _sec(truth_obj, "route"), _sec(truth_obj, "valuation")
    br, sb, fx = _sec(truth_obj, "bridge"), _sec(truth_obj, "share_bridge"), _sec(truth_obj, "forensics")
    asm, tri, gov = _sec(truth_obj, "assumptions_snapshot"), _sec(truth_obj, "triangulation"), _sec(truth_obj, "governance")
    lender = str(route.get("route_id", "")) == "financial_services" or val.get("model_type") == "excess_return"

    data = truth_obj.to_dict()
    info = _read_narrative(truth_obj, narrative)
    claims = info["validated"] if info["ok"] else None
    rejected = info["rejected"] if info["ok"] else None
    ver = _resolve_verification(truth_obj, verification, verifier_claims(claims), rejected)
    badge_text, badge_state = _badge_state(truth_obj, ver)

    m = _Model(
        company=_txt(meta.get("name")) or _txt(meta.get("ticker"), "Company"),
        ticker=_txt(meta.get("ticker"), "n/a"), sector=_txt(meta.get("sector")),
        route_name=_route_name(route),
        model_label=_MODEL_LABELS.get(str(val.get("model_type")), _txt(val.get("model_type"), "DCF")),
        lender=lender, valuation_date=_txt(getattr(truth_obj, "valuation_date", ""), "n/a"),
        truth_hash=_txt(truth_obj.truth_hash), digest=_txt(truth_obj.content_digest),
        badge_text=badge_text, badge_state=badge_state, verification=ver,
        narrative_present=info["present"], narrative_ok=info["ok"], narrative_issues=list(info["issues"]),
        include_rejected=include_rejected, ledger=dict(info["ledger"]),
        validated=list(info["validated"]) if info["ok"] else [],
        rejected=list(info["rejected"]) if info["ok"] else [],
    )
    # Headline strip and key data
    price, upside = _num(val.get("intrinsic_price")), _num(val.get("upside_to_market_pct"))
    current = _num(br.get("current_price"))
    current = current if current is not None else _num(meta.get("current_price"))
    if upside is None and price is not None and current:
        upside = 100.0 * (price / current - 1.0)
    level = _confidence_level(val)
    m.headline = [
        ("Intrinsic value / share (INR)", _price(price), None),
        ("Current price (INR)", _price(current), None),
        ("Upside / downside", "n/a" if upside is None else f"{upside:+,.1f}%",
         None if upside is None else (EMERALD_HEX if upside >= 0 else CRIMSON_HEX)),
        ("DCF confidence", level, {"HIGH": EMERALD_HEX, "MEDIUM": AMBER_HEX, "LOW": CRIMSON_HEX}.get(level)),
        ("Valuation model", m.model_label, None),
    ]
    market_cap = _chart_market_cap_cr(truth_obj) if _chart_market_cap_cr else _num(meta.get("market_cap_cr"))
    kd: list[tuple[str, str]] = [
        ("Ticker", m.ticker), ("Sector", m.sector or "n/a"), ("Sector route", m.route_name),
        ("Market cap", _inr(market_cap)),
        ("Enterprise value", "n/a (lender)" if lender else _inr(val.get("enterprise_value_cr"))),
        ("Equity value", _inr(br.get("equity_value_cr"))),
        ("Cost of equity" if lender else "WACC",
         _rate(val.get("cost_of_equity") if lender else val.get("wacc"), 2)),
        ("Terminal ROE" if lender else "Terminal ROIC", _rate(val.get("terminal_roic"))),
    ]
    if not lender and _num(val.get("tv_share_pct")) is not None:
        kd.append(("Terminal value share of EV", _pp(val.get("tv_share_pct"))))
    if _num(val.get("accreted_12m_price")) is not None:
        kd.append(("12-month accreted value", _inr_price(val.get("accreted_12m_price"))))
    if _num(val.get("prob_weighted_price")) is not None:
        kd.append(("Probability-weighted value", _inr_price(val.get("prob_weighted_price"))))
    if _num(val.get("reverse_dcf_implied_growth")) is not None:
        kd.append(("Market-implied revenue growth", _rate(val.get("reverse_dcf_implied_growth"))))
    kd.append(("Valuation date", m.valuation_date))
    if _txt(meta.get("data_source")):
        kd.append(("Data source", display_text(_txt(meta.get("data_source")))))
    m.key_data = kd

    # Tables
    m.tables["forensics"] = _forensics_table(fx, anomaly_profile(data))
    m.tables["allocation"] = _allocation_table(fx)
    m.tables["bridge"] = _bridge_table(val, br, sb, lender, (sb, meta, val, asm, fx))
    m.tables["wacc"] = _wacc_table(val, asm, lender, beta_profile(data)["label"])
    m.tables["shares"] = _share_table(sb)
    m.tables["assumptions"] = _assumptions_table(asm, lender)
    m.tables["football"] = _football_table(data)
    m.tables["curve"] = _curve_table(val.get("wacc_price_curve"), lender)
    m.tables["triangulation"], m.notes["triangulation"] = _triangulation(tri, data)
    m.tables["judgment"] = _judgment_table(judgment_rows(data))
    m.tables["governance"] = _governance_table(gov, governance_checks(data))
    m.tables["sotp"], m.sotp_summary = _sotp_table(truth_obj)
    m.flags = dedupe_reasons(display_text(_txt(x)) for x in fx.get("flags") or [])

    # Narrative sections with deterministic fallback
    fallback = build_sections(data)
    rejected_text = [_txt(c.get("claim")).lower() for c in (info["rejected"] if info["ok"] else [])
                     if len(_txt(c.get("claim"))) >= 25]
    for key in _SECTION_KEYS:
        text = info["sections"].get(key, "") if info["ok"] else ""
        leaked = bool(text) and any(r in _txt(text).lower() for r in rejected_text)
        if leaked:
            m.narrative_issues.append(f"Section '{key}' quoted a rejected claim; deterministic text was used.")
        chosen = fix_benchmark_copy(text if text and not leaked else fallback[key], data)
        m.sections[key] = dedupe_repeats(chosen) if key == "financial_quality_analysis" else chosen
        m.provenance[key] = _PROVENANCE
    if info["ok"]:  # log only the extracts that Section 1 actually prints
        thesis = _txt(m.sections["executive_thesis"])
        m.ar_claims = [c for c in info["ar_claims"] if _txt(c.get("quote")) and _txt(c.get("quote")) in thesis]
    return m


# ---- claim presentation ------------------------------------------------------ #
_EVIDENCE_LABELS = {
    "share_bridge.fully_diluted_shares_cr": "Share Bridge \u00b7 Diluted Shares",
    "valuation.wacc": "Valuation \u00b7 WACC",
    "valuation.cost_of_equity": "Valuation \u00b7 Cost of Equity",
    "forensics.cfo_to_pat_5y": "Forensics \u00b7 CFO to PAT (5y)",
}
_LABEL_WORDS = {"wacc": "WACC", "cfo": "CFO", "pat": "PAT", "roe": "ROE", "roic": "ROIC", "ev": "EV",
                "fcff": "FCFF", "ebit": "EBIT", "ebitda": "EBITDA", "tv": "TV", "of": "of", "to": "to"}
_CITATION_GAP_RE = re.compile(r"not\s+citations|citations?\b[^.;]*\bnot\s+(?:run|checked|verified)", re.IGNORECASE)


def _evidence_label(ref: Any) -> str:
    """``company_meta.current_price`` as ``Company Meta · Current Price``."""
    if isinstance(ref, (list, tuple)):
        return "; ".join(_evidence_label(r) for r in ref)
    text = _txt(ref)
    if text in _EVIDENCE_LABELS:
        return _EVIDENCE_LABELS[text]
    if not re.fullmatch(r"[a-z0-9_]+(?:\.[a-z0-9_]+)+", text):
        return text  # page references and free text are already readable

    def pretty(part: str) -> str:
        words = part.split("_")
        if len(words) > 1 and words[-1] in ("cr", "pct", "bps"):
            words = words[:-1]
        return " ".join(_LABEL_WORDS.get(w, w.capitalize()) for w in words)

    return " \u00b7 ".join(pretty(p) for p in text.split("."))


def _cited_pages(ledger: dict) -> str:
    """Page ids such as ``p_42`` as ``p.42``."""
    pages = [re.sub(r"^.*?(\d+)\D*$", r"p.\1", str(x)) for x in ledger.get("ar_pages_cited") or []]
    return ", ".join(pages) or "none"


def _claims_checked(m: _Model) -> int:
    return len(m.validated) + len(m.ar_claims)


def _verification_notes(m: _Model) -> list[str]:
    """Errors and warnings, led by a statement of what was verified when claims were checked."""
    ver = m.verification
    notes = [f"Error: {e}" for e in ver.get("errors") or []] + [f"Warning: {w}" for w in ver.get("warnings") or []]
    notes = [n for n in notes if "No claims supplied" not in n]
    if _claims_checked(m):
        notes = [n for n in notes if not (n.startswith("Warning:") and _CITATION_GAP_RE.search(n))]
        if m.badge_state == "ok":
            scope = ("deterministic arithmetic, the cross-artifact truth hash and page-cited annual report "
                     "extracts are verified" if m.ar_claims else
                     "deterministic arithmetic and the cross-artifact truth hash are verified; no annual report "
                     "extracts were cited")
            notes.insert(0, f"Zero-AI verification: {scope}.")
    return notes


# --------------------------------------------------------------------------- #
# PDF renderer
# --------------------------------------------------------------------------- #
def _styles() -> dict[str, ParagraphStyle]:
    def ps(name: str, **kw: Any) -> ParagraphStyle:
        base = dict(fontName="Times-Roman", fontSize=9.4, leading=13.2, textColor=INK, alignment=TA_LEFT)
        base.update(kw)
        return ParagraphStyle(name, **base)

    styles = {
        "body": ps("body", spaceAfter=5),
        "bullet": ps("bullet", leftIndent=10, firstLineIndent=0, bulletIndent=1, spaceAfter=2.5),
        "kicker": ps("kicker", fontName="Helvetica-Bold", fontSize=7, leading=9, textColor=CRIMSON, spaceAfter=3),
        "title": ps("title", fontName="Times-Bold", fontSize=26, leading=29, spaceAfter=3),
        "subtitle": ps("subtitle", fontName="Helvetica", fontSize=8, leading=11, textColor=MUTED, spaceAfter=2),
        "h1": ps("h1", fontName="Times-Bold", fontSize=17, leading=20, spaceAfter=3),
        "h2": ps("h2", fontName="Helvetica-Bold", fontSize=7.6, leading=10, textColor=INK, spaceBefore=7,
                 spaceAfter=2),
        "prov": ps("prov", fontName="Helvetica-Oblique", fontSize=6.6, leading=8.5, textColor=MUTED, spaceAfter=5),
        "caption": ps("caption", fontName="Helvetica-Oblique", fontSize=6.6, leading=8.5, textColor=MUTED,
                      alignment=TA_CENTER, spaceBefore=2),
        "note": ps("note", fontName="Helvetica-Oblique", fontSize=6.6, leading=8.6, textColor=MUTED, spaceBefore=2),
        "th": ps("th", fontName="Helvetica-Bold", fontSize=6.3, leading=8, textColor=MUTED),
        "th_r": ps("th_r", fontName="Helvetica-Bold", fontSize=6.3, leading=8, textColor=MUTED, alignment=TA_RIGHT),
        "cell": ps("cell", fontName="Helvetica", fontSize=7.2, leading=9),
        "cell_r": ps("cell_r", fontName="Helvetica", fontSize=7.2, leading=9, alignment=TA_RIGHT),
        "stat_label": ps("stat_label", fontName="Helvetica", fontSize=5.9, leading=7.5, textColor=MUTED),
        "stat_value": ps("stat_value", fontName="Times-Bold", fontSize=15, leading=18),
        "mono": ps("mono", fontName="Courier", fontSize=7, leading=9),
        "banner": ps("banner", fontName="Helvetica-Oblique", fontSize=7.4, leading=10, textColor=INK),
        "badge": ps("badge", fontName="Helvetica-Bold", fontSize=9.5, leading=12),
        "tiny": ps("tiny", fontName="Helvetica", fontSize=6.4, leading=8.2, textColor=MUTED),
    }
    # ReportLab equivalents of "hyphens: none" and "overflow-wrap: anywhere"
    for style in styles.values():
        style.hyphenationLang = ""
        style.embeddedHyphenation = 0
        style.uriWasteReduce = 0
        style.splitLongWords = 1
    return styles


def _rich(text: str) -> str:
    """Escaped Paragraph markup with **bold** support."""
    escaped = _xml_escape(_pdf_safe(text.replace("`", "")))
    return re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", escaped)


def _narrative_flowables(text: str, st: dict[str, ParagraphStyle]) -> list[Any]:
    out: list[Any] = []
    for para in re.split(r"\n\s*\n", _block(text)):
        lines = [ln for ln in para.split("\n") if ln.strip()]
        if not lines:
            continue
        bullet_re = re.compile(r"^\s*(?:[-*]|\d+[.)])\s+")
        if all(bullet_re.match(ln) for ln in lines):
            out.extend(Paragraph(_rich(bullet_re.sub("", ln)), st["bullet"], bulletText="-") for ln in lines)
        else:
            out.append(Paragraph(_rich(" ".join(lines)), st["body"]))
    return out


def _rl_table(t: _Table, width: float, st: dict[str, ParagraphStyle], *, with_title: bool = True) -> list[Any]:
    total = sum(t.weights)
    widths = [width * w / total for w in t.weights]
    data: list[list[Any]] = [[Paragraph(_p(h).upper(), st["th_r" if a == "r" else "th"])
                              for h, a in zip(t.header, t.aligns)]]
    for i, row in enumerate(t.rows):
        cells = []
        for j, (text, align) in enumerate(zip(row, t.aligns)):
            style = st["cell_r" if align == "r" else "cell"]
            body = _p(text)
            tone = _TONES.get(_txt(text).upper()) if t.tone_col == j else None
            if tone:
                body = f'<font color="{tone}"><b>{body}</b></font>'
            elif i in t.bold_rows:
                body = f"<b>{body}</b>"
            cells.append(Paragraph(body, style))
        data.append(cells)
    table = Table(data, colWidths=widths, repeatRows=1, splitByRow=1, splitInRow=0)  # rows stay whole
    commands: list[tuple[Any, ...]] = [
        ("LINEBELOW", (0, 0), (-1, 0), 0.8, CRIMSON),
        ("LINEBELOW", (0, 1), (-1, -1), 0.35, HAIRLINE),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 2.4), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.4),
        ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ]
    commands += [("LINEABOVE", (0, i + 1), (-1, i + 1), 0.7, INK) for i in t.bold_rows]
    # A left-aligned column that follows a right-aligned one needs air so the two do not touch
    commands += [("LEFTPADDING", (j, 0), (j, -1), 10) for j in range(1, len(t.aligns))
                 if t.aligns[j] == "l" and t.aligns[j - 1] == "r"]
    table.setStyle(TableStyle(commands))
    out: list[Any] = []
    if with_title:
        out.append(Paragraph(_p(t.title).upper(), st["h2"]))
    out.append(table)
    if t.note:
        out.append(Paragraph(_p(t.note), st["note"]))
    return out


def _split(left_fraction: float, gap: float = 16.0) -> tuple[float, float]:
    """Left and right content widths that, with the gap, fill the frame exactly."""
    left = FRAME_W * left_fraction
    return left, FRAME_W - left - gap


def _two_columns(left: list[Any], right: list[Any], left_w: float, right_w: float, gap: float = 16.0) -> Table:
    table = Table([[left, right]], colWidths=[left_w, right_w + gap], hAlign="LEFT")
    table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (0, 0), 0),
        ("LEFTPADDING", (1, 0), (1, 0), gap), ("RIGHTPADDING", (1, 0), (1, 0), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    return table


def _heading(number: int, title: str, st: dict[str, ParagraphStyle]) -> list[Any]:
    return [Paragraph(f"{number:02d}  |  {_p(title).upper()}", st["kicker"]),
            Paragraph(_p(title), st["h1"]),
            HRFlowable(width="100%", thickness=1.3, color=CRIMSON, spaceBefore=1, spaceAfter=7)]


def _shorten(text: str, limit: int) -> tuple[str, bool]:
    """Trim at a paragraph boundary (or a sentence boundary for one long paragraph)."""
    text = _block(text)
    if len(text) <= limit:
        return text, False
    kept: list[str] = []
    used = 0
    for para in re.split(r"\n\s*\n", text):
        if used + len(para) + 2 > limit:
            break
        kept.append(para)
        used += len(para) + 2
    if not kept:
        out = ""
        for sentence in re.split(r"(?<=[.!?])\s+", text):
            if len(out) + len(sentence) + 1 > limit:
                break
            out = (out + " " + sentence).strip()
        kept = [out or re.split(r"(?<=[.!?])\s+", text)[0]]
    return "\n\n".join(kept), True


def _section_block(m: _Model, key: str, st: dict[str, ParagraphStyle]) -> list[Any]:
    text, cut = _shorten(m.sections[key], _PDF_LIMITS[key])
    items = [Paragraph(_p(m.provenance[key]), st["prov"]), *_narrative_flowables(text, st)]
    if cut:
        items.append(Paragraph("Continued in the Markdown research memo.", st["note"]))
        m.pdf_notes.append(f"Section '{key}' was shortened to fit the page; the Markdown memo carries the full text.")
    return items


def _png_size(data: bytes) -> tuple[int, int] | None:
    if len(data) < 24 or data[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    width, height = struct.unpack(">II", data[16:24])
    return (width, height) if width and height else None


def _figure(m: _Model, data: bytes | None, title: str, st: dict[str, ParagraphStyle], max_w: float,
            max_h: float) -> list[Any]:
    size = _png_size(data) if data else None
    if not data or size is None:
        return []
    width = min(max_w, max_h * size[0] / size[1])
    image = Image(io.BytesIO(data), width=width, height=width * size[1] / size[0])
    image.hAlign = "CENTER"
    m.figure_count += 1  # numbered in order of appearance; a skipped chart leaves no gap
    return [Spacer(1, 4), image, Paragraph(_p(f"Figure {m.figure_count}. {title}"), st["caption"])]


def _stats_strip(m: _Model, st: dict[str, ParagraphStyle], width: float) -> Table:
    cells = []
    for index, (label, value, tone) in enumerate(m.headline):
        text = _p(value)
        text = f'<font color="{tone}">{text}</font>' if tone else text
        size_style = st["stat_value"]
        if index == len(m.headline) - 1:  # the model name is text, not a headline number
            size_style = ParagraphStyle("stat_small", parent=size_style, fontSize=11.5, leading=18)
        cells.append([Paragraph(_p(label).upper(), st["stat_label"]), Paragraph(text, size_style)])
    table = Table([cells], colWidths=[width * w for w in (0.24, 0.19, 0.17, 0.16, 0.24)])
    table.setStyle(TableStyle([
        ("LINEABOVE", (0, 0), (-1, 0), 1.6, CRIMSON), ("LINEBELOW", (0, 0), (-1, 0), 0.5, HAIRLINE),
        ("LINEAFTER", (0, 0), (-2, 0), 0.5, HAIRLINE), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 7), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]))
    return table


def _key_data_table(m: _Model, st: dict[str, ParagraphStyle], width: float) -> list[Any]:
    widths = [width * 0.48, width * 0.52]
    data: list[list[Any]] = []
    for k, v in m.key_data:
        text = _pdf_safe(_txt(v))
        # A plain string cell never wraps, so a number and its unit or % sign stay on one line
        fits = stringWidth(text, "Helvetica-Bold", 7.2) <= widths[1] - 11
        data.append([Paragraph(_p(k), st["cell"]), text if fits else Paragraph(f"<b>{_p(v)}</b>", st["cell_r"])])
    table = Table(data, colWidths=widths)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), CARD), ("BOX", (0, 0), (-1, -1), 0.5, HAIRLINE),
        ("LINEBELOW", (0, 0), (-1, -2), 0.3, HAIRLINE), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("FONTNAME", (1, 0), (1, -1), "Helvetica-Bold"), ("FONTSIZE", (1, 0), (1, -1), 7.2),
        ("LEADING", (1, 0), (1, -1), 9), ("TEXTCOLOR", (1, 0), (1, -1), INK), ("ALIGN", (1, 0), (1, -1), "RIGHT"),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    return [Paragraph("KEY DATA", st["h2"]), table]


def _banner(m: _Model, st: dict[str, ParagraphStyle], width: float) -> Table:
    color = _BADGE_HEX[m.badge_state]
    left = [Paragraph(f'<font color="{color}">{_p(m.badge_text)}</font>', st["badge"]),
            Paragraph(_p(_PROVENANCE), st["tiny"])]
    right = [Paragraph(f"{_p(m.truth_hash)}", st["mono"]),
             Paragraph(_p(f"Content digest {m.digest} | {m.verification.get('checks_run', 0)} checks run"),
                       st["tiny"])]
    table = Table([[left, right]], colWidths=[width * 0.58, width * 0.42])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), CARD), ("BOX", (0, 0), (-1, -1), 0.5, HAIRLINE),
        ("LINEBEFORE", (0, 0), (0, 0), 3, colors.HexColor(color)), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 0), (1, 0), "RIGHT"),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 9), ("RIGHTPADDING", (0, 0), (-1, -1), 9),
    ]))
    return table


# ---- pages ------------------------------------------------------------------ #
def _page_cover(m: _Model, st: dict[str, ParagraphStyle], figs: dict[str, bytes | None], cover_key: str | None) -> list[Any]:
    items: list[Any] = [
        Paragraph("INITIATION OF COVERAGE  |  " + _p(m.sector.upper() or "EQUITY RESEARCH"), st["kicker"]),
        Paragraph(_p(m.company), st["title"]),
        Paragraph(_p(f"{m.ticker}  |  {m.route_name}  |  Valuation date {m.valuation_date}"), st["subtitle"]),
        Spacer(1, 7), _stats_strip(m, st, FRAME_W), Spacer(1, 9),
    ]
    lw, rw = _split(0.64, 18.0)
    left = [Paragraph("EXECUTIVE THESIS", st["h2"]), *_section_block(m, "executive_thesis", st)]
    items.append(_two_columns(left, _key_data_table(m, st, rw), lw, rw, 18.0))
    if cover_key and figs.get(cover_key):
        title = (("Book equity and ROE, actual and forecast." if m.lender
                  else "Revenue and EBIT margin, actual and forecast.") if cover_key == "seam"
                 else ("Book equity to equity value (Excess Return bridge)." if m.lender
                       else "Enterprise value to equity value."))
        items += _figure(m, figs[cover_key], title, st, FRAME_W, 225)
    items += [Spacer(1, 7), _banner(m, st, FRAME_W)]
    return items


def _page_quality(m: _Model, st: dict[str, ParagraphStyle], figs: dict[str, bytes | None]) -> list[Any]:
    items = _heading(2, "Financial quality analysis", st) + _section_block(m, "financial_quality_analysis", st)
    items += _rl_table(m.tables["forensics"], FRAME_W, st)
    items += _figure(m, figs.get("allocation"), "Capital allocation of cumulative operating cash flow.",
                     st, FRAME_W, 200)
    alloc = m.tables.get("allocation")
    lw, rw = _split(0.5)
    left = _rl_table(alloc, lw, st) if alloc else []
    flag_items: list[Any] = [Paragraph("FORENSIC FLAGS", st["h2"])]
    if m.flags:
        flag_items += [Paragraph(_p(f), st["bullet"], bulletText="-") for f in m.flags[:6]]
    else:
        flag_items.append(Paragraph("No forensic flags were raised.", st["body"]))
    items += [Spacer(1, 3), _two_columns(left or [Spacer(1, 1)], flag_items, lw, rw)]
    return items


def _page_valuation(m: _Model, st: dict[str, ParagraphStyle], figs: dict[str, bytes | None],
                    waterfall_on_cover: bool) -> list[Any]:
    items = _heading(3, "Valuation framing", st) + _section_block(m, "valuation_framing", st)
    if not waterfall_on_cover:
        wf_cap = "Book equity to equity value (Excess Return bridge)." if m.lender else "Enterprise value to equity value."
        items += _figure(m, figs.get("waterfall"), wf_cap, st, FRAME_W, 238)
    lw, rw = _split(0.52)
    left = _rl_table(m.tables["bridge"], lw, st)
    right = _rl_table(m.tables["wacc"], rw, st) + [Spacer(1, 4)] + _rl_table(m.tables["shares"], rw, st)
    items += [Spacer(1, 3), _two_columns(left, right, lw, rw)]
    return items


def _page_drivers(m: _Model, st: dict[str, ParagraphStyle], figs: dict[str, bytes | None]) -> list[Any]:
    items = _heading(4, "Valuation drivers and cross-checks", st)
    items += _rl_table(m.tables["assumptions"], FRAME_W, st)
    lw, rw = _split(0.5)
    left: list[Any] = []
    for key in ("football", "curve"):
        if m.tables.get(key):
            left += _rl_table(m.tables[key], lw, st) + [Spacer(1, 4)]
    right: list[Any] = []
    if m.tables.get("triangulation"):
        right += _rl_table(m.tables["triangulation"], rw, st)
    if m.notes.get("triangulation"):
        right.append(Paragraph(_p(m.notes["triangulation"]), st["body"]))
    if left or right:
        items += [Spacer(1, 4), _two_columns(left or [Spacer(1, 1)], right or [Spacer(1, 1)], lw, rw)]
    if figs.get("sotp"):
        items += _figure(m, figs["sotp"], "Sum of the parts against current market cap.", st, FRAME_W, 190)
        items.append(Paragraph(_p(" ".join(m.sotp_summary)), st["note"]))
    return items


def _page_risks(m: _Model, st: dict[str, ParagraphStyle]) -> list[Any]:
    items = _heading(5, "Key risks and catalysts", st) + _section_block(m, "risks_and_governance", st)
    if m.tables.get("judgment"):
        t = m.tables["judgment"]
        capped = _Table(t.title, t.header, t.rows[:8], t.weights, t.aligns, t.tone_col,
                        note=f"Showing the top 8 of {len(t.rows)} drivers." if len(t.rows) > 8 else "")
        items += _rl_table(capped, FRAME_W, st)
    if m.tables.get("governance"):
        g = m.tables["governance"]
        note = g.note + (f" Showing the first 10 of {len(g.rows)}, failures first." if len(g.rows) > 10 else "")
        items += _rl_table(_Table(g.title, g.header, g.rows[:10], g.weights, g.aligns, g.tone_col, note=note),
                           FRAME_W, st)
    return items


def _sect(claim: dict) -> str:
    return _txt(claim.get("section")).replace("_", " ")


def _page_ledger(m: _Model, st: dict[str, ParagraphStyle]) -> list[Any]:
    ver, led = m.verification, m.ledger
    items = _heading(6, "Verification and evidence ledger", st)
    items += [_banner(m, st, FRAME_W), Spacer(1, 6)]
    ident = _Table("Report fingerprints", ["Item", "Value"], [
        ["Truth hash", m.truth_hash], ["Content digest", m.digest], ["Engine", "MANTIS"],
        ["Valuation date", m.valuation_date], ["Verification checks run", str(ver.get("checks_run", 0))],
        ["Text mode", m.mode_label],
    ], [2.0, 3.0], ["l", "l"])
    cited = _cited_pages(led)
    counts = _Table("Deterministic evidence ledger", ["Item", "Value"], [
        ["Source of text", "Locked TruthObject, written in Python"],
        ["Claims checked", str(_claims_checked(m))],
        ["Annual report pages cited", cited],
        ["TruthObject keys cited", str(len(led.get("truth_keys_cited") or []))],
    ], [2.0, 3.0], ["l", "l"], note=" ".join(m.narrative_issues[:1]))
    lw, rw = _split(0.5)
    items.append(_two_columns(_rl_table(ident, lw, st), _rl_table(counts, rw, st), lw, rw))
    if _claims_checked(m):
        # Extract rows are always shown; numeric claims fill the remaining slots
        shown = m.validated[:max(10 - len(m.ar_claims), 0)] + m.ar_claims
        rows = [[str(i), _sect(c).title(), _txt(c.get("claim")), _evidence_label(c.get("evidence_ref")),
                 _txt(c.get("reasoning"))] for i, c in enumerate(shown, 1)]
        note = (f"Showing {len(shown)} of {_claims_checked(m)} accepted claims; the Markdown memo lists all."
                if _claims_checked(m) > len(shown) else "")
        items += _rl_table(_Table("Accepted claims and reasoning", ["#", "Section", "Claim", "Evidence", "Reasoning"],
                                  rows, [0.3, 1.1, 2.9, 1.7, 2.2], ["l", "l", "l", "l", "l"], note=note), FRAME_W, st)
    if m.rejected and m.include_rejected:
        rows = [[str(i), _sect(c).title(), _txt(c.get("claim")),
                 _txt("; ".join(map(str, c.get("rejection_reasons") or [])))]
                for i, c in enumerate(m.rejected[:5], 1)]
        note = ("Rejected claims are excluded from every section of this report and are listed for audit only."
                + (f" Showing 5 of {len(m.rejected)}." if len(m.rejected) > 5 else ""))
        items += _rl_table(_Table("Rejected claims (not relied upon)", ["#", "Section", "Claim", "Rejection reasons"],
                                  rows, [0.3, 1.1, 3.2, 3.6], ["l", "l", "l", "l"], note=note), FRAME_W, st)
    problems = _verification_notes(m) + m.narrative_issues + m.pdf_notes
    if problems:
        items.append(Paragraph("VERIFICATION NOTES", st["h2"]))
        items += [Paragraph(_p(_txt(x)), st["bullet"], bulletText="-") for x in problems[:6]]
    items += [Spacer(1, 6), Paragraph(_p(_DISCLAIMER), st["tiny"])]
    return items


# ---- document ------------------------------------------------------------------ #
def _chrome(m: _Model):
    def draw(canvas: Any, doc: Any) -> None:
        canvas.saveState()
        canvas.setFillColor(PAPER)
        canvas.rect(0, 0, PAGE_W, PAGE_H, stroke=0, fill=1)
        canvas.setFillColor(CRIMSON)
        canvas.rect(0, PAGE_H - 5, PAGE_W, 5, stroke=0, fill=1)
        canvas.setFont("Helvetica-Bold", 6.6)
        canvas.drawString(MARGIN_X, PAGE_H - 27, "MANTIS RESEARCH  |  INITIATION OF COVERAGE")
        canvas.setFillColor(MUTED)
        canvas.setFont("Helvetica", 6.6)
        canvas.drawRightString(PAGE_W - MARGIN_X, PAGE_H - 27,
                               _pdf_safe(f"{m.company} ({m.ticker})  |  {m.valuation_date}"))
        canvas.setStrokeColor(HAIRLINE)
        canvas.setLineWidth(0.6)
        canvas.line(MARGIN_X, PAGE_H - 36, PAGE_W - MARGIN_X, PAGE_H - 36)
        canvas.line(MARGIN_X, 36, PAGE_W - MARGIN_X, 36)
        canvas.setFillColor(colors.HexColor(_BADGE_HEX[m.badge_state]))
        canvas.rect(MARGIN_X, 24.2, 4, 4, stroke=0, fill=1)
        canvas.setFillColor(INK)
        canvas.setFont("Helvetica-Bold", 6)
        canvas.drawString(MARGIN_X + 8, 24, _pdf_safe(m.badge_text))
        canvas.setFillColor(MUTED)
        canvas.setFont("Helvetica", 5.8)
        canvas.drawString(MARGIN_X, 15, _pdf_safe(CREDIT_LINE))
        canvas.setFont("Courier", 6.4)
        canvas.drawRightString(PAGE_W - MARGIN_X, 24,
                               f"MANTIS | {m.truth_hash} | Page {doc.page} of {TOTAL_PAGES}")
        canvas.restoreState()

    return draw


def _render_figures(truth_obj: Any, hist_df: Any, proj_df: Any, figures: dict | None, dpi: int) -> dict[str, bytes | None]:
    """Pre-rendered figures win; anything missing is rendered, and a failed chart is simply skipped."""
    out: dict[str, bytes | None] = {}
    given = figures or {}

    def has_rows(df: Any) -> bool:
        try:
            return df is not None and len(df) > 0
        except TypeError:
            return False

    jobs = {
        "seam": (lambda: render_hist_forecast_seam_png(
            hist_df, proj_df, company_name=_txt(_sec(truth_obj, "company_meta").get("name")), dpi=dpi)
                 if has_rows(hist_df) or has_rows(proj_df) else None),
        "waterfall": lambda: _render_bridge_waterfall_png(truth_obj, dpi=dpi),
        "allocation": lambda: render_capital_allocation_png(truth_obj, dpi=dpi),
        "sotp": lambda: render_sotp_stack_png(truth_obj, dpi=dpi),
    }
    for key, job in jobs.items():
        # A caller may suppress the waterfall with None but cannot swap in the old bundled chart
        if key in given and given[key] is not None:
            out[key] = given[key]
            continue
        try:
            out[key] = job()
        except Exception:  # a chart must never stop the report
            out[key] = None
    return out


def build_research_report_pdf(truth_obj: TruthObject, narrative: dict | None = None, *,
                              verification: dict | None = None, hist_df: Any = None, proj_df: Any = None,
                              figures: dict[str, bytes | None] | None = None,
                              output_path: str | os.PathLike[str] | None = None, dpi: int = 200,
                              include_rejected_claims: bool = True) -> bytes:
    """Compile the 6-page Initiation of Coverage PDF and return its bytes.

    Args:
        truth_obj: the locked TruthObject.
        narrative: the verified narrative dict (see module docstring); ``None`` uses deterministic text.
        verification: result of ``verify_report_accuracy``; recomputed when missing or stamped for
            another run.
        hist_df, proj_df: historical and projected frames for the revenue and margin chart (columns
            ``year``, ``revenue``, ``ebit_margin``).  The chart is skipped when both are absent.
        figures: optional pre-rendered PNG bytes keyed ``seam``, ``waterfall``, ``allocation`` and
            ``sotp``; a key set to ``None`` suppresses that figure.
        output_path: also write the PDF to this path.
        dpi: render resolution for figures made here.
        include_rejected_claims: list rejected claims in the ledger (audit only).
    """
    m = _build_model(truth_obj, narrative, verification, include_rejected_claims)
    st = _styles()
    figs = _render_figures(truth_obj, hist_df, proj_df, figures, dpi)
    cover_key = "seam" if figs.get("seam") else ("waterfall" if figs.get("waterfall") else None)

    pages = [
        _page_cover(m, st, figs, cover_key),
        _page_quality(m, st, figs),
        _page_valuation(m, st, figs, waterfall_on_cover=cover_key == "waterfall"),
        _page_drivers(m, st, figs),
        _page_risks(m, st),
        _page_ledger(m, st),
    ]
    story: list[Any] = []
    for index, items in enumerate(pages):
        story.append(KeepInFrame(FRAME_W, FRAME_H - 3, items, mode="shrink", hAlign="LEFT"))
        if index < len(pages) - 1:
            story.append(PageBreak())

    buffer = io.BytesIO()
    doc = BaseDocTemplate(
        buffer, pagesize=A4, leftMargin=MARGIN_X, rightMargin=MARGIN_X, topMargin=MARGIN_TOP,
        bottomMargin=MARGIN_BOTTOM, invariant=1,
        title=_pdf_safe(f"{m.company} ({m.ticker}): Initiation of Coverage"),
        author="Dinu Denny Culas", creator="MANTIS pdf_research_report",
        subject=_pdf_safe(f"Truth hash {m.truth_hash} | valuation date {m.valuation_date}"),
        keywords=f"MANTIS, {m.truth_hash}, {m.ticker}")
    frame = Frame(MARGIN_X, MARGIN_BOTTOM, FRAME_W, FRAME_H, leftPadding=0, rightPadding=0, topPadding=0,
                  bottomPadding=0, id="body")
    doc.addPageTemplates([PageTemplate(id="research", frames=[frame], onPage=_chrome(m))])
    doc.build(story)
    if doc.page != TOTAL_PAGES:
        raise RuntimeError(f"Research report must have {TOTAL_PAGES} pages, built {doc.page}.")
    data = buffer.getvalue()
    if output_path is not None:
        with open(output_path, "wb") as handle:
            handle.write(data)
    return data


# --------------------------------------------------------------------------- #
# Markdown renderer
# --------------------------------------------------------------------------- #
def _md_cell(value: Any) -> str:
    return _txt(value).replace("|", "\\|")


def _md_table(t: _Table | None, *, heading: str | None = None, level: int = 3) -> list[str]:
    if t is None or not t.rows:
        return []
    lines = [f"{'#' * level} {heading or t.title}", ""]
    lines.append("| " + " | ".join(_md_cell(h) for h in t.header) + " |")
    lines.append("|" + "|".join("---:" if a == "r" else ":---" for a in t.aligns) + "|")
    for i, row in enumerate(t.rows):
        cells = [_md_cell(c) for c in row]
        if i in t.bold_rows:
            cells = [f"**{c}**" if c else c for c in cells]
        lines.append("| " + " | ".join(cells) + " |")
    if t.note:
        lines += ["", f"*{_txt(t.note)}*"]
    lines.append("")
    return lines


def _md_narrative(text: str) -> list[str]:
    cleaned = re.sub(r"^#{1,6}\s*", "", _block(text), flags=re.MULTILINE)
    return [cleaned, ""]


def build_research_report_md(truth_obj: TruthObject, narrative: dict | None = None, *,
                             verification: dict | None = None,
                             output_path: str | os.PathLike[str] | None = None,
                             include_rejected_claims: bool = True) -> str:
    """Compile the Markdown research memo; it carries the same numbers, hash, badge and ledger as the PDF."""
    m = _build_model(truth_obj, narrative, verification, include_rejected_claims)
    ver, led = m.verification, m.ledger
    out: list[str] = [
        f"# {_txt(m.company)} ({_txt(m.ticker)}): Initiation of Coverage", "",
        f"**MANTIS Research Memo** | {_txt(m.sector) or 'Equity research'} | {_txt(m.route_name)} "
        f"| Valuation date {m.valuation_date}", "",
        f"**Verification:** {m.badge_text}  ", f"**Truth hash:** `{m.truth_hash}`  ",
        f"**Content digest:** `{m.digest}`  ",
        f"**Text mode:** {m.mode_label}", "",
    ]

    out += ["## Headline", "", "| Measure | Value |", "|:---|---:|"]
    out += [f"| {_md_cell(k)} | {_md_cell(v)} |" for k, v, _ in m.headline]
    out += [""]
    out += ["### Key data", "", "| Item | Value |", "|:---|---:|"]
    out += [f"| {_md_cell(k)} | {_md_cell(v)} |" for k, v in m.key_data]
    out += [""]

    out += ["## 1. Executive thesis", "", f"*{m.provenance['executive_thesis']}*", ""]
    out += _md_narrative(m.sections["executive_thesis"])

    out += ["## 2. Financial quality analysis", "", f"*{m.provenance['financial_quality_analysis']}*", ""]
    out += _md_narrative(m.sections["financial_quality_analysis"])
    out += _md_table(m.tables["forensics"]) + _md_table(m.tables["allocation"])
    out += ["### Forensic flags", ""]
    out += [f"- {f}" for f in m.flags] if m.flags else ["No forensic flags were raised."]
    out += [""]

    out += ["## 3. Valuation framing", "", f"*{m.provenance['valuation_framing']}*", ""]
    out += _md_narrative(m.sections["valuation_framing"])
    out += _md_table(m.tables["bridge"]) + _md_table(m.tables["wacc"]) + _md_table(m.tables["shares"])

    out += ["## 4. Valuation drivers and cross-checks", ""]
    out += _md_table(m.tables["assumptions"]) + _md_table(m.tables["football"]) + _md_table(m.tables["curve"])
    out += _md_table(m.tables["triangulation"])
    if m.notes.get("triangulation"):
        out += [_txt(m.notes["triangulation"]), ""]
    out += _md_table(m.tables["sotp"])
    if m.sotp_summary:
        out += [" ".join(m.sotp_summary), ""]

    out += ["## 5. Key risks and catalysts", "", f"*{m.provenance['risks_and_governance']}*", ""]
    out += _md_narrative(m.sections["risks_and_governance"])
    out += _md_table(m.tables["judgment"]) + _md_table(m.tables["governance"])

    out += ["## 6. Verification and evidence ledger", "",
            f"**{m.badge_text}** | {ver.get('checks_run', 0)} checks run | truth hash `{m.truth_hash}`", "",
            "| Ledger item | Value |", "|:---|---:|",
            f"| Claims checked | {_claims_checked(m)} |",
            f"| Annual report pages cited | {_md_cell(_cited_pages(led))} |",
            f"| TruthObject keys cited | {_md_cell(', '.join(_evidence_label(x) for x in led.get('truth_keys_cited') or []) or 'none')} |",
            ""]
    if _claims_checked(m):
        out += ["### Accepted claims and reasoning", "", "| # | Section | Claim | Evidence | Reasoning |",
                "|---:|:---|:---|:---|:---|"]
        for i, c in enumerate(m.validated + m.ar_claims, 1):
            ref = _evidence_label(c.get("evidence_ref"))
            out.append(f"| {i} | {_md_cell(_sect(c).title())} | {_md_cell(c.get('claim'))} | "
                       f"{_md_cell(ref)} | {_md_cell(c.get('reasoning'))} |")
        out.append("")
    if m.rejected and m.include_rejected:
        out += ["### Rejected claims (not relied upon)", "",
                "*Rejected claims are excluded from every section of this memo and are listed for audit only.*", "",
                "| # | Section | Claim | Rejection reasons |", "|---:|:---|:---|:---|"]
        for i, c in enumerate(m.rejected, 1):
            out.append(f"| {i} | {_md_cell(_sect(c).title())} | {_md_cell(c.get('claim'))} | "
                       f"{_md_cell('; '.join(map(str, c.get('rejection_reasons') or [])))} |")
        out.append("")
    problems = _verification_notes(m) + m.narrative_issues
    if problems:
        out += ["### Verification notes", ""] + [f"- {_txt(x)}" for x in problems] + [""]
    out += ["---", "", f"{CREDIT_LINE}  ", f"MANTIS | {m.truth_hash}  ", _DISCLAIMER, ""]

    text = _punct("\n".join(out))
    if output_path is not None:
        with open(output_path, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(text)
    return text
