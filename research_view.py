"""research_view.py
=================
MANTIS, engineered by Dinu Denny Culas.

Equity Research Tool (Obsidian, Emerald) Initiation of Coverage workspace.  Turns one locked
``TruthObject`` and an optional read-only narrative dict into a printed-note style page.

Design direction
    Product    An initiation note for one Indian equity, where every number traces to a locked
               valuation and every sentence says where it came from.
    Character  exact, composed, printed.
    World      a sell-side research note on warm paper: serif headlines, hairline rules, a
               narrow margin column for footnotes.
    Moments    1. The cover: one large intrinsic value against the market price.
               2. The football field, the largest exhibit, drawn once and drawn with care.
    Signature  The evidence margin.  Beside every section sits a column that lists each claim
               with the locked data key behind it and the value that key holds right now.

Rules kept here
    * Read only.  Nothing is written back to the TruthObject or to ui_theme.
    * Numbers come from the TruthObject.  This module only formats them.
    * AI text is escaped before it reaches HTML and is never shown if its hash is stale.
    * Rejected claims never appear in the note body, only in the evidence appendix.
"""
from __future__ import annotations

import csv
import datetime as dt
import html
import io
import math
import re
from dataclasses import dataclass
from typing import Any

import plotly.graph_objects as go
import streamlit as st

import ui_theme as ut
from truth_object import (
    CASH_CONVERSION_FLOOR,
    CONTINGENT_REVIEW_PCT,
    DIVIDEND_COVERAGE_LIMIT_PCT,
    RECEIVABLES_SPREAD_LIMIT,
    RPT_REVIEW_PCT,
    TV_SHARE_HIGH_PCT,
    TruthObject,
    serialize_truth_snapshot,
    verify_report_accuracy,
)

__all__ = ["render_research_view"]

MODE = "research"
NA = "n/a"

# --------------------------------------------------------------------------- #
# Section registry
# --------------------------------------------------------------------------- #
_SECTIONS: tuple[tuple[str, str, str, str, str], ...] = (
    ("executive_thesis", "r-thesis", "Executive thesis",
     "What the valuation says and what it rests on", "Thesis"),
    ("financial_quality_analysis", "r-quality", "Financial quality analysis",
     "Cash conversion, capital allocation and model audit", "Financial quality"),
    ("valuation_framing", "r-valuation", "Valuation framing",
     "Where the value comes from, and how it compares with other benchmarks", "Valuation"),
    ("key_risks_and_catalysts", "r-risks", "Key risks and catalysts",
     "The drivers an analyst should confirm before relying on the price", "Risks"),
)
_KEYS = tuple(s[0] for s in _SECTIONS)

_MODEL_LABELS = {
    "fcff": "free cash flow to firm DCF",
    "excess_return": "excess return model",
    "normalized_fcff": "normalized FCFF DCF",
    "convergence_fcff": "margin convergence DCF",
}

# Leaves that hold decimal rates (0.125 means 12.5%)
_DECIMAL_LEAVES = frozenset({
    "wacc", "cost_of_equity", "terminal_roic", "reverse_dcf_implied_growth", "initial_rev_growth",
    "terminal_growth", "target_ebit_margin", "terminal_roe", "initial_roe", "india_10y_gsec",
    "sovereign_default_spread", "mature_market_erp", "india_crp", "initial_tax_rate",
    "marginal_tax_rate", "pretax_cost_of_debt", "weight_debt", "weight_equity",
    "initial_payout_ratio", "terminal_roe_spread",
})
_ACRONYMS = {"ev": "EV", "roic": "ROIC", "roe": "ROE", "ebit": "EBIT", "ebitda": "EBITDA",
             "fcff": "FCFF", "pat": "PAT", "cfo": "CFO", "rpt": "RPT", "nci": "NCI", "dcf": "DCF",
             "tv": "TV", "ttm": "TTM", "esop": "ESOP", "wacc": "WACC", "sotp": "SOTP"}
_DROP_TOKENS = {"pct", "cr", "bps"}


# --------------------------------------------------------------------------- #
# Formatting helpers (formatting only, never new arithmetic)
# --------------------------------------------------------------------------- #
def _num(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _plain(value: Any) -> str:
    return "" if value is None else str(value).replace("\u2014", "-")


def _esc(value: Any) -> str:
    # The dollar sign is escaped so Streamlit never treats a stray pair as LaTeX
    return html.escape(_plain(value)).replace("$", "&#36;")


def _inr(value: Any, digits: int = 2) -> str:
    n = _num(value)
    return NA if n is None else f"INR {n:,.{digits}f}"


def _cr(value: Any) -> str:
    n = _num(value)
    return NA if n is None else f"INR {n:,.0f} Cr"


def _pp(value: Any, digits: int = 1) -> str:
    """Percent points, such as 12.5 for 12.5%."""
    n = _num(value)
    return NA if n is None else f"{n:.{digits}f}%"


def _rate(value: Any, digits: int = 2) -> str:
    """Decimal rate, such as 0.125 for 12.5%."""
    n = _num(value)
    return NA if n is None else f"{n * 100.0:.{digits}f}%"


def _mult(value: Any, digits: int = 2) -> str:
    n = _num(value)
    return NA if n is None else f"{n:.{digits}f}x"


def _date(value: Any) -> str:
    try:
        return dt.date.fromisoformat(str(value)[:10]).strftime("%d %b %Y")
    except ValueError:
        return _plain(value) or NA


def _pretty(key: str) -> str:
    tokens = [t for t in str(key).split("_") if t and t not in _DROP_TOKENS]
    words = [_ACRONYMS.get(t, t) for t in tokens]
    text = " ".join(words)
    return (text[:1].upper() + text[1:]) if text else str(key)


def _fmt_leaf(path: str, value: Any) -> str:
    """Show a value from the locked data in the unit its key name implies."""
    if value is None:
        return NA
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, str):
        return _plain(value) or NA
    if isinstance(value, (dict, list, tuple)):
        return f"{len(value)} items"
    n = _num(value)
    if n is None:
        return NA
    leaf = path.rsplit(".", 1)[-1]
    if "capital_allocation_scorecard" in path or leaf.endswith("_pct"):
        return f"{n:.1f}%"
    if leaf.endswith("_bps"):
        return f"{n:+,.0f} bps"
    if leaf.endswith("_cr") or ".capital_allocation_amounts_cr." in path:
        return f"INR {n:,.0f} Cr"
    if leaf.endswith("_months"):
        return f"{n:.1f} months"
    if "price" in leaf:
        return f"INR {n:,.2f}"
    if leaf in _DECIMAL_LEAVES:
        return f"{n * 100.0:.2f}%"
    if leaf.startswith(("cfo_to_", "ev_to_")) or leaf.endswith("_ratio"):
        return f"{n:.2f}x"
    if float(n).is_integer():
        return f"{int(n):,}"
    return f"{n:,.2f}"


def _resolve(data: Any, path: str) -> tuple[bool, Any]:
    node = data
    for part in path.split("."):
        if isinstance(node, dict) and part in node:
            node = node[part]
        elif isinstance(node, list) and part.isdigit() and int(part) < len(node):
            node = node[int(part)]
        else:
            return False, None
    return True, node


def _paragraphs(text: Any) -> list[str]:
    blocks = re.split(r"\n\s*\n", _plain(text).strip())
    return [" ".join(b.split()) for b in blocks if b.strip()]


def _section_key(raw: Any) -> str | None:
    s = re.sub(r"[^a-z0-9]+", "_", _plain(raw).lower()).strip("_")
    if not s:
        return None
    for key in _KEYS:
        if s == key or key.startswith(s) or s.startswith(key):
            return key
    return None


def _confidence_text(value: Any) -> str:
    if isinstance(value, dict):
        for key in ("label", "grade", "level", "rating", "score"):
            if value.get(key) is not None:
                return _plain(value[key])
        return NA
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        n = _num(value)
        return NA if n is None else f"{n:,.2f}".rstrip("0").rstrip(".")
    return _plain(value) or NA


def _safe_url(url: Any) -> str:
    text = _plain(url).strip()
    return text if text.startswith(("https://", "http://")) else ""


def _csv_safe(value: Any) -> str:
    text = _plain(value)
    return "'" + text if text[:1] in ("=", "+", "-", "@") else text


# --------------------------------------------------------------------------- #
# Narrative intake
# --------------------------------------------------------------------------- #
@dataclass
class _Narr:
    mode: str
    model: str
    banner: str
    sections: dict[str, str]
    validated: list[dict]
    rejected: list[dict]
    ledger: dict


def _prepare_narrative(truth: TruthObject, narrative: Any) -> tuple[_Narr | None, str]:
    """Return the usable narrative and a notice.  A narrative written for another valuation is dropped."""
    if not isinstance(narrative, dict):
        return None, ""
    written_for = _plain(narrative.get("truth_hash"))
    if written_for != truth.truth_hash:
        return None, (f"The supplied narrative was written for {written_for or 'an unknown valuation'}, "
                      f"not for {truth.truth_hash}. It is hidden and the note is assembled from the locked data.")
    raw_sections = narrative.get("sections")
    sections = {k: _plain(raw_sections.get(k)).strip() for k in _KEYS} if isinstance(raw_sections, dict) \
        else dict.fromkeys(_KEYS, "")
    as_dicts = lambda items: [i for i in items if isinstance(i, dict)] if isinstance(items, (list, tuple)) else []
    ledger = narrative.get("ai_ledger") if isinstance(narrative.get("ai_ledger"), dict) else {}
    return _Narr(
        mode=_plain(narrative.get("mode")) or "deterministic_fallback",
        model=_plain(narrative.get("model_used")),
        banner=_plain(narrative.get("ai_role_banner")).strip(),
        sections=sections,
        validated=as_dicts(narrative.get("validated_claims")),
        rejected=as_dicts(narrative.get("rejected_claims")),
        ledger=ledger,
    ), ""


# --------------------------------------------------------------------------- #
# Evidence resolution
# --------------------------------------------------------------------------- #
def _evidence(view: "_View", ref: Any) -> list[dict]:
    """One entry per atomic reference: where it points and what it holds now."""
    if isinstance(ref, (list, tuple)):
        parts = [str(x) for x in ref]
    else:
        parts = re.split(r"[;,]\s*", _plain(ref))
    out: list[dict] = []
    for part in parts:
        item = part.strip()
        if not item:
            continue
        if item in view.keys:
            _found, value = _resolve(view.d, item)
            out.append({"kind": "truth", "label": item, "shown": _fmt_leaf(item, value)})
        elif item in view.ar:
            out.append({"kind": "ar", "label": f"Annual report, {item}", "shown": ""})
        else:
            out.append({"kind": "unresolved", "label": item, "shown": "not found in the locked data"})
    if not out:
        out.append({"kind": "unresolved", "label": "No reference", "shown": "the claim carries no evidence"})
    return out


def _chips(evidence: list[dict]) -> str:
    return "".join(
        f'<div class="r-ref{" r-bad" if e["kind"] == "unresolved" else ""}"><b>{_esc(e["label"])}</b>'
        f'{(" " + _esc(e["shown"])) if e["shown"] else ""}</div>' for e in evidence)


# --------------------------------------------------------------------------- #
# Deterministic prose, built only from the locked data
# --------------------------------------------------------------------------- #
def _sentences(*parts: str) -> str:
    return " ".join(p.strip() for p in parts if p and p.strip())


def _det_sections(d: dict) -> dict[str, tuple[list[str], list[tuple[str, str]]]]:
    val, br, meta = d["valuation"], d["bridge"], d["company_meta"]
    fx, gov, sb = d["forensics"], d["governance"], d["share_bridge"]
    lender = val.get("model_type") == "excess_return"
    name = _plain(meta.get("name") or meta.get("ticker") or "The company")
    model = _MODEL_LABELS.get(val.get("model_type"), _plain(val.get("model_type")).replace("_", " "))

    # Executive thesis
    price, mkt, up = _num(val.get("intrinsic_price")), _num(br.get("current_price")), _num(val.get("upside_to_market_pct"))
    s1 = f"{name} is valued at {_inr(price)} per share on the {model}"
    if mkt is not None and up is not None:
        s1 += f", {abs(up):.1f}% {'above' if up >= 0 else 'below'} the market price of {_inr(mkt)}"
    s1 += "."
    s2 = f"The 12 month accreted value is {_inr(val.get('accreted_12m_price'))}." \
        if _num(val.get("accreted_12m_price")) is not None else ""
    s3 = f"The probability weighted value is {_inr(val.get('prob_weighted_price'))}." \
        if _num(val.get("prob_weighted_price")) is not None else ""
    rate_label, roic_label = ("cost of equity", "terminal ROE") if lender else ("WACC", "terminal ROIC")
    t1 = f"The discount rate is a {rate_label} of {_rate(val.get('cost_of_equity') if lender else val.get('wacc'))}, " \
         f"and the {roic_label} is {_rate(val.get('terminal_roic'))}."
    tv = _num(val.get("tv_share_pct"))
    t2 = ""
    if tv is not None:
        t2 = f"Terminal value carries {tv:.1f}% of enterprise value."
        if tv > TV_SHARE_HIGH_PCT:
            t2 += f" That is above the {TV_SHARE_HIGH_PCT:.0f}% review line, so the terminal assumptions drive the answer."
    u1 = f"Model confidence is {_confidence_text(val.get('dcf_confidence'))}." \
        if val.get("dcf_confidence") is not None else ""
    u2 = f"At the market price, the reverse DCF implies revenue growth of {_rate(val.get('reverse_dcf_implied_growth'))} a year." \
        if _num(val.get("reverse_dcf_implied_growth")) is not None else ""
    thesis = ([_sentences(s1, s2, s3), _sentences(t1, t2), _sentences(u1, u2)],
              [("Intrinsic value per share", "valuation.intrinsic_price"),
               ("Market price", "bridge.current_price"),
               ("Upside to market", "valuation.upside_to_market_pct"),
               ("12 month accreted value", "valuation.accreted_12m_price"),
               ("Probability weighted value", "valuation.prob_weighted_price"),
               ("Cost of equity" if lender else "WACC", "valuation.cost_of_equity" if lender else "valuation.wacc"),
               ("Terminal return on capital", "valuation.terminal_roic"),
               ("Terminal value share of EV", "valuation.tv_share_pct"),
               ("Reverse DCF implied growth", "valuation.reverse_dcf_implied_growth")])

    # Financial quality
    score = fx.get("capital_allocation_scorecard") or {}
    basis = fx.get("capital_allocation_basis")
    if not fx.get("applicable", True):
        q1 = _plain(fx.get("applicability_note")) or \
            "Cash flow forensics are not applied to lenders, because loan book movement drives operating cash flow."
        q2 = ""
    else:
        years = fx.get("cfo_to_pat_years") or []
        to_pat, to_ebitda = _num(fx.get("cfo_to_pat_5y")), _num(fx.get("cfo_to_ebitda_5y"))
        if to_pat is not None:
            q1 = f"Across {len(years)} years, cumulative operating cash flow was {to_pat:.2f}x PAT"
            q1 += f" and {to_ebitda:.2f}x EBITDA." if to_ebitda is not None else "."
            q1 += f" The screening floor is {CASH_CONVERSION_FLOOR:.2f}x."
        else:
            q1 = "Cash conversion could not be assessed from the reported history."
        q2 = ""
        if basis and basis != "unavailable":
            base_label = "operating cash flow" if basis == "share_of_cfo" else "total uses of cash"
            q2 = (f"As a share of {base_label}, capex took {_pp(score.get('CapEx'))}, dividends and buybacks "
                  f"{_pp(score.get('Dividends/Buybacks'))}, debt paydown {_pp(score.get('Debt Paydown'))} "
                  f"and cash built {_pp(score.get('Cash Built'))}.")
    flags = fx.get("flags") or []
    q3 = (f"The forensic screen raised {len(flags)} flag{'s' if len(flags) != 1 else ''}. "
          + " ".join(_plain(f) for f in flags)) if fx.get("applicable", True) and flags \
        else ("The forensic screen raised no flags." if fx.get("applicable", True) else "")
    q4 = (f"The model audit passed {gov.get('passed', 0)} of {gov.get('total', 0)} checks, "
          f"with {gov.get('warned', 0)} warnings and {gov.get('failed', 0)} failures.")
    quality = ([p for p in (_sentences(q1, q2), q3, q4) if p],
               [("Cash conversion, CFO to PAT", "forensics.cfo_to_pat_5y"),
                ("Cash conversion, CFO to EBITDA", "forensics.cfo_to_ebitda_5y"),
                ("Capex share", "forensics.capital_allocation_scorecard.CapEx"),
                ("Cash built share", "forensics.capital_allocation_scorecard.Cash Built"),
                ("Model audit result", "governance.status")])

    # Valuation framing
    if lender:
        v1 = (f"The excess return model starts from book equity of {_cr(br.get('book_value_equity_cr'))}, "
              f"adds the present value of excess returns, {_cr(br.get('pv_excess_returns_cr'))}, and of terminal "
              f"excess returns, {_cr(br.get('pv_terminal_excess_return_cr'))}. Equity value is "
              f"{_cr(br.get('equity_value_cr'))}.")
        v_refs = [("Book value of equity", "bridge.book_value_equity_cr"),
                  ("PV of excess returns", "bridge.pv_excess_returns_cr"),
                  ("Equity value", "bridge.equity_value_cr")]
    else:
        shares = _num(sb.get("fully_diluted_shares_cr"))
        share_text = NA if shares is None else f"{shares:,.2f}"
        v1 = (f"Enterprise value is {_cr(val.get('enterprise_value_cr'))}, with {_pp(val.get('tv_share_pct'))} in terminal "
              f"value. After debt, leases, minority interest and other claims, and adding cash and investments, equity "
              f"value is {_cr(br.get('equity_value_cr'))}, or {_inr(price)} per share over {share_text} Cr "
              f"fully diluted shares.")
        v_refs = [("Enterprise value", "valuation.enterprise_value_cr"),
                  ("Terminal value share of EV", "valuation.tv_share_pct"),
                  ("Equity value", "bridge.equity_value_cr"),
                  ("Fully diluted shares", "share_bridge.fully_diluted_shares_cr")]
    v2 = _plain(d["triangulation"].get("message"))
    v3a = f"Macro inputs are as of {_plain(val.get('macro_as_of'))}" if val.get("macro_as_of") else ""
    v3a += f" from {_plain(val.get('macro_source'))}." if v3a and val.get("macro_source") else ("." if v3a else "")
    shock_bps = _num(val.get("ttm_shock_bps"))
    v3b = (f"A trailing margin shift of {shock_bps:+,.0f} bps switched the TTM anchor on."
           if val.get("ttm_shock_auto_triggered") and shock_bps is not None else "")
    v3c = f"The equity value is rolled forward from {_date(val.get('roll_forward_anchor_date'))}." \
        if val.get("roll_forward_anchor_date") else ""
    valuation = ([p for p in (v1, v2, _sentences(v3a, v3b, v3c)) if p],
                 v_refs + [("Largest gap to a benchmark", "triangulation.max_gap_pct"),
                           ("Macro data date", "valuation.macro_as_of")])

    # Risks and catalysts
    matrix = d["judgment_matrix"]
    high = [r for r in matrix if r.get("chance_to_change") == "HIGH"]
    if not matrix:
        r1 = "No judgment drivers were listed for this valuation."
    elif high:
        r1 = (f"{len(high)} of {len(matrix)} judgment drivers are rated high for change: "
              + ", ".join(_plain(r["item"]) for r in high) + ".")
    else:
        r1 = f"None of the {len(matrix)} judgment drivers is rated high for change."
    r2 = " ".join(f"{_plain(r['item'])} is set at {_plain(r['current_value'])}. {_plain(r['why_it_may_change'])}"
                  for r in matrix[:3])
    drift = d["assumptions_snapshot"].get("caller_mismatches") or []
    r3 = ("The supplied assumptions differ from those the engine used for " + ", ".join(_pretty(k).lower() for k in drift) + "."
          if drift else "")
    r4 = "The locked data holds no dated catalysts, so none are listed here."
    risks = ([p for p in (r1, r2, _sentences(r3, r4)) if p],
             [("Top priority driver", "judgment_matrix.0.item"),
              ("Its chance to change", "judgment_matrix.0.chance_to_change"),
              ("Model audit failures", "governance.failed"),
              ("Assumption drift", "assumptions_snapshot.caller_mismatches")])
    return dict(zip(_KEYS, (thesis, quality, valuation, risks)))


# --------------------------------------------------------------------------- #
# View context
# --------------------------------------------------------------------------- #
@dataclass
class _View:
    truth: TruthObject
    d: dict
    keys: set
    ar: set
    narr: _Narr | None
    notice: str
    dets: dict
    check: dict

    def content(self, key: str) -> tuple[list[str], list[tuple[str, list[dict]]], str]:
        text = self.narr.sections.get(key, "") if self.narr else ""
        if text:
            claims = [c for c in self.narr.validated if _section_key(c.get("section")) == key]
            notes = [(_plain(c.get("claim")), _evidence(self, c.get("evidence_ref"))) for c in claims]
            source = "Assembled by rule from the locked valuation and filing extracts."
            return _paragraphs(text), notes, source
        paras, refs = self.dets[key]
        return paras, [(label, _evidence(self, ref)) for label, ref in refs], \
            "Assembled by rule from the locked valuation."


def _verify(truth: TruthObject, narr: _Narr | None) -> dict:
    try:
        return verify_report_accuracy(truth, narr.validated if narr else None, narr.rejected if narr else None)
    except Exception as exc:  # the gate must never take the page down
        return {"verified": False, "badge": "VERIFICATION FAILED", "truth_hash": truth.truth_hash,
                "checks_run": 0, "errors": [f"Verification could not run: {exc}"], "warnings": []}


def _build_view(truth: TruthObject, narrative: Any) -> _View:
    d = truth.to_dict()
    narr, notice = _prepare_narrative(truth, narrative)
    return _View(truth=truth, d=d, keys=truth.valid_metric_keys(), ar=set(d["ar_citations_available"]),
                 narr=narr, notice=notice, dets=_det_sections(d), check=_verify(truth, narr))


# --------------------------------------------------------------------------- #
# CSS
# --------------------------------------------------------------------------- #
_CSS = """
.r-anchor { display: block; position: relative; top: -64px; visibility: hidden; height: 0; }
.r-mast { display: flex; justify-content: space-between; align-items: baseline; gap: 16px; flex-wrap: wrap;
  padding-bottom: 12px; border-bottom: 1px solid var(--ink); font: 400 .8125rem/1.4 var(--sans); color: var(--muted); }
.r-brand { font: 600 1.125rem/1.2 var(--head); color: var(--ink); }
.r-cover { display: grid; grid-template-columns: minmax(0, 1fr) 380px; gap: 48px; padding: 48px 0 40px;
  border-bottom: 1px solid var(--line); }
.stApp .r-title { margin: 0; padding: 0; font: 500 3.5rem/1.05 var(--head); letter-spacing: -.02em; color: var(--ink); }
.r-sub { margin-top: 16px; font: 400 .9375rem/1.4 var(--sans); color: var(--muted); }
.r-sep { display: inline-block; width: 1px; height: 12px; margin: 0 12px; background: var(--line); vertical-align: -1px; }
.stApp .r-deck { margin: 24px 0 0; max-width: 36rem; font: 400 1.375rem/1.45 var(--head); color: var(--ink); }
.r-lead { display: flex; align-items: flex-end; gap: 24px; flex-wrap: wrap; margin-top: 40px; }
.r-lead-num { font: 500 4rem/1 var(--head); letter-spacing: -.02em; color: var(--ink); font-variant-numeric: tabular-nums; }
.r-cur { margin-right: 12px; font: 400 1.25rem/1 var(--sans); letter-spacing: 0; color: var(--muted); }
.r-lead-meta { padding-bottom: 4px; font: 400 .875rem/1.5 var(--sans); color: var(--muted); }
.r-lead-meta .m-up, .r-lead-meta .m-down { font: 500 .875rem/1.5 var(--mono); }
.r-keydata { align-self: start; padding: 20px 24px; background: var(--surface); border: 1px solid var(--line); border-radius: 18px; }
.r-keydata .r-kd-title { margin-bottom: 8px; font: 600 1.0625rem/1.3 var(--head); color: var(--ink); }
.r-kd { display: flex; justify-content: space-between; align-items: baseline; gap: 16px; min-height: 36px;
  padding: 8px 0; border-bottom: 1px solid var(--line); }
.r-kd:last-child { border-bottom: 0; }
.r-kd span { font: 400 .8125rem/1.4 var(--sans); color: var(--muted); }
.r-kd b { font: 500 .8125rem/1.4 var(--mono); color: var(--ink); text-align: right; overflow-wrap: anywhere; }
.r-kd a { color: var(--accent); text-decoration: underline; text-underline-offset: 3px; font: 500 .875rem/1.4 var(--sans); }
.r-seal { display: flex; align-items: center; gap: 12px 24px; flex-wrap: wrap; padding: 16px 0; border-bottom: 1px solid var(--line);
  font: 400 .8125rem/1.5 var(--sans); color: var(--muted); }
.r-seal strong { font: 600 .8125rem/1.5 var(--sans); color: var(--ink); }
.r-seal code, .r-seal .r-mono { font: 400 .8125rem/1.5 var(--mono); color: var(--ink); background: transparent; padding: 0; }
.r-toc { display: flex; gap: 8px 24px; flex-wrap: wrap; padding: 16px 0 0; font: 500 .875rem/1.4 var(--sans); }
.r-toc a { color: var(--muted); text-decoration: none; padding: 4px 0; border-bottom: 1px solid transparent;
  transition: color 160ms cubic-bezier(.22, 1, .36, 1), border-color 160ms cubic-bezier(.22, 1, .36, 1); }
.r-toc a:hover, .r-toc a:focus-visible { color: var(--ink); border-bottom-color: var(--accent); outline: none; }
.r-notice { margin: 24px 0 0; padding: 8px 16px; border-left: 2px solid var(--warn); font: 400 .875rem/1.5 var(--sans); color: var(--ink); }
.r-bad-box { margin: 16px 0 0; padding: 8px 16px; border-left: 2px solid var(--down); font: 400 .875rem/1.5 var(--sans); color: var(--ink); }

.r-row { display: grid; grid-template-columns: minmax(0, 1fr) 280px; gap: 48px; margin: 24px 0 32px; }
.stApp .r-prose p { margin: 0 0 16px; max-width: 64ch; font: 400 1.125rem/1.7 var(--head); color: var(--ink); }
.stApp .r-prose p:first-child { font-size: 1.3125rem; line-height: 1.6; }
.stApp .r-prose p.r-empty { color: var(--muted); }
.r-margin { align-self: start; padding-left: 20px; border-left: 1px solid var(--line); }
.r-src { margin-bottom: 16px; font: 400 .8125rem/1.5 var(--sans); color: var(--muted); }
.r-note { padding: 0 0 16px; }
.r-note.r-muted { font: 400 .8125rem/1.5 var(--sans); color: var(--muted); }
.r-note-claim { font: 400 .8125rem/1.5 var(--sans); color: var(--ink); }
.r-ref { margin-top: 4px; font: 400 .75rem/1.5 var(--mono); color: var(--muted); overflow-wrap: anywhere; }
.r-ref b { font-weight: 500; color: var(--ink); }
.r-ref.r-bad, .r-ref.r-bad b { color: var(--warn); }

.r-scroll { width: 100%; overflow-x: auto; margin: 8px 0 24px; }
.stApp .r-table th { text-align: left; font: 500 .8125rem/1.4 var(--sans); color: var(--muted) !important; vertical-align: bottom; }
.stApp .r-table td { font: 400 .875rem/1.5 var(--sans); vertical-align: top; }
.stApp .r-table td.r-num, .stApp .r-table th.r-num { text-align: right; font-family: var(--mono); white-space: nowrap; }
.stApp .r-table td.r-m { color: var(--muted) !important; }
.stApp .r-table td.r-wide { min-width: 240px; }
.r-st { display: inline-flex; align-items: center; font: 500 .75rem/1.4 var(--sans); color: var(--ink); white-space: nowrap; }
.r-list { margin: 8px 0 24px; padding-left: 20px; font: 400 .875rem/1.6 var(--sans); color: var(--ink); }
.r-lede { margin: 24px 0 8px; font: 600 1.0625rem/1.3 var(--head); color: var(--ink); }
.r-foot { margin-top: 64px; padding-top: 16px; border-top: 1px solid var(--ink); font: 400 .8125rem/1.6 var(--sans); color: var(--muted); max-width: 80ch; }
.r-foot p { margin: 0 0 8px; }

@media (max-width: 900px) {
  .r-cover { grid-template-columns: 1fr; gap: 32px; padding: 32px 0; }
  .stApp .r-title { font-size: 2.5rem; }
  .r-lead-num { font-size: 3rem; }
  .r-row { grid-template-columns: 1fr; gap: 16px; }
  .r-margin { padding: 16px 0 0; border-left: 0; border-top: 1px solid var(--line); }
}
@media print {
  [data-testid="stSidebar"], [data-testid="stHeader"], [data-testid="stToolbar"], .r-toc { display: none !important; }
  .r-row, .r-cover, .r-table tr, .r-keydata { break-inside: avoid; }
}
"""


def _inject_css() -> None:
    st.markdown("<style>" + _CSS + "</style>", unsafe_allow_html=True)


def _html(markup: str) -> None:
    st.markdown(markup, unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Small HTML builders (no newlines or indentation, so Markdown leaves them alone)
# --------------------------------------------------------------------------- #
def _table(headers: list[tuple[str, str]], rows: list[list[str]]) -> str:
    head = "".join(f'<th class="{c}">{_esc(h)}</th>' for h, c in headers)
    body = "".join("<tr>" + "".join(f'<td class="{headers[i][1]}">{cell}</td>' for i, cell in enumerate(row)) + "</tr>"
                   for row in rows)
    return f'<div class="r-scroll"><table class="r-table"><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>'


def _status(kind: str) -> str:
    style = {"flag": "border-color:var(--accent);background:var(--accent)",
             "clear": "border-color:var(--muted)",
             "none": "border-color:var(--line);border-style:dashed"}.get(kind, "border-color:var(--muted)")
    text = {"flag": "Flag", "clear": "Clear", "none": "Not assessed"}.get(kind, kind)
    return f'<span class="r-st"><span class="m-dot" style="{style}"></span>{text}</span>'


def _anchor(anchor_id: str) -> None:
    _html(f'<span class="r-anchor" id="{anchor_id}"></span>')


def _plot(fig: go.Figure | None, key: str) -> None:
    if fig is None:
        return
    config = {"displayModeBar": False}
    try:
        st.plotly_chart(fig, theme=None, width="stretch", key=key, config=config)
    except (TypeError, ValueError):  # older Streamlit releases
        st.plotly_chart(fig, theme=None, use_container_width=True, key=key, config=config)


def _article(view: _View, key: str) -> None:
    paras, notes, source = view.content(key)
    body = "".join(f"<p>{_esc(p)}</p>" for p in paras) or '<p class="r-empty">No text is available for this section</p>'
    if notes:
        items = "".join(f'<div class="r-note"><div class="r-note-claim">{_esc(claim)}</div>{_chips(ev)}</div>'
                        for claim, ev in notes)
    else:
        items = '<div class="r-note r-muted">No claims are attached to this section</div>'
    _html(f'<div class="r-row"><div class="r-prose">{body}</div>'
          f'<aside class="r-margin" aria-label="Evidence"><div class="r-src">{_esc(source)}</div>{items}</aside></div>')


def _header(anchor_id: str, title: str, subtitle: str) -> None:
    _anchor(anchor_id)
    _html(ut.render_section_header(title, subtitle, MODE))


# --------------------------------------------------------------------------- #
# Cover
# --------------------------------------------------------------------------- #
def _headline(d: dict) -> str:
    val, br = d["valuation"], d["bridge"]
    price, mkt, up = _num(val.get("intrinsic_price")), _num(br.get("current_price")), _num(val.get("upside_to_market_pct"))
    if price is None:
        return "The valuation could not produce an intrinsic value per share"
    if mkt is not None and up is not None:
        return (f"Intrinsic value of {_inr(price)} per share, {abs(up):.1f}% "
                f"{'above' if up >= 0 else 'below'} the market price of {_inr(mkt)}")
    return f"Intrinsic value of {_inr(price)} per share"


_LABELS = {"fy_annual": "Annual, fiscal year", "^CRSLDX": "Nifty 500", "^NSEI": "Nifty 50", "yfinance": "Yahoo Finance",
           "dcf": "DCF", "fcff": "FCFF", "ttm": "trailing twelve months"}


def _label(value: Any) -> str:
    """Display text for engine codes such as fy_annual or ^CRSLDX."""
    text = str(value)
    for raw, nice in _LABELS.items():
        text = re.sub(rf"(?<![A-Za-z0-9]){re.escape(raw)}(?![A-Za-z0-9])", nice, text, flags=re.I)
    text = re.sub(r"(?<=[a-z])_(?=[a-z])", " ", text)
    return text[:1].upper() + text[1:]


_AR_TITLES = {"mda": "Management discussion and analysis", "segments": "Segments",
              "contingent_liabilities": "Contingent liabilities", "related_party": "Related party transactions",
              "auditor_caro": "Auditor report and CARO", "concall_or_results": "Results or concall",
              "borrowings": "Borrowings", "leases": "Leases", "nci": "Non-controlling interests",
              "investments": "Investments", "financial_notes": "Financial notes", "esop": "Employee stock options"}


def _section_ar(ar: dict | None) -> None:
    """Opening text of the first page found for each section, quoted as extracted."""
    cards, seen = [], set()
    for name, chunks in ((ar or {}).get("sections") or {}).items():
        if not chunks or chunks[0].get("page_num") in seen:
            continue
        seen.add(chunks[0].get("page_num"))
        text = " ".join(str(chunks[0].get("text", "")).split())
        quote = text[:420] + ("..." if len(text) > 420 else "")
        pages = ", ".join(str(c.get("page_num")) for c in chunks)
        cards.append(f'<div class="m-card"><div class="m-label">{_esc(_AR_TITLES.get(name, _label(name)))}</div>'
                     f'<p>{_esc(quote)}</p><div class="m-note">Quoted from page {_esc(chunks[0].get("page_num"))}. '
                     f'Pages found: {_esc(pages)}</div></div>')
    if not cards:
        return
    _header("r-ar", "Annual report extracts", f"Verbatim text from the uploaded {ar.get('fiscal_year', '')} filing")
    for col, start in zip(st.columns(2), (0, 1)):
        with col:
            _html("".join(cards[start::2]))


def _render_cover(view: _View) -> None:
    d = view.d
    meta, val, br, route = d["company_meta"], d["valuation"], d["bridge"], d["route"]
    lender = val.get("model_type") == "excess_return"
    name = _plain(meta.get("name") or meta.get("ticker") or "Company")
    route_name = next((_plain(route[k]) for k in ("label", "route_label", "name", "route_name", "display_name")
                       if route.get(k)), _plain(route.get("route_id")).replace("_", " "))
    sub = f'{_esc(meta.get("ticker"))}<span class="r-sep"></span>{_esc(_label(meta.get("sector") or route_name))}'

    price, mkt, up = _num(val.get("intrinsic_price")), _num(br.get("current_price")), _num(val.get("upside_to_market_pct"))
    lead = ""
    if price is not None:
        lead = ut.render_hero(_inr(price), up, val.get("wacc_price_curve"))

    rows: list[tuple[str, str]] = [
        ("Market price", _inr(meta.get("current_price"))),
        ("Market capitalisation", _cr(meta.get("market_cap_cr"))),
        ("Intrinsic value", _inr(val.get("intrinsic_price"))),
        ("12 month accreted value", _inr(val.get("accreted_12m_price"))),
        ("Probability weighted value", _inr(val.get("prob_weighted_price"))),
        ("Valuation model", _MODEL_LABELS.get(val.get("model_type"), _plain(val.get("model_type")).replace("_", " "))),
        ("Cost of equity" if lender else "WACC", _rate(val.get("cost_of_equity") if lender else val.get("wacc"))),
        ("Terminal ROE" if lender else "Terminal ROIC", _rate(val.get("terminal_roic"))),
        ("Terminal value share of EV", _pp(val.get("tv_share_pct"))),
        ("Model confidence", _confidence_text(val.get("dcf_confidence")) if val.get("dcf_confidence") is not None else NA),
        ("Data source", _plain(meta.get("data_source")) or NA),
    ]
    kd = "".join(f'<div class="r-kd"><span>{_esc(k)}</span><b>{_esc(v if str(v).startswith("INR") else _label(v))}</b></div>' for k, v in rows if v != NA)
    url = _safe_url(meta.get("screener_url"))
    if url:
        kd += (f'<div class="r-kd"><span>Source data</span>'
               f'<a href="{html.escape(url, quote=True)}" target="_blank" rel="noopener noreferrer">Screener.in</a></div>')

    _html(f'<div class="r-mast"><span class="r-brand">MANTIS Research</span>'
          f'<span>Initiation of coverage, valuation date {_esc(_date(d["valuation_date"]))}</span></div>'
          f'<div class="r-cover"><div><h1 class="r-title">{_esc(name)}</h1><div class="r-sub">{sub}</div>'
          f'<p class="r-deck">{_esc(_headline(d))}</p>{lead}</div>'
          f'<aside class="r-keydata" aria-label="Key data"><div class="r-kd-title">Key data</div>{kd}</aside></div>')


def _render_seal(view: _View) -> None:
    check = view.check
    ok = bool(check.get("verified"))
    dot = "border-color:var(--up);background:var(--up)" if ok else "border-color:var(--down);background:var(--down)"
    scope = ("Covers arithmetic, hashes and every cited claim." if view.narr
             else "Covers arithmetic and hashes. ")
    _html(f'<div class="r-seal"><span><span class="m-dot" style="{dot}"></span><strong>{_esc(check.get("badge"))}</strong></span>'
          f'<span class="r-mono">{_esc(view.truth.truth_hash)}</span>'
          f'<span>Content digest <span class="r-mono">{_esc(view.truth.content_digest)}</span></span>'
          f'<span>{_esc(check.get("checks_run", 0))} checks run. {_esc(scope)}</span></div>')
    errors = check.get("errors") or []
    if errors:
        _html('<div class="r-bad-box">' + "".join(f"<div>{_esc(e)}</div>" for e in errors) + "</div>")
    warnings = check.get("warnings") or []
    if warnings:
        with st.expander(f"Verification notes ({len(warnings)})"):
            _html('<ul class="r-list">' + "".join(f"<li>{_esc(w)}</li>" for w in warnings) + "</ul>")
    if view.notice:
        _html(f'<div class="r-notice">{_esc(view.notice)}</div>')
    links = "".join(f'<a href="#{a}">{_esc(short)}</a>' for _k, a, _t, _s, short in _SECTIONS)
    _html(f'<nav class="r-toc" aria-label="Contents">{links}<a href="#r-evidence">Evidence</a></nav>')


# --------------------------------------------------------------------------- #
# Charts
# --------------------------------------------------------------------------- #
_NAME_KEYS = ("name", "method", "label", "title", "source", "approach", "segment")
_LOW_KEYS = ("low", "min", "bear", "lo", "low_price", "low_value")
_HIGH_KEYS = ("high", "max", "bull", "hi", "high_price", "high_value")
_MID_KEYS = ("base", "mid", "point", "central", "median", "value")


def _first_num(item: dict, keys: tuple[str, ...]) -> float | None:
    for k in keys:
        n = _num(item.get(k))
        if n is not None:
            return n
    return None


def _range_of(value: Any) -> tuple[float, float, float | None] | None:
    if isinstance(value, dict):
        low, high, mid = _first_num(value, _LOW_KEYS), _first_num(value, _HIGH_KEYS), _first_num(value, _MID_KEYS)
        return None if low is None or high is None else (min(low, high), max(low, high), mid)
    if isinstance(value, (list, tuple)):
        nums = [n for n in (_num(x) for x in value) if n is not None]
        if len(nums) >= 2:
            return min(nums[0], nums[-1]), max(nums[0], nums[-1]), nums[1] if len(nums) == 3 else None
    return None


def _football_rows(raw: Any) -> list[tuple[str, float, float, float | None]]:
    rows: list[tuple[str, float, float, float | None]] = []
    if isinstance(raw, dict):
        for name, value in raw.items():
            span = _range_of(value)
            if span:
                rows.append((_pretty(name) if "_" in str(name) else _plain(name), *span))
    elif isinstance(raw, (list, tuple)):
        for item in raw:
            if isinstance(item, dict):
                span = _range_of(item)
                name = next((_plain(item[k]) for k in _NAME_KEYS if item.get(k)), "")
                if span and name:
                    rows.append((name, *span))
            elif isinstance(item, (list, tuple)) and len(item) >= 3 and isinstance(item[0], str):
                span = _range_of(item[1:])
                if span:
                    rows.append((item[0], *span))
    return rows


def _football_figure(view: _View) -> go.Figure | None:
    d = view.d
    rows = _football_rows(d["valuation"].get("football_field_ranges"))
    if not rows:
        return None
    c = ut.PALETTES[MODE]
    intrinsic, market = _num(d["valuation"].get("intrinsic_price")), _num(d["bridge"].get("current_price"))
    fig = go.Figure()
    fig.add_bar(orientation="h", y=[r[0] for r in rows], x=[r[2] - r[1] for r in rows], base=[r[1] for r in rows],
                marker=dict(color=c["s4"], line=dict(color=c["s3"], width=1)),
                text=[f"{r[1]:,.0f} to {r[2]:,.0f}" for r in rows], textposition="auto",
                textfont=dict(family=ut.MONO, color=c["ink"], size=12),
                customdata=[[r[1], r[2]] for r in rows],
                hovertemplate="%{y}<br>INR %{customdata[0]:,.1f} to %{customdata[1]:,.1f}<extra></extra>")
    mids = [(r[0], r[3]) for r in rows if r[3] is not None]
    if mids:
        fig.add_scatter(x=[m[1] for m in mids], y=[m[0] for m in mids], mode="markers",
                        marker=dict(symbol="line-ns", size=16, line=dict(color=c["ink"], width=2)),
                        hovertemplate="%{y}<br>Central INR %{x:,.1f}<extra></extra>")
    values = [r[1] for r in rows] + [r[2] for r in rows] + [x for x in (intrinsic, market) if x is not None]
    pad = (max(values) - min(values)) * 0.08 or max(abs(max(values)), 1.0) * 0.1
    left_first = intrinsic is not None and market is not None and market > intrinsic
    for x, label, color, dash, anchor in (
            (intrinsic, "Intrinsic", c["accent"], "solid", "right" if left_first else "left"),
            (market, "Market", c["ink"], "dash", "left" if left_first else "right")):
        if x is None:
            continue
        fig.add_shape(type="line", x0=x, x1=x, y0=0, y1=1, xref="x", yref="paper",
                      line=dict(color=color, width=2 if dash == "solid" else 1, dash=dash))
        fig.add_annotation(x=x, y=1.02, xref="x", yref="paper", yanchor="bottom", xanchor=anchor, showarrow=False,
                           text=f"{label} {x:,.0f}", font=dict(family=ut.MONO, size=11, color=color))
    fig.update_layout(title_text="Value per share by method", showlegend=False, bargap=0.5,
                      height=min(440, max(300, 56 * len(rows) + 160)))
    ut.apply_plotly_theme(fig, MODE)
    fig.update_xaxes(tickformat=",.0f", title_text="INR per share", range=[min(values) - pad, max(values) + pad])
    fig.update_yaxes(autorange="reversed", showgrid=False)
    return fig


def _wacc_curve_figure(view: _View) -> go.Figure | None:
    val = view.d["valuation"]
    points = [(float(r), float(p)) for r, p in (val.get("wacc_price_curve") or [])
              if _num(r) is not None and _num(p) is not None]
    if len(points) < 2:
        return None
    lender = val.get("model_type") == "excess_return"
    c = ut.PALETTES[MODE]
    points.sort()
    fig = go.Figure(go.Scatter(x=[p[0] for p in points], y=[p[1] for p in points], mode="lines+markers",
                               line=dict(color=c["s2"], width=2), marker=dict(color=c["s2"], size=6),
                               hovertemplate=("Cost of equity" if lender else "WACC") + " %{x:.2%}<br>INR %{y:,.1f}<extra></extra>"))
    rate, price = _num(val.get("cost_of_equity") if lender else val.get("wacc")), _num(val.get("intrinsic_price"))
    if rate is not None and price is not None:
        fig.add_scatter(x=[rate], y=[price], mode="markers", marker=dict(color=c["accent"], size=11),
                        hovertemplate="Base case INR %{y:,.1f}<extra></extra>")
    market = _num(view.d["bridge"].get("current_price"))
    if market is not None:
        fig.add_hline(y=market, line=dict(color=c["ink"], width=1, dash="dash"))
    fig.update_layout(title_text="Value per share across the discount rate", showlegend=False, height=360)
    ut.apply_plotly_theme(fig, MODE)
    fig.update_xaxes(tickformat=".1%", title_text="Cost of equity" if lender else "WACC")
    fig.update_yaxes(tickformat=",.0f", title_text="INR per share")
    return fig


def _bridge_figure(view: _View) -> go.Figure | None:
    if view.d["bridge"].get("operating_ev_cr") is None:
        return None
    try:
        fig = ut.build_ev_to_equity_waterfall(view.truth.chart_bridge_data(), MODE)
    except (KeyError, TypeError, ValueError):
        return None
    return fig.update_layout(height=360)


def _tv_figure(view: _View) -> go.Figure | None:
    val = view.d["valuation"]
    fcff, tv = _num(val.get("pv_fcff_cr")), _num(val.get("pv_tv_cr"))
    if fcff is None or tv is None:
        return None
    return ut.build_terminal_value_bar(fcff, tv, MODE).update_layout(height=200)


def _allocation_figure(view: _View) -> go.Figure | None:
    fx = view.d["forensics"]
    score = fx.get("capital_allocation_scorecard") or {}
    if fx.get("capital_allocation_basis") in (None, "unavailable") or not any((_num(v) or 0) > 0 for v in score.values()):
        return None
    return ut.build_capital_allocation_bar({k: _num(v) or 0.0 for k, v in score.items()}, MODE).update_layout(height=200)


def _sotp_segments(sotp: dict) -> list[dict]:
    """Segments with an explicit crore value.  Anything without a stated unit is left out of the chart."""
    raw = next((sotp[k] for k in ("segments", "segment_values", "parts", "components") if sotp.get(k)), None)
    items: list[tuple[str, dict | float]] = []
    if isinstance(raw, dict):
        items = [(str(k), v) for k, v in raw.items()]
    elif isinstance(raw, (list, tuple)):
        items = [(next((_plain(i[k]) for k in _NAME_KEYS if isinstance(i, dict) and i.get(k)), ""), i) for i in raw]
    out = []
    for name, item in items:
        value = _first_num(item, ("value_cr", "equity_value_cr", "ev_cr", "enterprise_value_cr", "amount_cr")) \
            if isinstance(item, dict) else None
        if name and value is not None:
            out.append({"name": name, "value": value})
    return out


# --------------------------------------------------------------------------- #
# Sections
# --------------------------------------------------------------------------- #
def _section_thesis(view: _View) -> None:
    key, anchor_id, title, sub, _short = _SECTIONS[0]
    _header(anchor_id, title, sub)
    _article(view, key)


def _section_quality(view: _View) -> None:
    key, anchor_id, title, sub, _short = _SECTIONS[1]
    d, fx, gov = view.d, view.d["forensics"], view.d["governance"]
    _header(anchor_id, title, sub)
    _article(view, key)

    lender = not fx.get("applicable", True)
    spread, div_pct = _num(fx.get("receivables_vs_rev_growth_spread_3y")), _num(fx.get("dividend_to_y1_fcff_pct"))
    cont, rpt = _num(fx.get("contingent_to_networth_pct")), _num(fx.get("rpt_to_rev_pct"))

    def state(value: Any, flagged: bool, applies: bool = True) -> str:
        return _status("none") if value is None or not applies else _status("flag" if flagged else "clear")

    rows = [
        ["Cash conversion, CFO to PAT", _mult(fx.get("cfo_to_pat_5y")), f"Floor {CASH_CONVERSION_FLOOR:.2f}x",
         state(fx.get("cfo_to_pat_5y"), bool(fx.get("low_cash_conversion_flag")), not lender)],
        ["Cash conversion, CFO to EBITDA", _mult(fx.get("cfo_to_ebitda_5y")), "No floor set",
         state(fx.get("cfo_to_ebitda_5y"), False, not lender)],
        ["Receivables growth less revenue growth, 3 years", NA if spread is None else f"{spread * 1e4:+,.0f} bps",
         f"Limit {RECEIVABLES_SPREAD_LIMIT * 1e4:,.0f} bps", state(spread, bool(fx.get("receivables_red_flag")), not lender)],
        ["Dividends to Year-1 FCFF", _pp(div_pct), f"Limit {DIVIDEND_COVERAGE_LIMIT_PCT:.1f}%",
         state(div_pct, bool(fx.get("dividend_coverage_flag")))],
        ["Contingent liabilities to net worth", _pp(cont), f"Review above {CONTINGENT_REVIEW_PCT:.1f}%",
         state(cont, cont is not None and cont > CONTINGENT_REVIEW_PCT)],
        ["Related-party transactions to revenue", _pp(rpt), f"Review above {RPT_REVIEW_PCT:.1f}%",
         state(rpt, rpt is not None and rpt > RPT_REVIEW_PCT)],
    ]
    _html(f'<div class="r-lede">Earnings quality tests</div>' + _table(
        [("Test", ""), ("Result", "r-num"), ("Threshold", "r-m"), ("Status", "")],
        [[_esc(r[0]), _esc(r[1]), _esc(r[2]), r[3]] for r in rows]))
    if fx.get("flags"):
        _html('<ul class="r-list">' + "".join(f"<li>{_esc(f)}</li>" for f in fx["flags"]) + "</ul>")

    years = fx.get("capital_allocation_years") or []
    alloc = _allocation_figure(view)
    if alloc is not None:
        base = "operating cash flow" if fx.get("capital_allocation_basis") == "share_of_cfo" else "total uses of cash"
        span = f", {years[0]} to {years[-1]}" if years else ""
        _html(f'<div class="r-lede">Where cash went, as a share of {_esc(base)}{_esc(span)}</div>')
        _plot(alloc, f"r_alloc_{view.truth.truth_hash}")

    lens = [(_pretty(k), _fmt_leaf(f"archetype_metrics.{k}", v)) for k, v in d["archetype_metrics"].items()
            if v is not None and not isinstance(v, (dict, list, tuple))][:12]
    if lens:
        _html('<div class="r-lede">Sector lens</div>' + _table(
            [("Measure", ""), ("Value", "r-num")], [[_esc(k), _esc(v)] for k, v in lens]))

    _html('<div class="r-lede">Model audit</div>' + ut.render_governance_bar(
        int(gov.get("passed", 0)), int(gov.get("warned", 0)), int(gov.get("failed", 0)), MODE))
    attention = [c for c in gov.get("checks", []) if c.get("status") != "PASS"]
    if attention:
        _html(_table([("Check", ""), ("Status", ""), ("Detail", "r-wide")],
                     [[_esc(c["check_name"]), _esc(c["status"]), _esc(c["detail"])] for c in attention]))
    if gov.get("checks"):
        with st.expander(f"All model audit checks ({len(gov['checks'])})"):
            _html(_table([("Check", ""), ("Status", ""), ("Detail", "r-wide")],
                         [[_esc(c["check_name"]), _esc(c["status"]), _esc(c["detail"])] for c in gov["checks"]]))


def _section_valuation(view: _View) -> None:
    key, anchor_id, title, sub, _short = _SECTIONS[2]
    d = view.d
    val, br, sb = d["valuation"], d["bridge"], d["share_bridge"]
    _header(anchor_id, title, sub)
    _article(view, key)

    price, mkt, up = _num(val.get("intrinsic_price")), _num(br.get("current_price")), _num(val.get("upside_to_market_pct"))
    shares = _num(sb.get("fully_diluted_shares_cr"))
    cards = []
    if price is not None:
        delta = f"{up:+.1f}% vs market price of {_inr(mkt)}" if up is not None and mkt is not None else ""
        cards.append(ut.render_metric_card("Intrinsic value per share", _inr(price), delta, "", MODE))
    if _num(val.get("accreted_12m_price")) is not None:
        cards.append(ut.render_metric_card("12 month accreted value", _inr(val["accreted_12m_price"]), "", "Value rolled forward 12 months", MODE))
    if _num(val.get("prob_weighted_price")) is not None:
        cards.append(ut.render_metric_card("Probability weighted value", _inr(val["prob_weighted_price"]), "", "", MODE))
    if _num(br.get("equity_value_cr")) is not None:
        cards.append(ut.render_metric_card("Equity value", _cr(br["equity_value_cr"]), "",
                                           f"{shares:,.2f} Cr diluted shares" if shares else "", MODE))
    if cards:
        for col, card in zip(st.columns(len(cards)), cards):
            with col:
                _html(card)

    _plot(_football_figure(view), f"r_football_{view.truth.truth_hash}")

    bridge_fig, curve_fig = _bridge_figure(view), _wacc_curve_figure(view)
    if bridge_fig is not None and curve_fig is not None:
        left, right = st.columns([7, 5])
        with left:
            _plot(bridge_fig, f"r_bridge_{view.truth.truth_hash}")
        with right:
            _plot(curve_fig, f"r_curve_{view.truth.truth_hash}")
    else:
        _plot(bridge_fig, f"r_bridge_{view.truth.truth_hash}")
        _plot(curve_fig, f"r_curve_{view.truth.truth_hash}")

    if val.get("model_type") == "excess_return":
        rows = [("Book value of equity", br.get("book_value_equity_cr")),
                ("Present value of excess returns", br.get("pv_excess_returns_cr")),
                ("Present value of terminal excess returns", br.get("pv_terminal_excess_return_cr")),
                ("Less employee options", br.get("employee_options_cr")),
                ("Equity value", br.get("equity_value_cr"))]
        _html('<div class="r-lede">Excess return build</div>' + _table(
            [("Item", ""), ("INR Cr", "r-num")], [[_esc(k), _esc(_cr(v))] for k, v in rows]))
    _plot(_tv_figure(view), f"r_tv_{view.truth.truth_hash}")

    tri = d["triangulation"]
    if tri.get("available") and tri.get("comparisons"):
        rows = []
        for comp in tri["comparisons"]:
            signed = _num(comp.get("signed_gap_pct"))
            rows.append([_esc(comp.get("benchmark_name")), _esc(_inr(comp.get("benchmark_price"))),
                         _esc(NA if signed is None else f"{signed:+.1f}%"),
                         _status("flag" if comp.get("breached") else "clear")])
        _html('<div class="r-lede">Cross-check against other benchmarks</div>' + _table(
            [("Benchmark", ""), ("Price", "r-num"), ("DCF versus benchmark", "r-num"), ("Status", "")], rows))

    sotp = d.get("sotp")
    if isinstance(sotp, dict):
        _render_sotp(view, sotp)


def _render_sotp(view: _View, sotp: dict) -> None:
    per_share = _num(sotp.get("sotp_value_per_share"))
    head = f"Sum of the parts, {_inr(per_share)} per share" if per_share is not None else "Sum of the parts"
    _html(f'<div class="r-lede">{_esc(head)}</div>')
    segments = _sotp_segments(sotp)
    market_cap = _num(view.d["company_meta"].get("market_cap_cr"))
    if len(segments) >= 2 and market_cap and market_cap > 0:
        _plot(ut.build_sotp_value_stack(segments, market_cap, MODE), f"r_sotp_{view.truth.truth_hash}")
    elif segments:
        _html(_table([("Segment", ""), ("INR Cr", "r-num")], [[_esc(s["name"]), _esc(_cr(s["value"]))] for s in segments]))


def _section_risks(view: _View) -> None:
    key, anchor_id, title, sub, _short = _SECTIONS[3]
    d = view.d
    _header(anchor_id, title, sub)
    _article(view, key)
    matrix = d["judgment_matrix"]
    if matrix:
        rows = [[_esc(r.get("item")), _esc(r.get("current_value")), ut.render_priority_dot(r.get("chance_to_change", "LOW")),
                 _esc(r.get("why_it_may_change")), _esc(r.get("user_insight_needed"))] for r in matrix]
        _html('<div class="r-lede">Drivers that need analyst judgment</div>' + _table(
            [("Driver", ""), ("Current value", "r-num"), ("Chance to change", ""),
             ("Why it may change", "r-wide"), ("Analyst input needed", "r-wide")], rows))
    drift = d["assumptions_snapshot"].get("caller_mismatches") or []
    if drift:
        _html('<div class="r-bad-box">Supplied assumptions differ from those the engine used: '
              + _esc(", ".join(_pretty(k).lower() for k in drift)) + "</div>")


# --------------------------------------------------------------------------- #
# Evidence appendix
# --------------------------------------------------------------------------- #
_ASSUMPTION_ROWS: tuple[tuple[str, str], ...] = (
    ("initial_rev_growth", "rate"), ("terminal_growth", "rate"), ("target_ebit_margin", "rate"),
    ("margin_convergence_year", "int"), ("sales_to_capital_ratio", "x"), ("terminal_roic", "rate"),
    ("forecast_years", "int"), ("terminal_method", "text"), ("mid_year_convention", "text"),
    ("india_10y_gsec", "rate"), ("mature_market_erp", "rate"), ("india_crp", "rate"),
    ("levered_beta", "beta"), ("beta_source", "text"), ("pretax_cost_of_debt", "rate"),
    ("weight_debt", "rate"), ("weight_equity", "rate"), ("macro_as_of", "text"), ("macro_source", "text"),
)


def _fmt_assumption(value: Any, kind: str) -> str:
    n = _num(value)
    if value is None:
        return NA
    if kind == "rate":
        return _rate(value)
    if kind == "x":
        return _mult(value)
    if kind == "int":
        return NA if n is None else f"{n:,.0f}"
    if kind == "beta":
        return NA if n is None else f"{n:.2f}"
    return _plain(value) or NA


def _flatten(value: Any) -> str:
    if isinstance(value, dict):
        return "; ".join(f"{_pretty(k)}: {_plain(v)}" for k, v in value.items() if not isinstance(v, (dict, list)))
    return _plain(value)


def _ledger_csv(narr: _Narr) -> str:
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow(["status", "section", "claim", "evidence_ref", "reasoning", "rejection_reasons"])
    for status, items in (("validated", narr.validated), ("rejected", narr.rejected)):
        for c in items:
            ref = c.get("evidence_ref")
            ref = "; ".join(str(x) for x in ref) if isinstance(ref, (list, tuple)) else ref
            reasons = c.get("rejection_reasons")
            reasons = "; ".join(str(x) for x in reasons) if isinstance(reasons, (list, tuple)) else reasons
            writer.writerow([status, *(_csv_safe(x) for x in (c.get("section"), c.get("claim"), ref, c.get("reasoning"), reasons))])
    return buf.getvalue()


def _section_label(raw: Any) -> str:
    key = _section_key(raw)
    return next((t for k, _a, t, _s, _sh in _SECTIONS if k == key), _plain(raw) or NA)


def _section_evidence(view: _View) -> None:
    _header("r-evidence", "Evidence and verification",
            "The locked data behind the note")
    d, narr = view.d, view.narr

    snap = d["assumptions_snapshot"]
    with st.expander("Assumptions and lineage"):
        rows = [[_esc(_pretty(k)), _esc(_fmt_assumption(snap.get(k), kind))] for k, kind in _ASSUMPTION_ROWS
                if snap.get(k) is not None]
        _html(_table([("Assumption", ""), ("Value used", "r-num")], rows))
        lineage = snap.get("lineage") or {}
        if lineage:
            _html('<div class="r-lede">Where each input came from</div>' + _table(
                [("Input", ""), ("Source", "r-wide")], [[_esc(_pretty(k)), _esc(_flatten(v))] for k, v in lineage.items()]))
    sb = d["share_bridge"]
    with st.expander("Share count bridge"):
        rows = [[_esc(_pretty(k)), _esc(_fmt_leaf(f"share_bridge.{k}", v))] for k, v in sb.items()
                if not isinstance(v, (dict, list)) and v is not None]
        _html(_table([("Item", ""), ("Value", "r-num")], rows))

    cols = st.columns([1, 1, 3])
    with cols[0]:
        st.download_button("Download locked snapshot", serialize_truth_snapshot(view.truth),
                           file_name=f"{view.truth.truth_hash}_snapshot.json", mime="application/json",
                           key=f"r_dl_snapshot_{view.truth.truth_hash}")
def _render_footer(view: _View) -> None:
    _html(f'<div class="r-foot"><p>{_esc(ut.EDUCATIONAL_FOOTER)}</p>'
          f'<p>MANTIS{f" v{_esc(view.truth.mantis_version)}" if str(view.truth.mantis_version)[:1].isdigit() else ""}, engineered by Dinu Denny Culas. '
          f'Locked as {_esc(view.truth.truth_hash)} on {_esc(_date(view.d["valuation_date"]))}.</p></div>')


# --------------------------------------------------------------------------- #
# Entry point
# --------------------------------------------------------------------------- #
def render_research_view(truth_obj: TruthObject, narrative: dict | None = None, *, apply_theme: bool = True,
                         ar_extract: dict | None = None) -> None:
    """Render the Initiation of Coverage workspace for one locked valuation.

    Args:
        truth_obj: the locked, hashed valuation.
        narrative: the optional read-only narrative.  It is ignored, with a notice, when its
            ``truth_hash`` does not match ``truth_obj``.
        apply_theme: inject the Research Mode theme.  Set False when the caller already did.
    """
    if not isinstance(truth_obj, TruthObject):
        st.error("Research view needs a locked TruthObject. Run the valuation and lock it first.")
        return
    if apply_theme:
        ut.inject_theme(MODE)
    _inject_css()
    view = _build_view(truth_obj, narrative)
    _render_cover(view)
    _render_seal(view)
    _section_thesis(view)
    _section_quality(view)
    _section_valuation(view)
    _section_risks(view)
    _section_ar(ar_extract)
    _section_evidence(view)
    _render_footer(view)
