"""
research_narrative.py
=====================
MANTIS, engineered by Dinu Denny Culas.

Zero-AI Research Mode narrative and claim ledger for ``research_view.py``,
``pdf_research_report.py`` and ``export_pack.py``.

Design contract
---------------
* The TruthObject is only ever read, through the detached copy from ``to_dict()``.
* All four chapters are written in Python from TruthObject fields.  No model is called, no key is
  read and no network is used.  The same inputs give the same text.
* Annual report evidence (optional, from the pure-Python ``ar_extractor``) is quoted verbatim with
  its page number.  Sentences are selected by rules, never rewritten.
* ``validated_claims`` are built from TruthObject leaves and re-checked by the pure-Python
  gatekeeper in ``ai_analyst`` when that module is importable.
* The read-only helpers below (beta, HoldCo discount, benchmarks, judgment rows, display names) are
  shared with ``pdf_research_report`` so that the text and the tables cannot disagree.
"""

from __future__ import annotations

import math
import re
import time
from typing import Any, Callable, Sequence

from truth_object import CASH_CONVERSION_FLOOR, TV_SHARE_HIGH_PCT, TruthObject

__all__ = ["generate_research_narrative", "SECTION_KEYS"]

SECTION_KEYS: tuple[str, ...] = (
    "executive_thesis", "financial_quality_analysis", "valuation_framing", "risks_and_governance",
)
LEGACY_SECTION_ALIASES: dict[str, str] = {"key_risks_and_catalysts": "risks_and_governance"}

DETERMINISTIC_BANNER: str = "DETERMINISTIC RESEARCH NARRATIVE | NO AI USED | ZERO INVENTED FIGURES"

_MODEL_NAMES: dict[str, str] = {
    "fcff": "FCFF discounted cash flow",
    "excess_return": "excess return",
    "normalized_fcff": "normalised-margin FCFF",
    "convergence_fcff": "margin-convergence FCFF",
}

# Field names read from the TruthObject.  The first one that is populated wins.
_FINAL_BETA_KEYS = ("effective_beta", "wacc_beta", "beta_used", "levered_beta")
_RAW_BETA_KEYS = ("raw_regression_beta", "raw_beta", "beta_raw", "regression_beta", "observed_beta")
_HOLDCO_KEYS = ("holdco_discount_pct", "holding_company_discount_pct", "holdco_discount",
                "holding_company_discount")
_ANOMALY_YEAR_KEYS = ("anomalous_years", "anomaly_years", "exceptional_years", "excluded_years",
                      "anomalous_year")
_ADJ_CFO_PAT_KEYS = ("cfo_to_pat_5y_adjusted", "cfo_to_pat_5y_adj", "cfo_to_pat_5y_ex_anomaly",
                     "cfo_to_pat_5y_normalised")
_ADJ_CAPEX_KEYS = ("capex_adjusted", "capex_adj", "capex_ex_anomaly", "capex_5y_adjusted_cr",
                   "capex_5y_ex_anomaly_cr")

_HOLDCO_RE = re.compile(r"hold(?:ing)?[\s_-]*co(?:mpany)?\b.*discount|holdco", re.IGNORECASE)
_BETA_RE = re.compile(r"\bbeta\b", re.IGNORECASE)
_NO_BENCHMARK_RE = re.compile(
    r"no\s+(?:sotp|peer)\b[\w\s/,-]*?benchmarks?\b(?:\s+(?:was|were|is|are|has been|have been))?"
    r"\s+supplied\.?", re.IGNORECASE)
_PRIORITY_ORDER: dict[str, int] = {"HIGH": 0, "MEDIUM": 1, "LOW": 2}


# --------------------------------------------------------------------------- #
# Text hygiene (shared with the PDF renderer)
# --------------------------------------------------------------------------- #
_VERSION_RE = re.compile(r"(?<![\w.])v4\.[01](?:\.\d+)?(?!\w)", re.IGNORECASE)
# Only a rupee amount in crore is unambiguous enough to repair "INR 70.296 Cr" to "INR 70,296 Cr"
_DOT_THOUSANDS_RE = re.compile(r"\b((?:INR|Rs\.?)\s*)(\d{1,3}(?:\.\d{3})+)(?=\s*(?:Cr\b|crores?\b))",
                               re.IGNORECASE)
_REPEAT_RE = re.compile(r"(?<!\w)(?P<a>[A-Za-z][^;|\n]{11,}?)(?:\s*[;|,.]\s*|\s+and\s+|\s+)(?P=a)"
                        r"(?=$|[\s;|,.)\]])", re.IGNORECASE | re.MULTILINE)


def strip_version_tags(text: str) -> str:
    """Brand strictly as MANTIS: drop legacy release tags."""
    return re.sub(r"[ \t]{2,}", " ", _VERSION_RE.sub("", text)) if _VERSION_RE.search(text) else text


def dedupe_repeats(text: Any) -> str:
    """Collapse a clause that is printed twice back to back."""
    out = str(text or "")
    while True:
        new = _REPEAT_RE.sub(lambda m: m.group("a"), out)
        if new == out:
            return out
        out = new


def dedupe_reasons(items: Any) -> list[str]:
    """Order-preserving de-duplication of reason strings and of the ``;`` clauses inside each one."""
    seen: set[str] = set()
    out: list[str] = []
    for item in items or []:
        clauses: dict[str, str] = {}
        for clause in re.split(r"\s*[;|]\s*", dedupe_repeats(item).strip()):
            key = " ".join(clause.lower().split()).rstrip(" .")
            if key:
                clauses.setdefault(key, clause)
        whole = " | ".join(clauses)
        if clauses and whole not in seen:
            seen.add(whole)
            out.append("; ".join(clauses.values()))
    return out


def sort_by_priority(rows: list[dict]) -> list[dict]:
    """Stable HIGH, MEDIUM, LOW ordering; unrated rows go last."""
    return sorted(rows, key=lambda r: _PRIORITY_ORDER.get(str(r.get("chance_to_change") or "").strip().upper(), 3))


def verifier_claims(claims: list[dict] | None) -> list[dict] | None:
    """TruthObject-backed claims in plain number form (no thousands commas or ``x``) for the gatekeepers.

    Annual report extracts are left out: they are matched against page text, not TruthObject keys.
    """
    if claims is None:
        return None
    out: list[dict] = []
    for claim in claims:
        if str(claim.get("evidence_ref") or "").startswith("AR p."):
            continue
        plain = re.sub(r"(?<=\d),(?=\d{3})", "", str(claim.get("claim") or ""))
        out.append({**claim, "claim": re.sub(r"(?<=\d)x\b", "", plain)})
    return out


# --------------------------------------------------------------------------- #
# Display names
# --------------------------------------------------------------------------- #
DISPLAY_NAMES: dict[str, str] = {
    "gordon_dcf": "Gordon Growth DCF (WACC / g)",
    "exit_multiple_dcf": "Exit Multiple DCF",
    "peer_comps_band": "Peer Comps Band",
    "ddm_value": "Dividend Discount (DDM)",
    "fy_annual": "Balance sheet basis: FY Annual",
    "gordon_growth": "Gordon Growth",
    "exit_multiple": "Exit Multiple",
}
_INDEX_NAMES: dict[str, str] = {"^CRSLDX": "Nifty 500", "^NSEI": "Nifty 50"}
_ACRONYMS = {"dcf", "ddm", "ttm", "fy", "ebit", "ebitda", "wacc", "roe", "roic", "nol", "cfo", "pat",
             "sotp", "ev", "nse", "fcff"}
_SNAKE_RE = re.compile(r"(?<![\w.])[a-z]+(?:_[a-z0-9]+)+(?!\w)")


def _words(token: str) -> str:
    return " ".join(w.upper() if w in _ACRONYMS else w for w in token.split("_"))


def display_text(value: Any) -> str:
    """Replace raw keys and index symbols with reader-facing names.  Dot paths are left alone."""
    text = "" if value is None else str(value)
    text = strip_version_tags(_DOT_THOUSANDS_RE.sub(lambda m: m.group(1) + m.group(2).replace(".", ","), text))
    bare = text.strip()
    if bare in DISPLAY_NAMES:
        return DISPLAY_NAMES[bare]
    for symbol, name in _INDEX_NAMES.items():
        text = text.replace(symbol, name)

    def swap(match: re.Match) -> str:
        token = match.group(0)
        if token == "fy_annual":
            return "FY Annual"
        return DISPLAY_NAMES.get(token) or _words(token)

    out = _SNAKE_RE.sub(swap, text)
    if _SNAKE_RE.fullmatch(bare):
        out = out[:1].upper() + out[1:]
    return out


# --------------------------------------------------------------------------- #
# Formatting helpers
# --------------------------------------------------------------------------- #
def _num(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _dict(value: Any) -> dict:
    return value if isinstance(value, dict) else {}


def _first(node: dict, keys: Sequence[str]) -> float | None:
    for key in keys:
        value = _num(node.get(key))
        if value is not None:
            return value
    return None


def _pct(value: Any, digits: int = 1) -> str | None:
    """A value already in percent points."""
    number = _num(value)
    return None if number is None else f"{number:,.{digits}f}%"


def _rate(value: Any) -> str | None:
    """A decimal rate shown as a percentage."""
    number = _num(value)
    return None if number is None else f"{100.0 * number:,.2f}%"


def _inr(value: Any) -> str | None:
    number = _num(value)
    return None if number is None else f"INR {number:,.2f}"


def _cr(value: Any) -> str | None:
    number = _num(value)
    if number is None:
        return None
    return f"INR {number:,.0f} Cr" if abs(number) >= 100.0 else f"INR {number:,.2f} Cr"


def _times(value: Any) -> str | None:
    number = _num(value)
    return None if number is None else f"{number:,.2f}x"


def _clean_prose(text: Any) -> str:
    out = str(text or "").replace("\u2014", ", ").replace("\u2013", "-")
    return re.sub(r"\s+", " ", out).strip()


def _sentence(text: Any) -> str:
    out = _clean_prose(text)
    return out if not out or out[-1] in ".!?" else out + "."


def _join(*sentences: str | None) -> str:
    return " ".join(s for s in sentences if s)


def _paragraphs(*blocks: str | None) -> str:
    return "\n\n".join(b for b in blocks if b)


def _labelled(pairs: Sequence[tuple[str, str | None]], lead: str) -> str:
    """``lead: label value; label value.`` using only the values that exist."""
    present = [f"{label} {value}" for label, value in pairs if value is not None]
    return f"{lead}: {'; '.join(present)}." if present else ""


def _first_text(node: dict, names: Sequence[str]) -> str:
    for name in names:
        value = node.get(name)
        if isinstance(value, (list, tuple)):
            value = " ".join(_sentence(v) for v in value if v)
        if isinstance(value, str) and value.strip():
            return _clean_prose(value)
    return ""


# --------------------------------------------------------------------------- #
# Shared read-only TruthObject views
# --------------------------------------------------------------------------- #
def _range_pair(item: Any) -> tuple[float, float] | None:
    if isinstance(item, dict):
        low = _first(item, ("low", "min", "bear", "lower", "low_price", "min_price"))
        high = _first(item, ("high", "max", "bull", "upper", "high_price", "max_price"))
    elif isinstance(item, (list, tuple)) and len(item) >= 2:
        low, high = _num(item[0]), _num(item[-1])
    else:
        return None
    if low is None or high is None:
        return None
    return min(low, high), max(low, high)


def valuation_ranges(d: dict) -> dict[str, tuple[float, float]]:
    """``{raw method name: (low, high)}`` from every place the engine may store ranges."""
    val = _dict(d.get("valuation"))
    found: dict[str, tuple[float, float]] = {}
    for raw in (d.get("valuation_ranges"), val.get("valuation_ranges"), val.get("football_field_ranges")):
        if isinstance(raw, dict):
            items = list(raw.items())
        elif isinstance(raw, (list, tuple)):
            items = [(next((str(x[k]) for k in ("name", "label", "method", "title", "range") if x.get(k)),
                           "Range"), x) for x in raw if isinstance(x, dict)]
        else:
            continue
        for name, item in items:
            pair = _range_pair(item)
            if pair:
                found.setdefault(str(name), pair)
    return found


def _sotp_built(d: dict) -> bool:
    sotp = _dict(d.get("sotp"))
    if _num(sotp.get("sotp_value_per_share")) is not None:
        return True
    return any(sotp.get(k) for k in ("segments", "segment_values", "segment_table", "segment_breakdown",
                                     "operating_segments", "segment_valuations", "parts", "components"))


def benchmark_note(d: dict) -> str:
    """One sentence naming the peer or SOTP evidence that is populated; empty when there is none."""
    parts: list[str] = []
    for name, (low, high) in valuation_ranges(d).items():
        if re.search(r"peer|sotp", name, re.IGNORECASE):
            label = display_text(name)
            parts.append(f"{label} of {_inr(low)} to {_inr(high)} per share")
    price = _num(_dict(d.get("sotp")).get("sotp_value_per_share"))
    if price is not None:
        parts.append(f"SOTP value of {_inr(price)} per share")
    if not any(part.startswith("Peer") for part in parts):
        for node in (d, _dict(d.get("valuation")), _dict(d.get("triangulation")),
                     _dict(d.get("assumptions_snapshot"))):
            band = node.get("peer_comps_band")
            if band:
                pair = _range_pair(band)
                span = f" of {_inr(pair[0])} to {_inr(pair[1])} per share" if pair else ""
                parts.append(f"Peer Comps Band{span}")
                break
    return f"Benchmark evidence supplied: {'; '.join(parts)}." if parts else ""


def fix_benchmark_copy(text: Any, d: dict) -> str:
    """Never say no benchmark was supplied when a peer band or SOTP is populated."""
    out = str(text or "")
    note = benchmark_note(d)
    return _NO_BENCHMARK_RE.sub(lambda _m: note, out) if note else out


def holdco_status(d: dict) -> tuple[float | None, str]:
    """The HoldCo discount actually active in the bridge or SOTP, as (percent points, label)."""
    def read(node: dict) -> float | None:
        for key in _HOLDCO_KEYS:
            value = _num(node.get(key))
            if value is not None:
                return value if key.endswith("_pct") or abs(value) > 1.0 else 100.0 * value
        return None

    bridge = read(_dict(d.get("bridge")))
    if bridge:
        return bridge, f"{bridge:.2f}% - Applied in bridge"
    if not _sotp_built(d):
        return 0.0, "0.00% - Not applied (SOTP not built)"
    sotp = read(_dict(d.get("sotp")))
    if sotp is None:
        sotp = bridge
    if sotp is None:
        return None, "n/a - No discount recorded in the SOTP"
    return sotp, f"{sotp:.2f}% - Applied in SOTP" if sotp else "0.00% - Not applied"


def beta_profile(d: dict) -> dict[str, Any]:
    """Final effective beta (the one used in WACC) beside the raw regression beta, if recorded."""
    asm, val = _dict(d.get("assumptions_snapshot")), _dict(d.get("valuation"))
    meta = _dict(d.get("company_meta"))
    final = _first(val, _FINAL_BETA_KEYS)
    if final is None:
        final = _first(asm, _FINAL_BETA_KEYS)
    source = str(asm.get("beta_source") or val.get("beta_source") or "")
    lineage = _dict(_dict(asm.get("lineage")).get("levered_beta"))

    raw = None
    for node in (asm, val, lineage, meta):
        raw = _first(node, _RAW_BETA_KEYS)
        if raw is not None:
            break
    checks = [c for c in _dict(d.get("governance")).get("checks") or [] if isinstance(c, dict)
              and _BETA_RE.search(str(c.get("check_name")))]
    if raw is None:  # fall back to a figure the engine printed as the raw or regression beta
        for text in [source] + [str(c.get("detail")) for c in checks]:
            match = re.search(r"(?:raw|regression|observed)(?:\s+beta)?\s*(?:of|=|:|is)?\s*(\d\.\d+)",
                              text, re.IGNORECASE)
            if not match:
                match = re.search(r"(?<!unlevered )(?<!sector )(?<!industry )\bbeta\s*(?:of|=|:|is)?\s*(\d\.\d+)",
                                  text, re.IGNORECASE)
            if match and final is not None and abs(float(match.group(1)) - final) > 0.005:
                raw = float(match.group(1))
                break

    if final is None:
        return {"final": None, "raw": raw, "label": "", "source": source}
    label = f"{final:.2f}"
    evidence = " ".join([source, str(lineage)] + [str(c.get("detail")) for c in checks])
    if raw is not None:
        ticker = str(meta.get("ticker") or "").upper()
        exchange = "NSE " if ticker.endswith(".NS") or re.search(r"NSE|NIFTY|CRSLDX", evidence, re.IGNORECASE) else ""
        window = re.search(r"\b(\d)\s*-?\s*(?:y|yr|year)s?\b", evidence, re.IGNORECASE)
        span = f"{window.group(1)}y " if window else ""
        steps = []
        if re.search(r"cash[\s_-]*(?:adj|correct)", evidence, re.IGNORECASE):
            steps.append("cash-adj.")
        if re.search(r"blend|bottom[\s_-]*up", evidence, re.IGNORECASE):
            steps.append("blended")
        same = abs(raw - final) <= 0.005
        how = "used unadjusted" if same else (" & ".join(steps) or "adjusted")
        label += f" (raw {exchange or 'regression '}{span}{raw:.3f}, {how})"
    elif source:
        label += f" ({display_text(source)})"
    return {"final": final, "raw": raw, "label": label, "source": source}


def anomaly_profile(d: dict) -> dict[str, Any]:
    f = _dict(d.get("forensics"))
    amounts = _dict(f.get("capital_allocation_amounts_cr"))
    years: list[str] = []
    for key in _ANOMALY_YEAR_KEYS:
        value = f.get(key)
        if value:
            years = list(dict.fromkeys(str(y) for y in (value if isinstance(value, (list, tuple)) else [value])))
            break
    capex_adj = _first(amounts, _ADJ_CAPEX_KEYS)
    if capex_adj is None:
        capex_adj = _first(f, _ADJ_CAPEX_KEYS)
    return {"years": years, "cfo_pat_adj": _first(f, _ADJ_CFO_PAT_KEYS), "capex_adj": capex_adj,
            "capex": _num(amounts.get("capex"))}


def uses_exceed_cfo(f: dict) -> bool:
    gap = _num(_dict(f.get("capital_allocation_amounts_cr")).get("funding_gap"))
    return (gap or 0.0) > 0.0 or f.get("capital_allocation_basis") == "share_of_total_uses"


CFI_NOTE = ("Read the gap with care: any non-cash demerger gain inside PAT lowers CFO to PAT without any cash "
            "leaving the business, and treasury interest income is reported in investing cash flow (CFI), not "
            "CFO, so it can fund uses without appearing in operating cash flow.")


def anomaly_sentences(d: dict) -> list[str]:
    f, a = _dict(d.get("forensics")), anomaly_profile(d)
    years = ", ".join(a["years"])
    excluded = f"Excluding {years}" if years else "On the anomalous-year adjusted basis"
    out: list[str] = []
    if a["cfo_pat_adj"] is not None:
        reported = _times(f.get("cfo_to_pat_5y"))
        tail = f" (reported {reported})" if reported else ""
        out.append(f"{excluded}, cumulative CFO to PAT is {_times(a['cfo_pat_adj'])}{tail}.")
    if a["capex_adj"] is not None:
        reported = _cr(a["capex"])
        tail = f" (reported {reported})" if reported else ""
        out.append(f"{excluded}, cumulative CapEx is {_cr(a['capex_adj'])}{tail}.")
    if years and not out:
        out.append(f"{years} is flagged as anomalous, but no adjusted CFO to PAT or CapEx figure was supplied, "
                   "so both are shown as reported.")
    return out


def judgment_rows(d: dict) -> list[dict]:
    """The judgment matrix with its HoldCo and beta rows tied to the values actually in use."""
    rows: list[dict] = []
    beta = beta_profile(d)
    for raw in d.get("judgment_matrix") or []:
        if not isinstance(raw, dict):
            continue
        row = dict(raw)
        item = str(row.get("item") or "")
        if row.get("chance_to_change"):
            row["chance_to_change"] = str(row["chance_to_change"]).strip().upper()
        for key in ("item", "current_value", "why_it_may_change", "user_insight_needed"):
            row[key] = fix_benchmark_copy(display_text(row.get(key)), d)
        if _HOLDCO_RE.search(item):
            pct, label = holdco_status(d)
            row["current_value"] = label
            if pct == 0.0:
                row["chance_to_change"] = "LOW"
                row["why_it_may_change"] = "No holding company discount is active in this valuation."
                row["user_insight_needed"] = "Decide on a discount only if a sum of the parts is built."
            elif pct is not None:
                row["why_it_may_change"] = "The discount is a judgment input and moves value per share directly."
                row["user_insight_needed"] = f"Confirm that {pct:.2f}% suits the holding structure."
        elif _BETA_RE.search(item) and beta["label"]:
            row["current_value"] = beta["label"]
        rows.append(row)
    return sort_by_priority(rows)


def governance_checks(d: dict) -> list[dict]:
    beta = beta_profile(d)
    out: list[dict] = []
    for raw in _dict(d.get("governance")).get("checks") or []:
        if not isinstance(raw, dict):
            continue
        check = dict(raw)
        name = str(check.get("check_name") or "")
        detail = fix_benchmark_copy(display_text(check.get("detail")), d)
        if _BETA_RE.search(name) and beta["label"]:
            detail = f"Effective beta {beta['label']}. Engine note: {detail}" if detail else \
                f"Effective beta {beta['label']}."
        elif _HOLDCO_RE.search(name):
            detail = f"Active holding company discount: {holdco_status(d)[1]}."
        check["check_name"], check["detail"] = display_text(name), detail
        out.append(check)
    return out


# --------------------------------------------------------------------------- #
# Annual report evidence (pure Python, verbatim)
# --------------------------------------------------------------------------- #
_COMMENTARY_RE = re.compile(r"\b(?:revenue|margin|demand|growth|capacity|order book|outlook|volume|profit)\w*",
                            re.IGNORECASE)
_SEGMENT_RE = re.compile(r"\bsegments?\b", re.IGNORECASE)
_BOILERPLATE_RE = re.compile(
    r"forward[\s-]looking|auditor|accounting polic|recognised when|recognized when|chief operating decision|"
    r"companies act|true and fair|in accordance with|viksit\s+bharat|amrit\s+kaal|aatma\s*nirbhar|"
    r"dear\s+(?:fellow\s+)?(?:share|stake)\s*holders?", re.IGNORECASE)
_CHAIRMAN_PAGE_RE = re.compile(
    r"chairman(?:['\u2019]s)?\s+(?:message|letter|statement|speech|address|desk|communique)|"
    r"(?:message|letter)\s+from\s+(?:the\s+|our\s+)?chairman|dear\s+(?:fellow\s+)?(?:share|stake)\s*holders?",
    re.IGNORECASE)
_MDNA_HINT_RE = re.compile(r"md&?a|mdna|management|discussion|director|outlook", re.IGNORECASE)
_SEGMENT_HINT_RE = re.compile(r"segment|108", re.IGNORECASE)


def _ar_pages(ar_extract: dict) -> list[tuple[str, str, str]]:
    """``(page_id, section_hint, text)`` for every page or block that carries text."""
    out: list[tuple[str, str, str]] = []

    def take(page_id: Any, hint: str, value: Any) -> None:
        if isinstance(value, str):
            out.append((str(page_id), hint, value))
        elif isinstance(value, dict):
            page = next((value[k] for k in ("page_id", "page", "page_no", "page_number") if value.get(k)), page_id)
            text = next((value[k] for k in ("text", "content", "snippet") if isinstance(value.get(k), str)), "")
            label = " ".join(str(value.get(k) or "") for k in ("section", "category", "tags", "heading"))
            if text and page is not None:
                out.append((str(page), f"{hint} {label}", text))

    for page_id, value in _dict(ar_extract.get("page_index")).items():
        take(page_id, "", value)
    for name, block in _dict(ar_extract.get("sections")).items():
        for item in block if isinstance(block, (list, tuple)) else [block]:
            if isinstance(item, dict):
                take(None, str(name), item)
    return out


def _page_label(page_id: str) -> str | None:
    match = re.search(r"(\d+)\D*$", page_id)
    return f"AR p.{match.group(1)}" if match else None


def ar_highlights(ar_extract: dict | None, limit: int = 2) -> dict[str, list[tuple[str, str]]]:
    """Up to ``limit`` verbatim ``(page_id, sentence)`` pairs for commentary and for segments."""
    scored: dict[str, list[tuple[int, int, str, str]]] = {"commentary": [], "segments": []}
    order = 0
    for page_id, hint, text in _ar_pages(_dict(ar_extract)):
        if _page_label(page_id) is None:
            continue
        if "chairman" in hint.lower() or _CHAIRMAN_PAGE_RE.search(text[:300]):
            continue  # a glossy Chairman's letter is not management discussion
        for piece in re.split(r"(?<=[.!?])\s+(?=[A-Z])|\n\s*\n", text):
            if re.search(r"[A-Za-z]-\s*\n", piece):  # a word broken across lines cannot be quoted safely
                continue
            line = " ".join(piece.split()).replace("\u2014", "-").replace("\u2013", "-")
            digits = sum(ch.isdigit() for ch in line)
            if not (50 <= len(line) <= 240 and line[0].isupper() and line.endswith(".")
                    and digits <= 0.2 * len(line)) or _BOILERPLATE_RE.search(line) or "**" in line:
                continue
            order += 1
            hits = len(_COMMENTARY_RE.findall(line))
            if _SEGMENT_RE.search(line) and (hits or digits or _SEGMENT_HINT_RE.search(hint)):
                score = 2 * bool(_SEGMENT_HINT_RE.search(hint)) + bool(digits) + hits
                scored["segments"].append((-score, order, page_id, line))
            elif hits and (digits or _MDNA_HINT_RE.search(hint)):
                score = 2 * bool(_MDNA_HINT_RE.search(hint)) + bool(digits) + hits
                scored["commentary"].append((-score, order, page_id, line))

    result: dict[str, list[tuple[str, str]]] = {}
    for key, rows in scored.items():
        picked: list[tuple[str, str]] = []
        seen: set[str] = set()
        for _, _, page_id, line in sorted(rows):
            if line.lower() not in seen and len(picked) < limit:
                seen.add(line.lower())
                picked.append((page_id, line))
        result[key] = picked
    return result


def _quotes(lead: str, items: list[tuple[str, str]]) -> str:
    if not items:
        return ""
    return f"{lead}: " + " ".join(f'"{line}" [{_page_label(page)}]' for page, line in items)


# --------------------------------------------------------------------------- #
# Deterministic chapters
# --------------------------------------------------------------------------- #
def _executive_thesis(d: dict, ar: dict) -> str:
    meta, val, route = _dict(d.get("company_meta")), _dict(d.get("valuation")), _dict(d.get("route"))
    assumptions, governance = _dict(d.get("assumptions_snapshot")), _dict(d.get("governance"))
    ticker = str(meta.get("ticker") or "").strip()
    name = str(meta.get("name") or ticker or "The company").strip()
    title = f"{name} ({ticker})" if ticker and ticker != name else name
    model = _MODEL_NAMES.get(val.get("model_type"), display_text(val.get("model_type")))
    price = _num(val.get("intrinsic_price"))
    market = _inr(meta.get("current_price"))
    upside = _num(val.get("upside_to_market_pct"))
    as_of = d.get("valuation_date")

    if price is None:
        headline = f"{title}: this run produced no finite intrinsic value, so no valuation view is stated."
    elif price <= 0.0:
        headline = (f"{title}: the {model} model returns {_inr(price)} per share as of {as_of}. "
                    "A value that is not positive cannot support an upside or downside reading.")
    else:
        versus = f", against a market price of {market}" if market else ""
        headline = (f"{title} has an intrinsic value of {_inr(price)} per share on the {model} model "
                    f"as of {as_of}{versus}.")
        if upside is not None:
            side = "upside" if upside >= 0 else "downside"
            headline += f" That is {_pct(abs(upside))} {side} to the market price."

    forward = _labelled((("12 month accreted value", _inr(val.get("accreted_12m_price"))),
                         ("probability-weighted value", _inr(val.get("prob_weighted_price")))),
                        "Other per-share reference points")

    label = _first_text(route, ("label", "display_name", "route_label", "name", "title"))
    label = label or str(route.get("route_id") or "unclassified").replace("_", " ")
    rationale = _first_text(route, ("rationale", "route_rationale", "routing_reason", "reason"))
    routing = _join(_sentence(f"Sector route: {label}"), _sentence(display_text(rationale)))

    implied = _rate(val.get("reverse_dcf_implied_growth"))
    used = _rate(assumptions.get("initial_rev_growth"))
    reverse = ""
    if implied:
        reverse = f"The reverse DCF reads the market price as implying revenue growth of {implied}"
        reverse += f"; the model's Year-1 growth input is {used}." if used else "."

    lead = ""
    rows = judgment_rows(d)
    if rows:
        row = next((r for r in rows if r.get("chance_to_change") in ("HIGH", "MEDIUM")), rows[0])
        lead = (f"The first judgment call is {row['item']} (now {row['current_value']}, "
                f"{str(row.get('chance_to_change')).lower()} chance of change). "
                f"{_sentence(row.get('why_it_may_change'))}")

    checks = (f"Model governance: {governance.get('passed', 0)} passed, {governance.get('warned', 0)} warned and "
              f"{governance.get('failed', 0)} failed out of {governance.get('total', 0)} checks.")
    confidence = val.get("dcf_confidence")
    confidence = _sentence(f"Engine DCF confidence: {confidence}") if isinstance(confidence, str) and confidence else ""

    return _paragraphs(_join(headline, forward), _quotes("Management commentary", ar.get("commentary", [])),
                       routing, reverse, lead, _join(checks, confidence))


def _financial_quality(d: dict) -> str:
    f = _dict(d.get("forensics"))
    blocks: list[str] = []

    if not f.get("applicable", True):
        blocks.append(_sentence(f.get("applicability_note")))
    else:
        lines: list[str] = []
        for key, years_key, base in (("cfo_to_pat_5y", "cfo_to_pat_years", "PAT"),
                                     ("cfo_to_ebitda_5y", "cfo_to_ebitda_years", "EBITDA")):
            ratio, years = _times(f.get(key)), f.get(years_key) or []
            if ratio is None:
                lines.append(f"Cumulative CFO to {base} cannot be assessed on the available history.")
                continue
            span = f" over {years[0]} to {years[-1]}" if years else ""
            lines.append(f"Cumulative operating cash flow was {ratio} {base}{span}.")
        pat = _num(f.get("cfo_to_pat_5y"))
        if pat is not None:
            side = "below" if pat < CASH_CONVERSION_FLOOR else "at or above"
            lines.append(f"Reported profit-to-cash conversion is {side} the screening floor of "
                         f"{CASH_CONVERSION_FLOOR:.2f}x.")
        spread = _num(f.get("receivables_vs_rev_growth_spread_3y"))
        if spread is not None:
            direction = "faster" if spread > 0 else "slower"
            lines.append(f"Over three years, receivables compounded {direction} than revenue "
                         f"(gap of {abs(spread) * 1e4:,.0f} bps).")
        blocks.append(_join(*lines))
        blocks.append(_join(*anomaly_sentences(d)))

    scorecard = _dict(f.get("capital_allocation_scorecard"))
    basis = f.get("capital_allocation_basis")
    if basis and basis != "unavailable":
        of_what = "operating cash flow" if basis == "share_of_cfo" else "total uses of cash"
        allocation = _labelled([(display_text(k), _pct(v)) for k, v in scorecard.items()],
                               f"Capital allocation as a share of {of_what}")
        amounts = _dict(f.get("capital_allocation_amounts_cr"))
        gap = ""
        if (_num(amounts.get("funding_gap")) or 0.0) > 0.0:
            gap = f"Uses of cash exceeded operating cash flow by {_cr(amounts['funding_gap'])}."
        note = CFI_NOTE if f.get("applicable", True) and uses_exceed_cfo(f) else ""
        caveat = "" if f.get("debt_flow_reported") else (
            "No debt flow series was reported, so the debt paydown share is not informative.")
        blocks.append(_join(gap, note))
        blocks.append(_join(allocation, caveat))
    else:
        blocks.append("Capital allocation cannot be assessed from the reported cash flow history.")

    disclosures: list[str] = []
    dividend = _pct(f.get("dividend_to_y1_fcff_pct"))
    if dividend:
        disclosures.append(f"Dividends equal {dividend} of Year-1 FCFF.")
    for label, key, base in (("Contingent liabilities", "contingent_to_networth_pct", "net worth"),
                             ("Related-party transactions", "rpt_to_rev_pct", "revenue")):
        share = _pct(f.get(key))
        disclosures.append(f"{label} are {share} of {base}." if share
                           else f"{label} were not tested because no usable ratio was supplied.")
    blocks.append(_join(*disclosures))

    flags = [_sentence(x) for x in dedupe_reasons(display_text(x) for x in f.get("flags") or [])]
    blocks.append("Forensic flags raised: " + " ".join(flags) if flags
                  else "No forensic flag was raised by the tests that could be run.")

    exceptions = [_sentence(f"{c.get('status')} on {c['check_name']}: {c['detail']}")
                  for c in governance_checks(d) if c.get("status") in ("FAIL", "WARN")]
    if exceptions:
        blocks.append("Governance exceptions: " + " ".join(exceptions))
    return dedupe_repeats(_paragraphs(*blocks))


def _valuation_framing(d: dict, ar: dict) -> str:
    val, br = _dict(d.get("valuation")), _dict(d.get("bridge"))
    a, tri = _dict(d.get("assumptions_snapshot")), _dict(d.get("triangulation"))
    share = _dict(d.get("share_bridge"))
    lender = val.get("model_type") == "excess_return"
    model = _MODEL_NAMES.get(val.get("model_type"), display_text(val.get("model_type")))
    beta = beta_profile(d)["label"] or None

    if lender:
        build = _labelled((("book value of equity", _cr(br.get("book_value_equity_cr"))),
                           ("present value of excess returns", _cr(br.get("pv_excess_returns_cr"))),
                           ("present value of terminal excess return", _cr(br.get("pv_terminal_excess_return_cr"))),
                           ("less employee options", _cr(br.get("employee_options_cr")))),
                          f"The {model} build")
        drivers = (("cost of equity", _rate(val.get("cost_of_equity"))),
                   ("terminal ROE", _rate(val.get("terminal_roic"))),
                   ("terminal growth", _rate(a.get("terminal_growth"))),
                   ("levered beta", beta))
    else:
        build = _labelled((("present value of explicit FCFF", _cr(val.get("pv_fcff_cr"))),
                           ("present value of terminal value", _cr(val.get("pv_tv_cr"))),
                           ("operating enterprise value", _cr(val.get("enterprise_value_cr"))),
                           ("terminal value share of EV", _pct(val.get("tv_share_pct")))),
                          f"The {model} build")
        drivers = (("WACC", _rate(val.get("wacc"))),
                   ("levered beta", beta),
                   ("Year-1 revenue growth", _rate(a.get("initial_rev_growth"))),
                   ("target EBIT margin", _rate(a.get("target_ebit_margin"))),
                   ("sales-to-capital", _times(a.get("sales_to_capital_ratio"))),
                   ("terminal ROIC", _rate(val.get("terminal_roic"))),
                   ("terminal growth", _rate(a.get("terminal_growth"))))

    bridge_pairs: list[tuple[str, str | None]] = []
    if not lender:
        bridge_pairs = [("plus cash", _cr(br.get("cash_cr"))),
                        ("plus non-operating investments", _cr(br.get("non_op_investments_cr"))),
                        ("less debt including leases", _cr(br.get("debt_incl_leases_cr"))),
                        ("less minority interest", _cr(br.get("minority_interest_cr"))),
                        ("less preferred stock", _cr(br.get("preferred_stock_cr"))),
                        ("less unfunded pension", _cr(br.get("unfunded_pension_cr"))),
                        ("less employee options", _cr(br.get("employee_options_cr")))]
        if (_num(br.get("accretion_years")) or 0.0) > 0.0:
            before, after = _num(br.get("equity_value_pre_roll_forward_cr")), _num(br.get("equity_value_cr"))
            if before is not None and after is not None:
                bridge_pairs.append(("net roll-forward to the valuation date", _cr(after - before)))
            bridge_pairs.append(("of which interim dividends deducted",
                                 _cr(br.get("interim_dividends_deducted_cr"))))
    bridge = _labelled(bridge_pairs, "Bridge from enterprise value") if bridge_pairs else ""

    equity = _cr(br.get("equity_value_cr"))
    shares = _num(share.get("fully_diluted_shares_cr"))
    close = ""
    if equity:
        close = f"Equity value is {equity}"
        close += f" across {shares:,.2f} Cr fully diluted shares." if shares is not None else "."

    message = fix_benchmark_copy(display_text(tri.get("message")), d)
    note = benchmark_note(d)
    benchmarks = [_sentence(message), "" if note and note in message else note]

    notes: list[str] = []
    if val.get("macro_as_of"):
        raw_src = str(val.get("macro_source") or "").strip()
        if raw_src.lower() in ("pinned", "pinned_defaults", "pinned_table"):
            source = " from the pinned Damodaran macro table"
        elif raw_src.lower() == "partial_live":
            source = " from live market / Damodaran macro sync"
        else:
            source = f" from {display_text(raw_src)}" if raw_src else ""
        notes.append(_sentence(f"Macro inputs are dated {val['macro_as_of']}{source}"))
    if a.get("caller_mismatches"):
        notes.append("The engine used values that differ from the supplied ones for: "
                     f"{', '.join(display_text(k) for k in a['caller_mismatches'])}.")

    return _paragraphs(build, _labelled(drivers, "Key drivers"), _quotes("Segment disclosure", ar.get("segments", [])),
                       _join(bridge, close), _join(*benchmarks), _join(*notes))


def _risks_and_governance(d: dict) -> str:
    val, tri = _dict(d.get("valuation")), _dict(d.get("triangulation"))
    a, governance = _dict(d.get("assumptions_snapshot")), _dict(d.get("governance"))
    rows = judgment_rows(d)

    summary = [f"Governance: {governance.get('passed', 0)} of {governance.get('total', 0)} checks passed, "
               f"{governance.get('warned', 0)} warned and {governance.get('failed', 0)} failed."]
    beta = beta_profile(d)["label"]
    if beta:
        summary.append(f"Effective beta used in the discount rate: {beta}.")
    if _sotp_built(d) or any(_HOLDCO_RE.search(str(r.get("item"))) for r in rows):
        summary.append(f"Holding company discount: {holdco_status(d)[1]}.")

    structural: list[str] = []
    tv_share = _num(val.get("tv_share_pct"))
    if tv_share is not None and tv_share > TV_SHARE_HIGH_PCT:
        structural.append(f"Terminal value is {_pct(tv_share)} of enterprise value, so long-run assumptions "
                          "dominate the result.")
    if tri.get("triggered"):
        structural.append(_sentence(f"Triangulation warning: {fix_benchmark_copy(tri.get('message'), d)}"))
    if val.get("ttm_shock_auto_triggered") and _num(val.get("ttm_shock_bps")) is not None:
        structural.append(f"The trailing twelve month margin moved {_num(val['ttm_shock_bps']):+,.0f} bps against "
                          "the latest fiscal year and triggered the TTM anchor.")
    elif a.get("ttm_shock_auto_triggered"):
        structural.append("A trailing twelve month margin shift triggered the TTM anchor.")

    blocks = [_join(*summary), _join(*structural)]
    for row in rows:
        if row.get("chance_to_change") in ("HIGH", "MEDIUM"):
            blocks.append(_join(
                f"{row['chance_to_change']} priority: {row['item']}, currently {row['current_value']}.",
                _sentence(row.get("why_it_may_change")),
                _sentence(f"Analyst check: {row.get('user_insight_needed')}")))
    low = [str(row["item"]) for row in rows if row.get("chance_to_change") == "LOW"]
    if low:
        blocks.append(f"Lower priority drivers to monitor: {', '.join(low)}.")
    blocks.append("The valuation record holds no dated corporate events, so none are listed as catalysts.")
    return _paragraphs(*blocks)


_STUDENT_NOTES: dict[str, str] = {
    "executive_thesis": "In plain terms: intrinsic value is what the model says one share is worth, and the gap "
                        "to the market price shows how far the two disagree.",
    "financial_quality_analysis": "In plain terms: these tests ask whether reported profit is turning into cash.",
    "valuation_framing": "In plain terms: future cash is discounted to today, then debts and other claims are "
                         "settled before the value is split across shares.",
    "risks_and_governance": "In plain terms: these are the assumptions to challenge first.",
}


def build_sections(d: dict, ar_extract: dict | None = None, depth_mode: str | None = None) -> dict[str, str]:
    """The four chapters from a ``TruthObject.to_dict()`` copy."""
    ar = ar_highlights(ar_extract)
    sections = {
        "executive_thesis": _executive_thesis(d, ar),
        "financial_quality_analysis": _financial_quality(d),
        "valuation_framing": _valuation_framing(d, ar),
        "risks_and_governance": _risks_and_governance(d),
    }
    if str(depth_mode or "").strip().lower() == "student":
        sections = {k: _paragraphs(_STUDENT_NOTES[k], v) for k, v in sections.items()}
    return {k: strip_version_tags(fix_benchmark_copy(v.replace("\u2014", "-"), d)) for k, v in sections.items()}


class _Sections(dict):
    """Exactly four keys, with read access under the legacy name of the risk chapter."""

    def __missing__(self, key: str) -> str:
        if key in LEGACY_SECTION_ALIASES:
            return self[LEGACY_SECTION_ALIASES[key]]
        raise KeyError(key)

    def get(self, key: str, default: Any = None) -> Any:
        if key not in self.keys():
            key = LEGACY_SECTION_ALIASES.get(key, key)
        return super().get(key, default)


# --------------------------------------------------------------------------- #
# Deterministic claim ledger
# --------------------------------------------------------------------------- #
_CLAIM_SPECS: tuple[tuple[str, str, str, float], ...] = (
    ("executive_thesis", "valuation.intrinsic_price", "Intrinsic value per share is INR {:,.2f}.", 1.0),
    ("executive_thesis", "company_meta.current_price", "Current market price is INR {:,.2f}.", 1.0),
    ("valuation_framing", "share_bridge.fully_diluted_shares_cr", "Fully diluted share count is {:,.2f} crore.", 1.0),
    ("valuation_framing", "valuation.cost_of_equity", "Cost of equity is {:,.2f}%.", 100.0),
    ("valuation_framing", "valuation.wacc", "Weighted average cost of capital is {:,.2f}%.", 100.0),
    ("financial_quality_analysis", "forensics.cfo_to_pat_5y",
     "Historical CFO to PAT conversion ratio is {:,.2f}x.", 1.0),
)


def _deterministic_claims(truth_obj: TruthObject, data: dict) -> list[dict]:
    valid_keys = truth_obj.valid_metric_keys()
    val_d = data.get("valuation") if isinstance(data.get("valuation"), dict) else {}
    rt_d = data.get("route") if isinstance(data.get("route"), dict) else {}
    is_lender = (val_d.get("model_type") == "excess_return"
                 or str(rt_d.get("route_id", "")) == "financial_services")
    candidates: list[dict] = []
    for section, dot_key, template, scale in _CLAIM_SPECS:
        if is_lender and dot_key == "valuation.wacc":
            continue
        if dot_key not in valid_keys:
            continue
        node: Any = data
        for part in dot_key.split("."):
            node = node.get(part) if isinstance(node, dict) else None
        number = _num(node)
        if number is None:
            continue
        shown = number * scale if scale != 1.0 and abs(number) <= 1.0 else number
        candidates.append({"section": section, "claim": template.format(shown), "evidence_ref": dot_key,
                           "reasoning": "Derived directly from the locked TruthObject valuation output."})
    try:
        from ai_analyst import validate_ai_claims  # pure-Python gatekeeper; no model is called
    except Exception:  # noqa: BLE001 - claims are read straight from TruthObject leaves
        return candidates
    accepted, _ = validate_ai_claims(verifier_claims(candidates), truth_obj)
    display = {c["evidence_ref"]: c["claim"] for c in candidates}
    return [{**c, "claim": display.get(str(c.get("evidence_ref")), c.get("claim"))} for c in accepted]


def _ar_claims(ar_extract: dict | None, quotes: list[tuple[str, str]]) -> list[dict]:
    """One verified row per Section 1 quote, confirmed by text match on the cited page."""
    pages: dict[str, list[str]] = {}
    for page_id, _, text in _ar_pages(_dict(ar_extract)):
        flat = " ".join(text.split()).replace("\u2014", "-").replace("\u2013", "-")
        pages.setdefault(page_id, []).append(flat)
    return [{"section": "executive_thesis", "claim": f'"{line}"', "quote": line,
             "evidence_ref": _page_label(page_id),
             "reasoning": "Verbatim text match on the cited annual report page."}
            for page_id, line in quotes if any(line in text for text in pages.get(page_id, []))]


# --------------------------------------------------------------------------- #
# Public entry point
# --------------------------------------------------------------------------- #
def generate_research_narrative(truth_obj: TruthObject, api_key: str | None = None,
                                ar_extract: dict | None = None, *,
                                models: Sequence[str] | None = None,
                                progress_callback: Callable[[str], None] | None = None,
                                depth_mode: str | None = None) -> dict:
    """Build the Research Mode narrative and claim ledger.  Never mutates its inputs.

    Args:
        truth_obj: The valuation contract from ``build_truth_object``.
        api_key: Ignored.  Kept so existing callers do not change.
        ar_extract: Optional output of ``ar_extractor.extract_ar_sections`` for page citations.
        models: Ignored.  Kept so existing callers do not change.
        progress_callback: Optional receiver for short status messages.
        depth_mode: ``"student"`` adds a plain-language line to each chapter; anything else is
            the concise professional register.
    """
    started = time.monotonic()
    if progress_callback is not None:
        try:
            progress_callback("Writing deterministic research chapters...")
        except Exception:  # noqa: BLE001 - a UI fault must not break the narrative
            pass

    data = truth_obj.to_dict()
    sections = _Sections(build_sections(data, ar_extract, depth_mode))
    claims = _deterministic_claims(truth_obj, data)

    highlights = ar_highlights(ar_extract)
    pages = sorted({page for items in highlights.values() for page, _ in items})
    ar_claims = _ar_claims(ar_extract, highlights.get("commentary", []))

    return {
        "truth_hash": truth_obj.truth_hash,
        "mode": "deterministic",
        "model_used": None,
        "ai_role_banner": DETERMINISTIC_BANNER,
        "sections": sections,
        "validated_claims": claims,
        "ar_claims": ar_claims,
        "rejected_claims": [],
        "ai_ledger": {
            "total_claims_proposed": len(claims),
            "accepted_count": len(claims),
            "rejected_count": 0,
            "ar_extracts_checked": len(ar_claims),
            "ar_pages_cited": pages,
            "truth_keys_cited": sorted({c["evidence_ref"] for c in claims}),
            "elapsed_sec": round(time.monotonic() - started, 3),
        },
    }
