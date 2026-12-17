"""excel_sotp.py - live-formula Sum-of-the-Parts (SOTP) worksheet writer for MANTIS.

Engineered by Dinu Denny Culas.

Adds a single ``SOTP Valuation`` worksheet to an existing ``xlsxwriter.Workbook``.  Every derived number on the
sheet is a live Excel formula; hard inputs are blue, formulas are black.  The sheet is built from the dictionary
returned by ``dcf_engine.compute_sotp_valuation(...)`` and ties out to it (see Section 5 on the sheet).

Layout (columns A to J):
    Header block     title, MANTIS version, truth hash, valuation date, currency note
    Section 1        operating segments (metric x multiple, or direct EV) with Low / Base / High EV
    Section 2        listed associate and subsidiary stakes, kept separate from liquid treasury
    Section 3        enterprise-to-equity bridge (Low / Base / High), value per share, upside vs market
    Section 4        DCF vs SOTP triangulation check (live divergence and PASS / WARN flag)
    Section 5        Python tie-out audit (Excel recalculation vs the dictionary the sheet was built from)

Only ``xlsxwriter`` and the standard library are required.  ``dcf_engine.py`` and ``truth_object.py`` are not
imported or modified; the module consumes plain dictionaries.
"""
from __future__ import annotations

import math
from typing import Any

__all__ = ["write_sotp_sheet"]

MANTIS_VERSION: str = "4.0"

# --------------------------------------------------------------------------- #
# Style constants
# --------------------------------------------------------------------------- #
_FONT = "Calibri"
_NAVY = "#0F172A"
_BLUE = "#0000FF"      # hard-coded inputs
_BLACK = "#000000"     # formulas
_WHITE = "#FFFFFF"
_GREY = "#64748B"
_HDR_FILL = "#E2E8F0"
_TOT_FILL = "#F1F5F9"

_NUM = '#,##0.0;(#,##0.0);"-"'
_MULT = '0.0"x"'
_PRICE = '"\u20b9"#,##0.00;("\u20b9"#,##0.00)'
_PCT = "0.0%;(0.0%);0.0%"
_SCI = "0.00E+00"

_LAST_COL = "J"
_DIVERGENCE_LIMIT = 0.20
_WARN_TEXT = "WARN: >20% Divergence - Review Segment Mix & HoldCo Discount"
_PASS_TEXT = "PASS: Within 20% Triangulation Band"
_SOTP_BENCHMARK_NAME = "sotp value per share"

_REQUIRED_KEYS: tuple[str, ...] = (
    "segments", "associates", "operating_ev_cr", "associates_value_cr", "treasury_cash_and_investments_cr",
    "gross_debt_ex_leases_cr", "lease_liabilities_cr", "nci_market_value_cr", "preferred_stock_cr",
    "unfunded_pension_cr", "employee_options_cr", "equity_value_cr", "sotp_value_per_share", "price_low",
    "price_high", "premium_to_market_pct", "line_items", "shares_cr",
)
_BASIS_LABEL = {"ev_ebitda": "EBITDA", "ev_ebit": "EBIT", "ev_sales": "Revenue", "dcf": "Direct EV"}


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def _clean(text: Any) -> str:
    """Plain-text label: no em or en dashes, no stray whitespace."""
    out = str(text if text is not None else "")
    return out.replace("\u2014", "-").replace("\u2013", "-").strip()


def _num(value: Any, name: str) -> float:
    """Finite float or ``ValueError`` naming the offending field."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        raise ValueError(f"{name} must be numeric, got {value!r}.") from None
    if not math.isfinite(number):
        raise ValueError(f"{name} must be finite, got {value!r}.")
    return number


def _positive_or_none(value: Any) -> float | None:
    """Finite float > 0, else ``None`` (used for optional prices)."""
    if value is None:
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) and number > 0.0 else None


class _Formats:
    """Cached ``add_format`` factory so identical styles share one format object."""

    def __init__(self, workbook: Any) -> None:
        self._wb = workbook
        self._cache: dict[tuple, Any] = {}

    def get(self, *, num: str | None = None, color: str = _BLACK, bold: bool = False, italic: bool = False,
            bg: str | None = None, top: bool = False, bottom: bool = False, align: str | None = None,
            wrap: bool = False, size: int = 10, indent: int = 0) -> Any:
        key = (num, color, bold, italic, bg, top, bottom, align, wrap, size, indent)
        if key not in self._cache:
            props: dict[str, Any] = {"font_name": _FONT, "font_size": size, "font_color": color, "bold": bold,
                                     "italic": italic, "valign": "vcenter"}
            if num:
                props["num_format"] = num
            if bg:
                props["bg_color"] = bg
            if top:
                props["top"] = 1
            if bottom:
                props["bottom"] = 1
            if align:
                props["align"] = align
            if wrap:
                props["text_wrap"] = True
            if indent:
                props["indent"] = indent
            self._cache[key] = self._wb.add_format(props)
        return self._cache[key]


def _normalise(sotp_result: dict) -> dict:
    """Validate the ``compute_sotp_valuation`` dictionary and flatten it into plain floats."""
    if not isinstance(sotp_result, dict):
        raise ValueError("sotp_result must be the dict returned by compute_sotp_valuation(...).")
    missing = [k for k in _REQUIRED_KEYS if k not in sotp_result]
    if missing:
        raise ValueError("sotp_result is missing keys: " + ", ".join(missing))

    shares = _num(sotp_result["shares_cr"], "shares_cr")
    if shares <= 0.0:
        raise ValueError("shares_cr must be > 0.")

    segments: list[dict] = []
    for i, seg in enumerate(sotp_result["segments"] or []):
        label = f"segments[{i}]"
        ev, lo, hi = (_num(seg.get(k), f"{label}.{k}") for k in ("ev_cr", "ev_low_cr", "ev_high_cr"))
        method = seg.get("method")
        metric, mult = seg.get("metric_cr"), seg.get("multiple")
        direct = method == "dcf" or metric is None or mult is None
        row: dict[str, Any] = {"name": _clean(seg.get("name", f"Segment {i + 1}")), "direct": direct,
                               "basis": _BASIS_LABEL.get(method, "Direct EV" if direct else "EBITDA"),
                               "ev": ev, "ev_low": lo, "ev_high": hi, "weight": seg.get("weight")}
        if not direct:
            metric, mult = _num(metric, f"{label}.metric_cr"), _num(mult, f"{label}.multiple")
            # The engine returns the low / high EV, not the low / high multiple; recover them so that
            # EV = metric x multiple reproduces the engine to floating-point precision.
            row.update(metric=metric, mult=mult,
                       mult_low=lo / metric if metric > 0.0 else mult,
                       mult_high=hi / metric if metric > 0.0 else mult)
        segments.append(row)

    associates: list[dict] = []
    for i, item in enumerate(sotp_result["associates"] or []):
        label = f"associates[{i}]"
        stake = _num(item.get("stake_pct"), f"{label}.stake_pct")
        stake = stake / 100.0 if stake > 1.0 else stake
        mcap = _num(item.get("associate_mcap_cr"), f"{label}.associate_mcap_cr")
        disc = _num(item.get("holdco_discount", 0.0), f"{label}.holdco_discount")
        associates.append({"name": _clean(item.get("name", f"Associate {i + 1}")), "mcap": mcap, "stake": stake,
                           "disc": disc, "gross": mcap * stake, "net": mcap * stake * (1.0 - disc)})

    out: dict[str, Any] = {"segments": segments, "associates": associates, "shares": shares}
    for key in ("operating_ev_cr", "associates_value_cr", "treasury_cash_and_investments_cr",
                "gross_debt_ex_leases_cr", "lease_liabilities_cr", "nci_market_value_cr", "preferred_stock_cr",
                "unfunded_pension_cr", "employee_options_cr", "equity_value_cr", "sotp_value_per_share",
                "price_low", "price_high"):
        out[key] = _num(sotp_result[key], key)
    out["claims"] = [
        ("Less: Gross Debt (Ex-Leases)", out["gross_debt_ex_leases_cr"],
         "Gross borrowings only; cash is added once in the treasury line"),
        ("Less: Ind AS 116 Lease Liabilities", out["lease_liabilities_cr"],
         "Kept separate so leases are never counted inside debt"),
        ("Less: Market-Value Non-Controlling Interest (NCI)", out["nci_market_value_cr"],
         "NCI at market value, not book"),
        ("Less: Preferred Stock", out["preferred_stock_cr"], "Other claim on equity"),
        ("Less: Unfunded Pension", out["unfunded_pension_cr"], "Other claim on equity"),
        ("Less: Employee Options", out["employee_options_cr"], "Other claim on equity"),
    ]
    return out


# --------------------------------------------------------------------------- #
# Public API
# --------------------------------------------------------------------------- #
def write_sotp_sheet(workbook, sotp_result: dict, *, company_name: str, ticker: str, truth_hash: str = "",
                     valuation_date: str = "", current_price: float | None = None,
                     dcf_intrinsic_price: float | None = None, triangulation: dict | None = None,
                     sheet_name: str = "SOTP Valuation") -> dict:
    """Add a live-formula SOTP worksheet to ``workbook`` and return a cell-reference map.

    Args:
        workbook: An open ``xlsxwriter.Workbook``.
        sotp_result: Dictionary from ``dcf_engine.compute_sotp_valuation(...)``.
        company_name, ticker: Used in the sheet title.
        truth_hash: Optional ``TRUTH-XXXXXXXXXX`` identifier shown in the header block.
        valuation_date: Optional valuation date text shown in the header block.
        current_price: Market price per share.  Falls back to ``sotp_result["current_price"]`` when absent.
        dcf_intrinsic_price: Consolidated DCF value per share for the Section 4 triangulation.  Falls back to
            ``triangulation["dcf_price"]`` (the ``truth_object.compute_triangulation`` output) when absent.
        triangulation: Optional ``truth_object`` triangulation dict; supplies the DCF fallback, its message, and
            any non-SOTP benchmarks (for example the peer median price).
        sheet_name: Worksheet name (Excel limits apply: 31 characters, no ``[]:*?/\\``).

    Returns:
        Cell-reference map for ``excel_builder.py``; see the ``Interface Contract Summary`` at the end of this file.

    Raises:
        ValueError: ``sotp_result`` is missing required keys or contains non-finite numbers.
    """
    d = _normalise(sotp_result)
    segs, assocs = d["segments"], d["associates"]
    shares = d["shares"]

    title = f"{_clean(company_name)} ({_clean(ticker)}) - Sum-of-the-Parts (SOTP) Valuation"
    price_in = _positive_or_none(current_price)
    if price_in is None:
        price_in = _positive_or_none(sotp_result.get("current_price"))
    tri = triangulation if isinstance(triangulation, dict) else {}
    dcf_raw = dcf_intrinsic_price if dcf_intrinsic_price is not None else tri.get("dcf_price")
    dcf_price = _positive_or_none(dcf_raw)

    ws = workbook.add_worksheet(sheet_name)
    fm = _Formats(workbook)
    quoted = sheet_name.replace("'", "''")

    def xref(cell: str) -> str:
        return f"'{quoted}'!{cell}"

    # ---- low-level writers ------------------------------------------------ #
    def put(cell: str, kind: str, content: Any, cached: Any = None, *, num: str = _NUM, bold: bool = False,
            top: bool = False, bg: str | None = None, align: str | None = None) -> None:
        """kind: 'in' blue number, 'f' black formula, 'txt' grey right-aligned note text."""
        if kind == "in":
            ws.write_number(cell, content, fm.get(num=num, color=_BLUE, bold=bold, top=top, bg=bg, align=align))
        elif kind == "f":
            ws.write_formula(cell, content, fm.get(num=num, color=_BLACK, bold=bold, top=top, bg=bg, align=align),
                             cached if cached is not None else 0)
        else:
            ws.write_string(cell, content, fm.get(color=_GREY, top=top, bg=bg, align=align or "right"))

    def label(cell: str, text: str, *, bold: bool = False, italic: bool = False, top: bool = False,
              bg: str | None = None, color: str = _BLACK, align: str = "left") -> None:
        ws.write_string(cell, text, fm.get(bold=bold, italic=italic, top=top, bg=bg, color=color, align=align))

    def banner(row: int, text: str) -> None:
        ws.merge_range(f"A{row}:{_LAST_COL}{row}", text, fm.get(color=_WHITE, bg=_NAVY, bold=True, size=11))
        ws.set_row(row - 1, 20)

    def col_headers(row: int, labels: list[str], height: float = 32.0) -> None:
        for i, text in enumerate(labels):
            ws.write_string(row - 1, i, text, fm.get(bold=True, bg=_HDR_FILL, bottom=True, wrap=True,
                                                     align="left" if i == 0 else "center"))
        ws.set_row(row - 1, height)

    def status_formats() -> tuple[Any, Any]:
        good = workbook.add_format({"bg_color": "#DCFCE7", "font_color": "#166534", "bold": True})
        bad = workbook.add_format({"bg_color": "#FEE2E2", "font_color": "#991B1B", "bold": True})
        return good, bad

    good_fmt, bad_fmt = status_formats()

    def flag_cells(rng: str) -> None:
        ws.conditional_format(rng, {"type": "text", "criteria": "begins with", "value": "PASS", "format": good_fmt})
        for word in ("WARN", "FAIL"):
            ws.conditional_format(rng, {"type": "text", "criteria": "begins with", "value": word, "format": bad_fmt})

    # ---- sheet furniture --------------------------------------------------- #
    ws.hide_gridlines(2)
    ws.set_tab_color(_NAVY)
    ws.set_column("A:A", 52)
    ws.set_column("B:D", 18)
    ws.set_column(f"E:{_LAST_COL}", 17)

    # ---- header block ------------------------------------------------------ #
    ws.merge_range(f"A1:{_LAST_COL}1", title, fm.get(bold=True, size=14, color=_NAVY))
    ws.set_row(0, 24)
    ws.merge_range(f"A2:{_LAST_COL}2", f"MANTIS v{MANTIS_VERSION}" if str(MANTIS_VERSION)[:1].isdigit() else "MANTIS", fm.get(bold=True, color=_GREY))
    label("A3", "Truth Hash", bold=True)
    ws.merge_range("B3:D3", _clean(truth_hash) or "n/a", fm.get(align="left"))
    label("A4", "Valuation Date", bold=True)
    ws.merge_range("B4:D4", _clean(valuation_date) or "n/a", fm.get(align="left"))
    ws.merge_range(f"A5:{_LAST_COL}5", "All figures in INR Crore except per-share values",
                   fm.get(italic=True, color=_GREY))

    # ======================================================================= #
    # Section 1: operating segments
    # ======================================================================= #
    r = 7
    banner(r, "SECTION 1: OPERATING SEGMENTS (ENTERPRISE VALUE BY SEGMENT)")
    r += 1
    col_headers(r, ["Segment Name", "Basis (EBITDA / EBIT / Revenue / Direct EV)", "Metric (INR Cr)",
                    "Multiple Low", "Multiple Base", "Multiple High", "EV Low (INR Cr)", "EV Base (INR Cr)",
                    "EV High (INR Cr)", "% of Operating EV"], height=44.0)
    r += 1
    seg_first = r
    seg_tot = seg_first + max(len(segs), 1)
    sum_low = sum(s["ev_low"] for s in segs)
    sum_base = sum(s["ev"] for s in segs)
    sum_high = sum(s["ev_high"] for s in segs)

    if not segs:
        label(f"A{r}", "None modeled", italic=True, color=_GREY)
        ws.write_string(f"B{r}", "-", fm.get(color=_GREY, align="center"))
        for col in "CDEF":
            put(f"{col}{r}", "txt", "n/a")
        for col in "GHI":
            put(f"{col}{r}", "in", 0.0)
        put(f"J{r}", "txt", "n/a")
        r += 1
    for s in segs:
        label(f"A{r}", s["name"])
        ws.write_string(f"B{r}", s["basis"], fm.get(align="center"))
        if s["direct"]:
            for col in "CDEF":
                put(f"{col}{r}", "txt", "n/a")
            put(f"G{r}", "in", s["ev_low"])
            put(f"H{r}", "in", s["ev"])
            put(f"I{r}", "in", s["ev_high"])
        else:
            put(f"C{r}", "in", s["metric"])
            put(f"D{r}", "in", s["mult_low"], num=_MULT)
            put(f"E{r}", "in", s["mult"], num=_MULT)
            put(f"F{r}", "in", s["mult_high"], num=_MULT)
            # MAX(metric, 0) reproduces the engine rule that a non-positive metric is valued at zero.
            put(f"G{r}", "f", f"=MAX(C{r},0)*D{r}", s["ev_low"])
            put(f"H{r}", "f", f"=MAX(C{r},0)*E{r}", s["ev"])
            put(f"I{r}", "f", f"=MAX(C{r},0)*F{r}", s["ev_high"])
        weight = s["weight"]
        w_cached: Any = float(weight) if isinstance(weight, (int, float)) and math.isfinite(weight) else "n/a"
        put(f"J{r}", "f", f'=IF($H${seg_tot}>0,H{r}/$H${seg_tot},"n/a")', w_cached, num=_PCT)
        r += 1

    seg_last = r - 1
    assert r == seg_tot
    label(f"A{r}", "Total Operating Enterprise Value", bold=True, top=True, bg=_TOT_FILL)
    for col in "BCDEF":
        ws.write_blank(f"{col}{r}", None, fm.get(top=True, bg=_TOT_FILL))
    put(f"G{r}", "f", f"=SUM(G{seg_first}:G{seg_last})", sum_low, bold=True, top=True, bg=_TOT_FILL)
    put(f"H{r}", "f", f"=SUM(H{seg_first}:H{seg_last})", sum_base, bold=True, top=True, bg=_TOT_FILL)
    put(f"I{r}", "f", f"=SUM(I{seg_first}:I{seg_last})", sum_high, bold=True, top=True, bg=_TOT_FILL)
    w_total = sum(float(s["weight"]) for s in segs
                  if isinstance(s["weight"], (int, float)) and math.isfinite(s["weight"]))
    put(f"J{r}", "f", f"=SUM(J{seg_first}:J{seg_last})", w_total, num=_PCT, bold=True, top=True, bg=_TOT_FILL)
    op_tot_row = r

    # ======================================================================= #
    # Section 2: listed associates (separate from liquid treasury)
    # ======================================================================= #
    r += 2
    banner(r, "SECTION 2: LISTED ASSOCIATE & SUBSIDIARY STAKES (SEPARATE FROM LIQUID TREASURY)")
    r += 1
    col_headers(r, ["Associate Name", "Listed Market Cap (INR Cr)", "Stake %", "Gross Stake Value (INR Cr)",
                    "HoldCo / Tax Discount %", "Net Attributable Value (INR Cr)"], height=32.0)
    r += 1
    as_first = r
    if not assocs:
        label(f"A{r}", "None modeled", italic=True, color=_GREY)
        put(f"B{r}", "in", 0.0)
        put(f"C{r}", "in", 0.0, num=_PCT)
        put(f"D{r}", "f", f"=B{r}*C{r}", 0.0)
        put(f"E{r}", "in", 0.0, num=_PCT)
        put(f"F{r}", "f", f"=D{r}*(1-E{r})", 0.0)
        r += 1
    for a in assocs:
        label(f"A{r}", a["name"])
        put(f"B{r}", "in", a["mcap"])
        put(f"C{r}", "in", a["stake"], num=_PCT)
        put(f"D{r}", "f", f"=B{r}*C{r}", a["gross"])
        put(f"E{r}", "in", a["disc"], num=_PCT)
        put(f"F{r}", "f", f"=D{r}*(1-E{r})", a["net"])
        r += 1
    as_last = r - 1
    label(f"A{r}", "Total Listed Associates (Net Attributable)", bold=True, top=True, bg=_TOT_FILL)
    ws.write_blank(f"B{r}", None, fm.get(top=True, bg=_TOT_FILL))
    ws.write_blank(f"C{r}", None, fm.get(top=True, bg=_TOT_FILL))
    put(f"D{r}", "f", f"=SUM(D{as_first}:D{as_last})", sum(a["gross"] for a in assocs), bold=True, top=True,
        bg=_TOT_FILL)
    ws.write_blank(f"E{r}", None, fm.get(top=True, bg=_TOT_FILL))
    assoc_net = sum(a["net"] for a in assocs)
    put(f"F{r}", "f", f"=SUM(F{as_first}:F{as_last})", assoc_net, bold=True, top=True, bg=_TOT_FILL)
    as_tot_row = r
    r += 1
    label(f"A{r}", "Stake value = listed market cap x stake % x (1 - discount). Cash and treasury investments "
                   "are NOT included here; see Section 3.", italic=True, color=_GREY)

    # ======================================================================= #
    # Section 3: enterprise-to-equity bridge
    # ======================================================================= #
    r += 2
    banner(r, "SECTION 3: SOTP ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    r += 1
    col_headers(r, ["Bridge Item (INR Cr)", "Low", "Base", "High", "Source / Note"], height=20.0)
    ws.merge_range(f"E{r}:{_LAST_COL}{r}", "Source / Note",
                   fm.get(bold=True, bg=_HDR_FILL, bottom=True, align="left"))
    r += 1

    def note(row: int, text: str) -> None:
        ws.write_string(f"E{row}", text, fm.get(italic=True, color=_GREY, align="left", indent=1))

    treasury = d["treasury_cash_and_investments_cr"]
    claims_total = sum(c[1] for c in d["claims"])
    eq_low = sum_low + assoc_net + treasury - claims_total
    eq_base = sum_base + assoc_net + treasury - claims_total
    eq_high = sum_high + assoc_net + treasury - claims_total

    # Operating EV
    ev_row = r
    label(f"A{r}", "Operating Enterprise Value (Sum of Segments)")
    put(f"B{r}", "f", f"=G{op_tot_row}", sum_low)
    put(f"C{r}", "f", f"=H{op_tot_row}", sum_base)
    put(f"D{r}", "f", f"=I{op_tot_row}", sum_high)
    note(r, "Section 1 totals (EV Low / Base / High)")
    r += 1
    # Associates
    assoc_row = r
    label(f"A{r}", "Plus: Listed Associates Net Value")
    for col in "BCD":
        put(f"{col}{r}", "f", f"=$F${as_tot_row}", assoc_net)
    note(r, "Section 2 net attributable subtotal (held constant across cases)")
    r += 1
    # Treasury
    treas_row = r
    label(f"A{r}", "Plus: Liquid Treasury Cash & Investments")
    put(f"C{r}", "in", treasury)
    put(f"B{r}", "f", f"=C{r}", treasury)
    put(f"D{r}", "f", f"=C{r}", treasury)
    note(r, "Cash plus treasury investments; excludes the listed stakes in Section 2")
    r += 1
    # Gross asset value
    gav_row = r
    label(f"A{r}", "Gross Asset Value", bold=True, top=True, bg=_TOT_FILL)
    for col, ev in (("B", sum_low), ("C", sum_base), ("D", sum_high)):
        put(f"{col}{r}", "f", f"=SUM({col}{ev_row}:{col}{treas_row})", ev + assoc_net + treasury, bold=True,
            top=True, bg=_TOT_FILL)
    r += 1
    # Claims
    claim_first = r
    for text, value, why in d["claims"]:
        label(f"A{r}", text)
        put(f"C{r}", "in", value)
        put(f"B{r}", "f", f"=C{r}", value)
        put(f"D{r}", "f", f"=C{r}", value)
        note(r, why)
        r += 1
    claim_last = r - 1
    claims_row = r
    label(f"A{r}", "Total Claims Ahead of Equity", bold=True, top=True, bg=_TOT_FILL)
    for col in "BCD":
        put(f"{col}{r}", "f", f"=SUM({col}{claim_first}:{col}{claim_last})", claims_total, bold=True, top=True,
            bg=_TOT_FILL)
    r += 1
    # Equity
    eq_row = r
    label(f"A{r}", "SOTP Equity Value (INR Cr)", bold=True, top=True, bg=_HDR_FILL)
    for col, val in (("B", eq_low), ("C", eq_base), ("D", eq_high)):
        put(f"{col}{r}", "f", f"={col}{gav_row}-{col}{claims_row}", val, bold=True, top=True, bg=_HDR_FILL)
    r += 2
    # Shares
    sh_row = r
    label(f"A{r}", "Fully Diluted Shares (Cr)")
    put(f"C{r}", "in", shares, num="#,##0.0000")
    put(f"B{r}", "f", f"=C{r}", shares, num="#,##0.0000")
    put(f"D{r}", "f", f"=C{r}", shares, num="#,##0.0000")
    note(r, "Share bridge count passed to compute_sotp_valuation")
    r += 1
    # Value per share
    price_row = r
    p_low, p_base, p_high = eq_low / shares, eq_base / shares, eq_high / shares
    label(f"A{r}", "SOTP Value / Share (INR)", bold=True, top=True, bg=_HDR_FILL)
    for col, val in (("B", p_low), ("C", p_base), ("D", p_high)):
        put(f"{col}{r}", "f", f"={col}{eq_row}/{col}{sh_row}", val, num=_PRICE, bold=True, top=True, bg=_HDR_FILL)
    r += 1
    # Current price
    cp_row = r
    label(f"A{r}", "Current Market Price (INR)")
    if price_in is not None:
        put(f"C{r}", "in", price_in, num=_PRICE)
        put(f"B{r}", "f", f"=C{r}", price_in, num=_PRICE)
        put(f"D{r}", "f", f"=C{r}", price_in, num=_PRICE)
    else:
        for col in "BCD":
            put(f"{col}{r}", "txt", "n/a")
        note(r, "Market price not supplied")
    r += 1
    # Upside
    up_row = r
    label(f"A{r}", "Implied Upside / (Downside) vs Current Price", bold=True)
    for col, val in (("B", p_low), ("C", p_base), ("D", p_high)):
        if price_in is not None:
            put(f"{col}{r}", "f", f'=IF(ISNUMBER({col}{cp_row}),{col}{price_row}/{col}{cp_row}-1,"n/a")',
                val / price_in - 1.0, num=_PCT, bold=True)
        else:
            put(f"{col}{r}", "txt", "n/a")

    # ======================================================================= #
    # Section 4: triangulation
    # ======================================================================= #
    r += 2
    banner(r, "SECTION 4: VALUATION TRIANGULATION CHECK (DCF VS SOTP)")
    r += 1
    div_cell: str | None = None
    check_cell: str | None = None
    if dcf_price is not None:
        col_headers(r, ["Comparison", "Consolidated DCF Value / Share", "SOTP Base Value / Share",
                        "% Divergence (SOTP vs DCF)", "Triangulation Check"], height=32.0)
        ws.merge_range(f"E{r}:{_LAST_COL}{r}", "Triangulation Check",
                       fm.get(bold=True, bg=_HDR_FILL, bottom=True, align="center"))
        r += 1
        tri_row = r
        div = (p_base - dcf_price) / dcf_price
        label(f"A{r}", "Consolidated DCF vs SOTP (Base)")
        put(f"B{r}", "in", dcf_price, num=_PRICE)
        put(f"C{r}", "f", f"=C{price_row}", p_base, num=_PRICE)
        put(f"D{r}", "f", f"=(C{r}-B{r})/B{r}", div, num=_PCT, bold=True)
        flag = _WARN_TEXT if abs(div) > _DIVERGENCE_LIMIT else _PASS_TEXT
        flag_fmt = fm.get(bold=True, align="left")
        ws.merge_range(f"E{r}:{_LAST_COL}{r}", "", flag_fmt)
        ws.write_formula(f"E{r}", f'=IF(ABS(D{r})>0.20,"{_WARN_TEXT}","{_PASS_TEXT}")', flag_fmt, flag)
        flag_cells(f"E{r}:{_LAST_COL}{r}")
        div_cell, check_cell = f"D{tri_row}", f"E{tri_row}"
        r += 1
        label(f"A{r}", "Divergence is measured against the DCF value; the band is +/-20%.", italic=True,
              color=_GREY)
    else:
        reason = ("DCF value per share is not positive; divergence is undefined." if dcf_raw is not None
                  else "DCF intrinsic price not supplied; triangulation not performed.")
        label(f"A{r}", reason, italic=True, color=_GREY)

    # Other benchmarks (for example the peer median price) from the truth-object triangulation dict
    peers = [c for c in (tri.get("comparisons") or [])
             if isinstance(c, dict) and _clean(c.get("benchmark_name")).lower() != _SOTP_BENCHMARK_NAME
             and _positive_or_none(c.get("benchmark_price")) is not None]
    if peers:
        r += 2
        col_headers(r, ["Other Benchmark", "Benchmark Price / Share", "SOTP Base Value / Share",
                        "% Divergence (SOTP vs Benchmark)", "Triangulation Check"], height=32.0)
        ws.merge_range(f"E{r}:{_LAST_COL}{r}", "Triangulation Check",
                       fm.get(bold=True, bg=_HDR_FILL, bottom=True, align="center"))
        r += 1
        for comp in peers:
            bench = float(comp["benchmark_price"])
            bdiv = (p_base - bench) / bench
            label(f"A{r}", _clean(comp.get("benchmark_name")))
            put(f"B{r}", "in", bench, num=_PRICE)
            put(f"C{r}", "f", f"=C{price_row}", p_base, num=_PRICE)
            put(f"D{r}", "f", f"=(C{r}-B{r})/B{r}", bdiv, num=_PCT, bold=True)
            bflag = _WARN_TEXT if abs(bdiv) > _DIVERGENCE_LIMIT else _PASS_TEXT
            bfmt = fm.get(bold=True, align="left")
            ws.merge_range(f"E{r}:{_LAST_COL}{r}", "", bfmt)
            ws.write_formula(f"E{r}", f'=IF(ABS(D{r})>0.20,"{_WARN_TEXT}","{_PASS_TEXT}")', bfmt, bflag)
            flag_cells(f"E{r}:{_LAST_COL}{r}")
            r += 1
        r -= 1
    msg = _clean(tri.get("message")) if tri else ""
    if msg:
        r += 1
        ws.merge_range(f"A{r}:{_LAST_COL}{r}", "Truth object note: " + msg,
                       fm.get(italic=True, color=_GREY, wrap=True, align="left"))
        ws.set_row(r - 1, 30)

    # ======================================================================= #
    # Section 5: Python tie-out
    # ======================================================================= #
    r += 2
    banner(r, "SECTION 5: PYTHON TIE-OUT (EXCEL RECALCULATION VS compute_sotp_valuation)")
    r += 1
    col_headers(r, ["Check", "Python Value", "Excel Value", "Difference", "Status"], height=20.0)
    r += 1
    tie_first = r
    ties = [
        ("Operating Enterprise Value (Base, INR Cr)", d["operating_ev_cr"], f"=H{op_tot_row}", sum_base, _NUM),
        ("Listed Associates Net Value (INR Cr)", d["associates_value_cr"], f"=F{as_tot_row}", assoc_net, _NUM),
        ("Liquid Treasury Cash & Investments (INR Cr)", treasury, f"=C{treas_row}", treasury, _NUM),
        ("SOTP Equity Value (Base, INR Cr)", d["equity_value_cr"], f"=C{eq_row}", eq_base, _NUM),
        ("SOTP Value / Share (Low)", d["price_low"], f"=B{price_row}", p_low, _PRICE),
        ("SOTP Value / Share (Base)", d["sotp_value_per_share"], f"=C{price_row}", p_base, _PRICE),
        ("SOTP Value / Share (High)", d["price_high"], f"=D{price_row}", p_high, _PRICE),
    ]
    for text, py, formula, excel_val, nf in ties:
        label(f"A{r}", text)
        put(f"B{r}", "in", py, num=nf)
        put(f"C{r}", "f", formula, excel_val, num=nf)
        put(f"D{r}", "f", f"=C{r}-B{r}", excel_val - py, num=_SCI)
        ok = abs(excel_val - py) <= 1e-9 * max(1.0, abs(py))
        ws.write_formula(f"E{r}", f'=IF(ABS(D{r})<=1E-9*MAX(1,ABS(B{r})),"PASS","FAIL")',
                         fm.get(bold=True, align="center"), "PASS" if ok else "FAIL")
        r += 1
    tie_last = r - 1
    all_ok = all(abs(t[3] - t[1]) <= 1e-9 * max(1.0, abs(t[1])) for t in ties)
    label(f"A{r}", "Overall Tie-Out (relative tolerance 1E-9)", bold=True, top=True, bg=_TOT_FILL)
    for col in "BCD":
        ws.write_blank(f"{col}{r}", None, fm.get(top=True, bg=_TOT_FILL))
    ws.write_formula(f"E{r}", f'=IF(COUNTIF(E{tie_first}:E{tie_last},"PASS")={len(ties)},"PASS","FAIL")',
                     fm.get(bold=True, align="center", top=True, bg=_TOT_FILL), "PASS" if all_ok else "FAIL")
    tie_status_row = r
    flag_cells(f"E{tie_first}:E{tie_status_row}")
    last_row = r

    # ---- freeze, print ----------------------------------------------------- #
    ws.freeze_panes(5, 1)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)
    ws.center_horizontally()
    ws.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.6)
    ws.print_area(f"A1:{_LAST_COL}{last_row}")
    ws.repeat_rows(0, 1)
    ws.set_footer(f"&L&8{f'MANTIS v{MANTIS_VERSION}' if str(MANTIS_VERSION)[:1].isdigit() else 'MANTIS'} SOTP&R&8Page &P of &N")

    return {
        "sheet_name": sheet_name,
        "operating_ev_cell": xref(f"H{op_tot_row}"),
        "equity_value_cell": xref(f"C{eq_row}"),
        "sotp_low_cell": xref(f"B{price_row}"),
        "sotp_base_cell": xref(f"C{price_row}"),
        "sotp_high_cell": xref(f"D{price_row}"),
        "python_base_price": float(d["sotp_value_per_share"]),
        # Additive keys (None when the underlying block is not on the sheet)
        "upside_base_cell": xref(f"C{up_row}") if price_in is not None else None,
        "divergence_cell": xref(div_cell) if div_cell else None,
        "triangulation_check_cell": xref(check_cell) if check_cell else None,
        "tieout_status_cell": xref(f"E{tie_status_row}"),
    }


# --------------------------------------------------------------------------- #
# Interface Contract Summary (Phase 13B, excel_builder.py)
# --------------------------------------------------------------------------- #
# 1. write_sotp_sheet(workbook, sotp_result: dict, *, company_name: str, ticker: str, truth_hash: str = "", valuation_date: str = "", current_price: float | None = None, dcf_intrinsic_price: float | None = None, triangulation: dict | None = None, sheet_name: str = "SOTP Valuation") -> dict
# 2. Input: sotp_result is the compute_sotp_valuation(...) dict; the tab is live formulas (blue = inputs, black = formulas) with a Section 5 Python tie-out.
# 3. Required keys returned: sheet_name, operating_ev_cell, equity_value_cell, sotp_low_cell, sotp_base_cell, sotp_high_cell, python_base_price (float).
# 4. Additive keys returned: upside_base_cell, divergence_cell, triangulation_check_cell (None if no DCF price), tieout_status_cell; refs are quoted as 'Sheet'!Cell.
# 5. Raises ValueError on missing or non-finite sotp_result fields; depends only on xlsxwriter and the standard library.
