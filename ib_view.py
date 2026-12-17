"""MANTIS IB Tool. Engineered by Dinu Denny Culas.

One calm, ad-ready page that renders a locked valuation for two depths:

    student        the story in plain words, a few drivers, one idea per chart
    professional   the same story plus bridge detail, forensics, cross-checks, SOTP and exports

The module only reads. Numbers come from the TruthObject, the Plotly charts and HTML components
come from ui_theme, and every tooltip and guide link comes from guide_page.

Wiring in app.py:
    ui_theme.inject_theme("ib")
    ib_view.render_ib_view(company, assumptions, result, truth_obj, depth_mode="professional",
                           verification=verify_report_accuracy(truth_obj, validated, rejected),
                           ai_audit_log=log, on_apply_overrides=apply_fn, on_run_sotp=sotp_fn,
                           on_build_excel=lambda: excel_bytes, on_build_tearsheet=lambda: pdf_bytes,
                           on_build_card_png=lambda: png_bytes, on_build_ic_zip=lambda: zip_bytes)

Callback contracts:
    on_apply_overrides(overrides)
        overrides maps a DCFAssumptions field to its new value. Only drivers the user changed are
        sent, rates are decimals (0.125 means 12.5%), money is INR Crores, toggles are bools.
    on_run_sotp(segments, stakes, holdco_discount)
        segments  [{"name": str, "metric_cr": float, "multiple": float}]
        stakes    [{"name": str, "stake_pct": float, "market_cap_cr": float}]
        holdco_discount  decimal, for example 0.20
    on_build_*()
        Lazy. Called only when the user presses Prepare, and must return bytes.

Money is in INR Crores unless a label says otherwise.
"""
from __future__ import annotations

import html
import inspect
import math
import re
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, Callable

import pandas as pd
import streamlit as st

import export_pack
import guide_page
import ui_theme
from truth_object import (
    BADGE_FAILED,
    BADGE_VERIFIED,
    CONTINGENT_REVIEW_PCT,
    RPT_REVIEW_PCT,
    diff_truth_objects,
    serialize_truth_snapshot,
    verify_report_accuracy,
)

if TYPE_CHECKING:
    from dcf_engine import DCFAssumptions, DCFResult
    from ingest import CompanyFinancials
    from truth_object import TruthObject

__all__ = ["render_ib_view"]

MODE = "ib"
GAP = 32  # vertical breathing room between blocks, in px

_MODEL_LABELS = {
    "fcff": "FCFF DCF",
    "excess_return": "Excess return model",
    "normalized_fcff": "Normalized FCFF DCF",
    "convergence_fcff": "Convergence FCFF DCF",
}

# DCFResult attributes tried in order for the forecast table and the ROIC sensitivity grid
_PROJECTION_ATTRS = ("projection_df", "projections_df", "projections", "forecast_df", "forecast",
                     "projected_df", "projection_table", "dcf_table")
_ROIC_GRID_ATTRS = ("sensitivity_wacc_vs_roic", "sensitivity_wacc_vs_terminal_roic", "sensitivity_roic_vs_wacc")
_YEAR_COLS = ("year", "fiscal_year", "fy")
_EBIT_COLS = ("ebit", "operating_income", "operating_profit")

_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


# ---------------------------------------------------------------- Context
@dataclass(frozen=True)
class _Ctx:
    company: Any
    assumptions: Any
    result: Any
    truth: Any
    student: bool
    lender: bool

    @property
    def uid(self) -> str:
        return str(self.truth.truth_hash)

    def key(self, name: str) -> str:
        return f"ib_{name}_{self.uid}"


# ---------------------------------------------------------------- Small helpers
def _num(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _inr(value: Any, places: int = 0) -> str:
    n = _num(value)
    return "n/a" if n is None else f"INR {n:,.{places}f} Cr"


def _price(value: Any) -> str:
    n = _num(value)
    return "n/a" if n is None else f"INR {n:,.2f}"


def _pct(value: Any, places: int = 1) -> str:
    """Decimal rate to percent text."""
    n = _num(value)
    return "n/a" if n is None else f"{100.0 * n:.{places}f}%"


def _pp(value: Any, places: int = 1) -> str:
    """Value already in percent points."""
    n = _num(value)
    return "n/a" if n is None else f"{n:.{places}f}%"


def _times(value: Any) -> str:
    n = _num(value)
    return "n/a" if n is None else f"{n:.2f}x"


def _signed_pct(value: Any, suffix: str = "") -> str:
    n = _num(value)
    return "" if n is None else f"{n:+.1f}%{suffix}"


def _is_script_control(exc: BaseException) -> bool:
    return type(exc).__name__ in {"RerunException", "StopException", "ScriptControlException"}


def _safe_name(text: Any) -> str:
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", str(text or "company")).strip("_") or "company"


def _route_label(route: dict) -> str:
    for key in ("label", "route_label", "name", "display_name"):
        if route.get(key):
            return str(route[key])
    rid = route.get("route_id")
    return str(rid).replace("_", " ").capitalize() if rid else ""


# ---------------------------------------------------------------- Layout primitives
def _html(markup: str) -> None:
    st.markdown(markup, unsafe_allow_html=True)


def _gap(px: int = GAP) -> None:
    _html(f'<div style="height:{px}px"></div>')


def _section(title: str, subtitle: str = "") -> None:
    _html(ui_theme.render_section_header(title, subtitle, MODE))


def _cards(cards: list[tuple[str, str, str, str]], columns: int = 2) -> None:
    """cards: (label, value, delta, note). Rows of at most `columns` cards."""
    for start in range(0, len(cards), columns):
        cols = st.columns(columns)
        for col, (label, value, delta, note) in zip(cols, cards[start:start + columns]):
            with col:
                _html(ui_theme.render_metric_card(label, value, delta, note, MODE))


class _Raw(str):
    """Trusted HTML that _table must not escape."""


def _cell(value: Any) -> str:
    return str(value) if isinstance(value, _Raw) else html.escape("" if value is None else str(value))


def _table(headers: list[str], rows: list[list[Any]], numeric: tuple[int, ...] = ()) -> str:
    def align(i: int) -> str:
        return "right" if i in numeric else "left"

    head = "".join(f'<th style="text-align:{align(i)}">{html.escape(h)}</th>' for i, h in enumerate(headers))
    body = "".join(
        "<tr>" + "".join(f'<td style="text-align:{align(i)}">{_cell(c)}</td>' for i, c in enumerate(row)) + "</tr>"
        for row in rows)
    return f'<div style="overflow-x:auto"><table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>'


def _stretch_kwargs(fn: Callable) -> dict:
    """Full-width keyword that this Streamlit version understands for `fn`."""
    try:
        params = inspect.signature(fn).parameters
    except (TypeError, ValueError):
        return {}
    if "width" in params:
        return {"width": "stretch"}
    if "use_container_width" in params:
        return {"use_container_width": True}
    return {}


_PLOT_KW = _stretch_kwargs(st.plotly_chart)


def _chart(ctx: _Ctx, name: str, builder: Callable, *args: Any, **kwargs: Any) -> bool:
    """Build a ui_theme figure and draw it. A failing chart never takes the page down."""
    try:
        fig = builder(*args, mode=MODE, **kwargs)
    except (KeyError, ValueError, TypeError, IndexError, ZeroDivisionError) as exc:
        st.caption(f"The {name} chart is unavailable: {exc}")
        return False
    st.plotly_chart(fig, theme=None, key=ctx.key(f"chart_{name}"), **_PLOT_KW)
    return True


def _editor(df: pd.DataFrame, **kwargs: Any) -> pd.DataFrame:
    for extra in ({"width": "stretch"}, {"use_container_width": True}, {}):
        try:
            return st.data_editor(df, **kwargs, **extra)
        except TypeError:
            continue
        except Exception as exc:  # old versions reject width="stretch" with an API exception
            if type(exc).__name__ == "StreamlitAPIException" and extra:
                continue
            raise
    return df


# ---------------------------------------------------------------- Verification and snapshots
def _verify(truth: TruthObject) -> dict:
    try:
        return verify_report_accuracy(truth)
    except Exception as exc:  # the page must still render, with a failed badge
        return {"verified": False, "badge": BADGE_FAILED, "truth_hash": truth.truth_hash, "checks_run": 0,
                "errors": [f"Verification could not run: {exc}"], "warnings": []}


def _track_snapshots(truth: TruthObject) -> str | None:
    """Remember the previous distinct valuation of this ticker in the session, return its snapshot."""
    key = f"ib_snapshots_{truth.company_meta.get('ticker') or 'unknown'}"
    state = st.session_state.get(key)
    if not isinstance(state, dict) or "current_hash" not in state:
        state = {"current_hash": truth.truth_hash, "current": serialize_truth_snapshot(truth), "prior": None}
    elif state["current_hash"] != truth.truth_hash:
        state = {"current_hash": truth.truth_hash, "current": serialize_truth_snapshot(truth),
                 "prior": state["current"]}
    st.session_state[key] = state
    return state["prior"]


# ---------------------------------------------------------------- Frame resolvers
def _margin_frame(df: Any) -> pd.DataFrame | None:
    """Normalise a history or forecast table to year, revenue, ebit_margin (decimal)."""
    if not isinstance(df, pd.DataFrame) or df.empty:
        return None
    lower = {str(c).lower(): c for c in df.columns}
    revenue_col = lower.get("revenue")
    if revenue_col is None:
        return None
    year_col = next((lower[c] for c in _YEAR_COLS if c in lower), None)
    years = df[year_col].to_numpy() if year_col is not None else df.index.to_numpy()
    revenue = pd.to_numeric(df[revenue_col], errors="coerce")
    if "ebit_margin" in lower:
        margin = pd.to_numeric(df[lower["ebit_margin"]], errors="coerce")
        if margin.abs().max() > 1.5:  # percent points supplied
            margin = margin / 100.0
    else:
        ebit_col = next((lower[c] for c in _EBIT_COLS if c in lower), None)
        if ebit_col is None:
            return None
        margin = pd.to_numeric(df[ebit_col], errors="coerce") / revenue.where(revenue > 0)
    out = pd.DataFrame({"year": years, "revenue": revenue.to_numpy(), "ebit_margin": margin.to_numpy()})
    out = out.dropna(subset=["revenue"]).reset_index(drop=True)
    return out if not out.empty else None


def _forecast_frames(ctx: _Ctx) -> tuple[pd.DataFrame, pd.DataFrame] | None:
    hist = _margin_frame(getattr(ctx.company, "historical_df", None))
    proj = None
    for attr in _PROJECTION_ATTRS:
        proj = _margin_frame(getattr(ctx.result, attr, None))
        if proj is not None:
            break
    if hist is None or proj is None:
        return None
    return hist.tail(6).reset_index(drop=True), proj


def _grid(df: Any, wacc_on_index: bool) -> tuple[list[float], list[float], list[list[float]]] | None:
    """(wacc_grid, y_grid, values_2d) with rows = y and columns = WACC, or None."""
    if not isinstance(df, pd.DataFrame) or df.empty:
        return None
    try:
        wacc = [float(v) for v in (df.index if wacc_on_index else df.columns)]
        ys = [float(v) for v in (df.columns if wacc_on_index else df.index)]
        values = df.to_numpy(dtype=float)
    except (TypeError, ValueError):
        return None
    return wacc, ys, (values.T if wacc_on_index else values).tolist()


def _heatmap_inputs(ctx: _Ctx) -> tuple[list[float], list[float], list[list[float]], str] | None:
    for attr in _ROIC_GRID_ATTRS:
        grid = _grid(getattr(ctx.result, attr, None), wacc_on_index="roic_vs_wacc" not in attr)
        if grid:
            return (*grid, "Terminal ROE" if ctx.lender else "Terminal ROIC")
    grid = _grid(getattr(ctx.result, "sensitivity_wacc_vs_g", None), wacc_on_index=True)
    return (*grid, "Terminal growth") if grid else None


def _football_rows(ranges: Any) -> list[tuple[str, float, float]]:
    def pair(value: Any) -> tuple[float, float] | None:
        if isinstance(value, dict):
            lo = next((_num(value[k]) for k in ("low", "min", "lo") if k in value), None)
            hi = next((_num(value[k]) for k in ("high", "max", "hi") if k in value), None)
        elif isinstance(value, (list, tuple)) and len(value) >= 2:
            lo, hi = _num(value[0]), _num(value[1])
        else:
            return None
        return (lo, hi) if lo is not None and hi is not None else None

    rows: list[tuple[str, float, float]] = []
    if isinstance(ranges, dict):
        for name, value in ranges.items():
            p = pair(value)
            if p:
                rows.append((str(name), *p))
    elif isinstance(ranges, (list, tuple)):
        for item in ranges:
            if isinstance(item, dict):
                name = item.get("name") or item.get("method") or item.get("label")
                p = pair(item)
                if name and p:
                    rows.append((str(name), *p))
    return rows


def _sotp_segments(sotp: Any) -> list[dict]:
    if not isinstance(sotp, dict):
        return []
    raw = sotp.get("segments") or sotp.get("segment_values") or sotp.get("segment_breakdown") or []
    out: list[dict] = []
    for item in raw if isinstance(raw, (list, tuple)) else []:
        if not isinstance(item, dict):
            continue
        name = item.get("name") or item.get("segment")
        value = next((_num(item[k]) for k in ("value_cr", "value", "equity_value_cr", "ev_cr") if k in item), None)
        if name and value is not None:
            out.append({"name": str(name), "value": value})
    return out


# ================================================================ Sections
def _render_header(ctx: _Ctx, ver: dict) -> None:
    t = ctx.truth
    meta = t.company_meta
    parts = [meta.get("ticker"), meta.get("sector"), _route_label(t.route),
             _MODEL_LABELS.get(t.valuation.get("model_type"), t.valuation.get("model_type")),
             f"Valued {t.valuation_date}"]
    _section(str(meta.get("name") or meta.get("ticker") or "Valuation"),
             " | ".join(str(p) for p in parts if p))

    verified = bool(ver.get("verified"))
    badge = ver.get("badge") or (BADGE_VERIFIED if verified else BADGE_FAILED)
    st.caption(f"{badge} | {ver.get('checks_run', 0)} checks | {t.truth_hash}")
    if not verified:
        errors = "\n".join(f"- {e}" for e in ver.get("errors") or [])
        st.error("Verification failed. Do not rely on this valuation until these are resolved.\n\n" + errors)
    warnings = list(ver.get("warnings") or [])
    if warnings and not ctx.student:
        with st.expander(f"Verification notes ({len(warnings)})"):
            st.markdown("\n".join(f"- {w}" for w in warnings))


def _render_verdict(ctx: _Ctx) -> None:
    t = ctx.truth
    val, meta = t.valuation, t.company_meta
    intrinsic, market = _num(val.get("intrinsic_price")), _num(t.bridge.get("current_price"))
    if market is None:
        market = _num(meta.get("current_price"))
    upside = _num(val.get("upside_to_market_pct"))
    target = _num(val.get("accreted_12m_price"))
    target_delta = _signed_pct(100.0 * (target / market - 1.0), " vs market price") \
        if target is not None and market else ""

    _section("Verdict", "What the model says one share is worth, against the market price"
             if ctx.student else "Intrinsic value per share against the market, with the model's own checks")
    tiles = [("Market price", _price(market), f"Market cap {_inr(meta.get('market_cap_cr'))}"),
             ("12 month accreted target", _price(target), target_delta),
             ("Cost of equity and terminal ROE" if ctx.lender else "WACC and terminal ROIC",
              _pct(val.get("cost_of_equity" if ctx.lender else "wacc"), 2), f"Terminal {_pct(val.get('terminal_roic'))}")]
    _html('<div class="m-bento">' + ui_theme.render_hero(_price(intrinsic), upside, val.get("wacc_price_curve"))
          + "".join(ui_theme.render_metric_card(k, x, "", n, MODE) for k, x, n in tiles) + "</div>")

    g = t.governance
    _html(ui_theme.render_governance_bar(int(g.get("passed", 0)), int(g.get("warned", 0)),
                                         int(g.get("failed", 0)), MODE))

    if ctx.student and intrinsic is not None and upside is not None:
        side = "above" if upside >= 0 else "below"
        st.markdown(f"The model values one share at **{_price(intrinsic)}**, which is "
                    f"**{abs(upside):.1f}% {side}** the market price.")

    if not ctx.student:
        checks = list(g.get("checks") or [])
        if checks:
            with st.expander(f"Governance checks ({len(checks)})"):
                rows = [[c.get("check_name"), _status_cell(c.get("status")), c.get("detail")] for c in checks]
                _html(_table(["Check", "Status", "Detail"], rows))


def _status_cell(status: Any) -> _Raw:
    key = str(status).upper()
    colour = {"PASS": "var(--up)", "WARN": "var(--warn)", "FAIL": "var(--down)"}.get(key, "var(--muted)")
    return _Raw(f'<span style="color:{colour}">{html.escape(key)}</span>')


def _render_snapshot(ctx: _Ctx) -> None:
    if ctx.student:
        return
    t = ctx.truth
    val, br = t.valuation, t.bridge
    _gap()
    _section("Valuation snapshot", "The numbers behind the headline")
    cards: list[tuple[str, str, str, str]] = [("Equity value", _inr(val.get("equity_value_cr")), "", "")]
    if ctx.lender:
        cards += [("Book value of equity", _inr(br.get("book_value_equity_cr")), "", ""),
                  ("Cost of equity", _pct(val.get("cost_of_equity"), 2), "", "Discount rate for a lender"),
                  ("Terminal ROE", _pct(val.get("terminal_roic")), "", "Return on book equity in the long run")]
    else:
        cards += [("Enterprise value", _inr(val.get("enterprise_value_cr")), "", ""),
                  ("WACC", _pct(val.get("wacc"), 2), "", "Discount rate"),
                  ("Terminal value share", _pp(val.get("tv_share_pct")), "", "Share of enterprise value")]
    weighted = _num(val.get("prob_weighted_price"))
    if weighted is not None:
        cards.append(("Probability weighted price", _price(weighted), "", "Across the model's scenarios"))
    if val.get("dcf_confidence") not in (None, ""):
        cards.append(("DCF confidence", str(val["dcf_confidence"]), "", ""))
    _cards(cards)


def _render_customize(ctx: _Ctx, on_apply: Callable[[dict], None] | None) -> None:
    _gap()
    snap = ctx.truth.assumptions_snapshot
    with st.expander("Customize assumptions", expanded=False):
        if ctx.student:
            st.caption("Change a driver and press apply. Hover the question mark for a plain explanation, "
                       "or open the guide below any control")
        else:
            st.caption("Controls show what the engine used. Only drivers you change are sent")
            mismatches = list(snap.get("caller_mismatches") or [])
            if mismatches:
                st.caption("Supplied inputs differed from the engine on: " + ", ".join(mismatches))

        entries: dict[str, tuple[Any, Any, str]] = {}
        with st.form(ctx.key("assumptions_form")):
            drivers = [d for d in _DRIVERS if _driver_visible(ctx, d)]
            for driver in drivers:
                    with st.container():
                        attr, new, base = _driver_control(ctx, driver)
                        entries[attr] = (new, base, driver.kind)
                        guide_page.render_driver_links(driver.var_id)
            submitted = st.form_submit_button("Apply assumptions", type="primary", disabled=on_apply is None)

        if on_apply is None:
            st.caption("Applying changes is not connected in this session")
        if submitted:
            overrides = _collect_overrides(entries)
            if not overrides:
                st.caption("No driver was changed")
            else:
                try:
                    on_apply(overrides)
                except Exception as exc:
                    if _is_script_control(exc):
                        raise
                    st.error(f"Could not apply the assumptions: {exc}")


@dataclass(frozen=True)
class _Driver:
    var_id: str                 # id in guide_page.GUIDE_VARIABLES
    attr: str                   # DCFAssumptions field sent back to the caller
    label: str
    kind: str                   # pct | ratio | bps | cr | toggle
    low: float = 0.0
    high: float = 0.0
    step: float = 0.0
    lender_attr: str | None = None
    core: bool = False          # shown at student depth
    operating_only: bool = False
    ttm_only: bool = False


_DRIVERS: tuple[_Driver, ...] = (
    _Driver("initial_rev_growth", "initial_rev_growth", "Year-1 revenue growth (%)", "pct", -50, 100, 0.5,
            core=True, operating_only=True),
    _Driver("target_ebit_margin", "target_ebit_margin", "Target EBIT margin (%)", "pct", -50, 80, 0.5,
            core=True, operating_only=True),
    _Driver("sales_to_capital", "sales_to_capital_ratio", "Sales to capital (x)", "ratio", 0.05, 25, 0.05,
            core=True, operating_only=True),
    _Driver("terminal_roic", "terminal_roic", "Terminal ROIC (%)", "pct", 0, 80, 0.5,
            lender_attr="terminal_roe", core=True),
    _Driver("terminal_growth", "terminal_growth", "Terminal growth (%)", "pct", -2, 12, 0.1, core=True),
    _Driver("beta", "beta_override", "Beta", "ratio", 0.1, 3.5, 0.05, core=True),
    _Driver("risk_free_rate", "india_10y_gsec", "Risk free rate (%)", "pct", 0, 20, 0.05),
    _Driver("erp", "mature_market_erp", "Equity risk premium (%)", "pct", 0, 15, 0.1),
    _Driver("esg_premium", "esg_exclusion_premium_bps", "ESG risk premium (bps)", "bps", 0, 500, 5),
    _Driver("use_ttm_anchor", "use_ttm_anchor", "Start from trailing twelve months", "toggle",
            operating_only=True, ttm_only=True),
    _Driver("non_op_investments", "non_operating_investments_cr", "Non operating investments (INR Cr)", "cr",
            0, 1e7, 10, operating_only=True),
    _Driver("nci_market_value", "minority_interest_override_cr", "Minority interest at market (INR Cr)", "cr",
            0, 1e7, 10, operating_only=True),
)


def _driver_visible(ctx: _Ctx, d: _Driver) -> bool:
    # a driver without a guide entry is skipped, so every shown control has its tooltip and links
    if d.var_id not in guide_page.GUIDE_VARIABLES:
        return False
    if ctx.student and not d.core:
        return False
    if ctx.lender and d.operating_only:
        return False
    if d.ttm_only and not bool(getattr(ctx.company, "ttm_available", False)):
        return False
    return True


def _driver_control(ctx: _Ctx, d: _Driver) -> tuple[str, Any, Any]:
    """Draw one control. Returns (attr, new display value, baseline display value)."""
    attr = d.lender_attr if ctx.lender and d.lender_attr else d.attr
    snap = ctx.truth.assumptions_snapshot
    base = snap.get(attr)
    if d.var_id == "beta" and snap.get("levered_beta") is not None:
        base = snap["levered_beta"]
    if base is None and d.var_id == "terminal_roic":
        base = ctx.truth.valuation.get("terminal_roic")
    if base is None:
        base = getattr(ctx.assumptions, attr, None)

    help_text = guide_page.driver_help(d.var_id)[0] or None
    widget_key = ctx.key(f"driver_{d.var_id}")
    if d.kind == "toggle":
        value = st.toggle(d.label, value=bool(base), key=widget_key, help=help_text)
        return attr, bool(value), bool(base)

    number = _num(base)
    if number is None:
        display = {"pct": 0.0, "ratio": 1.0, "bps": 0.0, "cr": 0.0}[d.kind]
    else:
        display = 100.0 * number if d.kind == "pct" else number
    display = min(max(display, float(d.low)), float(d.high))
    fmt = "%.2f" if d.kind in ("pct", "ratio") else "%.0f"
    value = st.number_input(d.label, min_value=float(d.low), max_value=float(d.high), value=float(display),
                            step=float(d.step), format=fmt, key=widget_key, help=help_text)
    return attr, float(value), float(display)


def _collect_overrides(entries: dict[str, tuple[Any, Any, str]]) -> dict[str, Any]:
    overrides: dict[str, Any] = {}
    for attr, (new, base, kind) in entries.items():
        if kind == "toggle":
            if bool(new) != bool(base):
                overrides[attr] = bool(new)
        elif abs(float(new) - float(base)) > 1e-9:
            overrides[attr] = float(new) / 100.0 if kind == "pct" else float(new)
    return overrides


def _render_value_sources(ctx: _Ctx) -> None:
    t = ctx.truth
    val, br = t.valuation, t.bridge
    _gap()
    _section("Where the value comes from",
             "How the value of the business becomes the value of one share" if ctx.student
             else "Operating enterprise value to equity value, and how much rests on the terminal value")

    if ctx.lender or _num(br.get("operating_ev_cr")) is None:
        st.markdown("For a lender, debt is raw material and not a funding choice. Value is built from book "
                    "equity plus the present value of returns earned above the cost of equity.")
        _cards([
            ("Book value of equity", _inr(br.get("book_value_equity_cr")), "", "Where the build starts"),
            ("PV of excess returns", _inr(br.get("pv_excess_returns_cr")), "", "Forecast years"),
            ("PV of terminal excess return", _inr(br.get("pv_terminal_excess_return_cr")), "",
             "After the forecast ends"),
        ], columns=3)
    else:
        _chart(ctx, "bridge", ui_theme.build_ev_to_equity_waterfall, t.chart_bridge_data())
        if ctx.student:
            st.caption("Read left to right: the value of the operating business, plus cash, minus what is owed, "
                       "leaves the value that belongs to shareholders")

    pv_fcff, pv_tv = _num(val.get("pv_fcff_cr")), _num(val.get("pv_tv_cr"))
    if not ctx.lender and pv_fcff is not None and pv_tv is not None:
        _gap()
        _chart(ctx, "terminal_value", ui_theme.build_terminal_value_bar, pv_fcff, pv_tv)
        if ctx.student:
            st.caption("Terminal value is everything after the forecast ends. Above 80% the answer leans "
                       "heavily on the far future")

    if not ctx.student:
        _render_bridge_detail(ctx)


def _render_bridge_detail(ctx: _Ctx) -> None:
    br, sb = ctx.truth.bridge, ctx.truth.share_bridge
    if ctx.lender:
        items = [("Book value of equity", "book_value_equity_cr"), ("Plus PV of excess returns", "pv_excess_returns_cr"),
                 ("Plus PV of terminal excess return", "pv_terminal_excess_return_cr"),
                 ("Less employee options", "employee_options_cr")]
    else:
        items = [("Operating enterprise value", "operating_ev_cr"), ("Plus cash", "cash_cr"),
                 ("Plus non operating investments", "non_op_investments_cr"),
                 ("Less debt excluding leases", "debt_ex_leases_cr"),
                 ("Less lease liabilities", "lease_liabilities_cr"),
                 ("Less minority interest", "minority_interest_cr"),
                 ("Less preferred stock", "preferred_stock_cr"),
                 ("Less unfunded pension", "unfunded_pension_cr"),
                 ("Less employee options", "employee_options_cr")]
    items += [("Equity value before roll forward", "equity_value_pre_roll_forward_cr"),
              ("Less interim dividends deducted", "interim_dividends_deducted_cr"),
              ("Equity value", "equity_value_cr")]
    rows = [[label, _inr(br[key], 1)] for label, key in items if _num(br.get(key)) is not None]

    shares = [("Basic shares", "basic_shares_cr"), ("ESOP net shares (treasury method)", "esop_tsm_net_shares_cr"),
              ("Warrants and convertibles", "warrants_convertibles_cr"),
              ("Fully diluted shares", "fully_diluted_shares_cr")]
    share_rows = [[label, f"{_num(sb[key]):,.4f} Cr"] for label, key in shares if _num(sb.get(key)) is not None]

    _gap(16)
    if rows:
        with st.expander("Bridge detail"):
            _html(_table(["Item", "INR Cr"], rows, numeric=(1,)))
            years, factor = _num(br.get("accretion_years")), _num(br.get("accretion_factor"))
            if years and years > 0 and factor:
                st.caption(f"Rolled forward {years:.2f} years at a factor of {factor:.4f}")
            if br.get("minority_interest_source"):
                st.caption(f"Minority interest source: {br['minority_interest_source']}")
    if share_rows:
        with st.expander("Share count bridge"):
            _html(_table(["Component", "Shares"], share_rows, numeric=(1,)))


def _render_forecast(ctx: _Ctx) -> None:
    _gap()
    _section("The forecast", "Revenue and operating margin, actual then forecast")
    frames = _forecast_frames(ctx)
    if frames is None:
        st.caption("The forecast chart is unavailable: the result does not expose a table with revenue and "
                   "EBIT or EBIT margin")
        return
    hist, proj = frames
    _chart(ctx, "forecast", ui_theme.build_historical_forecast_seam_chart, hist, proj)
    if ctx.student:
        st.caption("Bars show revenue and the line shows operating margin. The shaded area is the forecast")


def _render_stress_test(ctx: _Ctx) -> None:
    t = ctx.truth
    _gap()
    _section("Stress test", "Value per share across discount rates and long run assumptions")
    inputs = _heatmap_inputs(ctx)
    price = _num(t.bridge.get("current_price"))
    if price is None:
        price = _num(t.company_meta.get("current_price"))
    if inputs is None or price is None:
        st.caption("The sensitivity grid is unavailable for this run")
    else:
        wacc_grid, y_grid, values, label = inputs
        _chart(ctx, "sensitivity", ui_theme.build_wacc_heatmap, wacc_grid, y_grid, values, price, y_label=label)
        if ctx.student:
            st.caption("Each cell is a value per share. Green beats today's price and red falls short")
        elif ctx.lender:
            st.caption("For a lender the horizontal axis is the cost of equity")

    implied = _num(t.valuation.get("reverse_dcf_implied_growth"))
    if implied is not None and not ctx.lender:
        _gap()
        _cards([("Year-1 growth the market price implies", _pct(implied), "",
                 f"The model uses {_pct(t.assumptions_snapshot.get('initial_rev_growth'))}")], columns=1)
        guide_page.render_driver_links("reverse_dcf")


def _render_judgment(ctx: _Ctx) -> None:
    rows = list(ctx.truth.judgment_matrix)
    if not rows:
        return
    _gap()
    _section("What needs your judgment",
             "The drivers most likely to change the answer" if ctx.student
             else "Drivers ranked by how likely they are to move, with what to check")
    if ctx.student:
        for row in rows[:3]:
            _html(ui_theme.render_priority_dot(row.get("chance_to_change", "LOW")))
            st.markdown(f"**{row['item']}**: {row['current_value']}")
            st.caption(str(row["why_it_may_change"]))
            st.caption(f"What to check: {row['user_insight_needed']}")
            if row.get("var_id") in guide_page.GUIDE_VARIABLES:
                guide_page.render_driver_links(row["var_id"])
            _gap(16)
        return

    table = [[_Raw(ui_theme.render_priority_dot(r.get("chance_to_change", "LOW"))), r["item"], r["current_value"],
              r["why_it_may_change"], r["user_insight_needed"]] for r in rows]
    _html(_table(["Priority", "Driver", "Current", "Why it may change", "Judgment needed"], table))
    guided = [r for r in rows if r.get("var_id") in guide_page.GUIDE_VARIABLES]
    if guided:
        _gap(16)
        with st.expander("Driver guides"):
            for r in guided:
                st.markdown(f"**{r['item']}**")
                guide_page.render_driver_links(r["var_id"])


def _render_earnings_quality(ctx: _Ctx) -> None:
    f = ctx.truth.forensics
    _gap()
    _section("Quality of earnings",
             "Where operating cash went, and what the cash flow history says about the profits")
    if not f.get("applicable", True) and f.get("applicability_note"):
        st.caption(str(f["applicability_note"]))

    scorecard = f.get("capital_allocation_scorecard") or {}
    if any((_num(v) or 0.0) > 0.0 for v in scorecard.values()):
        _chart(ctx, "capital_allocation", ui_theme.build_capital_allocation_bar, scorecard)
        years = f.get("capital_allocation_years") or []
        window = f"{len(years)} years" if years else "the window"
        basis = f.get("capital_allocation_basis")
        if basis == "share_of_total_uses":
            st.caption(f"Uses exceeded operating cash flow over {window}, so shares are of total uses")
        else:
            st.caption(f"Shares of operating cash flow over {window}")
    else:
        st.caption("Capital allocation needs at least one year of positive operating cash flow")

    flags = list(f.get("flags") or [])
    _gap(16)
    if flags:
        st.markdown("\n".join(f"- {flag}" for flag in flags))
    else:
        st.caption("No forensic flags were raised")

    if ctx.student:
        return
    spread = _num(f.get("receivables_vs_rev_growth_spread_3y"))
    contingent, rpt = _num(f.get("contingent_to_networth_pct")), _num(f.get("rpt_to_rev_pct"))
    rows = [
        ["Cumulative CFO to EBITDA, 5y", _times(f.get("cfo_to_ebitda_5y")), _flag_cell(False, f.get("cfo_to_ebitda_5y"))],
        ["Cumulative CFO to PAT, 5y", _times(f.get("cfo_to_pat_5y")),
         _flag_cell(f.get("low_cash_conversion_flag"), f.get("cfo_to_pat_5y"))],
        ["Receivables CAGR less revenue CAGR, 3y", "n/a" if spread is None else f"{spread * 1e4:,.0f} bps",
         _flag_cell(f.get("receivables_red_flag"), spread)],
        ["Dividends to Year-1 FCFF", _pp(f.get("dividend_to_y1_fcff_pct")),
         _flag_cell(f.get("dividend_coverage_flag"), f.get("dividend_to_y1_fcff_pct"))],
        ["Contingent liabilities to net worth", _pp(contingent),
         _flag_cell(contingent is not None and contingent > CONTINGENT_REVIEW_PCT, contingent)],
        ["Related party transactions to revenue", _pp(rpt),
         _flag_cell(rpt is not None and rpt > RPT_REVIEW_PCT, rpt)],
    ]
    with st.expander("Forensic ratios"):
        _html(_table(["Test", "Value", "Status"], rows, numeric=(1,)))


def _flag_cell(flag: Any, value: Any) -> _Raw:
    if _num(value) is None:
        return _Raw('<span style="color:var(--muted)">No data</span>')
    if flag:
        return _Raw('<span style="color:var(--warn)">Review</span>')
    return _Raw('<span style="color:var(--muted)">Clear</span>')


def _render_cross_checks(ctx: _Ctx) -> None:
    t = ctx.truth
    tri = t.triangulation
    arche = t.archetype_metrics
    football = _football_rows(t.valuation.get("football_field_ranges"))
    cards: list[tuple[str, str, str, str]] = []
    guide_ids: list[str] = []
    if _num(arche.get("ev_to_sales")) is not None:
        cards.append(("EV to sales", _times(arche["ev_to_sales"]), "", ""))
    if _num(arche.get("ev_to_invested_capital")) is not None:
        cards.append(("EV to invested capital", _times(arche["ev_to_invested_capital"]), "", ""))
    if _num(arche.get("rule_of_40_pct")) is not None:
        cards.append(("Rule of 40", _pp(arche["rule_of_40_pct"]), "", "Growth plus margin, 40% or more passes"))
        guide_ids.append("rule_of_40")
    if _num(arche.get("cash_runway_months")) is not None:
        cards.append(("Cash runway", f"{_num(arche['cash_runway_months']):.1f} months", "", "At the current burn"))
        guide_ids.append("cash_runway")

    show_tri = bool(tri.get("available"))
    if ctx.student:
        if not show_tri:
            return
    elif not (show_tri or cards or football):
        return

    _gap()
    _section("Cross-checks", "Does the answer agree with independent benchmarks")
    if show_tri:
        (st.warning if tri.get("triggered") else st.caption)(str(tri.get("message", "")))
        if not ctx.student and tri.get("comparisons"):
            rows = [[c["benchmark_name"], _price(c["benchmark_price"]), _signed_pct(c.get("signed_gap_pct")) or "n/a",
                     _Raw('<span style="color:var(--warn)">Wide</span>' if c.get("breached")
                          else '<span style="color:var(--muted)">Within limit</span>')]
                    for c in tri["comparisons"]]
            _html(_table(["Benchmark", "Price", "DCF vs benchmark", "Gap"], rows, numeric=(1, 2)))
    if ctx.student:
        return
    if cards:
        _gap(16)
        _cards(cards)
        for gid in guide_ids:
            guide_page.render_driver_links(gid)
    if football:
        _gap(16)
        st.markdown("**Football field**")
        _html(_table(["Method", "Low", "High"], [[n, _price(lo), _price(hi)] for n, lo, hi in football],
                     numeric=(1, 2)))
        guide_page.render_driver_links("football_field")


def _render_sotp(ctx: _Ctx, on_run: Callable | None) -> None:
    t = ctx.truth
    route = t.route
    sotp = t.sotp if isinstance(t.sotp, dict) else None
    recommended = route.get("route_id") == "conglomerate" or bool(route.get("sotp_recommended"))
    if not (sotp or recommended):
        return
    if ctx.student and not sotp:
        return
    _gap()
    _section("Sum of the parts", "Each business valued on its own terms, then added up")

    if sotp:
        price = _num(sotp.get("sotp_value_per_share"))
        dcf = _num(t.valuation.get("intrinsic_price"))
        delta = _signed_pct(100.0 * (price / dcf - 1.0), " vs DCF value") if price is not None and dcf else ""
        _cards([("SOTP value per share", _price(price), delta, "")], columns=1)
        segments, market_cap = _sotp_segments(sotp), _num(t.company_meta.get("market_cap_cr"))
        if segments and market_cap is not None:
            _gap(16)
            _chart(ctx, "sotp", ui_theme.build_sotp_value_stack, segments, market_cap)
    if not ctx.student:
        if sotp is None:
            st.caption("This route suggests a sum of the parts. None has been built yet")
        guide_page.render_driver_links("sotp")
        if on_run is not None:
            _render_sotp_builder(ctx, on_run)


def _render_sotp_builder(ctx: _Ctx, on_run: Callable) -> None:
    route_default = _num(ctx.truth.route.get("holdco_discount_default"))
    with st.expander("Build or edit the sum of the parts"):
        st.caption("Segments take an earnings or revenue base and a multiple. Stakes take a holding and the "
                   "market cap of the listed company")
        seg_df = _editor(
            pd.DataFrame({"name": ["Segment 1"], "metric_cr": [0.0], "multiple": [10.0]}),
            key=ctx.key("sotp_segments"), num_rows="dynamic", hide_index=True,
            column_config={
                "name": st.column_config.TextColumn("Segment"),
                "metric_cr": st.column_config.NumberColumn("Base (INR Cr)", min_value=0.0, format="%.0f"),
                "multiple": st.column_config.NumberColumn("Multiple (x)", min_value=0.0, format="%.1f"),
            })
        _gap(16)
        stake_df = _editor(
            pd.DataFrame({"name": pd.Series(dtype="object"), "stake_pct": pd.Series(dtype="float64"),
                          "market_cap_cr": pd.Series(dtype="float64")}),
            key=ctx.key("sotp_stakes"), num_rows="dynamic", hide_index=True,
            column_config={
                "name": st.column_config.TextColumn("Listed stake"),
                "stake_pct": st.column_config.NumberColumn("Stake (%)", min_value=0.0, max_value=100.0, format="%.1f"),
                "market_cap_cr": st.column_config.NumberColumn("Market cap (INR Cr)", min_value=0.0, format="%.0f"),
            })
        _gap(16)
        discount = st.number_input(
            "Holding company discount (%)", min_value=0.0, max_value=60.0,
            value=min(max(100.0 * (route_default or 0.0), 0.0), 60.0), step=1.0, format="%.1f",
            key=ctx.key("sotp_discount"), help=guide_page.driver_help("holdco_discount")[0] or None)
        guide_page.render_driver_links("holdco_discount")
        if st.button("Run sum of the parts", key=ctx.key("sotp_run"), type="primary"):
            segments = _records(seg_df, ("metric_cr", "multiple"))
            stakes = _records(stake_df, ("stake_pct", "market_cap_cr"))
            if not segments and not stakes:
                st.caption("Add at least one complete segment or stake first")
                return
            try:
                on_run(segments, stakes, float(discount) / 100.0)
            except Exception as exc:
                if _is_script_control(exc):
                    raise
                st.error(f"Could not run the sum of the parts: {exc}")


def _records(df: pd.DataFrame, numeric_fields: tuple[str, ...]) -> list[dict]:
    out: list[dict] = []
    for row in df.to_dict("records"):
        name = str(row.get("name") or "").strip()
        values = {f: _num(row.get(f)) for f in numeric_fields}
        if name and all(v is not None for v in values.values()):
            out.append({"name": name, **values})
    return out


def _render_changes(ctx: _Ctx, prior: str | None) -> None:
    if prior is None:
        return
    try:
        diff = diff_truth_objects(prior, ctx.truth)
    except (ValueError, KeyError, TypeError):
        return
    if diff.get("prior_hash") == diff.get("current_hash"):
        return
    _gap()
    _section("What changed", "This valuation against the previous one in this session")
    _chart(ctx, "diff", ui_theme.build_snapshot_diff_waterfall, diff)
    summary = list(diff.get("changes_summary") or [])
    if summary:
        shown = summary[:3] if ctx.student else summary
        st.markdown("\n".join(f"- {line}" for line in shown))
    if not ctx.student:
        notes = {
            "prior_sensitivity_grid": "The WACC effect is read from the previous run's sensitivity grid",
            "extrapolated_prior_grid": "The WACC effect goes beyond the previous grid, so treat the split as approximate",
            "unavailable_model_changed": "The WACC effect cannot be separated because the valuation model changed",
            "unavailable_no_grid": "The WACC effect cannot be separated because the previous run has no grid",
        }
        note = notes.get(str(diff.get("attribution_method")))
        if note:
            st.caption(note)


def _render_deliverables(ctx: _Ctx, ver: dict, builders: list[tuple[str, str, Callable | None, str, str]]) -> None:
    active = [b for b in builders if b[2] is not None]
    if not active:
        return
    _gap()
    _section("Deliverables", "Built on request from this locked valuation")
    allowed = bool(ver.get("verified"))
    if not allowed:
        st.caption("Exports are locked until verification passes")
    with st.container(border=True):
        st.caption(ver.get("badge", ""))
        for item in active:
            name, action = st.columns([3, 2], vertical_alignment="center")
            name.markdown(f"**{item[1][:1].upper() + item[1][1:]}** `{item[3]}`")
            with action:
                _export_slot(ctx, *item, allowed=allowed)


def _export_slot(ctx: _Ctx, kind: str, label: str, builder: Callable, ext: str, mime: str, *, allowed: bool) -> None:
    cache_key = ctx.key(f"export_{kind}")
    data = st.session_state.get(cache_key)
    if data is not None:
        st.download_button(f"Download {label}", data=data, mime=mime, key=f"{cache_key}_download",
                           file_name=export_pack.pack_filename(ctx.truth) if kind == "ic_pack" else
                           f"MANTIS_{_safe_name(ctx.truth.company_meta.get('ticker'))}_{kind}_{ctx.uid}{ext}")
        return
    if st.button(f"Prepare {label}", key=f"{cache_key}_prepare", disabled=not allowed):
        with st.spinner(f"Building {label}"):
            try:
                built = builder()
            except Exception as exc:
                if _is_script_control(exc):
                    raise
                st.error(f"Could not build {label}: {exc}")
                return
        if not isinstance(built, (bytes, bytearray)):
            st.error(f"The {label} builder did not return bytes")
            return
        st.session_state[cache_key] = bytes(built)
        st.rerun()


def _render_footer(ctx: _Ctx) -> None:
    t = ctx.truth
    _gap(48)
    st.caption(f"MANTIS {t.mantis_version} | {t.truth_hash} | digest {t.content_digest} | valued {t.valuation_date}")
    meta = t.company_meta
    if not ctx.student:
        source = meta.get("data_source")
        url = meta.get("screener_url")
        if source or url:
            line = f"Data source: {source}" if source else ""
            if url:
                line += (" | " if line else "") + f"[Screener.in consolidated]({url})"
            st.caption(line)
    st.caption(ui_theme.EDUCATIONAL_FOOTER)


# ================================================================ Entry point
def render_customize_drawer(company, assumptions, result, truth_obj, depth_mode: str, on_apply) -> None:
    lender = truth_obj.valuation.get("model_type") == "excess_return" or truth_obj.route.get("route_id") == "financial_services"
    _render_customize(_Ctx(company, assumptions, result, truth_obj, depth_mode == "student", bool(lender)), on_apply)


def render_ib_view(
    company: CompanyFinancials,
    assumptions: DCFAssumptions,
    result: DCFResult,
    truth_obj: TruthObject,
    *,
    depth_mode: str = "professional",  # "student" | "professional"
    verification: dict | None = None,
    on_run_sotp: Callable[[list[dict], list[dict], float], None] | None = None,
    on_build_excel: Callable[[], bytes] | None = None,
    on_build_tearsheet: Callable[[], bytes] | None = None,
    on_build_card_png: Callable[[], bytes] | None = None,
    on_build_ic_zip: Callable[[], bytes] | None = None,
) -> None:
    """Render the IB Night view for a locked valuation. Reads only; all changes go through callbacks."""
    ui_theme.inject_theme(MODE)

    val, route = truth_obj.valuation, truth_obj.route
    lender = (val.get("model_type") == "excess_return" or route.get("route_id") == "financial_services"
              or val.get("enterprise_value_cr") is None)
    ctx = _Ctx(company=company, assumptions=assumptions, result=result, truth=truth_obj,
               student=str(depth_mode).strip().lower() == "student", lender=bool(lender))

    ver = verification if isinstance(verification, dict) else _verify(truth_obj)
    prior = _track_snapshots(truth_obj)

    _render_header(ctx, ver)
    _render_verdict(ctx)
    dcf, sens, quality, sotp, more = st.tabs(["DCF and bridge", "Sensitivity", "Quality", "SOTP", "Snapshot"])
    with dcf:
        _render_value_sources(ctx)
        _render_forecast(ctx)
    with sens:
        _render_stress_test(ctx)
    with quality:
        _render_judgment(ctx)
        _render_earnings_quality(ctx)
        _render_cross_checks(ctx)
    with sotp:
        _render_sotp(ctx, on_run_sotp)
    with more:
        _render_snapshot(ctx)
        _render_changes(ctx, prior)
    _render_deliverables(ctx, ver, [
        ("excel", "Excel model", on_build_excel, ".xlsx", _XLSX),
        ("tearsheet", "tear sheet", on_build_tearsheet, ".pdf", "application/pdf"),
        ("card", "share card", on_build_card_png, ".png", "image/png"),
        ("ic_pack", "IC pack", on_build_ic_zip, ".zip", "application/zip"),
    ])
    _render_footer(ctx)
