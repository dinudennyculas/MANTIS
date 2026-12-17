"""MANTIS design system (Streamlit + Plotly). Engineered by Dinu Denny Culas.

Night ("ib") is a matte terminal. Day ("research") is an editorial research note.
Colour is reserved for judgement: accent, warnings, gains and losses.
Call inject_theme() on every rerun, and render charts with st.plotly_chart(fig, theme=None).
"""
from __future__ import annotations

import html
import math

import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

VERSION = ""
MODES = ("ib", "research")
SANS = "'Plus Jakarta Sans', sans-serif"
MONO = "'JetBrains Mono', ui-monospace, monospace"
SERIF = "'Cormorant Garamond', Georgia, serif"

_BASE = dict(bg="#09090B", surface="#131316", raised="#1A1A1F", line="#232329", ink="#F4F4F5", muted="#A1A1AA",
             up="#10B981", down="#EF4444", warn="#E5A23B", grid="#1C1C22", s1="#E4E4E7", s2="#A1A1AA",
             s3="#71717A", s4="#3F3F46", mid="#1A1A1F", hi="#065F46", lo="#7F1D1D",
             zone="rgba(255,255,255,0.035)", head=SERIF, scheme="dark")
PALETTES: dict[str, dict[str, str]] = {
    "ib": dict(_BASE, accent="#EF4444", deep="#DC2626", glow="rgba(239,68,68,0.14)"),
    "research": dict(_BASE, accent="#10B981", deep="#059669", glow="rgba(16,185,129,0.14)"),
}

AI_ROLE_TEXT = "AI ROLE: EXTRACTION & QUALITATIVE ANALYSIS ONLY | ZERO MATH"
EDUCATIONAL_FOOTER = (
    "Educational project by Dinu Denny Culas. Not investment advice, not SEBI registered. "
    "For Indian equities, Screener.in consolidated data is recommended over Yahoo Finance."
)


def _p(mode: str) -> dict[str, str]:
    return PALETTES.get(mode, PALETTES["ib"])


def _e(value: object) -> str:
    return html.escape("" if value is None else str(value))


# ---------------------------------------------------------------- CSS
_CSS = """
@import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@600;700&family=Plus+Jakarta+Sans:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;600&display=swap');

#MainMenu, footer, [data-testid="stAppDeployButton"], [data-testid="stMainMenu"], [data-testid="stDecoration"] { display:none !important; }
[data-testid="stHeader"] { background:transparent !important; }
.stApp { background:var(--bg); color:var(--ink); font-variant-numeric:tabular-nums; }
[data-testid="stSidebar"] { background:var(--surface); border-right:1px solid var(--line); }
.block-container { max-width:1280px; padding:3.5rem 2rem 6rem !important; }
.stApp p,.stApp li,.stApp label,.stApp input,.stApp button,.stApp td,.stApp th { font-family:var(--sans); }
.stApp h1,.stApp h2,.stApp h3 { font-family:var(--head); font-weight:700; color:var(--ink); }
.stApp button { border-radius:999px; }
.stApp button[kind="primary"] { background:var(--deep); border-color:var(--deep); color:#fff; }
.stApp [data-testid="stBaseButton-segmented_controlActive"] { background:var(--glow); border-color:var(--accent); color:var(--accent); }
.stApp button:focus-visible,.stApp a:focus-visible { outline:2px solid var(--accent); outline-offset:2px; }
.stApp [data-baseweb="tab-highlight"] { background:var(--accent); }
.stApp [data-baseweb="input"],.stApp [data-baseweb="base-input"] { background:var(--raised); border-radius:12px; }
.stApp [data-testid="stFileUploaderDropzone"],.stApp [data-baseweb="select"]>div { background:var(--raised); border-radius:12px; }
.stApp [data-testid="stExpander"] details,.stApp [data-testid="stVerticalBlockBorderWrapper"] { border-color:var(--line); border-radius:18px; }
.stApp table { width:100%; border-collapse:collapse; }
.stApp th,.stApp td { border:0 !important; border-bottom:1px solid var(--line) !important; padding:10px 12px; }
.stApp td { font-family:var(--mono); font-size:.82rem; } .stApp td:first-child { font-family:var(--sans); }
.m-sec { margin:40px 0 16px; } .stApp .m-sec h2 { margin:0; padding:0; font-size:1.9rem; }
.stApp .m-sec p { margin:2px 0 0; color:var(--muted); font-size:.875rem; }
.m-card,.m-hero { background:var(--surface); border:1px solid var(--line); border-radius:18px; padding:18px 20px; margin-bottom:12px; overflow-wrap:anywhere; }
.m-hero { background:radial-gradient(120% 140% at 0% 0%,var(--glow),transparent 65%),var(--surface); box-shadow:0 0 48px var(--glow); }
.m-label,.m-note { font:500 .8125rem/1.4 var(--sans); color:var(--muted); }
.m-value { font:500 1.5rem/1.3 var(--mono); margin:6px 0 2px; }
.m-hero .m-value { font-size:clamp(2rem,3.6vw,3rem); }
.m-delta { font:500 .8125rem/1.4 var(--mono); color:var(--muted); }
.m-pill { display:inline-block; padding:4px 10px; border-radius:999px; border:1px solid var(--line); background:var(--raised); font:600 .75rem var(--mono); }
.m-up { color:var(--up) !important; } .m-down { color:var(--down) !important; }
.m-bento { display:grid; grid-template-columns:1.6fr 1fr 1fr 1fr; gap:12px; } .m-bento>div { margin:0; }
.m-spark { display:block; width:100%; height:44px; margin-top:12px; }
.m-gov { margin:16px 0; font:500 .8125rem var(--sans); color:var(--muted); }
.m-track { display:flex; gap:2px; height:6px; margin-bottom:8px; border-radius:9px; overflow:hidden; background:var(--line); }
.m-dot { display:inline-block; width:8px; height:8px; border-radius:50%; margin-right:8px; border:1.5px solid; }
.m-pri { font:500 .75rem var(--sans); white-space:nowrap; }
.st-key-topbar { position:sticky; top:2.75rem; z-index:99; background:rgba(19,19,22,.94); border:1px solid var(--line); border-radius:28px; padding:10px 16px; backdrop-filter:blur(12px); }
.st-key-topbar p { margin:0; }
.st-key-topbar [data-testid="stMarkdownContainer"] { margin:0; }
.st-key-topbar [data-testid="stHorizontalBlock"] { flex-wrap:wrap; align-items:center; gap:8px 12px; }
.st-key-topbar [data-testid="stColumn"] { width:auto !important; min-width:max-content !important; overflow:visible; }
.st-key-topbar [data-testid="stColumn"]:nth-child(1) { flex:2.2 1 0% !important; }
.st-key-topbar [data-testid="stColumn"]:nth-child(2) { flex:4.8 1 0% !important; }
.st-key-topbar [data-testid="stColumn"]:nth-child(3) { flex:1.8 1 0% !important; }
.st-key-topbar [data-testid="stElementContainer"] { width:max-content !important; max-width:100%; flex:0 0 auto; margin-block:0; }
.st-key-topbar [data-testid="stColumn"]:nth-child(2) [data-testid="stElementContainer"] { margin-inline:auto; }
.st-key-topbar [data-testid="stColumn"]:nth-child(3) [data-testid="stElementContainer"] { margin-left:auto; }
.st-key-brand { flex-direction:row !important; flex-wrap:nowrap !important; align-items:center !important; gap:10px !important; }
.st-key-topbar [data-testid="stButtonGroup"], .st-key-topbar [data-testid="stButtonGroup"]>div, .st-key-topbar [role="radiogroup"] { width:max-content; max-width:none; flex-wrap:nowrap; overflow:visible; }
.st-key-topbar button, .st-key-topbar button p, .st-key-topbar .m-pill { white-space:nowrap; overflow:visible; text-overflow:clip; }
.st-key-topbar button { flex:0 0 auto; }
.l-bar { display:flex; justify-content:space-between; align-items:center; margin-bottom:16px; }
.l-mark { font:700 1.6rem var(--head); }
.l-hero { position:relative; display:grid; grid-template-columns:1fr auto; align-items:center; gap:32px; min-height:68vh; padding:48px; border:1px solid var(--line);
  background:radial-gradient(60% 70% at 35% 45%,var(--glow),transparent 70%),linear-gradient(var(--grid) 1px,transparent 1px) 0 0/96px 96px,linear-gradient(90deg,var(--grid) 1px,transparent 1px) 0 0/96px 96px; }
.l-hero i { position:absolute; font:400 20px/20px var(--mono); font-style:normal; color:var(--s3); width:20px; text-align:center; }
.stApp .l-hero h1 { font-size:clamp(4rem,11vw,8.5rem); line-height:.95; margin:0; padding:0; }
.stApp .l-hero h2 { font-size:clamp(1.8rem,3.5vw,3rem); font-weight:600; margin:0; padding:8px 0; }
.stApp .l-hero p { color:var(--muted); max-width:48ch; margin:8px 0 28px; }
.stApp a.l-cta { display:inline-block; padding:12px 26px; border-radius:999px; background:var(--ink); color:var(--bg); font-weight:700; text-decoration:none; }
.l-tel { font:500 .8rem/1 var(--mono); color:var(--muted); } .l-tel div { padding:18px 0 18px 16px; border-left:1px solid var(--accent); }
@media (max-width:900px) { .m-bento { grid-template-columns:1fr; } .l-hero { grid-template-columns:1fr; padding:28px; } .st-key-topbar { position:static; } }
@media (max-width:640px) { .st-key-topbar [data-testid="stColumn"] { flex-basis:100% !important; min-width:0 !important; }
  .st-key-topbar [data-testid="stElementContainer"] { margin-inline:auto !important; }
  .st-key-topbar [data-testid="stButtonGroup"], .st-key-topbar [data-testid="stButtonGroup"]>div, .st-key-topbar [role="radiogroup"] { width:auto; max-width:100%; flex-wrap:wrap; justify-content:center; } }
.stApp [data-testid="stIconMaterial"] { font-family:'Material Symbols Rounded' !important; }
"""


def inject_theme(workspace_mode: str = "ib") -> None:
    c = _p(workspace_mode)
    keys = ("bg", "surface", "raised", "line", "ink", "muted", "accent", "deep", "glow", "up", "down", "warn", "grid", "s3")
    tokens = "".join(f"--{k}:{c[k]};" for k in keys)
    tokens += f"--sans:{SANS};--mono:{MONO};--head:{SERIF};color-scheme:dark;"
    imports, rules = _CSS.strip().split("\n\n", 1)  # @import must precede every rule
    st.markdown(f"<style>{imports}\n:root{{{tokens}}}\n{rules}</style>", unsafe_allow_html=True)


def _spark(values: list) -> str:
    v = [float(x) for x in values if isinstance(x, (int, float)) and math.isfinite(x)]
    if len(v) < 2:
        return ""
    lo, span = min(v), (max(v) - min(v)) or 1.0
    pts = " ".join(f"{i * 200 / (len(v) - 1):.1f},{40 - 36 * (x - lo) / span:.1f}" for i, x in enumerate(v))
    return (f'<svg class="m-spark" viewBox="0 0 200 44" preserveAspectRatio="none" aria-hidden="true">'
            f'<polyline points="{pts}" fill="none" stroke="var(--accent)" stroke-width="2"/></svg>')


def render_hero(value: str, upside: float | None, curve: list) -> str:
    """curve: [(discount rate, value per share)] from the locked valuation."""
    pill = "" if upside is None else (f'<span class="m-pill {"m-up" if upside >= 0 else "m-down"}">'
                                      f'{upside:+.1f}% vs market</span>')
    spark = _spark([p for _, p in sorted(curve or [])])
    note = '<div class="m-note">Value per share across discount rates</div>' if spark else ""
    return (f'<div class="m-hero"><div class="m-label">Intrinsic value per share</div>'
            f'<div class="m-value">{_e(value)}</div>{pill}{spark}{note}</div>')


# ---------------------------------------------------------------- Components
# Colours come from inject_theme() variables, so `mode` exists for a uniform interface.
def render_governance_bar(passed: int, warned: int, failed: int, mode: str = "ib") -> str:
    total = passed + warned + failed
    segs = "".join(f'<div style="flex:{n};background:var(--{v})"></div>'
                   for n, v in ((passed, "up"), (warned, "warn"), (failed, "down")) if n > 0)
    text = f"{passed} of {total} checks passed, {warned} warnings, {failed} failed" if total else "No checks run"
    return f'<div class="m-gov"><div class="m-track" role="img" aria-label="{text}">{segs}</div>{text}</div>'


def render_priority_dot(level: str) -> str:
    key = str(level).strip().upper()
    key = key if key in ("HIGH", "MEDIUM", "LOW") else "LOW"
    style = {"HIGH": "border-color:var(--accent);background:var(--accent)",
             "MEDIUM": "border-color:var(--warn);background:linear-gradient(90deg,var(--warn) 50%,transparent 50%)",
             "LOW": "border-color:var(--muted)"}[key]
    return f'<span class="m-pri"><span class="m-dot" style="{style}"></span>{key}</span>'


def render_metric_card(label: str, value: str, delta: str = "", help_note: str = "", mode: str = "ib") -> str:
    d = str(delta).strip()
    tone = "m-up" if d.startswith("+") else "m-down" if d.startswith(("-", "\u2212")) else ""
    extra = f'<div class="m-delta {tone}">{_e(d)}</div>' if d else ""
    extra += f'<div class="m-note">{_e(help_note)}</div>' if help_note else ""
    return f'<div class="m-card"><div class="m-label">{_e(label)}</div><div class="m-value">{_e(value)}</div>{extra}</div>'


def render_section_header(title: str, subtitle: str = "", mode: str = "ib") -> str:
    sub = f"<p>{_e(subtitle)}</p>" if subtitle else ""
    return f'<div class="m-sec"><h2>{_e(title)}</h2>{sub}</div>'


def render_ai_role_banner(mode: str = "ib") -> str:
    return f'<div class="m-ai">{_e(AI_ROLE_TEXT)}</div>'


# ---------------------------------------------------------------- Charts
def apply_plotly_theme(fig: go.Figure, mode: str = "ib") -> go.Figure:
    c = _p(mode)
    fig.update_layout(
        template="none", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=SANS, color=c["muted"], size=12),
        title=dict(font=dict(family=c["head"], color=c["ink"], size=17), x=0, xref="paper", xanchor="left"),
        margin=dict(l=64, r=40, t=72, b=56),
        hoverlabel=dict(bgcolor=c["surface"], bordercolor=c["line"], font=dict(family=MONO, color=c["ink"])),
        legend=dict(orientation="h", y=-0.18, x=0, bgcolor="rgba(0,0,0,0)", traceorder="normal"),
        bargap=0.35,
    )
    axis = dict(gridcolor=c["grid"], zerolinecolor=c["line"], linecolor=c["line"], automargin=True)
    fig.update_xaxes(**axis)
    fig.update_yaxes(**axis)
    return fig


def _waterfall(x, y, measure, hover, title, mode) -> go.Figure:
    c = _p(mode)
    fig = go.Figure(go.Waterfall(
        x=x, y=y, measure=measure, customdata=hover,
        hovertemplate="%{x}<br>%{customdata}<extra></extra>",
        increasing=dict(marker=dict(color=c["up"])), decreasing=dict(marker=dict(color=c["down"])),
        totals=dict(marker=dict(color=c["s2"])), connector=dict(line=dict(color=c["line"], width=1))))
    fig.update_layout(title_text=title, showlegend=False, height=420)
    fig.update_yaxes(tickformat=",.0f")
    return apply_plotly_theme(fig, mode)


def build_ev_to_equity_waterfall(bridge_data: dict, mode: str = "ib") -> go.Figure:
    """Keys: enterprise_value, cash_and_non_op, debt, leases, minority_interest, equity_value (optional)."""
    g = lambda k: float(bridge_data.get(k) or 0.0)
    x = ["Operating EV", "Cash and non-op", "Debt", "Leases", "NCI"]
    y = [g("enterprise_value"), g("cash_and_non_op"), -abs(g("debt")), -abs(g("leases")),
         -abs(g("minority_interest"))]
    equity = bridge_data.get("equity_value")
    equity = sum(y) if equity is None else float(equity)
    if abs(equity - sum(y)) > 0.5:  # show any unexplained gap instead of hiding it
        x.append("Other")
        y.append(equity - sum(y))
    hover = [f"{v:,.0f}" for v in y] + [f"{equity:,.0f}"]
    return _waterfall(x + ["Equity value"], y + [equity],
                      ["absolute"] + ["relative"] * (len(y) - 1) + ["total"], hover,
                      "Enterprise value to equity value", mode)


def build_historical_forecast_seam_chart(hist_df, proj_df, mode: str = "ib") -> go.Figure:
    """Both frames need columns: year, revenue, ebit_margin (decimal)."""
    c = _p(mode)
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    years = [str(v) for v in hist_df["year"]] + [str(v) for v in proj_df["year"]]
    for name, df, colour in (("Actual revenue", hist_df, c["s2"]), ("Forecast revenue", proj_df, c["s4"])):
        fig.add_bar(x=[str(v) for v in df["year"]], y=list(df["revenue"]), name=name, marker_color=colour,
                    hovertemplate="%{x}<br>Revenue %{y:,.0f}<extra></extra>")
    margins = list(hist_df["ebit_margin"]) + list(proj_df["ebit_margin"])
    fig.add_scatter(x=years, y=margins, name="EBIT margin", mode="lines+markers", secondary_y=True,
                    line=dict(color=c["accent"], width=2),
                    hovertemplate="%{x}<br>EBIT margin %{y:.1%}<extra></extra>")
    n = len(hist_df)
    if n and len(proj_df):
        fig.add_shape(type="rect", xref="x", yref="paper", x0=n - .5, x1=len(years) - .5, y0=0, y1=1,
                      fillcolor=c["zone"], line_width=0, layer="below")
        fig.add_shape(type="line", xref="x", yref="paper", x0=n - .5, x1=n - .5, y0=0, y1=1,
                      line=dict(color=c["muted"], width=1, dash="dash"))
        fig.add_annotation(x=n - .5, y=1.02, xref="x", yref="paper", yanchor="bottom", showarrow=False,
                           text="ACTUAL | FORECAST", font=dict(family=MONO, size=11))
    fig.update_layout(title_text="Revenue and EBIT margin", height=440, hovermode="closest")
    fig.update_xaxes(type="category", categoryorder="array", categoryarray=years)
    apply_plotly_theme(fig, mode)
    fig.update_yaxes(tickformat=",.0f", secondary_y=False)
    fig.update_yaxes(tickformat=".0%", showgrid=False, secondary_y=True)
    return fig.update_layout(margin_r=64)


def _stack(parts, title, mode, fmt) -> go.Figure:
    """parts: (name, plotted x, colour, hover text)."""
    c = _p(mode)
    fig = go.Figure()
    for name, x, colour, hover in parts:
        fig.add_bar(y=[""], x=[x], name=name, orientation="h", customdata=[hover],
                    marker=dict(color=colour, line=dict(color=c["surface"], width=2)),
                    hovertemplate=f"{_e(name)}<br>%{{customdata}}<extra></extra>")
    fig.update_layout(title_text=title, barmode="relative", height=240)
    apply_plotly_theme(fig, mode)
    fig.update_xaxes(tickformat=fmt)
    return fig


def build_terminal_value_bar(pv_fcff: float, pv_tv: float, mode: str = "ib") -> go.Figure:
    c = _p(mode)
    total = pv_fcff + pv_tv
    share = pv_tv / total if total > 0 else None
    flag = c["s3"] if share is None or share <= .8 else c["warn"] if share <= .9 else c["down"]
    title = "Terminal value share: not meaningful" if share is None else (
        f"Terminal value is {share:.0%} of EV" + (", above the 80% limit" if share > .8 else ""))
    return _stack([("PV of forecast FCFF", pv_fcff, c["s2"], f"{pv_fcff:,.0f}"),
                   ("PV of terminal value", pv_tv, flag, f"{pv_tv:,.0f}")], title, mode, ",.0f")


def build_capital_allocation_bar(alloc_dict: dict, mode: str = "ib") -> go.Figure:
    """{use: amount}. Negative amounts are sources of cash: left out of the 100% and named in the title."""
    c = _p(mode)
    uses = {k: float(v) for k, v in alloc_dict.items() if v and float(v) > 0}
    total = sum(uses.values())
    shades = [c["s1"], c["s2"], c["s3"], c["s4"]]
    parts = [(k, v / total, shades[i % 4], f"{v:,.0f} ({v / total:.0%})") for i, (k, v) in enumerate(uses.items())]
    neg = [str(k) for k, v in alloc_dict.items() if v and float(v) < 0]
    title = "Capital allocation" + (f" (excludes negative: {', '.join(neg)})" if neg else "")
    fig = _stack(parts, title, mode, ".0%")
    fig.update_xaxes(range=[0, 1])
    return fig


def build_sotp_value_stack(segments: list[dict], market_cap: float, mode: str = "ib") -> go.Figure:
    """segments: [{"name": str, "value": float}]. Negative values (net debt, discount) extend left."""
    c = _p(mode)
    shades = [c["s1"], c["s2"], c["s3"], c["s4"]]
    parts = [(s["name"], float(s["value"]), c["down"] if s["value"] < 0 else shades[i % 4], f"{s['value']:,.0f}")
             for i, s in enumerate(segments)]
    total = sum(p[1] for p in parts)
    gap = f", {total / market_cap - 1:+.0%} vs market cap" if market_cap > 0 else ""
    fig = _stack(parts, f"Sum of the parts {total:,.0f}{gap}", mode, ",.0f")
    fig.add_vline(x=market_cap, line=dict(color=c["accent"], width=2, dash="dash"))
    fig.add_annotation(x=market_cap, y=1.02, yref="paper", yanchor="bottom", showarrow=False,
                       text=f"Current Market Cap {market_cap:,.0f}", font=dict(color=c["ink"], size=11))
    return fig.update_layout(height=280)


def build_wacc_heatmap(wacc_grid: list[float], y_grid: list[float], values_2d: list[list[float]],
                       current_price: float, y_label: str = "Terminal ROIC", mode: str = "ib") -> go.Figure:
    """Rates are decimals. values_2d[row = y_grid][column = wacc_grid]. None or NaN renders blank."""
    c = _p(mode)
    z = [[float(v) if v is not None and math.isfinite(v) else None for v in row] for row in values_2d]
    flat = [v for row in z for v in row if v is not None]
    # symmetric limits keep the neutral midpoint exactly on the current price
    span = max((abs(v - current_price) for v in flat), default=0) or max(abs(current_price), 1)
    fig = go.Figure(go.Heatmap(
        x=[f"{w:.2%}" for w in wacc_grid], y=[f"{v:.2%}" for v in y_grid], z=z,
        colorscale=[[0.0, c["lo"]], [0.5, c["mid"]], [1.0, c["hi"]]],
        zmin=current_price - span, zmax=current_price + span, xgap=2, ygap=2, showscale=False,
        texttemplate="%{z:,.0f}", textfont=dict(family=MONO, color=c["ink"], size=12), hoverongaps=False,
        hovertemplate=f"WACC %{{x}}<br>{_e(y_label)} %{{y}}<br>Value %{{z:,.1f}}<extra></extra>"))
    fig.update_layout(title_text=f"Value per share vs current price {current_price:,.0f}",
                      height=max(360, 48 * len(y_grid) + 144))
    apply_plotly_theme(fig, mode)
    fig.update_xaxes(title_text="WACC", type="category", showgrid=False)
    fig.update_yaxes(title_text=y_label, type="category", showgrid=False)
    return fig.update_layout(margin_l=80)


def build_snapshot_diff_waterfall(diff_dict: dict, mode: str = "ib") -> go.Figure:
    """Keys: previous_value, operating_delta, wacc_delta, current_value. The fourth bar is the residual."""
    prev, cur = float(diff_dict["previous_value"]), float(diff_dict["current_value"])
    op, wacc = float(diff_dict.get("operating_delta") or 0), float(diff_dict.get("wacc_delta") or 0)
    y = [prev, op, wacc, cur - prev - op - wacc, cur]
    hover = [f"{prev:,.1f}"] + [f"{v:+,.1f}" for v in y[1:4]] + [f"{cur:,.1f}"]
    return _waterfall(["Last valuation", "Operations", "WACC", "Bridge and other", "Current"], y,
                      ["absolute", "relative", "relative", "relative", "total"], hover,
                      "What changed since the last valuation", mode)
