"""
research_charts.py
==================
MANTIS, engineered by Dinu Denny Culas.

Static, print-ready PNG renderers for the Initiation of Coverage research PDF and the
shareable valuation card.  Everything is rendered 100% in memory (``io.BytesIO``), with no
temp files, no network calls and only the bundled DejaVu fonts, so output is identical on
Windows, macOS, Linux and Streamlit Cloud.

Exports
-------
    render_ev_waterfall_png          EV to equity waterfall           -> bytes | None
    render_hist_forecast_seam_png    Revenue + EBIT margin seam chart -> bytes
    render_capital_allocation_png    100% stacked capital allocation  -> bytes
    render_sotp_stack_png            SOTP stack vs market cap         -> bytes | None
    render_valuation_card_png        16:9 shareable valuation card    -> bytes

Conventions (inherited from ``truth_object``): ``*_cr`` is INR Crores, ``*_pct`` is percent
points, rates without a suffix (wacc, terminal_roic, ebit_margin) are decimals.

Rendering is serialised behind one re-entrant lock because pyplot keeps global figure state
and Streamlit runs sessions on separate threads.
"""

from __future__ import annotations

import io
import math
import re
import threading
from functools import wraps
from typing import TYPE_CHECKING, Any, Callable

import matplotlib

try:  # must happen before pyplot is imported; force=True covers an earlier GUI backend
    matplotlib.use("Agg", force=True)
except Exception:  # pragma: no cover - a locked backend still renders through FigureCanvasAgg below
    pass

import matplotlib.colors as mcolors  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
from matplotlib.backends.backend_agg import FigureCanvasAgg  # noqa: E402
from matplotlib.lines import Line2D  # noqa: E402
from matplotlib.patches import FancyBboxPatch, Patch, Rectangle  # noqa: E402
from matplotlib.ticker import FuncFormatter, MaxNLocator  # noqa: E402

if TYPE_CHECKING:
    from truth_object import TruthObject

__all__ = [
    "render_ev_waterfall_png",
    "render_hist_forecast_seam_png",
    "render_capital_allocation_png",
    "render_sotp_stack_png",
    "render_valuation_card_png",
]

# --------------------------------------------------------------------------- #
# Palette and typography
# --------------------------------------------------------------------------- #
PAPER = "#FAF9F6"
CARD = "#FFFFFF"
HAIRLINE = "#E4E4E7"
AXIS_LINE = "#A1A1AA"
INK = "#18181B"
MUTED = "#52525B"
CRIMSON = "#991B1B"
EMERALD = "#166534"
AMBER = "#B45309"
SLATE = "#334155"
SLATE_LIGHT = "#94A3B8"
FORECAST_TINT = "#F1E9DA"

_SEGMENT_RAMP = ("#1E293B", "#334155", "#475569", "#64748B", "#7C8DA5", "#94A3B8", "#AEBBCD", "#CBD5E1")
_ALLOCATION_KEYS = ("CapEx", "Dividends/Buybacks", "Debt Paydown", "Cash Built")
_ALLOCATION_COLORS = {"CapEx": SLATE, "Dividends/Buybacks": AMBER, "Debt Paydown": CRIMSON, "Cash Built": EMERALD}

BADGE_VERIFIED = "100% MATH VERIFIED (DETERMINISTIC)"  # fallback when the snapshot carries no badge
BADGE_ARITHMETIC_ONLY = "MATH VERIFIED | CITATIONS NOT RUN"
BADGE_FAILED = "VERIFICATION FAILED"
BADGE_NOT_RUN = "VERIFICATION NOT RUN"
CREDIT_LINE = "Engineered by Dinu Denny Culas | Educational Valuation Project"

_RC: dict[str, Any] = {
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans"],
    "font.serif": ["DejaVu Serif"],
    "font.monospace": ["DejaVu Sans Mono"],
    "axes.unicode_minus": False,
    "text.antialiased": True,
    "axes.linewidth": 0.6,
    "savefig.facecolor": PAPER,
}

_RENDER_LOCK = threading.RLock()


def _render_guard(fn: Callable[..., Any]) -> Callable[..., Any]:
    """Serialise pyplot use and apply the shared rc settings for the duration of one render."""

    @wraps(fn)
    def wrapper(*args: Any, **kwargs: Any) -> Any:
        with _RENDER_LOCK, plt.rc_context(_RC):
            return fn(*args, **kwargs)

    return wrapper


# --------------------------------------------------------------------------- #
# Small pure helpers
# --------------------------------------------------------------------------- #
def _num(value: Any) -> float | None:
    """A finite float, or None."""
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


_VERSION_RE = re.compile(r"(?<![\w.])v4\.[01](?:\.\d+)?(?!\w)", re.IGNORECASE)
_DOT_THOUSANDS_RE = re.compile(r"\b((?:INR|Rs\.?)\s*)(\d{1,3}(?:\.\d{3})+)(?=\s*(?:Cr\b|crores?\b))",
                               re.IGNORECASE)


def _txt(value: Any, default: str = "") -> str:
    """Display-safe text: no em or en dashes, collapsed whitespace."""
    if value is None:
        return default
    text = str(value).replace("\u2014", "-").replace("\u2013", "-")
    text = _DOT_THOUSANDS_RE.sub(lambda m: m.group(1) + m.group(2).replace(".", ","), text)
    text = " ".join(_VERSION_RE.sub("", text).split())
    return text or default


def _section(obj: Any, name: str) -> Any:
    """A TruthObject section as a mapping, or an empty dict."""
    value = getattr(obj, name, None)
    return value if hasattr(value, "get") else {}


def _clamp_dpi(dpi: Any, default: int) -> int:
    try:
        value = int(dpi)
    except (TypeError, ValueError):
        value = default
    return max(72, min(value, 600))


def _fmt_cr(value: Any) -> str:
    """Whole INR Cr with thousands separators and accounting parentheses for negatives."""
    number = _num(value)
    if number is None:
        return "n/a"
    rounded = int(round(abs(number)))
    text = f"{rounded:,}"
    return f"({text})" if number < 0 and rounded != 0 else text


def _fmt_pct_paren(value: float, decimals: int = 1) -> str:
    text = f"{abs(value):,.{decimals}f}%"
    return f"({text})" if value < 0 and round(abs(value), decimals) != 0 else text


def _fmt_price(value: Any) -> str:
    number = _num(value)
    return "n/a" if number is None else f"{number:,.2f}"


def _fmt_rate(value: Any, decimals: int = 1) -> str:
    """A decimal rate (0.125) as a percent string."""
    number = _num(value)
    return "n/a" if number is None else f"{100.0 * number:,.{decimals}f}%"


def _text_on(color: str) -> str:
    """Readable ink for a fill colour."""
    r, g, b = mcolors.to_rgb(color)
    return INK if (0.2126 * r + 0.7152 * g + 0.0722 * b) > 0.62 else "#FFFFFF"


def _nice_ticks(lo: float, hi: float, bins: int = 5) -> list[float]:
    ticks = MaxNLocator(nbins=bins, steps=[1, 2, 2.5, 5, 10]).tick_values(lo, hi)
    return [float(t) for t in ticks]


def _new_figure(width: float, height: float, dpi: int, facecolor: str) -> Any:
    fig = plt.figure(figsize=(width, height), dpi=dpi, facecolor=facecolor)
    FigureCanvasAgg(fig)  # guarantees get_renderer() even if the backend switch was refused
    return fig


def _save_png(fig: Any, dpi: int) -> bytes:
    buffer = io.BytesIO()
    try:
        fig.savefig(buffer, format="png", dpi=dpi, facecolor=fig.get_facecolor(), edgecolor="none")
        return buffer.getvalue()
    finally:
        buffer.close()


def _style_axes(ax: Any, *, grid: bool = True) -> None:
    """Editorial axes: no top or right spine, hairline grid, muted tabular tick labels."""
    ax.set_facecolor(PAPER)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.spines["left"].set_color(HAIRLINE)
    ax.spines["bottom"].set_color(AXIS_LINE)
    ax.tick_params(axis="y", length=0, pad=5, labelsize=7, labelcolor=MUTED)
    ax.tick_params(axis="x", length=3, width=0.6, color=AXIS_LINE, pad=4, labelsize=7, labelcolor=MUTED)
    ax.set_axisbelow(True)
    if grid:
        ax.yaxis.grid(True, color=HAIRLINE, linewidth=0.6)
    ax.xaxis.grid(False)


def _editorial_header(fig: Any, title: str, subtitle: str, *, left: float = 0.035) -> None:
    fig.text(left, 0.955, title, fontsize=11.5, fontweight="bold", fontfamily="serif",
             color=INK, ha="left", va="top")
    if subtitle:
        fig.text(left, 0.885, subtitle, fontsize=7.2, color=MUTED, ha="left", va="top")


def _editorial_footer(fig: Any, notes: list[str], stamp: str, *, left: float = 0.035,
                      right: float = 0.965) -> None:
    if notes:
        fig.text(left, 0.022, "\n".join(notes), fontsize=6, color=MUTED, ha="left", va="bottom",
                 linespacing=1.35)
    fig.text(right, 0.022, stamp, fontsize=6, color=MUTED, ha="right", va="bottom", fontfamily="monospace")


def _stamp(truth_obj: Any) -> str:
    return f"MANTIS | {_txt(getattr(truth_obj, 'truth_hash', ''), 'no hash')}"


def _company_name(truth_obj: Any) -> str:
    meta = _section(truth_obj, "company_meta")
    return _txt(meta.get("name")) or _txt(meta.get("ticker"))


# --------------------------------------------------------------------------- #
# Inch-based canvas with measured, overlap-safe text (cards and compact charts)
# --------------------------------------------------------------------------- #
class _Canvas:
    """A full-figure axes in inches (x: 0..width, y: 0..height) with text measurement."""

    def __init__(self, width: float, height: float, dpi: int, background: str) -> None:
        self.w, self.h, self.dpi = width, height, dpi
        self.fig = _new_figure(width, height, dpi, background)
        self.ax = self.fig.add_axes([0.0, 0.0, 1.0, 1.0])
        self.ax.set_xlim(0.0, width)
        self.ax.set_ylim(0.0, height)
        self.ax.axis("off")
        self._renderer: Any = None

    def _get_renderer(self) -> Any:
        if self._renderer is None:
            self._renderer = self.fig.canvas.get_renderer()
        return self._renderer

    def width_of(self, text: str, size: float, **kw: Any) -> float:
        artist = self.ax.text(0.0, 0.0, text, fontsize=size, **kw)
        try:
            return artist.get_window_extent(renderer=self._get_renderer()).width / self.dpi
        finally:
            artist.remove()

    def put(self, x: float, y: float, text: str, size: float, **kw: Any) -> Any:
        kw.setdefault("va", "center")
        kw.setdefault("ha", "left")
        return self.ax.text(x, y, text, fontsize=size, **kw)

    def fit(self, x: float, y: float, text: str, max_w: float, size: float, *,
            min_size: float = 4.2, **kw: Any) -> float:
        """Draw text that is shrunk, then truncated with '...', to stay within ``max_w`` inches."""
        text = _txt(text)
        current = size
        while current > min_size and self.width_of(text, current, **kw) > max_w:
            current -= 0.25
        if self.width_of(text, current, **kw) > max_w:
            while len(text) > 1 and self.width_of(text + "...", current, **kw) > max_w:
                text = text[:-1]
            text = text.rstrip() + "..."
        self.put(x, y, text, current, **kw)
        return self.width_of(text, current, **kw)

    def line(self, x0: float, y0: float, x1: float, y1: float, color: str, lw: float = 0.6,
             **kw: Any) -> None:
        self.ax.plot([x0, x1], [y0, y1], color=color, linewidth=lw, solid_capstyle="butt", **kw)

    def flow(self, items: list[tuple[str, float, dict[str, Any]]], y: float, x: float, align: str,
             max_w: float, gap: float = 0.07) -> float:
        """A single row of mixed styles, scaled down together if it would exceed ``max_w``."""
        def widths(scale: float) -> list[float]:
            return [self.width_of(t, s * scale, **kw) for t, s, kw in items]

        scale = 1.0
        sizes = widths(scale)
        total = sum(sizes) + gap * (len(items) - 1)
        if total > max_w:
            scale = max(max_w / total, 0.72)
            sizes = widths(scale)
            total = sum(sizes) + gap * (len(items) - 1)
        cursor = x if align == "left" else x - total
        for (text, size, kw), width in zip(items, sizes):
            self.put(cursor, y, text, size * scale, **kw)
            cursor += width + gap
        return total

    def pill(self, x_right: float, y: float, text: str, size: float, color: str, fill: str,
             height: float = 0.17, pad: float = 0.09) -> float:
        """A right-anchored rounded badge; returns the left edge of the pill."""
        width = self.width_of(text, size, fontweight="bold") + 2 * pad
        left = x_right - width
        self.ax.add_patch(FancyBboxPatch(
            (left, y - height / 2), width, height,
            boxstyle=f"round,pad=0,rounding_size={height / 2}",
            facecolor=fill, edgecolor=color, linewidth=0.7))
        self.put(left + width / 2, y, text, size, color=color, fontweight="bold", ha="center")
        return left


# --------------------------------------------------------------------------- #
# 1. EV to equity waterfall
# --------------------------------------------------------------------------- #
@_render_guard
def render_ev_waterfall_png(truth_obj: TruthObject, *, dpi: int = 220) -> bytes | None:
    """Editorial EV to equity waterfall in INR Cr.  Returns None on the lender route."""
    dpi = _clamp_dpi(dpi, 220)
    route, valuation = _section(truth_obj, "route"), _section(truth_obj, "valuation")
    if str(route.get("route_id", "")) == "financial_services" or valuation.get("enterprise_value_cr") is None:
        return None

    data = truth_obj.chart_bridge_data()
    ev, equity = _num(data.get("enterprise_value")), _num(data.get("equity_value"))
    if ev is None or equity is None:
        return None
    cash = _num(data.get("cash_and_non_op")) or 0.0
    debt = _num(data.get("debt")) or 0.0
    leases = _num(data.get("leases")) or 0.0
    minority = _num(data.get("minority_interest")) or 0.0

    steps = [
        ("Enterprise\nvalue", "total", ev),
        ("Cash and\nnon-operating", "delta", cash),
        ("Debt and\nother claims", "delta", -debt),
        ("Lease\nliabilities", "delta", -leases),
        ("Minority\ninterest", "delta", -minority),
        ("Equity\nvalue", "total", equity),
    ]

    geometry: list[dict[str, Any]] = []
    running = 0.0
    for label, kind, value in steps:
        if kind == "total":
            low, high, end = min(0.0, value), max(0.0, value), value
            running = value
            color = INK if label.startswith("Equity") else SLATE
        else:
            start, end = running, running + value
            low, high = min(start, end), max(start, end)
            running = end
            color = EMERALD if value >= 0 else CRIMSON
        geometry.append({"label": label, "kind": kind, "value": value, "low": low, "high": high,
                         "end": end, "color": color})

    lo_all = min(g["low"] for g in geometry)
    hi_all = max(g["high"] for g in geometry)
    span = (hi_all - lo_all) or 1.0
    y_hi = hi_all + 0.15 * span
    y_lo = lo_all - (0.14 * span if lo_all < 0 else 0.0)
    min_height = span * 0.006

    fig = None
    try:
        fig = _new_figure(7.0, 3.7, dpi, PAPER)
        ax = fig.add_axes([0.095, 0.23, 0.875, 0.58])
        _style_axes(ax)

        xs = np.arange(len(geometry))
        width = 0.58
        for x, g in zip(xs, geometry):
            height = max(g["high"] - g["low"], min_height)
            ax.bar(x, height, bottom=g["low"], width=width, color=g["color"], zorder=3, linewidth=0)

        for i in range(len(geometry) - 1):
            level = geometry[i]["end"]
            ax.plot([xs[i] + width / 2, xs[i + 1] - width / 2], [level, level], color=AXIS_LINE,
                    linewidth=0.7, linestyle=(0, (3, 2)), zorder=2)

        for x, g in zip(xs, geometry):
            below = g["value"] < 0 and (g["low"] - y_lo) > 0.11 * span
            label_color = INK if g["kind"] == "total" else g["color"]
            ax.annotate(_fmt_cr(g["value"]), (x, g["low"] if below else g["high"]),
                        xytext=(0, -4 if below else 4), textcoords="offset points",
                        ha="center", va="top" if below else "bottom", fontsize=8.2,
                        fontweight="bold", color=label_color, zorder=6)

        ax.set_xlim(-0.6, len(geometry) - 0.4)
        ax.set_ylim(y_lo, y_hi)
        ax.set_xticks(xs)
        ax.set_xticklabels([g["label"] for g in geometry], fontsize=7.2, linespacing=1.25)
        ax.yaxis.set_major_locator(MaxNLocator(nbins=5, steps=[1, 2, 2.5, 5, 10]))
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _p: _fmt_cr(v)))
        if y_lo < 0:
            ax.axhline(0.0, color=AXIS_LINE, linewidth=0.7, zorder=2)

        name = _company_name(truth_obj)
        _editorial_header(
            fig,
            f"{name}: enterprise value to equity value" if name else "Enterprise value to equity value",
            f"INR Cr  |  Valuation date {_txt(getattr(truth_obj, 'valuation_date', ''), 'n/a')}  |  "
            f"Equity value INR {_fmt_cr(equity)} Cr")
        _editorial_footer(
            fig,
            ["Debt includes preferred stock, unfunded pension and employee options.",
             "Cash includes non-operating investments and the roll-forward to the valuation date."],
            _stamp(truth_obj))
        return _save_png(fig, dpi)
    finally:
        if fig is not None:
            plt.close(fig)


# --------------------------------------------------------------------------- #
# 2. Historical and forecast seam
# --------------------------------------------------------------------------- #
def _year_label(value: Any) -> str:
    number = _num(value)
    if number is not None and float(number).is_integer():
        return str(int(number))
    return _txt(value, "")


def _seam_rows(df: Any, *, lender_mode: bool = False) -> list[tuple[str, float | None, float | None]]:
    """(label, bar_metric, line_metric) rows from a DataFrame-like; tolerant of None, empty or odd frames."""
    if df is None:
        return []
    try:
        columns = list(df.columns)
        count = len(df)
    except (AttributeError, TypeError):
        return []
    if count == 0:
        return []
    years = list(df["year"]) if "year" in columns else list(df.index)
    is_er = lender_mode or (("bv_end" in columns or "bv_start" in columns) and ("roe" in columns))
    if is_er:
        bar_col = next((c for c in ("bv_end", "bv_start", "total_equity") if c in columns), None)
        bars = list(df[bar_col]) if bar_col else [None] * count
        if "roe" in columns:
            lines = list(df["roe"])
        elif "net_income" in columns and "total_equity" in columns:
            lines = [(_num(ni) / _num(eq)) if (_num(ni) is not None and (_num(eq) or 0.0) > 0.0) else None
                     for ni, eq in zip(df["net_income"], df["total_equity"])]
        else:
            lines = [None] * count
    else:
        bars = list(df["revenue"]) if "revenue" in columns else [None] * count
        if "ebit_margin" in columns:
            lines = list(df["ebit_margin"])
        elif "ebit" in columns and "revenue" in columns:
            lines = [(_num(eb) / _num(rv)) if (_num(eb) is not None and (_num(rv) or 0.0) > 0.0) else None
                     for eb, rv in zip(df["ebit"], df["revenue"])]
        else:
            lines = [None] * count
    rows = []
    for year, b_val, l_val in zip(years, bars, lines):
        b_n, l_n = _num(b_val), _num(l_val)
        if b_n is None and l_n is None:
            continue
        rows.append((_year_label(year), b_n, l_n))
    return rows


@_render_guard
def render_hist_forecast_seam_png(hist_df: Any, proj_df: Any, *, company_name: str = "",
                                  dpi: int = 220) -> bytes:
    """Revenue bars with an EBIT margin line (or Book Equity bars with ROE line on Excess Return)."""
    dpi = _clamp_dpi(dpi, 220)
    _rc = getattr(proj_df, "columns", None)
    proj_cols = set(list(_rc)) if _rc is not None else set()
    lender_mode = ("bv_end" in proj_cols or "bv_start" in proj_cols) and ("roe" in proj_cols)
    hist = _seam_rows(hist_df, lender_mode=lender_mode)
    proj = _seam_rows(proj_df, lender_mode=lender_mode)
    rows = hist + proj
    n_hist, n_proj, n = len(hist), len(proj), len(hist) + len(proj)
    name = _txt(company_name)
    if lender_mode:
        title = f"{name}: book equity and ROE" if name else "Book equity and ROE"
    else:
        title = f"{name}: revenue and EBIT margin" if name else "Revenue and EBIT margin"

    fig = None
    try:
        fig = _new_figure(7.0, 3.7, dpi, PAPER)
        if n == 0:
            _editorial_header(fig, title, "")
            fig.text(0.5, 0.5, "Historical and forecast data unavailable", fontsize=9, color=MUTED,
                     ha="center", va="center")
            _editorial_footer(fig, [], "MANTIS")
            return _save_png(fig, dpi)

        ax = fig.add_axes([0.085, 0.17, 0.83, 0.56])
        _style_axes(ax)
        xs = np.arange(n)
        revenue = [r[1] for r in rows]
        margin = [r[2] for r in rows]

        # Forecast zone tint and divider sit below the data
        if n_proj > 0:
            ax.axvspan(n_hist - 0.5, n - 0.5, color=FORECAST_TINT, alpha=0.95, zorder=0, linewidth=0)
        label_tf = ax.get_xaxis_transform()
        if n_hist > 0 and n_proj > 0:
            ax.axvline(n_hist - 0.5, color=INK, linewidth=0.9, linestyle=(0, (4, 3)), zorder=4)
            ax.text(n_hist - 0.5 - 0.08, 0.985, "ACTUAL", transform=label_tf, ha="right", va="top",
                    fontsize=6.6, fontweight="bold", color=MUTED)
            ax.text(n_hist - 0.5 + 0.08, 0.985, "FORECAST", transform=label_tf, ha="left", va="top",
                    fontsize=6.6, fontweight="bold", color=AMBER)
        elif n_hist > 0:
            ax.text(-0.45, 0.985, "ACTUAL", transform=label_tf, ha="left", va="top", fontsize=6.6,
                    fontweight="bold", color=MUTED)
        else:
            ax.text(-0.45, 0.985, "FORECAST", transform=label_tf, ha="left", va="top", fontsize=6.6,
                    fontweight="bold", color=AMBER)

        # Revenue bars keep to the lower half so the margin line reads cleanly above them
        rev_values = [v for v in revenue if v is not None]
        for i, value in enumerate(revenue):
            if value is not None:
                ax.bar(i, value, width=0.62, color=SLATE if i < n_hist else SLATE_LIGHT, zorder=3,
                       linewidth=0)
        rev_hi = max([v for v in rev_values if v > 0], default=0.0)
        rev_lo = min([v for v in rev_values if v < 0], default=0.0)
        y_top = rev_hi / 0.52 if rev_hi > 0 else 1.0
        y_bottom = rev_lo * 1.2 if rev_lo < 0 else 0.0
        ticks = [t for t in _nice_ticks(y_bottom, max(rev_hi, 1.0), 4)
                 if y_bottom - 1e-9 <= t <= max(rev_hi, 1.0) * 1.02]
        ax.set_yticks(ticks)
        ax.set_ylim(y_bottom, y_top)
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _p: _fmt_cr(v)))
        ax.set_xlim(-0.6, n - 0.4)

        step = 1 if n <= 12 else 2
        ax.set_xticks(xs[::step])
        ax.set_xticklabels([rows[i][0] for i in range(0, n, step)], fontsize=7)

        bar_act_lbl = "Book equity (actual)" if lender_mode else "Revenue (actual)"
        bar_fc_lbl = "Book equity (forecast)" if lender_mode else "Revenue (forecast)"
        line_lbl = "ROE" if lender_mode else "EBIT margin"
        sub_lbl = ("Book equity in INR Cr (left axis)  |  Return on equity % (right axis)"
                   if lender_mode else
                   "Revenue in INR Cr (left axis)  |  EBIT margin as % of revenue (right axis)")

        # Rate line on a twin axis, mapped into the upper band of the plot
        valid = [(i, m) for i, m in enumerate(margin) if m is not None]
        legend_handles: list[Any] = [Patch(facecolor=SLATE, label=bar_act_lbl)] if n_hist else []
        if n_proj:
            legend_handles.append(Patch(facecolor=SLATE_LIGHT, label=bar_fc_lbl))
        if valid:
            ax2 = ax.twinx()
            for side in ("top", "right", "left", "bottom"):
                ax2.spines[side].set_visible(False)
            ax2.tick_params(axis="y", length=0, pad=5, labelsize=7, labelcolor=CRIMSON)
            m_lo, m_hi = min(m for _, m in valid), max(m for _, m in valid)
            m_span = m_hi - m_lo
            if m_span < 1e-6:
                m_span = max(abs(m_lo) * 0.2, 0.02)
                m_lo -= m_span / 2
                m_hi = m_lo + m_span
            f_lo, f_hi = 0.60, 0.84
            full = m_span / (f_hi - f_lo)
            axis_lo = m_lo - f_lo * full
            ax2.set_ylim(axis_lo, axis_lo + full)
            tick_vals = sorted({round(m_lo, 6), round((m_lo + m_hi) / 2, 6), round(m_hi, 6)})
            ax2.set_yticks(tick_vals)
            ax2.yaxis.set_major_formatter(FuncFormatter(lambda v, _p: f"{100 * v:.1f}%"))
            ax2.set_xlim(ax.get_xlim())

            hist_pts = [(i, m) for i, m in valid if i < n_hist]
            proj_pts = [(i, m) for i, m in valid if i >= n_hist]
            if hist_pts:
                ax2.plot([p[0] for p in hist_pts], [p[1] for p in hist_pts], color=CRIMSON, linewidth=1.6,
                         marker="o", markersize=3.6, markerfacecolor=PAPER, markeredgewidth=1.2, zorder=6)
            if proj_pts:
                seam = ([hist_pts[-1]] if hist_pts else []) + proj_pts
                ax2.plot([p[0] for p in seam], [p[1] for p in seam], color=CRIMSON, linewidth=1.6,
                         linestyle=(0, (3, 2)), marker="o", markersize=3.6, markerfacecolor=PAPER,
                         markeredgewidth=1.2, zorder=6)
            if n <= 12:
                for i, m in valid:
                    ax2.annotate(f"{100 * m:.1f}%", (i, m), xytext=(0, 6), textcoords="offset points",
                                 ha="center", va="bottom", fontsize=6.4, color=CRIMSON, zorder=7)
            legend_handles.append(Line2D([0], [0], color=CRIMSON, linewidth=1.6, marker="o", markersize=3.6,
                                         markerfacecolor=PAPER, markeredgewidth=1.2, label=line_lbl))

        _editorial_header(fig, title, sub_lbl)
        if legend_handles:
            fig.legend(handles=legend_handles, loc="upper left", bbox_to_anchor=(0.03, 0.835),
                       ncol=len(legend_handles), frameon=False, fontsize=6.8, handlelength=1.5,
                       columnspacing=1.8, labelcolor=MUTED)
        _editorial_footer(fig, ["Shaded zone is the explicit forecast period of the MANTIS valuation model."],
                          "MANTIS")
        return _save_png(fig, dpi)
    finally:
        if fig is not None:
            plt.close(fig)


# --------------------------------------------------------------------------- #
# 3. Capital allocation
# --------------------------------------------------------------------------- #
def _fmt_multiple(value: Any) -> str:
    number = _num(value)
    return "n/a" if number is None else f"{number:,.2f}x"


@_render_guard
def render_capital_allocation_png(truth_obj: TruthObject, *, dpi: int = 220) -> bytes:
    """100% stacked capital allocation bar with CFO / EBITDA and CFO / PAT callouts."""
    dpi = _clamp_dpi(dpi, 220)
    forensics = _section(truth_obj, "forensics")
    scorecard = forensics.get("capital_allocation_scorecard") or {}
    amounts = forensics.get("capital_allocation_amounts_cr") or {}
    shares = [(key, max(_num(scorecard.get(key)) or 0.0, 0.0)) for key in _ALLOCATION_KEYS]
    total = sum(v for _, v in shares)
    basis = _txt(forensics.get("capital_allocation_basis"), "unavailable")
    years = [str(y) for y in (forensics.get("capital_allocation_years") or [])]

    lender_alloc = not bool(forensics.get("applicable", True))
    cfo = None if lender_alloc else _num(amounts.get("cfo"))
    capex, dividends, paydown = (
        (None, None, None)
        if lender_alloc
        else tuple(_num(amounts.get(k)) for k in ("capex", "dividends", "debt_paydown"))
    )
    cash_built = None
    if not lender_alloc and cfo is not None and None not in (capex, dividends, paydown):
        cash_built = max(cfo - capex - dividends - paydown, 0.0)
    amount_by_key = {"CapEx": capex, "Dividends/Buybacks": dividends, "Debt Paydown": paydown,
                     "Cash Built": cash_built}

    if total > 0 and basis == "share_of_total_uses":
        gap = _num(amounts.get("funding_gap")) or 0.0
        subtitle = (f"Uses exceeded operating cash flow, so shares are of total uses "
                    f"(funding gap INR {_fmt_cr(gap)} Cr)")
    elif total > 0 and years:
        span = f"{years[0]} to {years[-1]}" if len(years) > 1 else years[0]
        subtitle = f"Share of cumulative operating cash flow, {span} ({len(years)} years)"
    elif total > 0:
        subtitle = "Share of cumulative operating cash flow"
    elif not bool(forensics.get("applicable", True)):
        subtitle = "Cash-flow capital allocation scorecard not applicable for lenders (evaluate NIM, GNPA/NNPA, Tier-1 CAR)"
    else:
        subtitle = "Insufficient cash flow history to build the scorecard"

    fig_w, fig_h = 7.0, 3.1
    cv = None
    try:
        cv = _Canvas(fig_w, fig_h, dpi, PAPER)
        ax = cv.ax
        name = _company_name(truth_obj)
        cv.fit(0.245, 2.86, f"{name}: capital allocation" if name else "Capital allocation", 6.5, 11.5,
               color=INK, fontweight="bold", fontfamily="serif")
        cv.fit(0.245, 2.62, subtitle, 6.5, 7.2, color=MUTED)

        x0, bar_w, y_bar, bar_h = 0.245, 6.5, 1.98, 0.38
        if not lender_alloc and total > 0:
            cursor = x0
            for key, value in shares:
                seg_w = bar_w * value / total
                if seg_w <= 0:
                    continue
                ax.add_patch(Rectangle((cursor, y_bar), seg_w, bar_h, facecolor=_ALLOCATION_COLORS[key],
                                       edgecolor=PAPER, linewidth=1.0))
                label = f"{100 * value / total:.1f}%"
                if seg_w >= 0.55:
                    cv.put(cursor + seg_w / 2, y_bar + bar_h / 2, label, 7.6, color="#FFFFFF",
                           fontweight="bold", ha="center")
                cursor += seg_w
        else:
            _unavail = ("Cash-flow allocation not applicable to lenders" if lender_alloc
                        else "Capital allocation unavailable")
            ax.add_patch(Rectangle((x0, y_bar), bar_w, bar_h, facecolor=CARD, edgecolor=HAIRLINE, linewidth=0.8))
            cv.put(x0 + bar_w / 2, y_bar + bar_h / 2, _unavail, 7.6, color=MUTED, ha="center")

        col_w = bar_w / 4
        for i, (key, value) in enumerate(shares):
            cx = x0 + i * col_w
            ax.add_patch(Rectangle((cx, 1.62), 0.11, 0.11, facecolor=_ALLOCATION_COLORS[key], edgecolor="none"))
            cv.fit(cx + 0.17, 1.675, key, col_w - 0.25, 7.2, color=INK, fontweight="bold")
            detail_parts = []
            if total > 0:
                detail_parts.append(f"{100 * value / total:.1f}%")
            amount = amount_by_key.get(key)
            if amount is not None and total > 0:
                detail_parts.append(f"INR {_fmt_cr(amount)} Cr")
            cv.fit(cx + 0.17, 1.47, "  |  ".join(detail_parts) if detail_parts else "n/a", col_w - 0.25, 6.8,
                   color=MUTED)

        cv.line(x0, 1.26, x0 + bar_w, 1.26, HAIRLINE)

        if lender_alloc:
            ax.add_patch(FancyBboxPatch((x0, 0.50), bar_w, 0.60, boxstyle="round,pad=0,rounding_size=0.05",
                                        facecolor=CARD, edgecolor=HAIRLINE, linewidth=0.7))
            cv.fit(x0 + 0.15, 0.80,
                   "CFO / EBITDA and CFO / PAT are not applicable to bank / NBFC balance sheets; "
                   "evaluate ROE, NIM, GNPA / NNPA, and Tier-1 CAR instead.",
                   bar_w - 0.30, 6.9, color=MUTED)
        else:
            flagged = bool(forensics.get("low_cash_conversion_flag"))
            callouts = (
                ("CFO / EBITDA", forensics.get("cfo_to_ebitda_5y"), forensics.get("cfo_to_ebitda_years"), INK),
                ("CFO / PAT", forensics.get("cfo_to_pat_5y"), forensics.get("cfo_to_pat_years"),
                 CRIMSON if flagged else INK),
            )
            card_w, card_gap = 3.2, 0.1
            for i, (label, value, matched, color) in enumerate(callouts):
                cx = x0 + i * (card_w + card_gap)
                ax.add_patch(FancyBboxPatch((cx, 0.50), card_w, 0.60, boxstyle="round,pad=0,rounding_size=0.05",
                                            facecolor=CARD, edgecolor=HAIRLINE, linewidth=0.7))
                cv.fit(cx + 0.15, 0.93, label, 1.6, 6.4, color=MUTED)
                val_w = cv.fit(cx + 0.15, 0.69, _fmt_multiple(value), 1.5, 15, color=color, fontweight="bold")
                count = len(matched) if matched else 0
                sub = f"cumulative, {count} years" if count else "not enough years"
                if label == "CFO / PAT" and flagged:
                    sub = "below 0.70x floor"
                cv.fit(cx + 0.15 + val_w + 0.15, 0.69, sub, card_w - 0.45 - val_w, 6.4, color=MUTED)

        note = _txt(forensics.get("applicability_note"))
        if note:
            cv.fit(x0, 0.30, note, 4.9, 6, color=MUTED)
        cv.put(fig_w - 0.245, 0.14, _stamp(truth_obj), 6, color=MUTED, ha="right", fontfamily="monospace")
        return _save_png(cv.fig, dpi)
    finally:
        if cv is not None:
            plt.close(cv.fig)


# --------------------------------------------------------------------------- #
# 4. SOTP stack
# --------------------------------------------------------------------------- #
_SEGMENT_CONTAINERS = ("segments", "segment_values", "segment_table", "segment_breakdown",
                       "operating_segments", "segment_valuations", "parts", "components")
_SEGMENT_NAME_KEYS = ("name", "segment", "segment_name", "business", "label", "entity")
_SEGMENT_VALUE_KEYS = ("value_cr", "equity_value_cr", "implied_ev_cr", "ev_cr", "enterprise_value_cr",
                       "attributable_value_cr", "attributable_cr", "contribution_cr", "valuation_cr", "value")
_ASSOCIATE_KEYS = ("net_associates_cr", "net_associates_value_cr", "net_associate_value_cr",
                   "associates_net_cr", "associates_value_cr", "associates_cr", "listed_stakes_net_cr")
_TREASURY_KEYS = ("liquid_treasury_cr", "liquid_treasury_value_cr", "treasury_cr", "treasury_value_cr",
                  "net_treasury_cr", "liquid_investments_cr")
_SOTP_TOTAL_KEYS = ("sotp_equity_value_cr", "sotp_equity_cr", "sotp_total_cr", "total_equity_value_cr",
                    "sum_of_parts_cr", "net_equity_value_cr", "equity_value_cr")


def _find_cr(sotp: Any, keys: tuple[str, ...]) -> float | None:
    """First numeric hit for any key, at the top level and then one level down."""
    for key in keys:
        value = _num(sotp.get(key))
        if value is not None:
            return value
    for child in sotp.values():
        if hasattr(child, "get") and not isinstance(child, (list, tuple)):
            for key in keys:
                value = _num(child.get(key))
                if value is not None:
                    return value
    return None


def _segment_value(item: Any) -> float | None:
    for key in _SEGMENT_VALUE_KEYS:
        value = _num(item.get(key))
        if value is not None:
            return value
    for key, raw in item.items():
        if str(key).endswith("_cr"):
            value = _num(raw)
            if value is not None:
                return value
    return None


def _segment_name(item: Any) -> str:
    for key in _SEGMENT_NAME_KEYS:
        text = _txt(item.get(key))
        if text:
            return text
    for raw in item.values():
        if isinstance(raw, str) and _txt(raw):
            return _txt(raw)
    return ""


def _parse_segments(sotp: Any) -> list[tuple[str, float]]:
    for key in _SEGMENT_CONTAINERS:
        raw = sotp.get(key)
        if not raw:
            continue
        found: list[tuple[str, float]] = []
        if hasattr(raw, "items"):
            for name, item in raw.items():
                value = _segment_value(item) if hasattr(item, "get") else _num(item)
                if value is not None:
                    found.append((_txt(name, f"Segment {len(found) + 1}"), value))
        elif isinstance(raw, (list, tuple)):
            for item in raw:
                if hasattr(item, "get"):
                    value = _segment_value(item)
                    if value is not None:
                        found.append((_segment_name(item) or f"Segment {len(found) + 1}", value))
        if found:
            return found
    return []


def _market_cap_cr(truth_obj: Any) -> float | None:
    meta = _section(truth_obj, "company_meta")
    cap = _num(meta.get("market_cap_cr"))
    if cap is not None and cap > 0:
        return cap
    price = _num(_section(truth_obj, "bridge").get("current_price")) or _num(meta.get("current_price"))
    shares = _num(_section(truth_obj, "share_bridge").get("fully_diluted_shares_cr"))
    if price and shares and price > 0 and shares > 0:
        return price * shares
    return None


@_render_guard
def render_sotp_stack_png(truth_obj: TruthObject, *, dpi: int = 220) -> bytes | None:
    """Stacked SOTP components against a dashed current market cap line.

    Returns None when ``truth_obj.sotp`` is None, or when it carries no plottable component
    (so the PDF can simply skip the figure).
    """
    dpi = _clamp_dpi(dpi, 220)
    sotp = getattr(truth_obj, "sotp", None)
    if sotp is None or not hasattr(sotp, "get"):
        return None

    segments = sorted(_parse_segments(sotp), key=lambda s: -s[1])
    if len(segments) > 6:  # keep the legend readable: fold the tail into one bucket
        tail = segments[5:]
        segments = segments[:5] + [(f"Other segments ({len(tail)})", sum(v for _, v in tail))]
    components: list[tuple[str, float, str]] = []
    for i, (name, value) in enumerate(segments):
        components.append((name, value, _SEGMENT_RAMP[min(i, len(_SEGMENT_RAMP) - 1)]))
    associates = _find_cr(sotp, _ASSOCIATE_KEYS)
    treasury = _find_cr(sotp, _TREASURY_KEYS)
    if associates is not None:
        components.append(("Net associates", associates, AMBER))
    if treasury is not None:
        components.append(("Liquid treasury", treasury, EMERALD))
    components = [c for c in components if abs(c[1]) > 0]
    if not components:
        return None

    pos_total = sum(v for _, v, _ in components if v > 0)
    neg_total = sum(v for _, v, _ in components if v < 0)
    net_total = pos_total + neg_total
    market_cap = _market_cap_cr(truth_obj)
    stated_total = _find_cr(sotp, _SOTP_TOTAL_KEYS)

    rows = math.ceil(len(components) / 2)
    fig_w = 7.0
    fig_h = 2.85 + (rows - 1) * 0.24
    x0, x1 = 0.245, fig_w - 0.245
    axis_w = x1 - x0

    v_min = min(0.0, neg_total)
    v_max = max(pos_total, market_cap or 0.0) * 1.05
    if v_max <= v_min:
        v_max = v_min + 1.0

    def sx(value: float) -> float:
        return x0 + (value - v_min) / (v_max - v_min) * axis_w

    cv = None
    try:
        cv = _Canvas(fig_w, fig_h, dpi, PAPER)
        ax = cv.ax
        name = _company_name(truth_obj)
        cv.fit(x0, fig_h - 0.29, f"{name}: sum of the parts vs market cap" if name else "Sum of the parts vs market cap",
               axis_w, 11.5, color=INK, fontweight="bold", fontfamily="serif")
        sub = f"Components sum to INR {_fmt_cr(net_total)} Cr"
        if market_cap:
            sub += (f"  |  Current market cap INR {_fmt_cr(market_cap)} Cr  |  "
                    f"{100 * (net_total / market_cap - 1):+,.1f}% vs market cap")
        cv.fit(x0, fig_h - 0.53, sub, axis_w, 7.2, color=MUTED)

        bar_top, bar_h = fig_h - 1.16, 0.42
        bar_bot = bar_top - bar_h
        pos_cursor, neg_cursor = 0.0, 0.0
        for comp_name, value, color in components:
            if value >= 0:
                left, right = sx(pos_cursor), sx(pos_cursor + value)
                pos_cursor += value
            else:
                left, right = sx(neg_cursor + value), sx(neg_cursor)
                neg_cursor += value
            seg_w = right - left
            ax.add_patch(Rectangle((left, bar_bot), seg_w, bar_h, facecolor=color, edgecolor=PAPER,
                                   linewidth=1.0, hatch="////" if value < 0 else None))
            if seg_w >= 0.62:
                cv.put(left + seg_w / 2, bar_bot + bar_h / 2, _fmt_cr(value), 7, color=_text_on(color),
                       fontweight="bold", ha="center")

        base_y = bar_bot - 0.09
        cv.line(x0, base_y, x1, base_y, AXIS_LINE, 0.7)
        for tick in _nice_ticks(v_min, v_max, 6):
            if v_min - 1e-9 <= tick <= v_max + 1e-9:
                tx = sx(tick)
                cv.line(tx, base_y, tx, base_y - 0.04, AXIS_LINE, 0.6)
                cv.put(tx, base_y - 0.14, _fmt_cr(tick), 6.4, color=MUTED, ha="center")

        if market_cap:
            mx = sx(market_cap)
            dash = (0, (4, 3))
            cv.line(mx, bar_bot - 0.06, mx, bar_top + 0.14, PAPER, 3.0, linestyle=dash)
            cv.line(mx, bar_bot - 0.06, mx, bar_top + 0.14, CRIMSON, 1.2, linestyle=dash)
            label = f"Current market cap  INR {_fmt_cr(market_cap)} Cr"
            label_w = cv.width_of(label, 7, fontweight="bold")
            if mx - label_w / 2 < x0:
                ha, lx = "left", x0
            elif mx + label_w / 2 > x1:
                ha, lx = "right", x1
            else:
                ha, lx = "center", mx
            cv.put(lx, bar_top + 0.26, label, 7, color=CRIMSON, fontweight="bold", ha=ha)

        legend_top = fig_h - 2.12
        col_w = axis_w / 2
        for i, (comp_name, value, color) in enumerate(components):
            col, row = i % 2, i // 2
            cx, cy = x0 + col * col_w, legend_top - row * 0.24
            ax.add_patch(Rectangle((cx, cy - 0.055), 0.11, 0.11, facecolor=color, edgecolor="none",
                                   hatch="////" if value < 0 else None))
            share = f"{_fmt_pct_paren(100 * value / net_total, 0)}" if net_total > 0 else "n/a"
            value_text = f"INR {_fmt_cr(value)} Cr  |  {share}"
            value_w = cv.width_of(value_text, 7)
            cv.put(cx + col_w - 0.2, cy, value_text, 7, color=MUTED, ha="right")
            cv.fit(cx + 0.17, cy, comp_name, col_w - 0.55 - value_w, 7, color=INK, fontweight="bold")

        note = ""
        if stated_total is not None and abs(stated_total - net_total) > 0.01 * max(abs(net_total), 1.0):
            note = f"SOTP equity value after adjustments such as holdco discount: INR {_fmt_cr(stated_total)} Cr."
        if note:
            cv.fit(x0, 0.30, note, 5.0, 6, color=MUTED)
        cv.put(x1, 0.12, _stamp(truth_obj), 6, color=MUTED, ha="right", fontfamily="monospace")
        return _save_png(cv.fig, dpi)
    finally:
        if cv is not None:
            plt.close(cv.fig)


# --------------------------------------------------------------------------- #
# 5. Shareable valuation card
# --------------------------------------------------------------------------- #
_CARD_THEMES: dict[str, dict[str, Any]] = {
    "ib": {
        "bg": "#09090B", "surface": "#111114", "text": "#F4F4F5", "muted": "#A1A1AA", "faint": "#8B8B94",
        "hair": "#27272A", "accent": "#D71921", "pos": "#22C55E", "neg": "#D71921", "warn": "#F59E0B",
        "display": "sans-serif",
    },
    "research": {
        "bg": PAPER, "surface": CARD, "text": INK, "muted": MUTED, "faint": "#71717A",
        "hair": HAIRLINE, "accent": CRIMSON, "pos": EMERALD, "neg": CRIMSON, "warn": AMBER,
        "display": "serif",
    },
}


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
    if tokens and tokens[0] in ("HIGH", "MEDIUM", "LOW"):
        return tokens[0]
    return "N/A"


def _truth_snapshot(truth_obj: Any) -> Any:
    """The TruthObject as a mapping, so that ``truth_snapshot["verification_badge"]`` can be read."""
    if hasattr(truth_obj, "get"):
        return truth_obj
    try:
        snapshot = truth_obj.to_dict()
    except Exception:  # noqa: BLE001 - an object without a snapshot falls back to its attributes
        snapshot = None
    return snapshot if hasattr(snapshot, "get") else {}


def _badge_state(truth_obj: Any, verification: dict | None) -> tuple[str, str]:
    """(text, state) for the footer badge.  State is one of ok, fail, idle.

    The text is bound to ``truth_snapshot["verification_badge"]``.  A run that fails verification
    is never shown as verified.  A missing result, or one stamped for another run, is recomputed.
    """
    truth_snapshot = _truth_snapshot(truth_obj)
    current_hash = getattr(truth_obj, "truth_hash", None)
    if not (hasattr(verification, "get") and "verified" in verification
            and verification.get("truth_hash") in (None, "", current_hash)):
        try:
            from truth_object import verify_report_accuracy
            verification = verify_report_accuracy(truth_obj, None, None)
        except Exception:  # noqa: BLE001 - a check that cannot run is not a pass
            verification = {"verified": False}
    if not verification.get("verified"):
        return BADGE_FAILED, "fail"
    badge = truth_snapshot.get("verification_badge") or getattr(truth_obj, "verification_badge", None)
    text = _txt(badge, BADGE_VERIFIED)
    upper = text.upper()
    return text, "fail" if "FAIL" in upper else "idle" if "NOT RUN" in upper else "ok"


def _card_metrics(truth_obj: Any) -> list[tuple[str, str]]:
    valuation, route = _section(truth_obj, "valuation"), _section(truth_obj, "route")
    governance, sotp = _section(truth_obj, "governance"), getattr(truth_obj, "sotp", None)
    lender = str(route.get("route_id", "")) == "financial_services" or valuation.get("model_type") == "excess_return"

    if lender:
        rate_label = "COST OF EQUITY"
        rate = _num(valuation.get("cost_of_equity"))
        rate = rate if rate is not None else _num(valuation.get("wacc"))
        returns_label = "TERMINAL ROE"
    else:
        rate_label, rate, returns_label = "WACC", _num(valuation.get("wacc")), "TERMINAL ROIC"

    sotp_price = _num(sotp.get("sotp_value_per_share")) if hasattr(sotp, "get") else None
    implied = _num(valuation.get("reverse_dcf_implied_growth"))
    implied_roe = _num(valuation.get("reverse_dcf_implied_terminal_roe"))
    tv_share = _num(valuation.get("tv_share_pct"))
    if sotp_price is not None:
        third = ("SOTP / SHARE (INR)", _fmt_price(sotp_price))
    elif lender and implied_roe is not None:
        third = ("IMPLIED TERM. ROE", _fmt_rate(implied_roe))
    elif implied is not None:
        third = ("IMPLIED REV GROWTH", _fmt_rate(implied))
    elif lender:
        third = ("IMPLIED TERM. ROE", "n/a")
    elif tv_share is not None:
        third = ("TV SHARE OF EV", f"{tv_share:,.1f}%")
    else:
        third = ("IMPLIED GROWTH", "n/a")

    passed, total = _num(governance.get("passed")), _num(governance.get("total"))
    gov = f"{int(passed)} / {int(total)}" if passed is not None and total is not None else "n/a"
    return [(rate_label, _fmt_rate(rate, 2)), (returns_label, _fmt_rate(valuation.get("terminal_roic"))),
            third, ("GOVERNANCE PASSES", gov)]


@_render_guard
def render_valuation_card_png(truth_obj: TruthObject, *, verification: dict | None = None,
                              theme: str = "ib", dpi: int = 200) -> bytes:
    """A 16:9 shareable valuation card (1200 x 675 px at the default 200 dpi).

    ``verification`` is the dict returned by ``truth_object.verify_report_accuracy``.
    """
    key = str(theme or "ib").strip().lower()
    if key not in _CARD_THEMES:
        raise ValueError(f"theme must be 'ib' or 'research', got {theme!r}.")
    th = _CARD_THEMES[key]
    dpi = _clamp_dpi(dpi, 200)

    valuation, route = _section(truth_obj, "valuation"), _section(truth_obj, "route")
    meta, bridge = _section(truth_obj, "company_meta"), _section(truth_obj, "bridge")
    intrinsic = _num(valuation.get("intrinsic_price"))
    current = _num(bridge.get("current_price"))
    current = current if current is not None else _num(meta.get("current_price"))
    upside = _num(valuation.get("upside_to_market_pct"))
    if upside is None and intrinsic is not None and current:
        upside = 100.0 * (intrinsic / current - 1.0)

    if upside is None:
        upside_text, upside_color = "n/a", th["muted"]
    else:
        upside_text = f"{upside:+,.1f}%"
        upside_color = th["pos"] if upside >= 0 else th["neg"]
    confidence = _confidence_level(valuation)
    confidence_color = {"HIGH": th["pos"], "MEDIUM": th["warn"], "LOW": th["neg"]}.get(confidence, th["faint"])
    badge_text, badge_state = _badge_state(truth_obj, verification)
    badge_color = {"ok": th["pos"], "partial": th["warn"], "fail": th["neg"], "idle": th["faint"]}[badge_state]

    width, height, margin = 6.0, 3.375, 0.28
    inner = width - 2 * margin
    cv = None
    try:
        cv = _Canvas(width, height, dpi, th["bg"])
        ax = cv.ax
        ax.add_patch(Rectangle((0, height - 0.03), width, 0.03, facecolor=th["accent"], edgecolor="none"))

        # Top bar
        top_y = height - 0.27
        ax.add_patch(Rectangle((margin, top_y - 0.03), 0.06, 0.06, facecolor=th["accent"], edgecolor="none"))
        cv.flow([("MANTIS", 5.8, {"color": th["text"], "fontweight": "bold"}),
                 ("\u00b7", 5.8, {"color": th["faint"]}),
                 (_route_name(route), 5.4, {"color": th["muted"]})],
                top_y, margin + 0.11, "left", 3.2)
        cv.flow([(_txt(getattr(truth_obj, "valuation_date", ""), "n/a"), 5.4, {"color": th["muted"]}),
                 ("\u00b7", 5.8, {"color": th["faint"]}),
                 (_txt(getattr(truth_obj, "truth_hash", ""), "no hash"), 5.2,
                  {"color": th["text"], "fontfamily": "monospace"})],
                top_y, width - margin, "right", 2.0)
        cv.line(margin, 2.93, width - margin, 2.93, th["hair"])

        # Hero block, left column: identity and the two prices
        cv.fit(margin, 2.70, _txt(meta.get("name")) or _txt(meta.get("ticker"), "Company"), 3.5, 15,
               color=th["text"], fontweight="bold", fontfamily=th["display"])
        ident = [(_txt(meta.get("ticker"), "n/a"), 6.2, {"color": th["text"], "fontweight": "bold"})]
        if _txt(meta.get("sector")):
            ident += [("\u00b7", 6.2, {"color": th["faint"]}), (_txt(meta.get("sector")), 6.0, {"color": th["muted"]})]
        cv.flow(ident, 2.50, margin, "left", 3.5)

        cv.fit(margin, 2.22, "INTRINSIC VALUE / SHARE (INR)", 1.95, 4.9, color=th["muted"])
        cv.fit(margin, 1.93, _fmt_price(intrinsic), 1.95, 22, color=th["text"], fontweight="bold",
               fontfamily=th["display"])
        cv.fit(2.38, 2.22, "CURRENT PRICE (INR)", 1.4, 4.9, color=th["muted"])
        cv.fit(2.38, 1.93, _fmt_price(current), 1.4, 20, color=th["muted"], fontfamily=th["display"])

        # Hero block, right column: signed upside and confidence
        right = width - margin
        cv.put(right, 2.22, "UPSIDE / DOWNSIDE", 4.9, color=th["muted"], ha="right")
        cv.fit(right, 1.92, upside_text, 1.68, 27, color=upside_color, fontweight="bold",
               fontfamily=th["display"], ha="right")
        pill_left = cv.pill(right, 1.60, confidence, 5.6, confidence_color, th["surface"])
        cv.put(pill_left - 0.08, 1.60, "DCF CONFIDENCE", 4.9, color=th["muted"], ha="right")

        # Key metrics strip
        strip_y, strip_h = 0.66, 0.68
        ax.add_patch(FancyBboxPatch((margin, strip_y), inner, strip_h, boxstyle="round,pad=0,rounding_size=0.06",
                                    facecolor=th["surface"], edgecolor=th["hair"], linewidth=0.7))
        cell_w = inner / 4
        for i, (label, value) in enumerate(_card_metrics(truth_obj)):
            cx = margin + i * cell_w
            if i:
                cv.line(cx, strip_y + 0.12, cx, strip_y + strip_h - 0.12, th["hair"])
            cv.fit(cx + 0.14, strip_y + 0.50, label, cell_w - 0.24, 4.7, color=th["muted"])
            cv.fit(cx + 0.14, strip_y + 0.23, value, cell_w - 0.24, 12, color=th["text"], fontweight="bold")

        # Bottom bar
        cv.line(margin, 0.50, width - margin, 0.50, th["hair"])
        ax.add_patch(Rectangle((margin, 0.28 - 0.03), 0.06, 0.06, facecolor=badge_color, edgecolor="none"))
        cv.fit(margin + 0.13, 0.28, badge_text, 2.5, 5.2, color=badge_color, fontweight="bold")
        cv.fit(width - margin, 0.28, CREDIT_LINE, 2.55, 4.8, color=th["muted"], ha="right")
        return _save_png(cv.fig, dpi)
    finally:
        if cv is not None:
            plt.close(cv.fig)
