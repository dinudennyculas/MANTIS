"""MANTIS orchestration shell. Engineered by Dinu Denny Culas. Run: streamlit run app.py

Deterministic only. Uploaded PDFs live in this session's memory.
"""
from __future__ import annotations

import hashlib
import inspect
import io
import math
import re

import streamlit as st
from PIL import Image, ImageDraw

import ar_extractor
import damodaran_data as dd
import dcf_engine as eng
import excel_builder
import export_pack
import guide_page
import ib_view
import ingest
import pdf_tearsheet
import research_charts
import research_narrative
import research_pdf
import research_view
import sector_router
import truth_object
import ui_theme

def _icon() -> Image.Image:
    img = Image.new("RGB", (64, 64), "#09090B")
    ImageDraw.Draw(img).line([(14, 50), (14, 14), (32, 36), (50, 14), (50, 50)], fill="#EF4444", width=7)
    return img


st.set_page_config(page_title="MANTIS | Institutional Valuation Terminal", page_icon=_icon(),
                   layout="wide", initial_sidebar_state="collapsed")

ss = st.session_state
IB, RESEARCH, GUIDE = "ib", "research", "guide"
NAV = {IB: "IB Tool", RESEARCH: "Equity Research", GUIDE: "Valuation Guide"}
SAMPLE_TITLES = {"sample_conglomerate": "Conglomerate", "sample_bank": "Private Bank", "sample_cyclical": "Cyclical Metals"}
SAMPLE_NOTES = {"sample_conglomerate": "Several businesses, ready for sum of the parts",
                "sample_bank": "Excess Return valuation for lenders",
                "sample_cyclical": "Normalised cash flows across the cycle"}

for k, v in dict(ws=IB, depth="Professional", company=None, val=None, overrides={}, sotp_args=None, ar=None,
                 pending_ar=None, live_macro=None, narratives={}, exports={}, last_mode=IB, upload_hash="",
                 error="", home=False).items():
    ss.setdefault(k, v)
ss.ws = ss.ws or ss.last_mode  # a segmented control can be clicked off
ss.depth = ss.depth or "Professional"
for k in ("ws", "depth"):  # keep widget state alive on runs where the widget is not drawn
    ss[k] = ss[k]


def _wide(fn) -> dict:
    return {"width": "stretch"} if "width" in inspect.signature(fn).parameters else {"use_container_width": True}


def _safe(exc: Exception) -> str:
    return re.sub(r"\s+", " ", f"{type(exc).__name__}: {exc}")[:300]


def _finite(x):
    return float(x) if isinstance(x, (int, float)) and math.isfinite(x) else None


# ---------------------------------------------------------------- Valuation pipeline
def _baseline():
    """Deterministic assumptions and result (user overrides, no AI)."""
    a = eng.build_default_assumptions(ss.company, live_macro=ss.live_macro)
    if ss.overrides:
        a = eng.apply_user_overrides(a, **ss.overrides)
    return a, eng.run_dcf_valuation(ss.company, a, include_simulations=True)


def _sotp(company, result):
    if not ss.sotp_args:
        return None
    segments, stakes, discount = ss.sotp_args
    kw = dict(eng.sotp_bridge_inputs(result))
    kw.setdefault("shares_cr", company.diluted_shares_cr)
    params = inspect.signature(eng.compute_sotp_valuation).parameters
    # Never drop a user input silently: fail loudly if the engine has no parameter for it.
    for names, value in ((("listed_stakes", "stakes"), stakes), (("holdco_discount", "holding_company_discount"), discount)):
        if value:
            name = next((n for n in names if n in params), None)
            if name is None:
                raise ValueError(f"compute_sotp_valuation has no parameter for {names[-1]}")
            kw[name] = value
    return eng.compute_sotp_valuation(segments, **kw)


def _recompute_valuation() -> None:
    """Route, value, lock and verify once. Keeps the last good valuation if a change fails."""
    if ss.company is None:
        return
    try:
        assumptions, result = _baseline()
        company, audit = ss.company, None
        route = sector_router.route_company(company)
        sotp = _sotp(company, result)
        truth = truth_object.build_truth_object(company, assumptions, result, route, sotp_result=sotp, ar_extract=ss.ar)
        proj = None
        for attr in ib_view._PROJECTION_ATTRS:
            proj = ib_view._margin_frame(getattr(result, attr, None))
            if proj is not None:
                break
        hist = ib_view._margin_frame(getattr(company, "historical_df", None))
        ss.val = dict(company=company, assumptions=assumptions, result=result, truth=truth, sotp=sotp, audit=audit,
                      verification=truth_object.verify_report_accuracy(truth), proj_df=proj,
                      hist_df=None if hist is None else hist.tail(6).reset_index(drop=True))
        ss.exports, ss.error = {}, ""
    except Exception as exc:  # noqa: BLE001
        ss.error = f"Valuation could not be updated. {_safe(exc)}"


def _set_company(loader, label: str) -> None:
    try:
        with st.spinner(f"Valuing {label}"):
            company = loader()
            ss.update(company=company, val=None, overrides={}, sotp_args=None, ar=None, narratives={}, exports={}, error="",
                      home=False)
            _recompute_valuation()
            if ss.pending_ar:
                pending, ss.pending_ar = ss.pending_ar, None
                try:
                    ss.ar = ar_extractor.extract_ar_sections(pending[0], fiscal_year=pending[1])
                    _recompute_valuation()
                except Exception as exc:  # noqa: BLE001  (the company is still loaded)
                    ss.error = f"Annual report not scanned. {_safe(exc)}"
    except Exception as exc:  # noqa: BLE001
        ss.error = f"Could not load {label}. {_safe(exc)}"


def _load_sample(sample_id: str) -> None:
    _set_company(lambda: ingest.load_sample_company(sample_id), SAMPLE_TITLES.get(sample_id, sample_id))


# ---------------------------------------------------------------- Data sources
def _screener(prefix: str) -> None:
    ticker = st.text_input("NSE/BSE ticker", placeholder="ITC", key=f"{prefix}_tk").strip().upper()
    sectors = ["Auto-detect"] + list(dd.INDIA_SECTOR_BETAS)
    sector_choice = st.selectbox("Sector", sectors, index=0, key=f"{prefix}_sec")
    sector = None if sector_choice == "Auto-detect" else sector_choice
    upload = st.file_uploader("Screener.in export (.xlsx), recommended", type=["xlsx"], key=f"{prefix}_xl")
    if ticker:
        st.link_button(f"Open {ticker} on Screener.in", ingest.screener_consolidated_url(ticker))
    if upload:
        data = upload.getvalue()
        digest = hashlib.sha256(data + f"{ticker}|{sector}".encode()).hexdigest()
        if digest != ss.upload_hash:
            ss.upload_hash = digest

            def parse():
                buf = io.BytesIO(data)
                buf.name = upload.name
                return ingest.parse_screener_excel(buf, 10, ticker=ticker or None, sector=sector, beta=0.0,
                                                   company_name=None)
            _set_company(parse, upload.name)
            if ss.val:
                st.rerun()
    if st.button("Value from Yahoo Finance", key=f"{prefix}_yf", disabled=not ticker, **_wide(st.button)):
        yf_ticker = ticker if "." in ticker else f"{ticker}.NS"
        _set_company(lambda: ingest.fetch_from_yfinance(yf_ticker, 4), yf_ticker)
        if ss.val:
            st.rerun()


def _annual_report(prefix: str) -> None:
    pdf = st.file_uploader("Annual report (.pdf, optional, up to 25 MB)", type=["pdf"], key=f"{prefix}_ar")
    year = st.text_input("Fiscal year", "FY26", key=f"{prefix}_fy")
    ok = pdf is not None and pdf.size <= ar_extractor.MAX_PDF_BYTES
    if pdf and not ok:
        st.warning("This file is over 25 MB.")
    if prefix == "land":
        ss.pending_ar = (pdf.getvalue(), year) if ok else None
    elif ok and st.button("Scan report", key=f"{prefix}_scan", **_wide(st.button)):
        try:
            with st.spinner("Scanning pages"):
                ss.ar = ar_extractor.extract_ar_sections(pdf.getvalue(), fiscal_year=year)
                _recompute_valuation()
        except Exception as exc:  # noqa: BLE001
            st.error(_safe(exc))


def _nav_changed() -> None:
    st.query_params.clear()


def _home() -> None:
    ss.home = True
    ss.ws = ss.last_mode
    st.query_params.clear()


def _open_guide() -> None:
    ss.ws, ss.home = GUIDE, False


def _resume() -> None:
    ss.home = False


def _set_mode() -> None:
    ss.ws = ss.land_mode or ss.last_mode


def _load_and_go(sample_id: str) -> None:
    _load_sample(sample_id)


# ---------------------------------------------------------------- Routing and theme
if st.query_params.get("view") == "guide":
    ss.ws, ss.home = GUIDE, False
if ss.ws != GUIDE:
    ss.last_mode = ss.ws
mode = ss.last_mode
ui_theme.inject_theme(mode)
landing = ss.ws != GUIDE and (ss.val is None or ss.home)


# ---------------------------------------------------------------- Landing
def _landing() -> None:
    ss.land_mode = mode
    ticks = "".join(f'<i style="{y}:-10px;{x}:-10px">+</i>' for x in ("left", "right") for y in ("top", "bottom"))
    st.markdown('<style>[data-testid="stSidebar"],[data-testid="stExpandSidebarButton"]{display:none}</style>'
                '<div class="l-bar"><span class="l-mark">MANTIS</span>'
                '<span class="m-pill">100% DETERMINISTIC</span></div>'
                f'<div class="l-hero">{ticks}<div><h1>MANTIS</h1><h2>Precision Equity Valuation</h2>'
                '<p>DCF, sum of the parts and research notes for Indian equities, with every figure traceable.</p>'
                '<a class="l-cta" href="#dock" target="_self">Launch Terminal &gt;</a></div>'
                '<div class="l-tel"><div>28 Live Checks</div><div>Ind AS 116 Guard</div>'
                '<div>Zero-AI Auditable</div></div></div><div id="dock" style="height:32px"></div>',
                unsafe_allow_html=True)
    if ss.error:
        st.error(ss.error)
    with st.container(border=True):
        st.segmented_control("Mode", [IB, RESEARCH], format_func=NAV.get, key="land_mode", on_change=_set_mode)
        left, right = st.columns(2, gap="large")
        with right:
            _annual_report("land")
        with left:
            _screener("land")
    for col, sid in zip(st.columns(3), SAMPLE_TITLES):
        with col, st.container(border=True):
            st.subheader(SAMPLE_TITLES[sid])
            st.caption(SAMPLE_NOTES[sid])
            st.button("Open sample", key=f"hero_{sid}", on_click=_load_and_go, args=(sid,), type="primary")
    a, b, _ = st.columns([1, 1, 3])
    a.button("Valuation Guide", on_click=_open_guide)
    if ss.val:
        b.button(f"Back to {ss.val['company'].ticker}", on_click=_resume)


if landing:
    _landing()
    st.stop()


# ---------------------------------------------------------------- Top bar
with st.container(key="topbar"):
    left, centre, right = st.columns([2.2, 4.8, 1.8], vertical_alignment="center")
    with left, st.container(key="brand"):
        st.button("MANTIS", on_click=_home, key="logo")
        if ss.val:
            st.markdown(f'<span class="m-pill">{ui_theme._e(ss.val["company"].ticker)}</span>', unsafe_allow_html=True)
    centre.segmented_control("Workspace", [IB, RESEARCH, GUIDE], format_func=NAV.get, key="ws",
                             on_change=_nav_changed, label_visibility="collapsed")
    right.segmented_control("Depth", ["Student", "Professional"], key="depth", label_visibility="collapsed",
                            format_func=lambda x: "Pro" if x == "Professional" else x)


# ---------------------------------------------------------------- Sidebar
def _apply_overrides(overrides: dict) -> None:
    previous = dict(ss.overrides)
    ss.overrides = {**previous, **overrides}
    _recompute_valuation()
    if ss.error:
        ss.overrides = previous
    st.rerun()


with st.sidebar:
    with st.expander("Switch company"):
        _screener("side")
        for sid in ingest.SAMPLE_COMPANIES:
            st.button(SAMPLE_TITLES.get(sid, sid), key=f"side_{sid}", on_click=_load_sample, args=(sid,),
                      **_wide(st.button))
    with st.expander("Annual report scanner"):
        _annual_report("side")
    if st.button("Sync Live Macro (FRED & Damodaran)", **_wide(st.button)):
        try:
            with st.spinner("Syncing macro data"):
                ss.live_macro = dd.sync_live_macro_and_damodaran()
            _recompute_valuation()
        except Exception as exc:  # noqa: BLE001
            st.warning(f"Sync failed, pinned values stay active. {_safe(exc)}")
    live = ss.live_macro
    if live and live.get("live_ok"):
        st.caption(f"Live G-Sec {live['india_10y_gsec']:.2%}, observed {live.get('gsec_obs_date')}")
    else:
        st.caption(f"Pinned G-Sec {dd.DEFAULT_INDIA_10Y_GSEC:.2%}")
    if ss.val:
        v = ss.val
        ib_view.render_customize_drawer(v["company"], v["assumptions"], v["result"], v["truth"], ss.depth.lower(),
                                        _apply_overrides)

if ss.ws == GUIDE:
    focus_var, focus_section = guide_page.focus_from_query_params()
    guide_page.render_guide_page(mode=mode, focus_var=focus_var, focus_section=focus_section)
    st.stop()
if ss.error:
    st.error(ss.error)


# ---------------------------------------------------------------- Exports
def _builders(theme: str, narrative=None) -> dict:
    v = ss.val
    truth, ver = v["truth"], v["verification"]
    return {
        "excel": lambda: excel_builder.build_dcf_excel(v["result"], None, v["audit"], truth_obj=truth,
                                                       verification=ver, sotp_result=v["sotp"]),
        "tearsheet": lambda: pdf_tearsheet.build_ic_tearsheet_pdf(v["result"], v["audit"], truth_obj=truth,
                                                                  verification=ver),
        "card": lambda: research_charts.render_valuation_card_png(truth, verification=ver, theme=theme),
        "zip": lambda: export_pack.build_ic_pack_zip(
            v["company"], v["assumptions"], v["result"], truth, narrative=narrative, hist_df=v["hist_df"],
            proj_df=v["proj_df"], ai_audit_log=v["audit"], sotp_result=v["sotp"], card_theme=theme, verification=ver),
    }


# ---------------------------------------------------------------- IB workspace
def _run_sotp(segments: list, stakes: list, discount: float) -> None:
    previous = ss.sotp_args
    clean = [{("name" if k == "segment" else k): x for k, x in s.items()} for s in segments]
    ss.sotp_args = (clean, stakes, discount)
    _recompute_valuation()
    if ss.error:
        ss.sotp_args = previous
    st.rerun()


depth = ss.depth.lower()
v = ss.val
if mode == "ib":
    b = _builders("ib")
    ib_view.render_ib_view(
        v["company"], v["assumptions"], v["result"], v["truth"], depth_mode=depth, verification=v["verification"],
        on_run_sotp=_run_sotp,
        on_build_excel=b["excel"], on_build_tearsheet=b["tearsheet"], on_build_card_png=b["card"],
        on_build_ic_zip=b["zip"])
    st.stop()


# ---------------------------------------------------------------- Research workspace
truth = v["truth"]
uid = truth.truth_hash
nkey = f"{uid}_{depth}_{id(ss.ar) if ss.ar else 0}"
refresh = st.button("Refresh research memo")
if refresh or nkey not in ss.narratives:
    try:
        with st.spinner("Writing the deterministic memo"):
            ss.narratives[nkey] = research_narrative.generate_research_narrative(
                truth, ar_extract=ss.ar, depth_mode=depth)
        ss.exports = {}
    except Exception as exc:  # noqa: BLE001
        ss.narratives[nkey] = None
        st.warning(f"Showing the built-in note. {_safe(exc)}")

narrative = ss.narratives.get(nkey)
research_view.render_research_view(truth, narrative=narrative, apply_theme=False, ar_extract=ss.ar)

st.subheader("Export Studio")
verified = bool(v["verification"].get("verified"))
if not verified:
    st.caption("Exports are locked until verification passes.")
b = _builders("research", narrative)
stem = re.sub(r"[^A-Za-z0-9]+", "_", str(v["company"].ticker))
items = [
    ("pdf", "6-Page Research Report (PDF)", f"MANTIS_{stem}_research.pdf", "application/pdf",
     lambda: research_pdf.build_research_report_pdf(truth, narrative, verification=v["verification"],
                                                    hist_df=v["hist_df"], proj_df=v["proj_df"])),
    ("md", "Research Memo (.md)", f"MANTIS_{stem}_memo.md", "text/markdown",
     lambda: research_pdf.build_research_report_md(truth, narrative, verification=v["verification"]).encode()),
    ("card", "Valuation Card (PNG)", f"MANTIS_{stem}_card.png", "image/png", b["card"]),
    ("zip", "Full Institutional IC Pack (.zip)", export_pack.pack_filename(truth), "application/zip", b["zip"]),
]
with st.container(border=True):
    st.caption(v["verification"].get("badge", ""))
    for kind, label, filename, mime, build in items:
        name, action = st.columns([3, 2], vertical_alignment="center")
        name.markdown(f"**{label}**")
        with action:
            key = f"{nkey}_{kind}"
            if key not in ss.exports and st.button("Prepare", key=f"prep_{key}", disabled=not verified,
                                                   **_wide(st.button)):
                try:
                    with st.spinner("Building"):
                        ss.exports[key] = build()
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    st.error(_safe(exc))
            if key in ss.exports:
                st.download_button("Download", ss.exports[key], filename, mime, key=f"dl_{key}",
                                   **_wide(st.download_button))
