"""
test_mantis.py
==============
Engineered by Dinu Denny Culas  |  MANTIS v4.0 end-to-end verification suite.

Runs 100% offline inside the project directory (a socket guard records and blocks every network attempt,
and the suite fails at teardown if one was made).  Runnable both ways:

    python test_mantis.py
    pytest -q test_mantis.py

Ten test groups, one ``unittest.TestCase`` method each:

     1. test_macro_defaults                 macro constants, offline guard, UI theme / guide contract
     2. test_ar_extractor                   in-memory PDF slicer, citation IDs, size and empty-input security
     3. test_ingest_leases_and_samples      3 samples, lease non-double-count identity, Screener URL
     4. test_sector_router                  5-route router, financial_services disables EV/EBITDA and FCFF
     5. test_dcf_engine_v4                  pinned-date determinism, TTM shock, interim roll-forward, shares, SOTP
     6. test_truth_object_suite             hash, verification gate, triangulation, snapshot diff reconciliation
     7. test_ai_gatekeeper                  idempotent lineage tag, anti-slop validator (citation, number, cliche)
     8. test_research_narrative_offline     deterministic fallback narrative, zero rejected claims
     9. test_pdf_outputs                    IC tear sheet, research PDF (SOTP and lender), research memo
    10. test_excel_and_ic_pack              full IC pack ZIP, workbook SOTP sheet and truth hash

Adapter notes
-------------
Interfaces of ``truth_object.py`` and ``ai_analyst.py`` are asserted exactly.  For the other modules the suite
relies on the verified contracts in the project brief.  Where a signature or a result shape is not pinned by those
contracts, the assumption lives in ONE small helper near the top of this file (``_call``, ``_build_sotp``,
``_sotp_line_items``, ``_route_view``, ``_narrative_sections``), so a different shape is a one-function change.
"""

from __future__ import annotations

import copy
import dataclasses
import importlib
import inspect
import io
import json
import math
import os
import re
import socket
import sys
import unittest
import zipfile
from collections.abc import Mapping
from datetime import date
from unittest import mock

os.environ.setdefault("MPLBACKEND", "Agg")                      # headless charts, no display needed
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # project modules sit next to this file

VALUATION_DATE = "2026-12-14"
SAMPLE_IDS = ("sample_conglomerate", "sample_bank", "sample_cyclical")
EXPECTED_ROUTE = {
    "sample_conglomerate": "conglomerate",
    "sample_bank": "financial_services",
    "sample_cyclical": "cyclical",
}
ALL_ROUTE_IDS = {"core_corporate", "financial_services", "conglomerate", "cyclical", "high_growth_pre_profit"}
PNG_MAGIC = b"\x89PNG\r\n\x1a\n"


# --------------------------------------------------------------------------- #
# Offline guard: every network attempt is recorded and blocked
# --------------------------------------------------------------------------- #
_NETWORK_ATTEMPTS: list[str] = []
_PATCHES: list = []


def _blocked(label: str):
    def _raise(*_args, **_kwargs):
        _NETWORK_ATTEMPTS.append(label)
        raise OSError(f"MANTIS tests are offline: blocked {label}")
    return _raise


def setUpModule() -> None:
    for target, name in ((socket.socket, "connect"), (socket.socket, "connect_ex"),
                         (socket, "create_connection"), (socket, "getaddrinfo")):
        patcher = mock.patch.object(target, name, _blocked(name))
        patcher.start()
        _PATCHES.append(patcher)


def tearDownModule() -> None:
    while _PATCHES:
        _PATCHES.pop().stop()
    if _NETWORK_ATTEMPTS:
        raise AssertionError(f"Network access was attempted during the suite: {_NETWORK_ATTEMPTS}")


# --------------------------------------------------------------------------- #
# Lazy module access: a broken module fails only the group that needs it
# --------------------------------------------------------------------------- #
class _Modules:
    def __getattr__(self, name: str):
        module = importlib.import_module(name)
        setattr(self, name, module)
        return module


M = _Modules()


# --------------------------------------------------------------------------- #
# Generic helpers
# --------------------------------------------------------------------------- #
_ALIASES: dict[str, tuple[str, ...]] = {
    "truth_obj": ("truth_obj", "truth_object", "truth", "t", "tobj"),
    "narrative": ("narrative", "research_narrative", "narr", "n", "memo"),
    "result": ("result", "dcf_result", "res", "dcf"),
    "verification": ("verification", "verify", "verified", "accuracy", "verification_result"),
    "sotp_result": ("sotp_result", "sotp", "sotp_summary", "sotp_valuation"),
    "ai_audit_log": ("ai_audit_log", "ai_log", "audit_log", "overlay", "ai_overlay"),
    "company": ("company", "co"),
    "assumptions": ("assumptions", "assump"),
    "ar_extract": ("ar_extract", "ar"),
    "snapshot": ("snapshot", "truth_snapshot", "snapshot_json", "truth_snapshot_json"),
    "validated_claims": ("validated_claims",),
    "rejected_claims": ("rejected_claims",),
    "valuation_date": ("valuation_date",),
}
_ALIAS_LOOKUP = {alias: key for key, aliases in _ALIASES.items() for alias in aliases}


def _call(fn, **values):
    """Call ``fn`` mapping canonical test values onto its parameter names (keyword, or positional-only).

    Unknown required parameters fail loudly with the signature, so the one alias table above is the only
    thing to extend if a builder names an argument differently."""
    sig = inspect.signature(fn)
    args: list = []
    kwargs: dict = {}
    for name, param in sig.parameters.items():
        if param.kind in (param.VAR_POSITIONAL, param.VAR_KEYWORD):
            continue
        key = _ALIAS_LOOKUP.get(name.lower())
        if key in values:
            if param.kind is param.POSITIONAL_ONLY:
                args.append(values[key])
            else:
                kwargs[name] = values[key]
        elif param.default is param.empty:
            raise AssertionError(f"{fn.__module__}.{fn.__name__}{sig}: required parameter {name!r} has no test "
                                 "value; extend _ALIASES in test_mantis.py.")
    return fn(*args, **kwargs)


def _as_bytes(obj) -> bytes:
    if isinstance(obj, (bytes, bytearray, memoryview)):
        return bytes(obj)
    if hasattr(obj, "getvalue"):
        return bytes(obj.getvalue())
    if isinstance(obj, str):
        return obj.encode("utf-8")
    raise AssertionError(f"Expected bytes or a buffer, got {type(obj).__name__}.")


def _as_text(obj) -> str:
    return _as_bytes(obj).decode("utf-8")


def _fitz():
    for name in ("pymupdf", "fitz"):
        try:
            module = importlib.import_module(name)
        except ImportError:
            continue
        if hasattr(module, "open"):
            return module
    return None


def _make_pdf(pages: list[str]) -> bytes:
    """A small multi-page PDF built in memory with PyMuPDF, falling back to reportlab."""
    fitz = _fitz()
    if fitz is not None:
        doc = fitz.open()
        for text in pages:
            page = doc.new_page()
            for row, line in enumerate(text.split("\n")):
                page.insert_text((50, 72 + 16 * row), line, fontsize=11)
        data = doc.tobytes()
        doc.close()
        return data
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfgen import canvas
    except ImportError as exc:
        raise unittest.SkipTest("Neither pymupdf nor reportlab is installed.") from exc
    buffer = io.BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=A4)
    for text in pages:
        for row, line in enumerate(text.split("\n")):
            pdf.drawString(50, 780 - 16 * row, line)
        pdf.showPage()
    pdf.save()
    return buffer.getvalue()


def _pdf_page_count(data: bytes) -> int:
    try:
        from pypdf import PdfReader
        return len(PdfReader(io.BytesIO(data)).pages)
    except Exception:  # noqa: BLE001 - library missing or unreadable, try the next method
        pass
    fitz = _fitz()
    if fitz is not None:
        try:
            with fitz.open(stream=data, filetype="pdf") as doc:
                return int(doc.page_count)
        except Exception:  # noqa: BLE001
            pass
    return len(re.findall(rb"/Type\s*/Page(?![A-Za-z])", data))


def _same(a, b) -> bool:
    if a is None or b is None:
        return a is b
    if isinstance(a, float) and isinstance(b, float) and math.isnan(a) and math.isnan(b):
        return True
    return a == b


def _fy_end(label: str) -> date:
    """Indian fiscal year end, e.g. ``FY26`` -> 2026-03-31."""
    digits = re.sub(r"\D", "", str(label))
    year = int(digits[-2:]) + 2000 if len(digits) <= 2 else int(digits[:4])
    return date(year, 3, 31)


def _sample_ids() -> set[str]:
    raw = M.ingest.SAMPLE_COMPANIES
    if isinstance(raw, Mapping):
        return {str(k) for k in raw}
    ids: set[str] = set()
    for item in raw:
        ids.add(str(item.get("id") or item.get("sample_id")) if isinstance(item, Mapping) else str(item))
    return ids


# --------------------------------------------------------------------------- #
# Cached fixtures (every build is offline, deterministic and pinned to the macro date)
# --------------------------------------------------------------------------- #
_CACHE: dict = {}


def _cached(key, factory):
    if key not in _CACHE:
        _CACHE[key] = factory()
    return _CACHE[key]


def _with(obj, **changes):
    """``dataclasses.replace`` with a copy-and-set fallback for non-dataclass assumption objects."""
    if dataclasses.is_dataclass(obj) and not isinstance(obj, type):
        return dataclasses.replace(obj, **changes)
    clone = copy.deepcopy(obj)
    for key, value in changes.items():
        setattr(clone, key, value)
    return clone


def _fresh_run(sample_id: str, **assumption_changes):
    """Load the sample, build default assumptions and run the engine; returns (company, assumptions, result)."""
    company = M.ingest.load_sample_company(sample_id)
    assumptions = M.dcf_engine.build_default_assumptions(company, valuation_date=VALUATION_DATE)
    if assumption_changes:
        assumptions = _with(assumptions, **assumption_changes)
    result = M.dcf_engine.run_dcf_valuation(company, assumptions, valuation_date=VALUATION_DATE)
    return company, assumptions, result


def _run(sample_id: str):
    return _cached(("run", sample_id), lambda: _fresh_run(sample_id))


def _segments_for(company) -> list[dict]:
    """Three Ind AS 108 style segment rows (the dict shape of ``ai_analyst.segments_for_sotp``) sized from the
    latest fiscal year of the company so the numbers stay realistic."""
    df = company.historical_df
    revenue = float(df["revenue"].iloc[-1])
    ebitda = float(df["ebitda"].iloc[-1]) if "ebitda" in df.columns else float(df["ebit"].iloc[-1])
    rows = []
    for name, share in (("Retail", 0.5), ("Digital Services", 0.3), ("Energy and Materials", 0.2)):
        rows.append({"name": name, "segment": name, "multiple": 12.0, "revenue_cr": revenue * share, "ebit_cr": None,
                     "ebitda_cr": ebitda * share, "page_id": "", "citation_check": "UNVERIFIED"})
    return rows


def _associate_row() -> dict:
    """A listed associate stake.  Several common key spellings are supplied so the row survives either naming."""
    return {"name": "Listed Associate Ltd", "stake_pct": 40.0, "is_listed": True,
            "market_cap_cr": 5000.0, "market_value_cr": 5000.0, "page_id": "", "citation_check": "UNVERIFIED"}


def _build_sotp(company, result, route, *, with_associate=True, holdco_discount="default") -> dict:
    """Run ``compute_sotp_valuation`` for a conglomerate.

    Bridge inputs come from ``sotp_bridge_inputs(result)``.  The associate list and HoldCo discount parameters are
    located by name in the real signature, so only this helper knows the keyword spelling."""
    eng = M.dcf_engine
    sig = inspect.signature(eng.compute_sotp_valuation)
    names = list(sig.parameters)
    inputs = eng.sotp_bridge_inputs(result)
    if not isinstance(inputs, Mapping):
        raise AssertionError("sotp_bridge_inputs(result) must return a mapping of keyword inputs.")
    accepts_any = any(p.kind is p.VAR_KEYWORD for p in sig.parameters.values())
    kwargs = {k: v for k, v in inputs.items() if k in names or accepts_any}
    if "shares_cr" not in kwargs:
        kwargs["shares_cr"] = result.share_bridge["fully_diluted_shares_cr"]

    assoc_param = next((n for n in names if "associate" in n.lower() or "stake" in n.lower()), None)
    if assoc_param is None:
        raise AssertionError(f"compute_sotp_valuation{sig} has no associate / stake parameter to exercise.")
    if with_associate:
        _a = dict(_associate_row())
        _a.setdefault('name', _a.get('entity') or _a.get('associate') or 'Listed Associate')
        _a.setdefault('associate_mcap_cr', _a.get('market_cap_cr') or _a.get('mcap_cr') or 15000.0)
        _a.setdefault('stake_pct', _a.get('stake') or 0.25)
        kwargs[assoc_param] = [_a]
    else:
        kwargs[assoc_param] = []

    discount_param = next((n for n in names if "holdco" in n.lower()), None)
    if discount_param is not None and holdco_discount is not None:
        value = route.holdco_discount_default if holdco_discount == "default" else holdco_discount
        kwargs[discount_param] = value * 100.0 if "pct" in discount_param.lower() else value
    return eng.compute_sotp_valuation(_segments_for(company), **kwargs)


def _sotp_line_items(sotp: Mapping) -> list[float]:
    """Signed values of the SOTP line items (segments, stakes, discount, bridge), excluding any total row."""
    value_keys = ("value_cr", "equity_value_cr", "contribution_cr", "amount_cr", "ev_cr", "net_value_cr")
    label_keys = ("label", "name", "item", "segment", "line")
    list_keys = ("line_items", "items", "components", "bridge_items", "bridge", "rows", "lines")
    candidates = [sotp.get(k) for k in list_keys if isinstance(sotp.get(k), list)]
    candidates += [v for v in sotp.values() if isinstance(v, list) and v and all(isinstance(i, Mapping) for i in v)]
    for items in candidates:
        values: list[float] = []
        for item in items:
            if not isinstance(item, Mapping):
                break
            label = " ".join(str(item.get(k, "")) for k in label_keys).lower()
            if "total" in label or "equity value" in label or "per share" in label:
                continue
            key = next((k for k in value_keys if isinstance(item.get(k), (int, float))), None)
            if key is None:
                break
            values.append(float(item[key]) * float(item.get("sign", 1)))
        else:
            if len(values) >= 2:
                return values
    raise AssertionError("No SOTP line items found; adapt _sotp_line_items() to the real result shape. "
                         f"Result keys: {sorted(map(str, sotp))}")


def _truth(sample_id: str, *, sotp: bool = False, ar_extract: dict | None = None):
    """Build the TruthObject of a sample (cached); ``sotp=True`` attaches a real SOTP result (conglomerate only)."""
    def factory():
        company, assumptions, result = _run(sample_id)
        sotp_result = None
        if sotp:
            sotp_result = _build_sotp(company, result, M.sector_router.route_company(company))
        return M.truth_object.build_truth_object(company, assumptions, result,
                                                 sotp_result=sotp_result, ar_extract=ar_extract)
    return _cached(("truth", sample_id, sotp, id(ar_extract) if ar_extract else None), factory)


_AR_PAGES = [
    "MANAGEMENT DISCUSSION AND ANALYSIS\nSegment information as per Ind AS 108\n"
    "Revenue from operations 4,321 crore\nQAMARKERPAGEONE\nContingent liabilities and commitments",
    "NOTES TO THE FINANCIAL STATEMENTS\nRelated party transactions as per Ind AS 24\n"
    "Borrowings and lease liabilities\nQAMARKERPAGETWO",
    "INDEPENDENT AUDITOR REPORT\nKey Audit Matters and CARO 2020\nContingent liabilities\nQAMARKERPAGETHREE",
    "SEGMENT RESULTS\nQuarterly results and concall highlights\nQAMARKERPAGEFOUR",
]


def _ar_extract() -> dict | None:
    def factory():
        try:
            pdf = _make_pdf(_AR_PAGES)
        except unittest.SkipTest:
            return None
        return M.ar_extractor.extract_ar_sections(pdf, fiscal_year="FY26", max_pages_per_section=8)
    return _cached("ar_extract", factory)


# --------------------------------------------------------------------------- #
# The suite
# --------------------------------------------------------------------------- #
class TestMantisV4(unittest.TestCase):
    maxDiff = None

    # ------------------------------------------------------------------ 1 --
    def test_macro_defaults(self):
        dd = M.damodaran_data
        self.assertEqual(dd.MANTIS_VERSION, "4.0")
        self.assertEqual(dd.DEFAULT_INDIA_10Y_GSEC, 0.0722)
        self.assertEqual(dd.MACRO_DATA_AS_OF, date(2026, 12, 14))
        self.assertIn(M.truth_object.MANTIS_VERSION, ("MANTIS", "4.0"))

        # Offline guard: a connection attempt is refused and recorded (and removed so teardown stays clean)
        before = len(_NETWORK_ATTEMPTS)
        with self.assertRaises(OSError):
            socket.create_connection(("example.com", 80), timeout=1)
        self.assertGreater(len(_NETWORK_ATTEMPTS), before)
        del _NETWORK_ATTEMPTS[before:]

        # UI theme and guide contract (pure constants, no rendering)
        theme, guide = M.ui_theme, M.guide_page
        self.assertIn(theme.VERSION, ("", "v4.0", "v4.1"))
        self.assertTrue(len(theme.PALETTES) > 0, "PALETTES must not be empty.")
        variables = guide.GUIDE_VARIABLES
        self.assertTrue(len(variables) > 0, "GUIDE_VARIABLES must not be empty.")
        first = next(iter(variables))                      # a key for a mapping, an entry for a list
        if isinstance(first, Mapping):
            first = first.get("var_id") or first.get("id") or next(iter(first.values()))
        self.assertTrue(guide.driver_help(str(first)), f"driver_help({first!r}) returned nothing.")

    # ------------------------------------------------------------------ 2 --
    def test_ar_extractor(self):
        ex = M.ar_extractor
        self.assertGreaterEqual(ex.MAX_PDF_BYTES, 25_000_000)
        self.assertLessEqual(ex.MAX_PDF_BYTES, 25 * 1024 * 1024)

        pdf = _make_pdf(_AR_PAGES)
        self.assertTrue(pdf.startswith(b"%PDF"))
        ar = ex.extract_ar_sections(pdf, fiscal_year="FY26", max_pages_per_section=8)
        self.assertIsInstance(ar, Mapping)
        self.assertIn("page_index", ar)
        self.assertIn("AR_FY26_p1", ar["page_index"])

        text = ex.lookup_page_text(ar, "AR_FY26_p1")
        self.assertIsInstance(text, str)
        self.assertIn("qamarkerpageone", text.lower())

        llm_text = ex.format_sections_for_llm(ar, max_chars=20_000)
        self.assertIsInstance(llm_text, str)
        self.assertIn("AR_FY26_p1", llm_text)

        other = ex.extract_ar_sections(pdf, fiscal_year="FY25")
        self.assertIn("AR_FY25_p1", other["page_index"])
        self.assertNotIn("AR_FY26_p1", other["page_index"])

        with self.subTest("empty input"):
            with self.assertRaises(ValueError):
                ex.extract_ar_sections(b"")
        with self.subTest("oversized input"):
            oversized = b"%PDF-1.4\n" + b"0" * (ex.MAX_PDF_BYTES + 1)
            with self.assertRaises(ValueError):
                ex.extract_ar_sections(oversized)

    # ------------------------------------------------------------------ 3 --
    def test_ingest_leases_and_samples(self):
        ingest = M.ingest
        self.assertTrue(set(SAMPLE_IDS) <= _sample_ids())
        for sample_id in SAMPLE_IDS:
            with self.subTest(sample=sample_id):
                company = ingest.load_sample_company(sample_id)
                self.assertEqual(company.data_source, "MANTIS Sample")
                self.assertTrue(str(company.ticker).strip())
                self.assertGreater(company.current_price, 0.0)
                self.assertGreater(company.diluted_shares_cr, 0.0)
                self.assertGreaterEqual(len(company.historical_df), 3)
                self.assertIn("revenue", company.historical_df.columns)
                vbs = company.valuation_balance_sheet()
                keys = ("total_debt_cr", "lease_liabilities_cr", "total_borrowings_incl_leases_cr")
                if sample_id == "sample_conglomerate" or all(k in vbs for k in keys):
                    for key in keys:
                        self.assertIn(key, vbs)
                    self.assertGreaterEqual(vbs["total_debt_cr"], 0.0)
                    self.assertGreaterEqual(vbs["lease_liabilities_cr"], 0.0)
                    self.assertAlmostEqual(vbs["total_debt_cr"] + vbs["lease_liabilities_cr"],
                                           vbs["total_borrowings_incl_leases_cr"], places=6)

        url = ingest.screener_consolidated_url("RELIANCE.NS")
        self.assertIsInstance(url, str)
        self.assertTrue(url.startswith("https://"))
        self.assertIn("screener.in/company/RELIANCE", url)
        self.assertIn("consolidated", url)
        self.assertNotIn(".NS", url)
        self.assertNotIn(" ", url)

    # ------------------------------------------------------------------ 4 --
    def test_sector_router(self):
        router = M.sector_router
        self.assertEqual(set(router.ROUTE_IDS), ALL_ROUTE_IDS)
        self.assertEqual(len(set(router.ROUTE_IDS)), 5)

        routes = {}
        for sample_id, expected in EXPECTED_ROUTE.items():
            with self.subTest(sample=sample_id):
                route = router.route_company(M.ingest.load_sample_company(sample_id))
                routes[sample_id] = route
                self.assertEqual(route.route_id, expected)
                self.assertIn(route.route_id, router.ROUTE_IDS)
                self.assertEqual(router.route_summary_dict(route)["route_id"], expected)

        conglomerate = routes["sample_conglomerate"]
        self.assertTrue(conglomerate.sotp_recommended)
        self.assertGreater(conglomerate.holdco_discount_default, 0.0)
        self.assertLess(conglomerate.holdco_discount_default, 0.6)

        # financial_services: EV/EBITDA and FCFF are disabled.  The route must never say they are enabled ...
        view = _route_view(router, routes["sample_bank"])
        for token in ("EV/EBITDA", "FCFF"):
            self.assertFalse(_explicitly_enabled(view, token),
                             f"financial_services route states that {token} is enabled: {view}")
        # ... and the engine behaviour proves they are off: excess return model, no enterprise value, no FCFF PV.
        _, _, bank = _run("sample_bank")
        self.assertEqual(bank.model_type, "excess_return")
        bank_truth = _truth("sample_bank")
        self.assertIsNone(bank_truth.valuation["enterprise_value_cr"])
        self.assertIsNone(bank_truth.bridge["operating_ev_cr"])
        self.assertIsNone(bank_truth.valuation["pv_fcff_cr"])
        self.assertIsNone(bank_truth.valuation["tv_share_pct"])
        self.assertFalse(bank_truth.forensics["applicable"])
        # The non-lender routes keep an enterprise value
        for sample_id in ("sample_conglomerate", "sample_cyclical"):
            self.assertIsNotNone(_truth(sample_id).valuation["enterprise_value_cr"])

    # ------------------------------------------------------------------ 5 --
    def test_dcf_engine_v4(self):
        eng = M.dcf_engine

        for sample_id in SAMPLE_IDS:
            with self.subTest(sample=sample_id, check="determinism and share bridge"):
                _, _, first = _fresh_run(sample_id)
                _, _, second = _fresh_run(sample_id)
                self.assertEqual(str(first.valuation_date_used)[:10], VALUATION_DATE)
                for getter in (lambda r: r.equity_bridge["intrinsic_price"],
                               lambda r: r.equity_bridge["equity_value"],
                               lambda r: r.wacc_breakdown["wacc"],
                               lambda r: r.forward_target_price_12m,
                               lambda r: r.probability_weighted_price):
                    self.assertTrue(_same(getter(first), getter(second)))
                self.assertGreater(first.equity_bridge["intrinsic_price"], 0.0)

                # assumptions=None must equal the explicit default assumptions
                company = M.ingest.load_sample_company(sample_id)
                implicit = eng.run_dcf_valuation(company, valuation_date=VALUATION_DATE)
                self.assertEqual(implicit.equity_bridge["intrinsic_price"], first.equity_bridge["intrinsic_price"])

                sb = first.share_bridge
                self.assertGreaterEqual(sb["fully_diluted_shares_cr"], sb["basic_shares_cr"])
                parts = sum(sb.get(k) or 0.0 for k in ("basic_shares_cr", "esop_tsm_net_shares_cr",
                                                       "warrants_convertibles_cr"))
                self.assertAlmostEqual(parts, sb["fully_diluted_shares_cr"], places=6)
                per_share = first.equity_bridge["equity_value"] / sb["fully_diluted_shares_cr"]
                price = first.equity_bridge["intrinsic_price"]
                self.assertAlmostEqual(per_share, price, delta=max(0.01, 1e-6 * abs(price)))

                if first.model_type != "excess_return":
                    br = first.equity_bridge
                    self.assertAlmostEqual(br["pv_explicit_fcff"] + br["pv_terminal_value"],
                                           br["enterprise_value"], delta=1.0)

        with self.subTest(check="TTM shock and interim roll-forward on the conglomerate"):
            company, _, res = _run("sample_conglomerate")
            self.assertTrue(res.ttm_shock_auto_triggered)
            self.assertGreater(abs(res.ttm_shock_bps), 200.0)
            self.assertTrue(res.assumptions.use_ttm_anchor)
            for sample_id in SAMPLE_IDS:
                other = _run(sample_id)[2]
                if other.ttm_shock_auto_triggered:
                    self.assertGreater(abs(other.ttm_shock_bps), 200.0)

            self.assertTrue(res.roll_forward_anchor_date)
            anchor = date.fromisoformat(str(res.roll_forward_anchor_date)[:10])
            valuation_date = date.fromisoformat(VALUATION_DATE)
            fy_end = _fy_end(company.historical_years[-1])
            self.assertGreater(anchor, fy_end, "The interim balance sheet must be later than the fiscal year end.")
            self.assertLessEqual(anchor, valuation_date)
            interim = getattr(company, "interim_bs_date", None)
            if interim:
                self.assertEqual(str(interim)[:10], anchor.isoformat())
            self.assertIn("interim", str(res.roll_forward_basis).lower())
            years = float(res.equity_bridge["accretion_years"])
            self.assertAlmostEqual(years, (valuation_date - anchor).days / 365.25, delta=0.05)
            # Months already inside the interim balance sheet must not be accreted again from the year end
            self.assertLess(years, (valuation_date - fy_end).days / 365.25 - 0.01)

            # No lease double count: debt and leases together never exceed the valuation balance sheet total
            vbs = res.valuation_balance_sheet
            borrowed = res.equity_bridge["less_total_debt"] + res.equity_bridge["less_lease_liabilities"]
            self.assertLessEqual(borrowed, vbs["total_borrowings_incl_leases_cr"]
                                 + 1e-6 * max(1.0, abs(borrowed)))

        with self.subTest(check="SOTP with a listed associate and a HoldCo discount"):
            company, _, res = _run("sample_conglomerate")
            route = M.sector_router.route_company(company)
            sotp = _build_sotp(company, res, route)
            self.assertIsInstance(sotp, Mapping)
            equity = float(sotp["equity_value_cr"])
            shares = float(M.dcf_engine.sotp_bridge_inputs(res).get("shares_cr")
                           or res.share_bridge["fully_diluted_shares_cr"])
            self.assertAlmostEqual(float(sotp["sotp_value_per_share"]) * shares, equity,
                                   delta=max(1.0, 1e-6 * abs(equity)))
            self.assertAlmostEqual(sum(_sotp_line_items(sotp)), equity, delta=max(1.0, 1e-6 * abs(equity)))

            without_associate = _build_sotp(company, res, route, with_associate=False)
            self.assertGreater(equity, float(without_associate["equity_value_cr"]),
                               "A listed associate stake must add value.")
            names = list(inspect.signature(M.dcf_engine.compute_sotp_valuation).parameters)
            if any("holdco" in n.lower() for n in names):
                undiscounted = _build_sotp(company, res, route, holdco_discount=0.0)
                self.assertGreater(float(undiscounted["equity_value_cr"]), equity,
                                   "The HoldCo discount must reduce the SOTP equity value.")
            else:
                flat = {str(k).lower(): v for k, v in sotp.items()}
                self.assertTrue(any("holdco" in k and isinstance(v, (int, float)) and v != 0
                                    for k, v in flat.items()), "No HoldCo discount found in the SOTP result.")

    # ------------------------------------------------------------------ 6 --
    def test_truth_object_suite(self):
        to = M.truth_object
        t1 = _truth("sample_conglomerate")
        _, _, rerun = _fresh_run("sample_conglomerate")
        company, assumptions, _ = _run("sample_conglomerate")
        t1b = to.build_truth_object(company, assumptions, rerun)

        self.assertRegex(t1.truth_hash, r"^TRUTH-[0-9A-F]{10}$")
        self.assertEqual(t1.truth_hash, t1b.truth_hash)
        self.assertEqual(t1.content_digest, t1b.content_digest)
        self.assertEqual(str(t1.valuation_date)[:10], VALUATION_DATE)
        self.assertIs(to.verify_report_accuracy(t1)["verified"], True)

        for sample_id in SAMPLE_IDS:
            with self.subTest(sample=sample_id, check="verified, forensics, judgment matrix"):
                t = _truth(sample_id)
                report = to.verify_report_accuracy(t)
                self.assertIs(report["verified"], True, report["errors"])
                self.assertEqual(report["badge"], to.BADGE_VERIFIED)
                self.assertFalse([w for w in report["warnings"] if "disagree" in w])
                card = t.forensics["capital_allocation_scorecard"]
                if t.forensics["capital_allocation_basis"] != "unavailable":
                    self.assertAlmostEqual(sum(card.values()), 100.0, delta=0.011)
                ranks = [{"HIGH": 0, "MEDIUM": 1, "LOW": 2}[r["chance_to_change"]] for r in t.judgment_matrix]
                self.assertEqual(ranks, sorted(ranks))

        with self.subTest(check="immutability and tamper detection"):
            with self.assertRaises(TypeError):
                t1.valuation["intrinsic_price"] = 1.0
            with self.assertRaises(dataclasses.FrozenInstanceError):
                t1.truth_hash = "TRUTH-0000000000"
            self.assertIsInstance(t1.to_dict()["valuation"], dict)
            forged = dataclasses.replace(
                t1, valuation={**t1.valuation, "intrinsic_price": t1.valuation["intrinsic_price"] + 5.0})
            failed = to.verify_report_accuracy(forged)
            self.assertIs(failed["verified"], False)
            self.assertEqual(failed["badge"], to.BADGE_FAILED)

        with self.subTest(check="stale result is refused"):
            bank_company, bank_assumptions, _ = _run("sample_bank")
            with self.assertRaises(ValueError):
                to.build_truth_object(bank_company, bank_assumptions, rerun)

        with self.subTest(check="conglomerate judgment matrix and chart bridge"):
            by_var = {row["var_id"]: row for row in t1.judgment_matrix}
            self.assertEqual(by_var["sotp"]["chance_to_change"], "HIGH")
            self.assertIn(by_var["holdco_discount"]["chance_to_change"], ("LOW", "HIGH"))
            self.assertEqual(by_var["target_ebit_margin"]["chance_to_change"], "HIGH")
            c = t1.chart_bridge_data()
            total = (c["enterprise_value"] + c["cash_and_non_op"] - c["debt"] - c["leases"]
                     - c["minority_interest"])
            self.assertAlmostEqual(total, c["equity_value"], delta=0.5)
            bank_chart = _truth("sample_bank").chart_bridge_data()
            self.assertEqual(bank_chart["enterprise_value"], 0.0)
            self.assertNotEqual(bank_chart["equity_value"], 0.0)

        self._check_triangulation(_run("sample_conglomerate")[2])

        # Snapshot diff: raise the discount rate, then reconcile every component
        snap1 = to.serialize_truth_snapshot(t1)
        self.assertEqual(json.loads(snap1)["truth_hash"], t1.truth_hash)
        t2 = _cached("truth_wacc_up", lambda: self._truth_with_higher_wacc(t1))
        self._check_diff(t1, t2, snap1)

        same = to.diff_truth_objects(snap1, t1)
        self.assertEqual(same["previous_value"], same["current_value"])
        self.assertEqual(same["wacc_delta"], 0.0)
        self.assertEqual(same["operating_delta"], 0.0)
        self.assertEqual(same["attribution_method"], "no_wacc_change")
        self.assertEqual(same["changes_summary"], ["No change in valuation inputs or outputs."])
        with self.assertRaises(ValueError):
            to.diff_truth_objects(snap1, _truth("sample_bank"))

    def _truth_with_higher_wacc(self, t1):
        """A second conglomerate TruthObject whose WACC is at least 5 bps above the first run."""
        company, assumptions, result = _run("sample_conglomerate")
        attempts = (("beta_override", float(result.wacc_breakdown["levered_beta"]) + 0.25),
                    ("india_10y_gsec", float(assumptions.india_10y_gsec) + 0.01))
        for field, value in attempts:
            company2, assumptions2, result2 = _fresh_run("sample_conglomerate", **{field: value})
            candidate = M.truth_object.build_truth_object(company2, assumptions2, result2)
            if candidate.valuation["wacc"] - t1.valuation["wacc"] >= 5e-4:
                return candidate
        self.fail("Neither beta_override nor india_10y_gsec moved the WACC by 5 bps; adapt _truth_with_higher_wacc.")

    def _check_triangulation(self, result):
        to = M.truth_object
        dcf = float(result.equity_bridge["intrinsic_price"])
        wide = to.compute_triangulation(result, {"sotp_value_per_share": dcf * 1.35})
        self.assertTrue(wide["available"])
        self.assertTrue(wide["triggered"])
        self.assertAlmostEqual(wide["max_gap_pct"], 100.0 * 0.35 / 1.35, places=6)
        self.assertEqual(wide["benchmark_name"], "SOTP value per share")
        self.assertGreater(wide["max_gap_pct"], to.TRIANGULATION_GAP_LIMIT_PCT)
        tight = to.compute_triangulation(result, {"sotp_value_per_share": dcf * 1.05})
        self.assertFalse(tight["triggered"])
        none = to.compute_triangulation(result)
        if none["available"]:
            self.assertTrue(bool(none.get("benchmark_name")))
        else:
            self.assertFalse(none["triggered"])

    def _check_diff(self, t1, t2, snap1):
        to = M.truth_object
        self.assertNotEqual(t1.truth_hash, t2.truth_hash)
        d = to.diff_truth_objects(snap1, t2)
        self.assertEqual(d["previous_value"], t1.valuation["intrinsic_price"])
        self.assertEqual(d["current_value"], t2.valuation["intrinsic_price"])
        scale = max(1.0, abs(d["current_value"]))
        self.assertLessEqual(abs(d["previous_value"] + d["operating_delta"] + d["wacc_delta"] - d["current_value"]),
                             1e-9 * scale)
        self.assertAlmostEqual(d["delta_wacc_bps"], 1e4 * (t2.valuation["wacc"] - t1.valuation["wacc"]), places=6)
        self.assertGreater(d["delta_wacc_bps"], 0.0)
        self.assertNotEqual(d["attribution_method"], "no_wacc_change")
        if d["attribution_method"] in ("prior_sensitivity_grid", "extrapolated_prior_grid"):
            self.assertLess(d["wacc_delta"], 0.0, "A higher WACC must lower the value along the prior grid.")
        self.assertEqual(d["prior_hash"], t1.truth_hash)
        self.assertEqual(d["current_hash"], t2.truth_hash)
        self.assertTrue(any("WACC" in line for line in d["changes_summary"]))
        from_dict = to.diff_truth_objects(json.loads(snap1), t2)
        self.assertEqual(from_dict["wacc_delta"], d["wacc_delta"])
        self.assertEqual(from_dict["operating_delta"], d["operating_delta"])

    # ------------------------------------------------------------------ 7 --
    def test_ai_gatekeeper(self):
        self._check_lineage_tag()
        ar = _ar_extract()
        t = _truth("sample_conglomerate", ar_extract=ar)
        self._check_gatekeeper(t, ar)

    def _check_lineage_tag(self):
        ai = M.ai_analyst
        self.assertEqual(ai.AI_ROLE_BANNER, "AI ROLE: EXTRACTION & QUALITATIVE ANALYSIS ONLY | ZERO MATH")
        self.assertIn("poised for growth", ai.BANNED_SLOP_PHRASES)

        once = ai.format_ai_lineage_tag("[YFINANCE LIVE]")
        twice = ai.format_ai_lineage_tag(once)
        self.assertEqual(once, "[AI OVERRIDE - USER APPROVED] (was: [YFINANCE LIVE])")
        self.assertEqual(twice, once)
        self.assertEqual(twice.count("[AI OVERRIDE"), 1)
        self.assertEqual(ai.format_ai_lineage_tag(twice), once)

        legacy = "[AI OVERRIDE \u2014 USER APPROVED] (was: [YFINANCE LIVE])"
        self.assertEqual(ai.format_ai_lineage_tag(legacy), once)
        nested = "[AI OVERRIDE - USER APPROVED] (was: [AI OVERRIDE - USER APPROVED] (was: [YFINANCE LIVE]))"
        self.assertEqual(ai.format_ai_lineage_tag(nested), once)
        self.assertEqual(ai.format_ai_lineage_tag(""), ai.AI_OVERRIDE_TAG)

        pending = ai.format_ai_lineage_tag(once, approved=False)
        self.assertTrue(pending.startswith(ai.AI_OVERRIDE_PENDING_TAG))
        self.assertEqual(pending.count("[AI OVERRIDE"), 1)
        self.assertEqual(ai.strip_ai_lineage_tag(pending), "[YFINANCE LIVE]")
        self.assertEqual(ai.format_ai_lineage_tag(pending), once)

    def _check_gatekeeper(self, t, ar):
        ai, to = M.ai_analyst, M.truth_object
        price = t.valuation["intrinsic_price"]
        wacc_pct = 100.0 * t.valuation["wacc"]

        good = [
            {"section": "valuation", "claim": f"The DCF gives an intrinsic value of INR {price:,.2f} per share.",
             "evidence_ref": "valuation.intrinsic_price",
             "reasoning": "The figure is read directly from the deterministic engine result."},
            {"section": "valuation", "claim": f"The discount rate used is {wacc_pct:.2f}%.",
             "evidence_ref": "valuation.wacc", "reasoning": "The rate comes from the WACC build in the engine."},
        ]
        accepted, rejected = ai.validate_ai_claims(good, t, ar)
        self.assertEqual(rejected, [])
        self.assertEqual([c["claim"] for c in accepted], [c["claim"] for c in good])

        if ar is not None:
            page_claim = {"section": "segment", "claim": "The segment note on this page prints 4,321 crore of revenue.",
                          "evidence_ref": "AR_FY26_p1", "reasoning": "The amount is printed in the segment note."}
            ok, bad = ai.validate_ai_claims([page_claim], t, ar)
            self.assertEqual(bad, [])
            self.assertEqual(len(ok), 1)

        # (a) an invented number, 99.4% unless the pool happens to hold it (then the next unsupported value)
        pool = [abs(x) for x in t.extract_numeric_pool()]
        invented = next((v for v in (99.4, 97.7, 96.3, 94.1, 92.6, 91.9, 89.7, 88.3, 87.2, 86.6)
                         if not _pool_supports(pool, v)), None)
        self.assertIsNotNone(invented, "Could not find an unsupported percentage to use as an invented number.")
        claim_a = {"section": "margin_shock", "claim": f"Management guides to a {invented}% EBIT margin.",
                   "evidence_ref": "valuation.wacc", "reasoning": "The guidance is quoted from the concall."}
        # (b) a page that does not exist
        claim_b = {"section": "contingent_liability", "claim": "The auditor flags a contingent liability matter.",
                   "evidence_ref": "AR_FY26_p999", "reasoning": "The matter is discussed in the auditor report."}
        # (c) a banned cliche phrase, including a hyphen and case variant
        claim_c = {"section": "catalyst", "claim": "The group is poised for growth across its segments.",
                   "evidence_ref": "valuation.wacc", "reasoning": "Segment momentum supports this view."}
        claim_c2 = {"section": "catalyst", "claim": "The retail arm looks Well-Positioned for the cycle.",
                    "evidence_ref": "valuation.wacc", "reasoning": "Store additions continue."}
        accepted, rejected = ai.validate_ai_claims([claim_a, claim_b, claim_c, claim_c2], t, ar)
        self.assertEqual(accepted, [])
        self.assertEqual(len(rejected), 4)
        reasons = [" ".join(c["rejection_reasons"]) for c in rejected]
        self.assertIn("Numeric guard", reasons[0])
        self.assertIn(str(invented), reasons[0])
        self.assertIn("Citation gate", reasons[1])
        self.assertIn("AR_FY26_p999", reasons[1])
        self.assertIn("Banned phrase gate", reasons[2])
        self.assertIn("poised for growth", reasons[2])
        self.assertIn("Banned phrase gate", reasons[3])

        # Every gate runs on every claim, and malformed input never raises
        everything = {"section": "risk", "claim": f"The business is poised for growth at {invented}%.",
                      "evidence_ref": "AR_FY26_p999", "reasoning": ""}
        _, bad = ai.validate_ai_claims([everything, "not a dict", {"claim": ""}], t, ar)
        self.assertEqual(len(bad), 3)
        joined = " ".join(bad[0]["rejection_reasons"])
        for gate in ("Schema gate", "Citation gate", "Numeric guard", "Banned phrase gate"):
            self.assertIn(gate, joined)
        self.assertIn("raw", bad[1])

        # The accepted claims clear the pre-export accuracy gate; the rejected ones stay out of it
        report = to.verify_report_accuracy(t, validated_claims=good, rejected_claims=rejected)
        self.assertIs(report["verified"], True, report["errors"])
        self.assertFalse([w for w in report["warnings"] if "unresolved evidence" in w])

    # ------------------------------------------------------------------ 8 --
    def test_research_narrative_offline(self):
        rn, to, ai = M.research_narrative, M.truth_object, M.ai_analyst
        t = _truth("sample_conglomerate")
        n = rn.generate_research_narrative(t, api_key=None)

        self.assertIn(n["mode"], ("deterministic", "deterministic_fallback"))
        self.assertEqual(n["rejected_claims"], [])
        sections = _narrative_sections(n)
        self.assertEqual(len(sections), 4)
        for position, body in enumerate(sections, start=1):
            self.assertTrue(body.strip(), f"Narrative section {position} is empty.")
        self.assertTrue(n["validated_claims"])
        self.assertIs(to.verify_report_accuracy(t, validated_claims=n["validated_claims"])["verified"], True)

        full_text = " ".join(sections).lower()
        for phrase in ai.BANNED_SLOP_PHRASES:
            self.assertNotIn(phrase, full_text)
        accepted, rejected = ai.validate_ai_claims(n["validated_claims"], t)
        self.assertEqual(rejected, [])
        self.assertEqual(len(accepted), len(n["validated_claims"]))

        again = rn.generate_research_narrative(t, api_key=None)
        self.assertEqual(_narrative_sections(again), sections)
        self.assertEqual(again["validated_claims"], n["validated_claims"])

        bank = rn.generate_research_narrative(_truth("sample_bank"), api_key=None)
        self.assertIn(bank["mode"], ("deterministic", "deterministic_fallback"))
        self.assertEqual(bank["rejected_claims"], [])
        self.assertTrue(all(s.strip() for s in _narrative_sections(bank)))

    # ------------------------------------------------------------------ 9 --
    def test_pdf_outputs(self):
        tearsheet, rpdf = M.pdf_tearsheet, M.research_pdf
        self.assertEqual(tearsheet._fmt_inr(-213), "(213)")
        self.assertEqual(tearsheet._fmt_inr(213), "213")

        for sample_id in ("sample_conglomerate", "sample_bank"):
            with self.subTest(sample=sample_id, output="IC tear sheet"):
                company, assumptions, result = _run(sample_id)
                t = _truth(sample_id)
                verification = M.truth_object.verify_report_accuracy(t)
                data = _as_bytes(tearsheet.build_ic_tearsheet_pdf(result, None, truth_obj=t,
                                                                  verification=verification))
                self.assertTrue(data.startswith(b"%PDF"))
                self.assertIn(b"%%EOF", data[-2048:])
                self.assertGreater(len(data), 2_000)
                self.assertGreaterEqual(_pdf_page_count(data), 1)

        for sample_id, with_sotp in (("sample_conglomerate", True), ("sample_bank", False)):
            with self.subTest(sample=sample_id, output="research report"):
                company, assumptions, result = _run(sample_id)
                t = _truth(sample_id, sotp=with_sotp)
                if not with_sotp:
                    self.assertIsNone(t.valuation["enterprise_value_cr"])
                sotp = _dict_or_none(t.sotp)
                narrative = M.research_narrative.generate_research_narrative(t, api_key=None)
                verification = M.truth_object.verify_report_accuracy(
                    t, validated_claims=narrative["validated_claims"])
                values = dict(truth_obj=t, narrative=narrative, verification=verification, sotp_result=sotp,
                              result=result, company=company, assumptions=assumptions, ai_audit_log=None)
                pdf = _as_bytes(_call(rpdf.build_research_report_pdf, **values))
                self.assertTrue(pdf.startswith(b"%PDF"))
                self.assertIn(b"%%EOF", pdf[-2048:])
                self.assertGreaterEqual(_pdf_page_count(pdf), 2, "The research report must be multi-page.")
                memo = _as_text(_call(_find_callable("build_research_report_md"), **values))
                self.assertIn(t.truth_hash, memo)

    # ----------------------------------------------------------------- 10 --
    def test_excel_and_ic_pack(self):
        import openpyxl

        self.assertTrue(callable(M.excel_sotp.write_sotp_sheet))
        company, assumptions, result = _run("sample_conglomerate")
        t = _truth("sample_conglomerate", sotp=True)
        sotp = _dict_or_none(t.sotp)
        self.assertIsNotNone(sotp, "The conglomerate truth object must carry the SOTP result.")
        narrative = M.research_narrative.generate_research_narrative(t, api_key=None)
        verification = M.truth_object.verify_report_accuracy(t, validated_claims=narrative["validated_claims"])
        self.assertIs(verification["verified"], True, verification["errors"])
        values = dict(company=company, assumptions=assumptions, result=result, truth_obj=t,
                      verification=verification, sotp_result=sotp, narrative=narrative, ai_audit_log=None,
                      ar_extract=None, snapshot=M.truth_object.serialize_truth_snapshot(t))
        blob = _as_bytes(_call(M.export_pack.build_ic_pack_zip, **values))

        zf = zipfile.ZipFile(io.BytesIO(blob))
        self.assertIsNone(zf.testzip())
        names = zf.namelist()

        def member(suffix: str, exact: bool = False) -> bytes:
            hits = [n for n in names if (n.rsplit("/", 1)[-1] == suffix if exact else n.endswith(suffix))]
            self.assertTrue(hits, f"ZIP has no member ending with {suffix!r}: {names}")
            return zf.read(hits[0])

        xlsx = member(".xlsx")
        self.assertTrue(member("_IC_TearSheet.pdf").startswith(b"%PDF"))
        research_pdf = member("_Research_Report.pdf")
        self.assertTrue(research_pdf.startswith(b"%PDF"))
        self.assertGreaterEqual(_pdf_page_count(research_pdf), 2)
        self.assertIn(t.truth_hash, member("_Research_Memo.md").decode("utf-8"))
        self.assertTrue(member("_Valuation_Card.png").startswith(PNG_MAGIC))
        snapshot = json.loads(member("_Truth_Snapshot.json").decode("utf-8"))
        self.assertEqual(snapshot["truth_hash"], t.truth_hash)
        manifest = json.loads(member("MANIFEST.json", exact=True).decode("utf-8"))
        self.assertTrue(manifest)

        workbook = openpyxl.load_workbook(io.BytesIO(xlsx))
        self.assertIn("SOTP Valuation", workbook.sheetnames)
        hash_found = any(t.truth_hash in str(cell) for sheet in workbook.worksheets
                         for row in sheet.iter_rows(values_only=True) for cell in row if cell is not None)
        self.assertTrue(hash_found, f"{t.truth_hash} not found in any workbook cell.")
        sotp_sheet = workbook["SOTP Valuation"]
        self.assertGreater(sotp_sheet.max_row, 1)


# --------------------------------------------------------------------------- #
# Adapters for result shapes of modules not pinned by the brief
# --------------------------------------------------------------------------- #
def _find_callable(name: str):
    """First module of the research / export layer that defines ``name`` (the brief does not pin its home)."""
    for module_name in ("research_pdf", "research_narrative", "export_pack", "research_charts"):
        module = getattr(M, module_name)
        if callable(getattr(module, name, None)):
            return getattr(module, name)
    raise AssertionError(f"{name} not found in the research / export modules.")


def _dict_or_none(value):
    return None if value is None else json.loads(json.dumps(value))


def _pool_supports(pool, value: float) -> bool:
    """Mirror of the gatekeeper tolerance: +/-0.15 absolute or 1.5 percent relative, in x1, x100 and /100 forms."""
    for form, factor in ((value, 1.0), (value * 100.0, 100.0), (value / 100.0, 0.01)):
        tol = max(0.15 * factor, 0.015 * abs(form))
        if any(abs(p - form) <= tol for p in pool):
            return True
    return False


def _narrative_sections(n) -> list[str]:
    """Text of the four narrative sections, from ``n["sections"]`` (mapping or list) or long top-level strings."""
    raw = n.get("sections") if isinstance(n, Mapping) else None
    if isinstance(raw, Mapping):
        items = list(raw.values())
    elif isinstance(raw, (list, tuple)):
        items = list(raw)
    else:
        items = [v for k, v in n.items() if k != "mode" and isinstance(v, str) and len(v) >= 40]
    texts = []
    for item in items:
        if isinstance(item, Mapping):
            body = item.get("text") or item.get("body") or item.get("content") or \
                " ".join(str(v) for v in item.values() if isinstance(v, str))
        elif isinstance(item, (list, tuple)):
            body = " ".join(map(str, item))
        else:
            body = str(item or "")
        texts.append(body.strip())
    return texts


def _route_view(router, route) -> dict:
    view: dict = {}
    if dataclasses.is_dataclass(route) and not isinstance(route, type):
        view.update(dataclasses.asdict(route))
    elif hasattr(route, "__dict__"):
        view.update(vars(route))
    summary = router.route_summary_dict(route)
    if isinstance(summary, Mapping):
        view.update(summary)
    return view


def _leaves(node, path: str = ""):
    if isinstance(node, Mapping):
        for key, child in node.items():
            yield from _leaves(child, f"{path}.{key}")
    elif isinstance(node, (list, tuple, set, frozenset)):
        for child in node:
            yield from _leaves(child, path)
    else:
        yield path, node


def _squash(text) -> str:
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


def _explicitly_enabled(view: Mapping, token: str) -> bool:
    """True only when the route view states, under an enabling-style key, that ``token`` is on."""
    wanted = _squash(token)
    positive = ("enabled", "allowed", "applicable", "show", "use", "supported", "available", "primary")
    negative = ("not", "disabled", "excluded", "suppressed", "hidden", "blocked", "off")
    for path, leaf in _leaves(view):
        key = _squash(path)
        if any(word in key for word in negative) or not any(word in key for word in positive):
            continue
        if wanted in key and leaf is True:
            return True
        if isinstance(leaf, str) and wanted in _squash(leaf):
            return True
    return False


if __name__ == "__main__":
    unittest.main(verbosity=2)
