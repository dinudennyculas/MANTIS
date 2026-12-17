"""
export_pack.py
==============
MANTIS, engineered by Dinu Denny Culas.

One-click Institutional IC Pack: every artifact of one valuation run in a single ``.zip``,
assembled strictly in memory (this module never touches the filesystem).

``truth_object.verify_report_accuracy`` runs at most ONCE per pack and the same ``truth_obj`` and
``verification`` objects are handed to every renderer, so all artifacts carry one truth hash and
one verification badge.

Pack contents (``<stem>`` = MANTIS_<ticker>_<valuation date>_<truth hash>)
    01_<stem>_Model.xlsx             live-formula valuation workbook
    02_<stem>_IC_TearSheet.pdf       IC tear sheet
    03_<stem>_Research_Report.pdf    research report (skipped when include_research_pdf=False)
    04_<stem>_Research_Memo.md       research memo
    05_<stem>_Valuation_Card.png     shareable valuation card
    06_<stem>_Truth_Snapshot.json    canonical truth snapshot plus a "verification" block
    MANIFEST.json                    hash, badge, warnings and SHA-256 of each artifact above
    README.txt                       plain-language cover note

Failure policy
    Inputs that belong to different valuation runs raise ``ValueError`` before anything renders.
    A renderer that fails or returns unusable bytes raises ``ICPackError``; no partial pack is
    ever returned.  A failed verification does not block the export: the pack is stamped
    ``VERIFICATION FAILED`` and the README says not to distribute it.

Badge
    Every artifact receives the same verification dict, carrying the canonical badge
    ``100% MATH VERIFIED (DETERMINISTIC)`` when the run passes.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import html
import io
import json
import math
import re
import zipfile
from typing import Any, Callable

import excel_builder
import pdf_tearsheet
import research_charts
import research_pdf
import truth_object

__all__ = ["ICPackError", "build_ic_pack_zip", "ic_pack_filename", "pack_filename"]

_XLSX_MAGIC = b"PK\x03\x04"
_PDF_MAGIC = b"%PDF-"
_PNG_MAGIC = b"\x89PNG\r\n\x1a\n"
_LEGACY_BADGE = "100% MATH & CITATION VERIFIED"
_EM_DASH = re.compile("\u2014")
_UNSAFE_NAME = re.compile(r"[^A-Za-z0-9-]+")
# Already-compressed formats are stored as they are
_STORED_SUFFIXES = (".xlsx", ".png")
# Caller assumptions compared with the hashed snapshot (differences are reported, not fatal)
_DRIFT_KEYS = (
    "forecast_years", "initial_rev_growth", "terminal_growth", "target_ebit_margin",
    "sales_to_capital_ratio", "india_10y_gsec", "beta_override",
)


class ICPackError(RuntimeError):
    """An artifact could not be produced, so no pack was returned."""


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def _plain(text: str) -> str:
    """Replace em dashes with hyphens in any text written by this module."""
    return _EM_DASH.sub("-", text)


def _slug(value: Any, fallback: str) -> str:
    return _UNSAFE_NAME.sub("_", str(value or "")).strip("_-") or fallback


def _stem(truth: Any) -> str:
    """``MANTIS_<ticker>_<valuation date>_<truth hash>`` from a TruthObject (or its dict form)."""
    d = truth if isinstance(truth, dict) else {}
    meta = getattr(truth, "company_meta", None) or d.get("company_meta") or {}
    ticker = _slug(str(meta.get("ticker") or meta.get("company_name") or meta.get("name") or "").upper(), "COMPANY")
    date = _slug(str(getattr(truth, "valuation_date", None) or d.get("valuation_date")
                     or meta.get("valuation_date") or "")[:10], "UNDATED")
    thash = _slug(getattr(truth, "truth_hash", None) or d.get("truth_hash"), "TRUTH")
    return f"MANTIS_{ticker}_{date}_{thash}"


def pack_filename(truth) -> str:
    """``MANTIS_{ticker}_{vdate}_{thash}_IC_Pack.zip``."""
    return f"{_stem(truth)}_IC_Pack.zip"


def ic_pack_filename(truth_obj: Any) -> str:
    """Backward-compatible alias of :func:`pack_filename`."""
    return pack_filename(truth_obj)


def _entry_timestamp(valuation_date: str) -> tuple[int, int, int, int, int, int]:
    """ZIP entry time taken from the valuation date, so no clock is read."""
    try:
        day = dt.date.fromisoformat(str(valuation_date)[:10])
    except ValueError:
        day = dt.date(1980, 1, 1)
    day = max(day, dt.date(1980, 1, 1))  # earliest date the ZIP format can hold
    return (day.year, day.month, day.day, 0, 0, 0)


def _finite(value: Any) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _same_number(left: Any, right: Any) -> bool:
    a, b = _finite(left), _finite(right)
    if a is None or b is None:
        return a is None and b is None
    return math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-6)


def _copy_frame(frame: Any) -> Any:
    return None if frame is None else frame.copy()


def _render(label: str, builder: Callable[[], Any]) -> Any:
    try:
        return builder()
    except Exception as exc:
        raise ICPackError(_plain(f"{label} failed: {type(exc).__name__}: {exc}")) from exc


# --------------------------------------------------------------------------- #
# Gates
# --------------------------------------------------------------------------- #
def _check_consistency(company: Any, assumptions: Any, result: Any, truth_obj: Any,
                       sotp_result: dict | None) -> list[str]:
    """Refuse mixed-run inputs, otherwise the hash would be stamped on numbers it does not cover.

    Returns non-fatal pack warnings.
    """
    ticker = str(truth_obj.company_meta.get("ticker"))
    if str(company.ticker) != ticker or str(result.company.ticker) != ticker:
        raise ValueError(f"company, result and truth_obj must share one ticker (truth_obj has {ticker}).")

    used_date = result.valuation_date_used
    used_date = used_date.isoformat() if hasattr(used_date, "isoformat") else str(used_date)
    valuation, bridge = truth_obj.valuation, result.equity_bridge
    if (used_date != truth_obj.valuation_date
            or result.model_type != valuation.get("model_type")
            or not _same_number(bridge.get("intrinsic_price"), valuation.get("intrinsic_price"))
            or not _same_number(bridge.get("equity_value"), valuation.get("equity_value_cr"))):
        raise ValueError("Stale truth_obj: it does not match this result. Rebuild it with build_truth_object().")

    warnings: list[str] = []
    snapshot = truth_obj.assumptions_snapshot
    drifted = []
    for key in _DRIFT_KEYS:
        supplied, hashed = _finite(getattr(assumptions, key, None)), _finite(snapshot.get(key))
        if supplied is not None and hashed is not None and not _same_number(supplied, hashed):
            drifted.append(key)
    if drifted:
        warnings.append(f"Supplied assumptions differ from the hashed snapshot: {', '.join(drifted)}.")

    if sotp_result is not None:
        if truth_obj.sotp is None:
            warnings.append("sotp_result was supplied but truth_obj has no SOTP section: "
                            "the SOTP tab in the workbook is not covered by the content digest.")
        elif not _same_number(sotp_result.get("sotp_value_per_share"),
                              truth_obj.sotp.get("sotp_value_per_share")):
            raise ValueError("sotp_result does not match truth_obj.sotp.")
    return warnings


def _resolve_verification(truth_obj: Any, verification: dict | None, narrative: dict | None) -> dict:
    """Run the accuracy gate once, or accept a result already computed for this exact hash."""
    if verification is None:
        claims = narrative or {}
        verification = truth_object.verify_report_accuracy(
            truth_obj,
            validated_claims=claims.get("validated_claims") or None,
            rejected_claims=claims.get("rejected_claims") or None,
        )
    elif verification.get("truth_hash") != truth_obj.truth_hash:
        raise ValueError("verification belongs to a different truth_obj (truth_hash mismatch).")
    if not verification.get("badge") or "verified" not in verification:
        raise ValueError("verification must contain 'badge' and 'verified'.")
    return excel_builder.canonical_verification(verification, truth_obj)


def _check_workbook_stamp(workbook: bytes, truth_hash: str, badge: str) -> None:
    """Confirm, in memory, that the workbook text carries this hash and badge."""
    with zipfile.ZipFile(io.BytesIO(workbook)) as book:
        text = "".join(book.read(name).decode("utf-8") for name in book.namelist()
                       if name.startswith("xl/") and name.endswith(".xml"))
    if truth_hash not in text or html.escape(badge, quote=False) not in text:
        raise ICPackError("Excel model is missing the expected truth hash or verification badge.")


# --------------------------------------------------------------------------- #
# Text artifacts
# --------------------------------------------------------------------------- #
def _memo_bytes(memo: str, truth_hash: str, badge: str) -> bytes:
    if not isinstance(memo, str) or not memo.strip():
        raise ICPackError("Research memo is empty.")
    memo = memo.replace(_LEGACY_BADGE, badge)
    if truth_hash not in memo or badge not in memo:
        memo = f"> {truth_hash} | {badge}\n\n{memo}"
    return _plain(memo).encode("utf-8")


def _snapshot_bytes(truth_obj: Any, verification: dict) -> bytes:
    """Canonical snapshot plus the verification block (still readable by diff_truth_objects)."""
    payload = json.loads(truth_object.serialize_truth_snapshot(truth_obj))
    payload["verification"] = verification
    text = json.dumps(payload, sort_keys=True, separators=(",", ":"), ensure_ascii=True, allow_nan=False)
    return text.encode("ascii")


def _readme_bytes(truth_obj: Any, verification: dict,
                  warnings: list[str], files: list[str]) -> bytes:
    meta = truth_obj.company_meta
    lines = [
        f"MANTIS{f' v{truth_object.MANTIS_VERSION}' if str(truth_object.MANTIS_VERSION)[:1].isdigit() else ''} Institutional IC Pack",
        "Engineered by Dinu Denny Culas",
        "",
        f"Company        : {meta.get('name')} ({meta.get('ticker')})",
        f"Valuation date : {truth_obj.valuation_date}",
        f"Truth hash     : {truth_obj.truth_hash}",
        f"Verification   : {verification['badge']}",
        f"Checks run     : {verification.get('checks_run', 'n/a')}",
    ]
    if not verification["verified"]:
        lines += ["", "DO NOT DISTRIBUTE: verification failed. Resolve the errors below and export again."]
    for title, items in (("Errors", verification.get("errors") or []), ("Warnings", warnings)):
        if items:
            lines += ["", f"{title}:"] + [f"  - {item}" for item in items]
    lines += ["", "Files:"] + [f"  {name}" for name in files]
    return _plain("\r\n".join(lines) + "\r\n").encode("utf-8")


# --------------------------------------------------------------------------- #
# Public API
# --------------------------------------------------------------------------- #
def build_ic_pack_zip(
    company,
    assumptions,
    result,
    truth_obj,
    *,
    narrative: dict | None = None,
    hist_df=None,
    proj_df=None,
    ai_audit_log=None,
    sotp_result: dict | None = None,
    card_theme: str = "ib",
    verification: dict | None = None,
    include_research_pdf: bool = True,
) -> bytes:
    """Build the complete IC pack and return the ``.zip`` bytes.

    Args:
        company: ``ingest.CompanyFinancials`` of the valued company.
        assumptions: ``dcf_engine.DCFAssumptions`` supplied by the caller.
        result: ``dcf_engine.DCFResult`` that ``truth_obj`` was built from.
        truth_obj: ``truth_object.TruthObject`` for the same run.
        narrative: optional research narrative, passed to the report and memo.
        hist_df: optional history frame; defaults to ``company.historical_df``.
        proj_df: optional projection frame; defaults to ``result.projection_df``.
        ai_audit_log: optional AI override log for the workbook and tear sheet.
        sotp_result: optional SOTP dict; defaults to ``truth_obj.sotp``.
        card_theme: theme of the valuation card.
        verification: optional precomputed ``verify_report_accuracy`` dict for ``truth_obj``.
        include_research_pdf: set False to leave out the research report PDF.

    Raises:
        ValueError: the inputs belong to different runs.
        ICPackError: an artifact could not be produced.
    """
    warnings = _check_consistency(company, assumptions, result, truth_obj, sotp_result)
    if narrative is None:
        try:
            import research_narrative as _rn
            narrative = _rn.generate_research_narrative(truth_obj)
        except Exception:  # noqa: BLE001 - fall back cleanly if unavailable
            narrative = None
    verification = _resolve_verification(truth_obj, verification, narrative)
    truth_hash, badge = truth_obj.truth_hash, str(verification["badge"])
    warnings = list(verification.get("warnings") or []) + warnings
    # Published verification block: arithmetic results only
    public = {k: v for k, v in verification.items() if not any(s in k.lower() for s in ("claim", "citation"))}

    hist_df = _copy_frame(getattr(company, "historical_df", None) if hist_df is None else hist_df)
    proj_df = _copy_frame(getattr(result, "projection_df", None) if proj_df is None else proj_df)
    if sotp_result is None and truth_obj.sotp is not None:
        sotp_result = truth_obj.to_dict()["sotp"]

    stem = _stem(truth_obj)
    stamp = _entry_timestamp(truth_obj.valuation_date)
    entries: list[dict] = []

    with io.BytesIO() as buffer:
        with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:

            def write(name: str, payload: bytes) -> None:
                info = zipfile.ZipInfo(name, date_time=stamp)
                info.compress_type = (zipfile.ZIP_STORED if name.endswith(_STORED_SUFFIXES)
                                      else zipfile.ZIP_DEFLATED)
                info.external_attr = 0o644 << 16
                archive.writestr(info, payload)

            def add(suffix: str, payload: Any, magic: bytes = b"") -> None:
                name = f"{len(entries) + 1:02d}_{stem}_{suffix}"
                if not isinstance(payload, (bytes, bytearray)) or not payload or not payload.startswith(magic):
                    raise ICPackError(f"{suffix} was not produced as a valid file.")
                write(name, bytes(payload))
                entries.append({"file": name, "bytes": len(payload),
                                "sha256": hashlib.sha256(payload).hexdigest()})

            # Each artifact is written as soon as it is built, so only one is held at a time
            workbook = _render("Excel model", lambda: excel_builder.build_dcf_excel(
                result, None, ai_audit_log, truth_obj=truth_obj, verification=verification,
                sotp_result=sotp_result))
            add("Model.xlsx", workbook, _XLSX_MAGIC)
            _render("Excel stamp check", lambda: _check_workbook_stamp(workbook, truth_hash, badge))
            del workbook

            add("IC_TearSheet.pdf", _render("IC tear sheet", lambda: pdf_tearsheet.build_ic_tearsheet_pdf(
                result, ai_audit_log, truth_obj=truth_obj, verification=verification)), _PDF_MAGIC)

            if include_research_pdf:
                add("Research_Report.pdf", _render("Research report", lambda: research_pdf.build_research_report_pdf(
                    truth_obj, narrative=narrative, hist_df=hist_df, proj_df=proj_df,
                    verification=verification)), _PDF_MAGIC)

            memo = _render("Research memo", lambda: research_pdf.build_research_report_md(
                truth_obj, narrative=narrative, verification=verification))
            add("Research_Memo.md", _memo_bytes(memo, truth_hash, badge))

            add("Valuation_Card.png", _render("Valuation card", lambda: research_charts.render_valuation_card_png(
                truth_obj, verification=verification, theme=card_theme, dpi=200)), _PNG_MAGIC)

            add("Truth_Snapshot.json",
                _render("Truth snapshot", lambda: _snapshot_bytes(truth_obj, public)))

            manifest = {
                "mantis_version": truth_object.MANTIS_VERSION,
                "engineered_by": "Dinu Denny Culas",
                "ticker": truth_obj.company_meta.get("ticker"),
                "company": truth_obj.company_meta.get("name"),
                "valuation_date": truth_obj.valuation_date,
                "truth_hash": truth_hash,
                "content_digest": truth_obj.content_digest,
                "verification": public,
                "warnings": warnings,
                "research_pdf_included": bool(include_research_pdf),
                "files": entries,
            }
            write("MANIFEST.json", _plain(json.dumps(
                manifest, indent=2, ensure_ascii=False, allow_nan=False)).encode("utf-8"))
            write("README.txt", _readme_bytes(
                truth_obj, verification, warnings,
                [entry["file"] for entry in entries] + ["MANIFEST.json", "README.txt"]))

        return buffer.getvalue()
