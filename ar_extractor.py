"""
ar_extractor.py

MANTIS | Annual Report section slicer (engineered by Dinu Denny Culas).

Slices 300-450 page Indian Annual Reports (and short 5-35 page quarterly
results / earnings concall PDFs) strictly in memory, keeping only the
high-signal pages and tagging every page chunk with an exact citation ID:

    page_id = f"AR_{fiscal_year}_p{page_num}"      (page_num is 1-indexed)

Design notes
------------
* Zero disk I/O. The PDF is held in an io.BytesIO buffer that is always
  closed in a finally block, together with the parser document.
* PyMuPDF is the primary parser (imported as pymupdf, or legacy fitz).
  pypdf is used automatically when PyMuPDF is not installed (or cannot
  open the file).
* Full Annual Report mode (> 35 pages) never extracts every page. Locating
  sections is a tiered, time-budgeted search:
    1. embedded PDF bookmarks (get_toc),
    2. printed Table of Contents in the first 15 pages, with a printed to
       physical page offset calibrated by checking page headers,
    3. lightweight page-header and numbered-note-heading matching, bounded
       by a wall-clock budget so runtime stays near 2 seconds with PyMuPDF.
* Only 6 sections are ever returned, each bounded by max_pages_per_section.
* token_savings_pct is page based: (1 - extracted_pages / total_pages) * 100.
* Boilerplate filter: glossy front matter (cover and opening pages, Chairman's
  letter, Board of Directors profiles) and ESG / "Viksit Bharat" style vision
  slogans are never returned and never used to locate a section.  Pages that
  carry operating margins, volumes, pricing / excise pass-through, capex and
  segment EBIT / capital employed (MD&A, Segment Performance, Financial Review,
  Notes to Accounts) are preferred when a section has several candidate pages.

Public API
----------
    extract_ar_sections(pdf_bytes, fiscal_year="FY26", max_pages_per_section=8)
    format_sections_for_llm(ar_extract, section_names=None, max_chars=45000)
    lookup_page_text(ar_extract, page_id)
"""

from __future__ import annotations

import io
import logging
import re
import time
from collections import defaultdict
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

__all__ = [
    "MAX_PDF_BYTES",
    "SHORT_FILING_MAX_PAGES",
    "TOC_SCAN_PAGES",
    "DEFAULT_FISCAL_YEAR",
    "DEFAULT_MAX_PAGES_PER_SECTION",
    "SECTION_NAMES",
    "SHORT_FILING_SECTION",
    "extract_ar_sections",
    "format_sections_for_llm",
    "lookup_page_text",
]

_log = logging.getLogger("mantis.ar_extractor")
logging.getLogger("pypdf").setLevel(logging.ERROR)

# --------------------------------------------------------------------------
# Public constants
# --------------------------------------------------------------------------
MAX_PDF_BYTES = 25 * 1024 * 1024  # 25 MB hard cap on the input PDF
SHORT_FILING_MAX_PAGES = 35  # <= 35 pages: quarterly results / concall mode
TOC_SCAN_PAGES = 15  # printed Table of Contents is searched here
DEFAULT_FISCAL_YEAR = "FY26"
DEFAULT_MAX_PAGES_PER_SECTION = 8
SHORT_FILING_SECTION = "concall_or_results"

SECTION_NAMES: Tuple[str, ...] = (
    "mda",
    "segments",
    "financial_notes",
    "contingent_liabilities",
    "related_party",
    "auditor_caro",
)

# --------------------------------------------------------------------------
# Internal tuning constants
# --------------------------------------------------------------------------
_HARD_MAX_PAGES_PER_SECTION = 40
_MAX_PAGE_CHARS = 20000  # per page text cap (dense table pages stay bounded)
_ZONE_CHARS = 700  # "page header" zone used for lightweight matching
_MAX_HITS_PER_KEY = 24
_MAX_TOC_ENTRIES = 5000
_MAX_PRINTED_PAGE = 2000
_PRINTED_OFFSET_MAX = 20  # printed page 1 may sit at physical page 1..21
_MIN_HINT_SPAN = 3  # ignore "next entry" hints closer than this (flat bookmarks)

# (front_scan_budget_sec, total_scan_budget_sec) measured from function start
_BUDGETS_PYMUPDF = (0.6, 1.5)
_BUDGETS_PYPDF = (2.5, 6.0)

_TRUNC_MARK = "\n[...truncated]"

_FRONT_KEYS = ("mda", "auditor_caro")
_NOTEISH_KEYS = ("segments", "contingent_liabilities", "related_party")
_TOPIC_ORDER = ("borrowings", "leases", "nci", "investments", "esop")


# --------------------------------------------------------------------------
# Optional parser imports
# --------------------------------------------------------------------------
def _import_pymupdf() -> Any:
    for modname in ("pymupdf", "fitz"):
        try:
            mod = __import__(modname)
        except Exception:  # ImportError, or broken native libs
            continue
        if hasattr(mod, "open"):  # skips the unrelated "fitz" package on PyPI
            return mod
    return None


_fitz = _import_pymupdf()

try:
    from pypdf import PdfReader as _PdfReader
except Exception:  # pragma: no cover - depends on environment
    _PdfReader = None


# --------------------------------------------------------------------------
# Regex library
# --------------------------------------------------------------------------
def _rx(pattern: str) -> "re.Pattern[str]":
    return re.compile(pattern, re.IGNORECASE)


# Section header patterns. Text is normalised first (curly quotes to "'").
_SECTION_RX: Dict[str, "re.Pattern[str]"] = {
    "mda": _rx(
        r"management(?:'s)?\s+discussions?\s*(?:and\s+|&\s*)?analysis"
        r"|\bmd\s*&\s*a\b"
        r"|financial\s+(?:review|performance\s+review)"
    ),
    "segments": _rx(
        r"segment[\s-]+(?:reporting|information|wise|results|revenues?|assets|disclosures?)"
        r"|operating\s+segments?|reportable\s+segments?|business\s+segments?"
        r"|segment\s+performance|segment\s+review|segmental|ind\s*as\s*108"
    ),
    "contingent_liabilities": _rx(
        r"contingent\s+liabilit(?:y|ies)|contingencies|capital\s+commitments?"
        r"|commitments?\s+and\s+contingen|ind\s*as\s*37"
    ),
    "related_party": _rx(
        r"related\s+part(?:y|ies)|ind\s*as\s*24\b"
    ),
    "auditor_caro": _rx(
        r"independent\s+auditors?'?s?'?\s+report|key\s+audit\s+matters?"
        r"|emphasis\s+of\s+matter|\bcaro\b|\bcaro\s*2020"
        r"|(?<!secretarial\s)(?<!cost\s)(?<!corporate governance\s)auditors?'?s?'?\s+report"
        r"|annexure\s*['\"]?[a-c]?['\"]?\s+to\s+the\s+independent"
    ),
}

# Financial-note topics: strong patterns (safe for page zone / body / titles).
_TOPIC_STRONG_RX: Dict[str, "re.Pattern[str]"] = {
    "borrowings": _rx(r"\bborrowings\b"),
    "leases": _rx(r"ind\s*as\s*116|lease\s+liabilit(?:y|ies)|right[\s-]*of[\s-]*use\s+assets?"),
    "nci": _rx(r"non[\s-]*controlling\s+interests?|\bnci\b|minority\s+interests?"),
    "investments": _rx(
        r"non[\s-]*current\s+investments?|investments?\s+in\s+(?:associates?|joint|subsidiar)"
        r"|associates?\s+and\s+joint\s+ventures?|joint\s+ventures?"
    ),
    "esop": _rx(
        r"employee\s+(?:stock|share)\s+(?:option|purchase|based)|\besops?\b|\besos\b"
        r"|share[\s-]*based\s+payments?|ind\s*as\s*102"
    ),
}

# Looser patterns, only applied to isolated heading text (TOC titles and
# numbered note headings such as "13 Borrowings").
_TOPIC_HEADING_RX: Dict[str, "re.Pattern[str]"] = {
    "borrowings": _rx(r"\bborrowings?\b"),
    "leases": _rx(r"\bleases?\b|lease\s+liabilit|right[\s-]*of[\s-]*use"),
    "nci": _TOPIC_STRONG_RX["nci"],
    "investments": _rx(r"\binvestments?\b|\bassociates?\b|joint\s+ventures?"),
    "esop": _rx(
        r"employee\s+(?:stock|share)|\besops?\b|\besos\b|share[\s-]*based\s+payment"
        r"|stock\s+options?"
    ),
}

_NOTES_START_RX = _rx(
    r"notes?\s+(?:forming\s+part\s+of|to)\s+(?:the\s+)?"
    r"(?:(?P<std>standalone|separate)\s+|(?P<cons>consolidated)\s+)?"
    r"(?:ind\s*as\s+)?(?:financial\s+statements?|accounts)"
)

# Integer-numbered note headings only ("13 Borrowings", "Note 7: Leases").
# Decimal numbers (policy numbering such as 2.12) are intentionally excluded.
_NUM_HEADING_RX = re.compile(
    r"^[ \t]*(?:note[ \t]*(?:no\.?[ \t]*)?)?\d{1,3}[ \t]*[.:)\-]?[ \t]+"
    r"([A-Za-z][A-Za-z ,&()'/:\-]{2,70})[ \t]*$",
    re.IGNORECASE | re.MULTILINE,
)

_TOC_TAIL_RX = re.compile(
    r"[ \t.\u2026_\-]+(\d{1,3})(?:[ \t]*(?:-|\u2013|to)[ \t]*(\d{1,3}))?[ \t]*$"
)
_TOC_HEAD_RX = re.compile(r"^(\d{1,3})[ \t.\-:)]+(?=[A-Za-z])")
_PURE_NUM_RX = re.compile(r"^\s*(\d{1,3})\s*$")
_TOC_LINE_RX = re.compile(r"(?:\.{3,}|\u2026+|[ \t])\d{1,3}[ \t]*$")
_CONTENTS_RX = re.compile(r"\bcontents\b|\bindex\b")

_CTRL_RX = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\u00ad\u200b\ufeff]")
_SPACES_RX = re.compile(r"[ \t\u00a0]+")
_NEWLINES_RX = re.compile(r"\n{3,}")
_WS_RX = re.compile(r"\s+")
_APOS_TABLE = str.maketrans(
    {"\u2019": "'", "\u2018": "'", "\u00b4": "'", "`": "'", "\u201c": '"', "\u201d": '"'}
)


# --------------------------------------------------------------------------
# Boilerplate filter and high-signal scoring
# --------------------------------------------------------------------------
# Slogans that never carry valuation inputs.  A sentence containing one is dropped.
_SLOGAN_RX = _rx(
    r"viksit\s+bharat|future[\s-]*ready\s+enterprise|chairman'?s?\s+(?:statement|message|letter|address)"
    r"|message\s+from\s+(?:our\s+|the\s+)?chairman|letter\s+from\s+(?:our\s+|the\s+)?chairman"
    r"|amrit\s+kaal|aatmanirbhar|nation[\s-]*building"
    r"|creating\s+(?:enduring\s+|sustainable\s+)?value\s+for\s+(?:all\s+)?(?:our\s+)?stakeholders"
    r"|(?:esg|sustainability|net[\s-]*zero)\s+(?:vision|ambition|aspiration)s?"
    r"|our\s+(?:vision|purpose|aspiration)\s+(?:is|to)\b|dear\s+(?:shareholders|members|stakeholders)"
)
# A short heading line that only names a front-matter block.
_FRONT_HEADING_RX = _rx(
    r"^(?:the\s+)?(?:board\s+of\s+directors|chairman'?s?\s+(?:statement|message|letter|address)"
    r"|corporate\s+information|our\s+(?:vision|purpose)|message\s+from\s+the\s+chairman)\s*:?$"
)
_COVER_RX = _rx(r"integrated\s+(?:annual\s+)?report|annual\s+report\s+20\d{2}|report\s+and\s+accounts")
_SENTENCE_SPLIT_RX = re.compile(r"(?<=[.!?])\s+(?=[A-Z0-9\"'(])")

# Categories of operating evidence the valuation needs (each counted up to _SIGNAL_CAP times).
_SIGNAL_RXS: Tuple["re.Pattern[str]", ...] = (
    _rx(r"operating\s+margins?|ebit(?:da)?\s+margins?|ebit(?:da)?\b"),
    _rx(r"\bvolumes?\b|\bsales\s+volumes?\b|\bofftake\b"),
    _rx(r"\bpricing\b|price\s+realisations?|price\s+realizations?|\bexcise\b|\bpass[\s-]*through\b|\bduty\b"),
    _rx(r"\bcapex\b|capital\s+expenditure"),
    _rx(r"capital\s+employed|segment\s+(?:results?|revenues?|assets|performance)"),
    _rx(r"\bnet\s+sales\b|\bgross\s+margins?\b|\bcost\s+of\s+materials?\b"),
)
_SIGNAL_CAP = 3
_FRONT_MATTER_PAGES = 12  # cover and opening pages sit within the first dozen
_FRONT_BOARD_PAGES = 40  # Board of Directors profile pages are normally before the statutory reports
_MIN_SIGNAL_FOR_CONTENT = 3


def _signal_score(text: str) -> int:
    """Operating-evidence density: distinct categories hit, each up to _SIGNAL_CAP times."""
    if not text:
        return 0
    low = _norm(text)
    return sum(min(len(rx.findall(low)), _SIGNAL_CAP) for rx in _SIGNAL_RXS)


def _is_boilerplate_page(idx: int, text: str, total: int) -> bool:
    """True for front-matter / Chairman-letter / Board-profile pages with no operating evidence."""
    if not text:
        return False
    zone = _norm(text[:1200])
    signal = _signal_score(text)
    slogans = len(_SLOGAN_RX.findall(zone))
    if slogans and signal < _MIN_SIGNAL_FOR_CONTENT:
        return True
    if idx < _FRONT_MATTER_PAGES and signal < 2 and (
        len(text) < 700 or _COVER_RX.search(zone) or slogans or _SLOGAN_RX.search(_norm(text))
    ):
        return True
    head_line = zone.split("\n", 1)[0].strip()
    if idx < _FRONT_BOARD_PAGES and signal < _MIN_SIGNAL_FOR_CONTENT:
        first = text.strip().split("\n", 1)[0].strip().lower().translate(_APOS_TABLE)
        if _FRONT_HEADING_RX.match(first) or _FRONT_HEADING_RX.match(head_line):
            return True
    return False


def _strip_boilerplate(text: str) -> Tuple[str, int]:
    """Drop slogan sentences and bare front-matter heading lines; returns (clean_text, sentences_removed)."""
    if not text:
        return "", 0
    removed = 0
    kept_lines: List[str] = []
    for line in text.split("\n"):
        stripped = line.strip()
        if not stripped:
            kept_lines.append("")
            continue
        norm_line = stripped.lower().translate(_APOS_TABLE)
        if len(stripped) <= 60 and _FRONT_HEADING_RX.match(norm_line):
            removed += 1
            continue
        if not _SLOGAN_RX.search(norm_line):
            kept_lines.append(line)
            continue
        sentences = _SENTENCE_SPLIT_RX.split(stripped)
        good = [s for s in sentences if not _SLOGAN_RX.search(s.lower().translate(_APOS_TABLE))]
        removed += len(sentences) - len(good)
        if good:
            kept_lines.append(" ".join(good))
    out = _NEWLINES_RX.sub("\n\n", "\n".join(kept_lines)).strip()
    return out, removed


# --------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------
def _clean(text: str) -> str:
    """Normalise raw parser text without touching digits or punctuation."""
    if not text:
        return ""
    t = text.replace("\r\n", "\n").replace("\r", "\n")
    t = _CTRL_RX.sub("", t)
    t = _SPACES_RX.sub(" ", t)
    t = "\n".join(line.strip() for line in t.split("\n"))
    t = _NEWLINES_RX.sub("\n\n", t)
    return t.strip()


def _norm(text: str) -> str:
    """Lowercase, quote-normalised, whitespace-collapsed text for matching."""
    return _WS_RX.sub(" ", text.translate(_APOS_TABLE)).strip().lower()


def _classify(text: str, isolated: bool = False) -> Tuple[Set[str], Set[str], Optional[bool]]:
    """
    Return (section_keys, note_topics, notes_start_flag) for normalised text.
    notes_start_flag: None = no notes header, True = consolidated, False = other.
    isolated=True applies the looser heading patterns (titles / note headings).
    """
    sections: Set[str] = set()
    topics: Set[str] = set()
    for name, rx in _SECTION_RX.items():
        if rx.search(text):
            sections.add(name)
    topic_rx = _TOPIC_HEADING_RX if isolated else _TOPIC_STRONG_RX
    for name, rx in topic_rx.items():
        if rx.search(text):
            topics.add(name)
    notes: Optional[bool] = None
    m = _NOTES_START_RX.search(text)
    if m:
        notes = bool(m.group("cons"))
    return sections, topics, notes


def _looks_like_toc(text: str) -> bool:
    lines = [ln for ln in text.split("\n") if ln.strip()]
    hits = sum(1 for ln in lines if len(ln) <= 140 and _TOC_LINE_RX.search(ln))
    if hits >= 6:
        return True
    return hits >= 3 and bool(_CONTENTS_RX.search(text[:400].lower()))


# --------------------------------------------------------------------------
# Validation
# --------------------------------------------------------------------------
def _validate_pdf_bytes(pdf_bytes: Any) -> None:
    if pdf_bytes is None:
        raise ValueError("pdf_bytes is empty")
    if not isinstance(pdf_bytes, (bytes, bytearray, memoryview)):
        raise TypeError("pdf_bytes must be bytes, bytearray or memoryview")
    size = pdf_bytes.nbytes if isinstance(pdf_bytes, memoryview) else len(pdf_bytes)
    if size == 0:
        raise ValueError("pdf_bytes is empty")
    if size > MAX_PDF_BYTES:
        raise ValueError(
            f"PDF is {size} bytes, which exceeds the {MAX_PDF_BYTES} byte (25 MB) cap"
        )
    if b"%PDF" not in bytes(pdf_bytes[:1024]):
        raise ValueError("pdf_bytes does not look like a PDF (missing %PDF header)")


def _sanitize_fiscal_year(fiscal_year: Any) -> str:
    fy = re.sub(r"[^A-Za-z0-9_\-]", "", str(fiscal_year or "").strip())
    return fy or DEFAULT_FISCAL_YEAR


def _validate_max_pages(value: Any) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < 1:
        raise ValueError("max_pages_per_section must be an integer >= 1")
    return min(value, _HARD_MAX_PAGES_PER_SECTION)


# --------------------------------------------------------------------------
# Parser backends
# --------------------------------------------------------------------------
class _EncryptedPdfError(ValueError):
    pass


class _FitzBackend:
    name = "pymupdf"

    def __init__(self, buf: io.BytesIO) -> None:
        self._doc = None
        try:
            doc = _fitz.open(stream=buf, filetype="pdf")
        except TypeError:
            doc = _fitz.open(stream=buf.getvalue(), filetype="pdf")
        try:
            if getattr(doc, "needs_pass", False) and not doc.authenticate(""):
                raise _EncryptedPdfError("PDF is password protected")
            self.page_count = int(doc.page_count)
        except Exception:
            doc.close()
            raise
        self._doc = doc

    def get_toc(self) -> List[Tuple[int, str, int]]:
        try:
            raw = self._doc.get_toc(simple=True)
            return [(int(l), str(t), int(p)) for l, t, p in raw[:_MAX_TOC_ENTRIES]]
        except Exception as exc:
            _log.debug("embedded TOC unavailable: %s", exc)
            return []

    def page_text(self, idx: int) -> str:
        page = self._doc.load_page(idx)
        try:
            return page.get_text("text") or ""
        finally:
            page = None

    def close(self) -> None:
        doc, self._doc = self._doc, None
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass


class _PypdfBackend:
    name = "pypdf"

    def __init__(self, buf: io.BytesIO) -> None:
        reader = _PdfReader(buf, strict=False)
        if reader.is_encrypted:
            try:
                ok = reader.decrypt("")
            except Exception as exc:
                raise _EncryptedPdfError(f"PDF is encrypted and cannot be opened: {exc}")
            if not ok:
                raise _EncryptedPdfError("PDF is password protected")
        self._reader = reader
        self.page_count = len(reader.pages)

    def get_toc(self) -> List[Tuple[int, str, int]]:
        out: List[Tuple[int, str, int]] = []
        try:
            outline = self._reader.outline
        except Exception as exc:
            _log.debug("pypdf outline unavailable: %s", exc)
            return out

        def walk(items: Sequence[Any], level: int) -> None:
            if level > 8:
                return
            for item in items:
                if len(out) >= _MAX_TOC_ENTRIES:
                    return
                if isinstance(item, list):
                    walk(item, level + 1)
                    continue
                try:
                    page = self._reader.get_destination_page_number(item)
                    title = str(getattr(item, "title", "") or "")
                except Exception:
                    continue
                if page is None or page < 0:
                    continue
                out.append((level, title, int(page) + 1))

        try:
            walk(outline, 1)
        except Exception as exc:
            _log.debug("pypdf outline walk failed: %s", exc)
        return out

    def page_text(self, idx: int) -> str:
        return self._reader.pages[idx].extract_text() or ""

    def close(self) -> None:
        self._reader = None


def _open_backend(buf: io.BytesIO) -> Any:
    factories = []
    if _fitz is not None:
        factories.append(_FitzBackend)
    if _PdfReader is not None:
        factories.append(_PypdfBackend)
    if not factories:
        raise ImportError("ar_extractor needs PyMuPDF (pymupdf / fitz) or pypdf installed")
    errors: List[str] = []
    for factory in factories:
        buf.seek(0)
        try:
            return factory(buf)
        except _EncryptedPdfError:
            raise
        except Exception as exc:
            errors.append(f"{factory.name}: {exc}")
            _log.debug("backend %s failed: %s", factory.name, exc)
    raise ValueError("Unable to parse PDF (" + "; ".join(errors) + ")")


class _PageReader:
    """Cached, cleaned, length-capped page text by 0-based page index."""

    def __init__(self, backend: Any) -> None:
        self._backend = backend
        self._cache: Dict[int, str] = {}
        self.total = int(getattr(backend, "page_count", 0) or 0)
        self._boiler: Dict[int, bool] = {}

    def is_boilerplate(self, idx: int) -> bool:
        """Cached :func:`_is_boilerplate_page` verdict for a 0-based page index."""
        hit = self._boiler.get(idx)
        if hit is None:
            hit = _is_boilerplate_page(idx, self.get(idx), self.total)
            self._boiler[idx] = hit
        return hit

    def get(self, idx: int) -> str:
        cached = self._cache.get(idx)
        if cached is not None:
            return cached
        try:
            raw = self._backend.page_text(idx)
        except Exception as exc:
            _log.debug("page %d unreadable: %s", idx + 1, exc)
            raw = ""
        text = _clean(raw)[:_MAX_PAGE_CHARS]
        self._cache[idx] = text
        return text


# --------------------------------------------------------------------------
# Findings container
# --------------------------------------------------------------------------
class _Findings:
    def __init__(self) -> None:
        self.hits: Dict[str, List[int]] = defaultdict(list)
        self.ends: Dict[Tuple[str, int], int] = {}
        self.notes_starts: List[Tuple[int, bool]] = []
        self.analyzed: Set[int] = set()

    def add(self, key: str, idx: int, end: Optional[int] = None) -> None:
        lst = self.hits[key]
        if idx not in lst and len(lst) < _MAX_HITS_PER_KEY:
            lst.append(idx)
        if end is not None and end >= idx:
            self.ends[(key, idx)] = end

    def add_notes_start(self, idx: int, consolidated: bool) -> None:
        if len(self.notes_starts) < 64:
            self.notes_starts.append((idx, consolidated))

    def notes_start_eff(self) -> Optional[int]:
        """First consolidated notes page if known, else first notes page."""
        if not self.notes_starts:
            return None
        cons = [i for i, c in self.notes_starts if c]
        return min(cons) if cons else min(i for i, _ in self.notes_starts)

    def front_missing(self) -> bool:
        return any(not self.hits.get(k) for k in _FRONT_KEYS)

    def core_complete(self) -> bool:
        return all(self.hits.get(k) for k in _FRONT_KEYS + _NOTEISH_KEYS)

    def notes_pending(self, fallback_start: int) -> bool:
        eff = self.notes_start_eff()
        thr = eff if eff is not None else fallback_start
        keys = list(_NOTEISH_KEYS) + ["topic:" + t for t in _TOPIC_ORDER]
        for key in keys:
            if not any(h >= thr for h in self.hits.get(key, ())):
                return True
        return False


# --------------------------------------------------------------------------
# Tier 1: embedded PDF bookmarks
# --------------------------------------------------------------------------
def _register_title_hit(
    f: _Findings, title: str, start: int, end: Optional[int]
) -> bool:
    secs, topics, notes = _classify(_norm(title), isolated=True)
    if not (secs or topics or notes is not None):
        return False
    for s in secs:
        f.add(s, start, end)
    for t in topics:
        f.add("topic:" + t, start, end)
    if notes is not None:
        f.add_notes_start(start, notes)
    return True


def _harvest_embedded_toc(backend: Any, total: int, f: _Findings) -> None:
    toc = backend.get_toc()
    if not toc:
        return
    for i, (lvl, title, page) in enumerate(toc):
        if page < 1 or page > total:
            continue
        start = page - 1
        end: Optional[int] = None
        for j in range(i + 1, len(toc)):
            lvl2, _t2, page2 = toc[j]
            if lvl2 <= lvl and 1 <= page2 <= total and (page2 - 1) - start >= _MIN_HINT_SPAN:
                end = page2 - 2
                break
        _register_title_hit(f, title, start, end)


# --------------------------------------------------------------------------
# Tier 2: printed Table of Contents (first 15 pages)
# --------------------------------------------------------------------------
def _parse_printed_toc(reader: _PageReader, total: int) -> List[Tuple[str, int, Optional[int]]]:
    entries: List[Tuple[str, int, Optional[int]]] = []
    for idx in range(min(total, TOC_SCAN_PAGES)):
        text = reader.get(idx)
        if not text or not _looks_like_toc(text):
            continue
        lines = [ln for ln in text.split("\n") if ln.strip()]
        for i, line in enumerate(lines):
            if len(line) > 160:
                continue
            title: Optional[str] = None
            page: Optional[int] = None
            end: Optional[int] = None
            m = _TOC_TAIL_RX.search(line)
            if m and len(line[: m.start()].strip()) >= 3:
                title = line[: m.start()]
                page = int(m.group(1))
                end = int(m.group(2)) if m.group(2) else None
            else:
                mh = _TOC_HEAD_RX.match(line)
                if mh:
                    title = line[mh.end():]
                    page = int(mh.group(1))
                elif (
                    i + 1 < len(lines)
                    and _PURE_NUM_RX.match(lines[i + 1])
                    and re.search(r"[A-Za-z]{3}", line)
                ):
                    title = line
                    page = int(lines[i + 1].strip())
            if title is None or page is None or page < 1 or page > _MAX_PRINTED_PAGE:
                continue
            if end is not None and end < page:
                end = None
            entries.append((title.strip(), page, end))
    return entries


def _zone_keys(zone: str) -> Tuple[Set[str], Set[str], Optional[bool]]:
    secs, topics, notes = _classify(zone, isolated=False)
    _s2, topics2, _n2 = _classify(zone, isolated=True)
    return secs, topics | topics2, notes


def _calibrate_offset(
    reader: _PageReader,
    total: int,
    printed_page: int,
    expected: Tuple[Set[str], Set[str], Optional[bool]],
    best: Optional[int],
    allow_full: bool,
) -> Optional[int]:
    """Find physical_index - (printed_page - 1) by checking page headers."""
    if best is not None:
        candidates = [best, best + 1, best - 1, best + 2]
    elif allow_full:
        candidates = list(range(0, _PRINTED_OFFSET_MAX + 1))
    else:
        return None
    exp_secs, exp_topics, exp_notes = expected
    for off in candidates:
        idx = printed_page - 1 + off
        if not 0 <= idx < total:
            continue
        zone = _norm(reader.get(idx)[:_ZONE_CHARS])
        if not zone:
            continue
        secs, topics, notes = _zone_keys(zone)
        if (secs & exp_secs) or (topics & exp_topics) or (
            notes is not None and exp_notes is not None
        ):
            return off
    return None


def _harvest_printed_toc(reader: _PageReader, total: int, f: _Findings) -> None:
    entries = _parse_printed_toc(reader, total)
    if not entries:
        return
    best: Optional[int] = None
    full_failures = 0
    for k, (title, page, end_printed) in enumerate(entries):
        expected = _classify(_norm(title), isolated=True)
        if not (expected[0] or expected[1] or expected[2] is not None):
            continue
        off = _calibrate_offset(
            reader, total, page, expected, best, allow_full=full_failures < 2
        )
        if off is None:
            if best is None:
                full_failures += 1
            continue
        best = off
        start = page - 1 + off
        if not 0 <= start < total:
            continue
        if end_printed is None:
            for _t2, page2, _e2 in entries[k + 1:]:
                if page2 >= page + _MIN_HINT_SPAN:
                    end_printed = page2 - 1
                    break
        end_idx: Optional[int] = None
        if end_printed is not None:
            cand = end_printed - 1 + off
            if start <= cand < total:
                end_idx = cand
        for s in expected[0]:
            f.add(s, start, end_idx)
        for t in expected[1]:
            f.add("topic:" + t, start, end_idx)
        if expected[2] is not None:
            f.add_notes_start(start, expected[2])


# --------------------------------------------------------------------------
# Tier 3: lightweight header / note-heading scan
# --------------------------------------------------------------------------
def _analyze_page(f: _Findings, idx: int, text: str) -> None:
    zone = _norm(text[:_ZONE_CHARS])
    secs, topics, notes = _classify(zone, isolated=False)
    for s in secs:
        f.add(s, idx)
    for t in topics:
        f.add("topic:" + t, idx)
    if notes is not None:
        f.add_notes_start(idx, notes)
    for m in _NUM_HEADING_RX.finditer(text):
        heading = _norm(m.group(1))
        h_secs, h_topics, _n = _classify(heading, isolated=True)
        for s in h_secs:
            if s in _NOTEISH_KEYS or s in _FRONT_KEYS:
                f.add(s, idx)
        for t in h_topics:
            f.add("topic:" + t, idx)


def _scan_one(reader: _PageReader, f: _Findings, idx: int) -> None:
    if idx in f.analyzed:
        return
    f.analyzed.add(idx)
    text = reader.get(idx)
    if not text:
        return
    if idx < TOC_SCAN_PAGES and _looks_like_toc(text):
        return  # printed contents pages would match every section
    if reader.is_boilerplate(idx):
        return  # Chairman letter / cover / Board profile pages never locate a section
    _analyze_page(f, idx, text)


# --------------------------------------------------------------------------
# Page selection
# --------------------------------------------------------------------------
def _select_pages(f: _Findings, total: int, max_pages: int,
                  reader: Optional[_PageReader] = None) -> Dict[str, List[int]]:
    out: Dict[str, List[int]] = {name: [] for name in SECTION_NAMES}
    eff = f.notes_start_eff()

    def clean(hl: List[int]) -> List[int]:
        """Hits that are not front-matter boilerplate (all of them when none survives)."""
        if reader is None:
            return hl
        kept = [h for h in hl if not reader.is_boilerplate(h)]
        return kept or hl

    def richest(hl: List[int]) -> int:
        """Among the first few candidate headers, the one whose window carries the most operating evidence."""
        if reader is None or len(hl) < 2:
            return hl[0]
        best, best_score = hl[0], -1
        for h in hl[:4]:
            score = sum(_signal_score(reader.get(i)) for i in range(h, min(h + 3, total)))
            if score > best_score:
                best, best_score = h, score
        return best

    def first_hit(key: str, noteish: bool) -> Optional[int]:
        hl = clean(sorted(set(f.hits.get(key, ()))))
        if not hl:
            return None
        if noteish and eff is not None:
            after = [h for h in hl if h >= eff]
            if after:
                return after[0]
        if key in ("mda", "segments"):
            return richest(hl)
        return hl[0]

    def window(key: str, start: int) -> List[int]:
        end = start + max_pages - 1
        hint = f.ends.get((key, start))
        if hint is not None and hint >= start:
            end = min(end, hint)
        pages = list(range(start, min(end, total - 1) + 1))
        if reader is None:
            return pages
        target = len(pages)
        pages = [p for p in pages if not reader.is_boilerplate(p)]
        limit = hint if hint is not None and hint >= start else total - 1
        nxt = (pages[-1] if pages else start) + 1          # refill the slots boilerplate pages gave up
        while len(pages) < target and nxt <= min(limit, total - 1):
            if not reader.is_boilerplate(nxt):
                pages.append(nxt)
            nxt += 1
        return pages

    for name in _FRONT_KEYS:
        s = first_hit(name, noteish=False)
        if s is not None:
            out[name] = window(name, s)

    for name in _NOTEISH_KEYS:
        s = first_hit(name, noteish=True)
        if s is not None:
            out[name] = window(name, s)

    # financial_notes: round-robin across topics so one note cannot crowd out
    # the others (hit page first, then the page after it for spill-over).
    candidates: Dict[str, List[int]] = {}
    for topic in _TOPIC_ORDER:
        key = "topic:" + topic
        s = first_hit(key, noteish=True)
        if s is None:
            continue
        pages = [s]
        hint = f.ends.get((key, s))
        if s + 1 < total and (hint is None or hint >= s + 1) and not (
                reader is not None and reader.is_boilerplate(s + 1)):
            pages.append(s + 1)
        candidates[topic] = pages
    chosen: List[int] = []
    pos = 0
    while len(chosen) < max_pages:
        progressed = False
        for topic in _TOPIC_ORDER:
            pages = candidates.get(topic)
            if pages and pos < len(pages):
                progressed = True
                if pages[pos] not in chosen:
                    chosen.append(pages[pos])
                if len(chosen) >= max_pages:
                    break
        if not progressed:
            break
        pos += 1
    out["financial_notes"] = sorted(chosen)
    return out


# --------------------------------------------------------------------------
# Mode drivers
# --------------------------------------------------------------------------
def _annual_report_pages(
    reader: _PageReader,
    backend: Any,
    total: int,
    max_pages: int,
    t0: float,
) -> Dict[str, List[int]]:
    front_budget, total_budget = (
        _BUDGETS_PYMUPDF if backend.name == "pymupdf" else _BUDGETS_PYPDF
    )
    front_deadline = t0 + front_budget
    total_deadline = t0 + total_budget
    f = _Findings()

    # Tier 1 and 2: bookmarks, then the printed contents pages.
    _harvest_embedded_toc(backend, total, f)
    if not f.core_complete():
        _harvest_printed_toc(reader, total, f)

    # Tier 3a: front sections (MD&A, auditor report) by header matching.
    if f.front_missing():
        for idx in range(total):
            if time.perf_counter() > front_deadline:
                break
            _scan_one(reader, f, idx)
            if not f.front_missing():
                break

    # Tier 3b: notes-region sections, scanned from the notes start onward.
    eff = f.notes_start_eff()
    if eff is not None:
        region_start = eff
    else:
        auditor = sorted(f.hits.get("auditor_caro", ()))
        region_start = max((auditor[0] + 2) if auditor else 0, int(total * 0.35))
    region_start = max(0, min(region_start, total - 1))
    if f.notes_pending(region_start):
        for idx in range(region_start, total):
            if time.perf_counter() > total_deadline:
                break
            _scan_one(reader, f, idx)
            if not f.notes_pending(region_start):
                break

    return _select_pages(f, total, max_pages, reader)


def _short_filing_pages(
    reader: _PageReader, total: int, max_pages: int
) -> Dict[str, List[int]]:
    n = min(total, SHORT_FILING_MAX_PAGES)
    out: Dict[str, List[int]] = {SHORT_FILING_SECTION: []}
    for name in SECTION_NAMES:
        out[name] = []
    for idx in range(n):
        text = reader.get(idx)
        if not text:
            continue
        out[SHORT_FILING_SECTION].append(idx)
        secs, topics, _notes = _classify(_norm(text), isolated=False)
        names = set(secs)
        if topics:
            names.add("financial_notes")
        for name in names:
            if len(out[name]) < max_pages:
                out[name].append(idx)
    return out


# --------------------------------------------------------------------------
# Public API
# --------------------------------------------------------------------------
def extract_ar_sections(
    pdf_bytes: bytes,
    fiscal_year: str = DEFAULT_FISCAL_YEAR,
    max_pages_per_section: int = DEFAULT_MAX_PAGES_PER_SECTION,
) -> dict:
    """
    Slice an Indian Annual Report (or short results / concall PDF) in memory.

    Returns:
        {
            "fiscal_year": str,
            "parser_used": "pymupdf" | "pypdf",
            "doc_mode": "annual_report" | "short_filing",
            "total_pages": int,
            "extracted_pages_count": int,
            "token_savings_pct": float,
            "elapsed_sec": float,
            "sections": {section_name: [{"page_num", "page_id", "text"}, ...]},
            "page_index": {page_id: text},
            "boilerplate_pages_excluded": [page_id, ...],
            "boilerplate_sentences_removed": int,
        }

    Raises:
        ValueError: empty input, input above MAX_PDF_BYTES, not a PDF,
            encrypted PDF, unreadable PDF, or invalid max_pages_per_section.
        ImportError: neither PyMuPDF nor pypdf is installed.
    """
    t0 = time.perf_counter()
    fy = _sanitize_fiscal_year(fiscal_year)
    max_pages = _validate_max_pages(max_pages_per_section)
    _validate_pdf_bytes(pdf_bytes)

    buf = io.BytesIO(pdf_bytes)
    backend: Any = None
    try:
        backend = _open_backend(buf)
        total = int(backend.page_count)
        if total <= 0:
            raise ValueError("PDF contains no pages")
        reader = _PageReader(backend)

        if total <= SHORT_FILING_MAX_PAGES:
            doc_mode = "short_filing"
            picks = _short_filing_pages(reader, total, max_pages)
        else:
            doc_mode = "annual_report"
            picks = _annual_report_pages(reader, backend, total, max_pages, t0)

        sections: Dict[str, List[Dict[str, Any]]] = {}
        used: Dict[int, str] = {}
        excluded_pages: Set[int] = set()
        removed_sentences = 0
        cleaned: Dict[int, str] = {}
        for name, indices in picks.items():
            chunks: List[Dict[str, Any]] = []
            for idx in sorted(set(indices)):
                if idx not in cleaned:
                    if doc_mode == "annual_report" and reader.is_boilerplate(idx):
                        excluded_pages.add(idx)
                        cleaned[idx] = ""
                    else:
                        cleaned[idx], n_removed = _strip_boilerplate(reader.get(idx))
                        removed_sentences += n_removed
                text = cleaned[idx]
                if not text:
                    continue
                chunks.append(
                    {"page_num": idx + 1, "page_id": f"AR_{fy}_p{idx + 1}", "text": text}
                )
                used[idx] = text
            sections[name] = chunks

        page_index = {f"AR_{fy}_p{idx + 1}": used[idx] for idx in sorted(used)}
        extracted = len(page_index)
        savings = max(0.0, round((1.0 - extracted / float(total)) * 100.0, 1))

        return {
            "fiscal_year": fy,
            "parser_used": backend.name,
            "doc_mode": doc_mode,
            "total_pages": total,
            "extracted_pages_count": extracted,
            "token_savings_pct": savings,
            "elapsed_sec": round(time.perf_counter() - t0, 3),
            "sections": sections,
            "page_index": page_index,
            "boilerplate_pages_excluded": [f"AR_{fy}_p{i + 1}" for i in sorted(excluded_pages)],
            "boilerplate_sentences_removed": removed_sentences,
        }
    finally:
        if backend is not None:
            backend.close()
        buf.close()


def format_sections_for_llm(
    ar_extract: dict,
    section_names: Optional[List[str]] = None,
    max_chars: int = 45000,
) -> str:
    """
    Render extracted pages as cleanly delimited blocks:

        === mda ===
        [AR_FY26_p142]
        <page text>

    Each page appears once even when several sections share it. Output is
    never longer than max_chars; a page that does not fit is truncated.
    """
    if not isinstance(ar_extract, dict):
        return ""
    if isinstance(max_chars, bool) or not isinstance(max_chars, int) or max_chars <= 0:
        return ""
    sections = ar_extract.get("sections")
    if not isinstance(sections, dict):
        return ""

    if section_names is None:
        names = [n for n in sections if n != SHORT_FILING_SECTION]
        if SHORT_FILING_SECTION in sections:
            names.append(SHORT_FILING_SECTION)
    elif isinstance(section_names, str):
        names = [section_names]
    else:
        names = list(section_names)

    out: List[str] = []
    used = 0
    seen: Set[str] = set()
    done = False
    for name in names:
        if done:
            break
        chunks = sections.get(name)
        if not isinstance(chunks, list):
            continue
        pending = [
            c for c in chunks
            if isinstance(c, dict) and c.get("page_id") and c["page_id"] not in seen
        ]
        if not pending:
            continue
        banner = f"=== {name} ===\n"
        if used + len(banner) + 100 > max_chars:
            break
        out.append(banner)
        used += len(banner)
        for chunk in pending:
            page_id = str(chunk["page_id"])
            seen.add(page_id)
            header = f"[{page_id}]\n"
            text = str(chunk.get("text") or "")
            block = header + text + "\n\n"
            if used + len(block) <= max_chars:
                out.append(block)
                used += len(block)
                continue
            room = max_chars - used - len(header) - len(_TRUNC_MARK)
            if room > 80:
                out.append(header + text[:room].rstrip() + _TRUNC_MARK)
                used = max_chars
            done = True
            break
    return "".join(out).rstrip()[:max_chars]


def lookup_page_text(ar_extract: dict, page_id: str) -> str:
    """Return raw page text for a citation ID such as 'AR_FY26_p142', or ''."""
    if not isinstance(ar_extract, dict) or not isinstance(page_id, str):
        return ""
    index = ar_extract.get("page_index")
    if not isinstance(index, dict):
        return ""
    value = index.get(page_id.strip().strip("[]").strip(), "")
    return value if isinstance(value, str) else ""
