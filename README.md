# MANTIS

**Deterministic Equity Valuation and Research Terminal for Indian Equities**

![Python 3.12](https://img.shields.io/badge/Python-3.12-18181B?style=flat-square&logo=python&logoColor=F4F4F5)
![Streamlit](https://img.shields.io/badge/Streamlit-1.50%2B-EF4444?style=flat-square&logo=streamlit&logoColor=F4F4F5)
![Architecture](https://img.shields.io/badge/Engine-100%25%20Deterministic%20Zero--AI-10B981?style=flat-square)
![Tests](https://img.shields.io/badge/Test%20Suite-10%2F10%20Passing-10B981?style=flat-square)

MANTIS is a zero-AI financial engineering and forensic valuation workbench built for NSE and BSE listed companies. It ingests consolidated Screener.in Excel exports or Yahoo Finance feeds, routes each business to the appropriate valuation framework, runs 28 automated accounting and governance checks, and exports a synced institutional pack where every number across the web terminal, live-formula Excel model, one-page IC tear sheet, and six-page equity research PDF reconciles through a single hash-locked `TruthObject`.

**[Launch Live Terminal](https://YOUR-STREAMLIT-URL.streamlit.app)** | Built-in offline samples (`Conglomerate`, `Private Bank`, `Cyclical Metals`) let you test every workflow in one click without uploading a file.

---

## Why MANTIS Exists

Standard DCF templates frequently break on real Indian filings. They pair stale March balance sheets with September TTM earnings, double-count Ind AS 116 lease liabilities inside borrowings, allow one-off demerger gains to distort multi-year cash conversion, or pass numbers through generative LLMs that drift between the model and the memo.

MANTIS removes black-box AI from the valuation stack completely. Every figure is mathematically auditable, anchored to the valuation date, and verified under a single cryptographic truth hash (`100% MATH VERIFIED (DETERMINISTIC)`).

---

## Dual Workspace Design

| Workspace | Visual Mode | Purpose |
| :--- | :--- | :--- |
| **IB Tool** | Obsidian & Crimson | Valuation verdict, EV-to-Equity waterfall, 10-year FCFF or Excess Return modeling, SOTP routing, sensitivity grids, Monte Carlo trials, and live-formula Excel generation |
| **Equity Research** | Obsidian & Emerald | Institutional coverage layout, financial quality and capital allocation forensics, peer triangulation, verbatim page-cited Annual Report extracts, and 6-page PDF report generation |
| **Valuation Guide** | Obsidian Bento Grid | Plain-English interactive glossary covering all 21 core valuation drivers, rupee examples, and override rules |

---

## Core Quantitative and Forensic Features

* **Automatic Sector Routing** directs companies across Standard Corporate FCFF DCF, Excess Return on Equity for banks and lenders, cycle-normalized cash flows for metals and commodities, and Sum-of-the-Parts (SOTP) flags for conglomerates.
* **Interim H1 Balance Sheet and TTM Alignment** anchors operating invested capital, net debt, leases, interest coverage, peer EBITDA, and accretion clocks to the exact valuation-date balance sheet when interim H1 data is active.
* **28 Automated Forensic and Governance Checks** screen for Ind AS 116 lease double-counting, anomalous demerger or zero-CapEx rows, reinvestment fade consistency, dividend coverage, terminal value dominance, and peer multiple divergence.
* **Pure-Python Annual Report Scanner** extracts verbatim, page-cited MD&A, segment performance, and financial note excerpts directly from uploaded PDF annual reports without external LLM APIs or keys.
* **Human Judgment Priority Matrix** ranks the exact high-impact assumptions requiring analyst override rather than hiding model sensitivities behind a single point estimate.

---

## Architecture Pipeline

```text
Screener.in (.xlsx) / NSE-BSE Ticker / Optional Annual Report (.pdf)
                                 |
                                 v
                ingest.py  +  ar_extractor.py
                                 |
                                 v
           sector_router.py  +  damodaran_data.py
                                 |
                                 v
      dcf_engine.py  (Valuation + 28 Live Governance Checks)
                                 |
                                 v
             truth_object.py  (Hash-Locked Single Source)
                                 |
        +------------------------+------------------------+
        |                        |                        |
        v                        v                        v
  Web Terminal             Excel & IC Pack         Equity Research Pack
  (ib_view.py,             (excel_builder.py,      (research_narrative.py,
   research_view.py,        excel_sotp.py,          research_charts.py,
   guide_page.py)           pdf_tearsheet.py)       research_pdf.py)
