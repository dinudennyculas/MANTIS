"""MANTIS Valuation Guide and Glossary. Engineered by Dinu Denny Culas.

A reading page that teaches every valuation driver from first principles, plus two small
interactive models (WACC sensitivity, ROIC versus WACC). It reuses ui_theme for colours,
section headers, metric cards and Plotly styling, so the IB Tool and Equity Research accents both work.

Wiring in app.py:
    * call ui_theme.inject_theme(mode) on every rerun, as for every other page
    * route to the guide when st.query_params.get("view") == "guide"
    * var, section = guide_page.focus_from_query_params()
      guide_page.render_guide_page(mode, var, section)
    * under any input slider: st.slider(..., help=guide_page.driver_help("wacc")[0])
                              guide_page.render_driver_links("wacc")

Money is in INR Crores unless a label says otherwise. All example numbers are illustrative.
"""
from __future__ import annotations

import html

import plotly.graph_objects as go
import streamlit as st

import ui_theme

__all__ = [
    "GUIDE_VARIABLES",
    "GUIDE_CHAPTERS",
    "driver_help",
    "render_driver_links",
    "focus_from_query_params",
    "render_guide_page",
]

# ---------------------------------------------------------------- Chapters
CH_GROWTH = "Growth & Margins"
CH_REINVEST = "Reinvestment & Efficiency"
CH_RISK = "Risk & Discount Rate"
CH_BRIDGE = "Enterprise-to-Equity Bridge"
CH_CHECKS = "Valuation Cross-Checks & Routes"

GUIDE_CHAPTERS: tuple[tuple[str, str], ...] = (
    (CH_GROWTH, "How fast sales grow and how much of each rupee of sales becomes operating profit"),
    (CH_REINVEST, "What it costs to grow, and what the business earns on the money it puts back in"),
    (CH_RISK, "The yearly return investors demand, and the pieces that build it"),
    (CH_BRIDGE, "Turning the value of the whole business into the value of the shares"),
    (CH_CHECKS, "Independent checks and alternative routes that test whether the answer makes sense"),
)

UP, DOWN, CTX = "Higher -> Higher Value", "Higher -> Lower Value", "Context-Dependent"
_TAG_KIND = {UP: "up", DOWN: "down", CTX: "ctx"}
_ENTRY_KEYS = ("chapter", "title", "short_help", "plain_meaning", "when_to_change",
               "how_it_moves_value", "direction_tag")


def _entry(chapter: str, title: str, short_help: str, plain_meaning: str,
           when_to_change: str, how_it_moves_value: str, direction_tag: str) -> dict:
    return dict(chapter=chapter, title=title, short_help=short_help, plain_meaning=plain_meaning,
                when_to_change=when_to_change, how_it_moves_value=how_it_moves_value,
                direction_tag=direction_tag)


# ---------------------------------------------------------------- Knowledge base
GUIDE_VARIABLES: dict[str, dict] = {
    # ---- 1. Growth & Margins
    "initial_rev_growth": _entry(
        CH_GROWTH, "Initial revenue growth",
        "How fast sales grow in the first forecast year, before the rate fades toward the long run. "
        "Change it only when you know something the last few years of data do not show.",
        "This is simply how much bigger next year's sales will be than this year's. Take a packaged "
        "foods company with revenue of INR 2,000 Cr. At 12% initial growth, next year's sales are "
        "INR 2,240 Cr. MANTIS starts from this number and fades it gently toward the long run rate, "
        "because no company outgrows the economy forever.",
        "Leave Auto-Pilot alone when the last three to five years of growth were steady and nothing "
        "about the business has changed. Override it after a merger or demerger, when a new plant "
        "is about to start, after a regulatory shock, or when the last year was a one-off rebound "
        "that Auto-Pilot would otherwise copy forward.",
        "Higher initial growth lifts every future cash flow, so value rises. The effect compounds, "
        "because each year's larger revenue becomes the base for the next year. An error of a few "
        "points here repeats through the whole fade period, so it can move value noticeably.",
        UP),
    "target_ebit_margin": _entry(
        CH_GROWTH, "Target EBIT margin",
        "The operating profit margin the business settles at by the end of the forecast. Raise it "
        "only when there is a clear reason margins can improve, such as scale or pricing power.",
        "EBIT margin is operating profit as a share of sales, before interest and tax. If a paint "
        "company sells INR 1,000 Cr and keeps INR 160 Cr after running costs, its EBIT margin is 16%. "
        "The target margin is where MANTIS lets that figure settle as the business matures. Think of "
        "it as how many paise of every rupee of sales end up as operating profit.",
        "Stay on Auto-Pilot when the margin has been stable, or when the sector clearly caps it, "
        "since high margins attract competitors. Override it for a turnaround, when management has "
        "a credible cost plan, or when the latest year is distorted by a one-time cost or gain.",
        "Higher margin means more profit from the same sales, and value rises roughly in proportion "
        "to after tax operating profit. Moving from 16% to 18% on INR 1,000 Cr of sales adds about "
        "INR 20 Cr of operating profit every year. It applies to every future year, so it is among "
        "the most powerful drivers and any lift needs a reason.",
        UP),
    "use_ttm_anchor": _entry(
        CH_GROWTH, "Trailing twelve months starting point",
        "Starts the forecast from the latest four quarters instead of the last full financial year. "
        "Keep it on when recent quarters differ a lot from the last annual report.",
        "Indian companies report on an April to March year. If you value a company in December, the "
        "last annual report is already nine months old. Trailing twelve months, or TTM, adds up the "
        "latest four quarters so the starting line is current. If a retailer did INR 4,000 Cr in its "
        "last full year but its latest four quarters add up to INR 4,600 Cr, TTM starts from the "
        "fresher number.",
        "Leave it on when quarterly data is available and the business is growing, shrinking or "
        "changing fast. Switch it off when the latest quarters hold a large one-off, such as an asset "
        "sale or a write-off, that you cannot clean out, or when your data source has annual numbers only.",
        "In a growing company the TTM figure is higher than last year's, so starting from it raises "
        "value. In a shrinking company it lowers value. It does not change your story about the "
        "future, only how fresh the starting line is.",
        CTX),

    # ---- 2. Reinvestment & Efficiency
    "sales_to_capital": _entry(
        CH_REINVEST, "Sales to capital ratio",
        "How many rupees of extra sales each rupee of new investment produces. A higher ratio makes "
        "growth cheaper and lifts value. Override only for a business unusually light or heavy on capital.",
        "Growth is never free. To sell more, a company builds plants, stocks inventory or funds "
        "customer credit. The sales to capital ratio says how much extra revenue each invested rupee "
        "brings. If a cement maker needs INR 100 Cr of new capital to add INR 80 Cr of sales, the "
        "ratio is 0.8. A software services firm might add INR 300 Cr of sales for the same INR 100 Cr, "
        "a ratio of 3.0. MANTIS uses it to work out how much cash must be ploughed back to deliver "
        "your growth forecast.",
        "Stay on Auto-Pilot, which leans on sector evidence, in most cases. Override when the company "
        "differs clearly from its peers, for example one about to open a large plant (a lower ratio "
        "for a few years) or one shifting to an asset light model (a higher ratio).",
        "A higher ratio means less reinvestment is needed for the same growth, so more of each year's "
        "profit becomes free cash flow and value rises. A lower ratio does the opposite. The effect "
        "grows with the growth rate: at 3% growth it barely matters, at 20% growth it matters a lot.",
        UP),
    "terminal_roic": _entry(
        CH_REINVEST, "Terminal return on invested capital",
        "The return the company earns on new investment once it is mature. When it equals WACC, growth "
        "adds no value. Put it above WACC only for a business with a lasting competitive edge.",
        "ROIC measures the profit a company makes for every rupee put into the business. If a company "
        "invests INR 100 Cr and earns INR 14 Cr of after tax operating profit a year, its ROIC is 14%. "
        "Terminal ROIC is the return on money invested after the forecast ends, in the steady state. "
        "A strong brand or a network that is hard to copy can hold it above the cost of capital for a "
        "long time. Without such an edge, competition pulls it down toward the cost of capital.",
        "Auto-Pilot usually keeps terminal ROIC close to WACC, which is the cautious and defensible "
        "choice. Override upward only for durable advantages such as a dominant consumer brand, a "
        "regulated monopoly or a deep cost moat, and be ready to say why competitors cannot copy it.",
        "Higher ROIC means each rupee of growth needs less reinvestment, so more cash is free and "
        "value rises. When ROIC equals WACC, growth is value neutral. When ROIC is below WACC, growth "
        "destroys value. The ROIC versus WACC model at the bottom of this page shows it live.",
        UP),
    "reinvestment_rate": _entry(
        CH_REINVEST, "Reinvestment rate",
        "The share of operating profit put back into the business to fund growth. It is normally "
        "derived from growth and sales to capital, so override it only to test a specific spending plan.",
        "Reinvestment rate is the slice of after tax operating profit that is ploughed back instead of "
        "paid out. If a company earns INR 500 Cr of after tax operating profit and invests INR 200 Cr "
        "in new capacity and working capital, the rate is 40%. The remaining INR 300 Cr is free cash "
        "flow to the firm. In MANTIS it links growth to its cost: faster growth needs a higher rate.",
        "Leave it derived from your growth and capital efficiency inputs. Override it only when "
        "management has an announced capital spending plan of a known size and you want the forecast "
        "to respect it.",
        "Holding growth fixed, a higher reinvestment rate shrinks the cash available today, so value "
        "falls. If the extra investment buys growth at a return above WACC, value can rise instead. "
        "Reinvesting at a return below WACC burns value even though it looks like growth.",
        CTX),

    # ---- 3. Risk & Discount Rate
    "wacc": _entry(
        CH_RISK, "Weighted average cost of capital (WACC)",
        "The yearly return investors demand to fund the company, used to bring future cash flows back "
        "to today. A higher WACC lowers value. Auto-Pilot builds it from the pieces below, so change those first.",
        "WACC is the price tag on the money behind the business, blending what shareholders and lenders "
        "each want. If a company is funded 80% by shareholders who want 13% and 20% by lenders who "
        "effectively pay 7% after tax, WACC is 0.8 x 13% + 0.2 x 7% = 11.8%. A rupee arriving later is "
        "worth less than a rupee today, because you could earn WACC on it in the meantime. At 11.8%, "
        "INR 100 Cr arriving in a year is worth about INR 89.4 Cr today.",
        "Stay on Auto-Pilot, which builds WACC from the risk free rate, beta, equity risk premium and "
        "your capital mix. Override it directly only for a quick what if, or when an investment "
        "committee fixes the hurdle rate. For a normal change of view, adjust the underlying pieces so "
        "the logic stays visible.",
        "Higher WACC discounts future cash flows harder, so value falls, and cash flows far in the "
        "future suffer most. In the WACC curve below, moving from 11% to 12% cuts the value of ten "
        "years of INR 100 Cr by about 4%.",
        DOWN),
    "risk_free_rate": _entry(
        CH_RISK, "Risk free rate",
        "The return on a government bond, the floor under every other return. For INR cash flows the "
        "natural choice is the 10 year Indian government bond yield. Higher rates raise WACC and lower value.",
        "The risk free rate is what you earn for taking no risk at all. In India the nearest thing is "
        "the yield on a 10 year government bond. If it is 7%, every company must offer more than 7%, "
        "otherwise you would simply buy the bond. Every other return in the model is built on top of "
        "it. It must be in the same currency as your cash flows, and since MANTIS values in INR, it is "
        "an INR rate.",
        "Leave Auto-Pilot alone unless the quoted yield is stale or you are testing a scenario. Do not "
        "mix a US treasury yield with INR cash flows, because the inflation gap between the two "
        "currencies would distort value.",
        "A higher risk free rate lifts the cost of equity point for point, so WACC rises and value "
        "falls. It usually comes with higher inflation expectations, so check that your growth forecast "
        "is consistent. Terminal growth should stay at or below this rate.",
        DOWN),
    "beta": _entry(
        CH_RISK, "Beta",
        "How strongly the stock tends to swing compared with the overall market. Above 1 means riskier "
        "than the market and a higher cost of equity. Override only if the sector beta looks wrong for this company.",
        "Beta measures how much a business moves when the market moves. A beta of 1 moves with the "
        "market. A beta of 1.3 tends to rise 13% when the market rises 10% and fall 13% when it falls "
        "10%. A cement maker or a bank, whose profits swing with the economy, usually has a higher beta "
        "than a packaged foods firm or a utility with steady demand. A sector based beta, adjusted for "
        "the company's own debt, is usually steadier than one stock's raw price history.",
        "Stay on Auto-Pilot when the company is a pure play in its sector. Override when the business "
        "mix has changed a lot recently, when the stock trades thinly (raw betas are unreliable), or "
        "when the company carries far more debt than its peers.",
        "Higher beta raises the cost of equity. With a risk free rate of 7% and an equity risk premium "
        "of 6%, a beta of 1.0 gives 13% and a beta of 1.3 gives 14.8%. That lifts WACC and lowers value.",
        DOWN),
    "erp": _entry(
        CH_RISK, "Equity risk premium",
        "The extra return investors want for owning shares instead of a risk free bond. It is a market "
        "wide number, so change it only when you hold a deliberate view on market risk.",
        "The equity risk premium, or ERP, is the reward for taking stock market risk instead of parking "
        "money in a government bond. If bonds give 7% and investors want 13% from shares on average, "
        "the ERP is 6%. For India it is usually set higher than for the US, because investors also ask "
        "to be paid for country level risk such as currency and policy swings. Every company's cost of "
        "equity includes it, scaled up or down by the company's beta.",
        "Treat it as a market wide setting, not a company setting. Leave Auto-Pilot alone for a single "
        "stock valuation. Change it when you are deliberately stress testing, or when you want every "
        "valuation to reflect one house view. Never lower it just to make one stock look cheaper.",
        "Higher ERP lifts the cost of equity for every company, more so for high beta companies. Value "
        "falls, and growth companies whose cash arrives late fall the most.",
        DOWN),
    "esg_premium": _entry(
        CH_RISK, "ESG risk premium",
        "An optional add-on to the discount rate for governance, environmental or social risks that "
        "could hurt cash flows. Use it sparingly and only for a risk you can name.",
        "Sometimes a company carries a risk that beta does not capture, such as a promoter with a weak "
        "governance record, a mine with pollution liabilities or a pending environmental penalty. The "
        "ESG premium lets you add a small amount, say 0.5 percentage points, to the discount rate. For "
        "a company with a WACC of 11.0%, the adjusted rate becomes 11.5%.",
        "Keep it at zero by default. Add a premium only when you can name the specific risk and explain "
        "why it is not already in your cash flows. If you can estimate the cost of the risk in rupees, "
        "it is cleaner to cut the cash flows than to nudge the discount rate.",
        "Each extra point of premium raises WACC and lowers value, with the same shape as the WACC curve "
        "below. Treat it as a flag for a named risk, not a free knob, because it is easy to use as a "
        "way to reach the answer you wanted.",
        DOWN),

    # ---- 4. Enterprise-to-Equity Bridge
    "debt_ex_leases": _entry(
        CH_BRIDGE, "Debt excluding leases",
        "Borrowings from banks and bondholders, with lease obligations kept on their own line. It is "
        "subtracted from enterprise value to reach equity value.",
        "The DCF first values the whole business, called enterprise value, which belongs to lenders and "
        "shareholders together. To find what is left for shareholders, subtract what lenders are owed. "
        "If a company's enterprise value is INR 10,000 Cr and it owes INR 1,500 Cr of bank loans and "
        "bonds, INR 1,500 Cr goes to lenders. Leases sit on a separate line so they are not counted twice.",
        "Leave Auto-Pilot alone when you are using the latest balance sheet. Override with a newer "
        "figure from a quarterly result, or to add debt like items the data feed missed, such as "
        "promoter guarantees that are likely to be called.",
        "Every extra rupee of debt is a rupee less for shareholders, so equity value falls by the same "
        "amount as debt rises, for a given enterprise value.",
        DOWN),
    "lease_liabilities": _entry(
        CH_BRIDGE, "Lease liabilities",
        "The present value of rent commitments under long leases, treated as debt. Keep it consistent "
        "with how operating profit is measured.",
        "Under Ind AS 116, long leases for stores, warehouses or aircraft appear on the balance sheet "
        "as a liability. A retailer that rents its stores and owes INR 800 Cr of future rent, in today's "
        "money, has INR 800 Cr of lease debt. Treating leases as debt means the rent is not deducted "
        "again as an operating cost: profit is measured before lease interest, and the liability is "
        "deducted in the bridge.",
        "Leave it as reported unless leases are large relative to borrowings, which is common for "
        "retailers, airlines and hospitals. Override only if the data feed has missed a large lease or "
        "counted one twice.",
        "More lease liabilities mean less value left for shareholders, so equity value falls rupee for "
        "rupee. If you leave leases out, an asset heavy renter looks cheaper to own than it really is.",
        DOWN),
    "nci_market_value": _entry(
        CH_BRIDGE, "Minority interest at market value",
        "The value of subsidiary shares owned by outside investors, not by the parent. It is deducted "
        "because consolidated profit includes cash that belongs to them.",
        "When a parent consolidates a subsidiary it owns 70% of, it reports 100% of the subsidiary's "
        "cash flows, but 30% belongs to other shareholders. That slice is the non controlling interest, "
        "or NCI. If the subsidiary is worth INR 2,000 Cr, outside holders own INR 600 Cr of it, and that "
        "amount must come off before reaching the parent's shareholders. Use market value where you "
        "can, because book value often understates it.",
        "Leave Auto-Pilot alone for companies with no subsidiaries or tiny minority holdings. Override "
        "when a subsidiary is listed (use its market cap times the outside holding), or when a fair "
        "value of the subsidiary is far above its book value.",
        "A higher NCI value means a bigger slice of the consolidated business belongs to others, so "
        "equity value for the parent's shareholders falls. Using book value for a highly profitable "
        "subsidiary can overstate your answer.",
        DOWN),
    "non_op_investments": _entry(
        CH_BRIDGE, "Non operating investments and cash",
        "Cash, deposits and investments that earn money outside the core business. They are added to "
        "enterprise value because the operating cash flows do not include them.",
        "A DCF values what the business does. Idle cash and stakes in other companies are not part of "
        "the operating cash flows, so they are added separately. If a company holds INR 1,200 Cr in "
        "cash and deposits and a INR 300 Cr stake in an associate, INR 1,500 Cr is added to the "
        "operating value.",
        "Leave Auto-Pilot alone for plain cash and deposits. Override when listed investments have "
        "moved in price since the balance sheet date, or when part of the cash is trapped, for example "
        "held in a foreign subsidiary or needed for working capital, and you want to count only part of it.",
        "More non operating assets mean more value for shareholders, rupee for rupee, if the assets are "
        "truly liquid and fairly valued. Over counting trapped or overvalued assets is a common way to "
        "inflate a result.",
        UP),
    "holdco_discount": _entry(
        CH_BRIDGE, "Holding company discount",
        "A haircut applied when a company's value mostly sits in stakes in other companies. Markets "
        "often price such structures below the sum of their parts.",
        "Some groups own stakes in many listed and unlisted companies through one holding company. "
        "Shares of such holding companies often trade below what the underlying stakes are worth, "
        "because investors face extra tax on dividends, have no control over the cash and see a "
        "complicated structure. If the stakes add up to INR 10,000 Cr and you apply a 20% discount, "
        "the value assigned to shareholders is INR 8,000 Cr.",
        "Leave it at zero for ordinary operating companies. Apply a discount to pure holding companies "
        "and to groups whose value is mostly stakes in others. Choose a number you can defend, such as "
        "the long run gap for similar holding companies, and keep it consistent across valuations.",
        "A bigger discount directly lowers the value of the holdings and so lowers value per share. It "
        "does not change the underlying businesses. It reflects how the market tends to price the structure.",
        DOWN),

    # ---- 5. Valuation Cross-Checks & Routes
    "reverse_dcf": _entry(
        CH_CHECKS, "Reverse DCF",
        "Works backward from today's price to find the growth and margins the market is already "
        "pricing in. Use it to test whether your forecast is more or less hopeful than the market's.",
        "A normal DCF takes your assumptions and returns a value. A reverse DCF flips it: it takes the "
        "current price and asks which assumptions would justify it. If a stock has a market cap of "
        "INR 50,000 Cr, the reverse DCF might show that the price needs 18% growth for ten years. Then "
        "you can ask whether that is believable. It is a reality check, not a forecast.",
        "Run it whenever your DCF value is far from the market price, in either direction. Do not "
        "override its output. Use it to challenge your own inputs. If the market needs heroic growth to "
        "justify the price, the stock may be expensive. If it needs almost nothing, you may have found "
        "a bargain, or you may be missing a risk.",
        "It does not change intrinsic value. It shows how demanding the market's expectations are. "
        "When the implied growth or margin is higher than your forecast, the market is more optimistic "
        "than you are.",
        CTX),
    "football_field": _entry(
        CH_CHECKS, "Football field",
        "A chart that lines up several valuation methods as ranges on one scale, so you can see where "
        "they agree and where they do not.",
        "No single method is right. A football field draws each method as a horizontal bar: the DCF "
        "range, a range from peer multiples, the 52 week trading range and so on. Where the bars "
        "overlap, the evidence agrees. If the DCF says INR 800 to 950 per share, peer multiples say "
        "INR 700 to 900 and the stock trades at INR 850, the overlap near INR 850 gives comfort. If one "
        "bar sits far away, ask why.",
        "Use it as a cross check after finalising your inputs, not as a place to adjust them. Do not "
        "tweak the DCF just to move its bar into the overlap. If a bar sits far from the rest, "
        "investigate the assumption behind it.",
        "It does not change intrinsic value, but it shows how much confidence the value deserves. A "
        "tight cluster of methods means higher confidence. A wide spread means the answer depends on "
        "which method you trust.",
        CTX),
    "sotp": _entry(
        CH_CHECKS, "Sum of the parts (SOTP)",
        "Values each business segment separately and adds them up. Use it for groups whose divisions "
        "deserve very different multiples or growth rates.",
        "A group with a retail arm, a telecom arm and an energy arm should not be valued as one blob, "
        "because each grows and earns differently. SOTP values each part on its own terms and adds "
        "them. Say segment A is worth INR 6,000 Cr, B is INR 3,500 Cr and C is INR 1,500 Cr. That is "
        "INR 11,000 Cr in total. After subtracting INR 2,000 Cr of net debt, INR 9,000 Cr is left for "
        "shareholders.",
        "Use SOTP when one blended DCF hides big differences, for example a regulated utility sitting "
        "beside a fast growing consumer business. Skip it for single business companies, where "
        "splitting adds guesswork and no insight. Subtract debt once at group level, and apply a "
        "holding company discount if it fits.",
        "SOTP can show more value than a single DCF when a fast growing segment is being averaged down "
        "by slower ones, and less when the group structure hides weak segments. The direction depends "
        "on how different the segments are.",
        CTX),
    "rule_of_40": _entry(
        CH_CHECKS, "Rule of 40",
        "A quick health check for growth companies: revenue growth plus profit margin should add up to "
        "40% or more. It is a screen, not a valuation.",
        "Fast growing companies often trade profit for growth. The rule of 40 adds the two together. A "
        "software firm growing 35% with a 10% operating margin scores 45, which passes. Another growing "
        "50% with a margin of negative 20% scores 30, which does not, however exciting the growth "
        "looks. The score asks whether growth is being bought at a sensible price in lost profit.",
        "Use it for software, internet and other high growth companies, especially loss making ones "
        "where a margin based DCF is shaky. Do not apply it to banks, cyclicals or mature companies, "
        "where it has little meaning. Use it to sanity check the growth and margin you entered, not to set them.",
        "A higher score supports a richer valuation and more confidence in a growth heavy forecast. It "
        "does not feed the DCF mechanically. Companies that score well tend to earn higher multiples.",
        UP),
    "cash_runway": _entry(
        CH_CHECKS, "Cash runway",
        "How many months a loss making company can keep operating on its cash before it must raise "
        "money. A short runway means a real risk of dilution or failure.",
        "If a company burns INR 40 Cr of cash a month and has INR 480 Cr in the bank, its runway is 12 "
        "months. After that it must raise fresh money, often at a worse price for existing shareholders, "
        "or stop. A DCF that assumes a loss making firm will simply reach its target margin can hide "
        "this risk, so check runway beside the DCF.",
        "Check it for every loss making or cash burning company. A runway under about 18 months is a "
        "common warning sign: the forecast then depends on raising capital, so treat the base case "
        "with care and consider allowing for dilution or a higher discount rate. Leave profitable "
        "companies alone.",
        "A longer runway lowers the chance that the company fails or must issue shares cheaply, which "
        "protects value. A short runway raises the odds of dilution, which lowers value per share even "
        "when the DCF looks fine.",
        UP),
}


def _validate_catalog() -> None:
    chapters = {name for name, _ in GUIDE_CHAPTERS}
    for var_id, entry in GUIDE_VARIABLES.items():
        missing = [k for k in _ENTRY_KEYS if not entry.get(k)]
        if missing:
            raise ValueError(f"{var_id} is missing {missing}")
        if entry["chapter"] not in chapters:
            raise ValueError(f"{var_id} has an unknown chapter {entry['chapter']!r}")
        if entry["direction_tag"] not in _TAG_KIND:
            raise ValueError(f"{var_id} has an unknown direction tag {entry['direction_tag']!r}")


_validate_catalog()


# ---------------------------------------------------------------- Tooltip and link helpers
def driver_help(var_id: str) -> tuple[str, str]:
    """Return (tooltip text for st.slider help=, two deep-links as markdown). Unknown ids give two empty strings."""
    entry = GUIDE_VARIABLES.get(var_id)
    if entry is None:
        return "", ""
    links = (f"[Deep-Dive Guide](?view=guide&var={var_id}&section=guide#guide-{var_id}) · "
             f"[How It Moves Value](?view=guide&var={var_id}&section=impact#impact-{var_id})")
    return entry["short_help"], links


def render_driver_links(var_id: str) -> None:
    """One quiet line of links, meant to sit directly beneath an input slider."""
    _, links = driver_help(var_id)
    if links:
        st.caption(links)


def focus_from_query_params() -> tuple[str | None, str]:
    """Read ?var= and ?section= from the URL. Returns (var_id or None, "guide" or "impact")."""
    try:
        var = st.query_params.get("var")
        section = st.query_params.get("section", "guide")
    except Exception:
        return None, "guide"
    var = var if var in GUIDE_VARIABLES else None
    return var, section if section in ("guide", "impact") else "guide"


# ---------------------------------------------------------------- Styling
_GUIDE_CSS = """
.g-anchor { display: block; height: 0; scroll-margin-top: 96px; }
.g-bento { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 12px; }
.g-card { background: var(--g-surface); border: 1px solid var(--g-line); border-radius: 18px; padding: 20px; min-width: 0; }
.g-card.g-focus { border-color: var(--g-accent); box-shadow: 0 0 48px var(--g-glow); }
.g-head { display: flex; align-items: flex-start; justify-content: space-between; gap: 8px 24px; flex-wrap: wrap; }
.g-title { font: 600 1.125rem/1.4 var(--g-head); color: var(--g-ink); }
.g-id { font: 400 .75rem/1.4 var(--g-mono); color: var(--g-muted); margin-top: 4px; }
.g-tag { font: 500 .8125rem/1.4 var(--g-sans); color: var(--g-ink); white-space: nowrap; padding-top: 4px; }
.g-dot { display: inline-block; width: 8px; height: 8px; border-radius: 50%; margin-right: 8px; border: 1.5px solid var(--g-muted); box-sizing: border-box; vertical-align: 1px; }
.g-dot.up { border-color: var(--g-up); background: var(--g-up); }
.g-dot.down { border-color: var(--g-down); background: var(--g-down); }
.g-short { font: 400 .9375rem/1.6 var(--g-sans); color: var(--g-ink); margin-top: 12px; max-width: 76ch; }
.g-grid { display: grid; grid-template-columns: 1fr; gap: 16px; margin-top: 20px; padding-top: 20px; border-top: 1px solid var(--g-line); }
.g-k { font: 500 .8125rem/1.4 var(--g-sans); color: var(--g-muted); margin-bottom: 8px; }
.g-p { font: 400 .875rem/1.7 var(--g-sans); color: var(--g-ink); }
.g-impact { margin-top: 20px; padding-left: 16px; border-left: 2px solid var(--g-line); transition: border-color .2s ease; }
.g-impact.g-hot { border-left-color: var(--g-accent); }
.g-viz-t { font: 600 1.125rem/1.4 var(--g-head); color: var(--g-ink); margin: 8px 0 4px; }
.g-viz-n { font: 400 .875rem/1.6 var(--g-sans); color: var(--g-muted); max-width: 76ch; margin-bottom: 16px; }
@media (max-width: 900px) { .g-bento { grid-template-columns: 1fr; } .g-grid { grid-template-columns: 1fr; gap: 20px; } .g-tag { white-space: normal; } }
"""


def _inject_css(mode: str) -> None:
    c = ui_theme.PALETTES[mode]
    tokens = "".join(f"--g-{k}:{c[k]};" for k in ("surface", "line", "ink", "muted", "accent", "glow", "up", "down"))
    tokens += f"--g-sans:{ui_theme.SANS};--g-mono:{ui_theme.MONO};--g-head:{c['head']};"
    st.markdown(f"<style>:root{{{tokens}}}{_GUIDE_CSS}</style>", unsafe_allow_html=True)


def _card_html(var_id: str, entry: dict, focus_var: str | None, focus_section: str) -> str:
    """One driver card as a single line of HTML, so Markdown never splits the block."""
    e = html.escape
    focused = var_id == focus_var
    card_cls = "g-card g-focus" if focused else "g-card"
    impact_cls = "g-impact g-hot" if focused and focus_section == "impact" else "g-impact"
    tag = entry["direction_tag"]
    tag_text = tag.replace("->", "\u2192")
    return (
        f'<div class="{card_cls}">'
        f'<div id="guide-{var_id}" class="g-anchor"></div>'
        f'<div class="g-head"><div><div class="g-title">{e(entry["title"])}</div>'
        f'<div class="g-id">{e(var_id)}</div></div>'
        f'<div class="g-tag"><span class="g-dot {_TAG_KIND[tag]}"></span>{e(tag_text)}</div></div>'
        f'<div class="g-short">{e(entry["short_help"])}</div>'
        f'<div class="g-grid">'
        f'<div><div class="g-k">In plain words</div><div class="g-p">{e(entry["plain_meaning"])}</div></div>'
        f'<div><div class="g-k">When to change it</div><div class="g-p">{e(entry["when_to_change"])}</div></div>'
        f'</div>'
        f'<div id="impact-{var_id}" class="g-anchor"></div>'
        f'<div class="{impact_cls}"><div class="g-k">How it moves value</div>'
        f'<div class="g-p">{e(entry["how_it_moves_value"])}</div></div>'
        f'</div>'
    )


def _scroll_to(anchor_id: str) -> None:
    """Best effort scroll to an anchor that is rendered after page load. Fails quietly if unsupported."""
    script = (
        "<script>let n=0;const t=setInterval(()=>{"
        f"const el=window.parent.document.getElementById('{anchor_id}');"
        "if(el){el.scrollIntoView({block:'start'});clearInterval(t);}"
        "else if(++n>40){clearInterval(t);}},100);</script>"
    )
    try:
        if hasattr(st, "iframe"):  # newer Streamlit, components.v1.html is being retired
            st.iframe(script, height=1)
        else:
            import streamlit.components.v1 as components
            components.html(script, height=0)
    except Exception:
        pass


# ---------------------------------------------------------------- Models behind the visualizers
_WACC_REF = 0.11          # reference rate drawn on the WACC curve
_CASH_FLOW = 100.0        # INR Cr a year
_YEARS = 10
_MATRIX_WACC = 0.11       # fixed WACC used by the ROIC matrix
_NOPAT = 100.0            # INR Cr of after tax operating profit in the terminal year


def _pv_annuity(rate: float, cash: float = _CASH_FLOW, years: int = _YEARS) -> float:
    return sum(cash / (1 + rate) ** t for t in range(1, years + 1))


def _terminal_value(roic: float, growth: float, wacc: float, nopat: float = _NOPAT) -> float:
    """FCFF = NOPAT x (1 - g / ROIC), valued as a growing perpetuity."""
    return nopat * (1 - growth / roic) / (wacc - growth)


def _growth_value_pct(roic: float, growth: float, wacc: float) -> float:
    """Terminal value versus the same firm with zero growth, in percent."""
    value = (_terminal_value(roic, growth, wacc) / (_NOPAT / wacc) - 1) * 100
    return 0.0 if abs(value) < 1e-9 else value


def _signed(value: float, spec: str, suffix: str = "") -> str:
    """Signed number, or an unsigned zero so the metric card does not tint a flat result."""
    text = format(value, spec)
    if float(text.replace("%", "")) == 0:
        return f"{format(abs(value), spec)}{suffix}"
    return f"{format(value, '+' + spec)}{suffix}"


def _build_wacc_curve(wacc: float, mode: str) -> go.Figure:
    c = ui_theme.PALETTES[mode]
    xs = [8.0 + 0.25 * i for i in range(29)]
    ys = [_pv_annuity(x / 100) for x in xs]
    pv, ref = _pv_annuity(wacc), _pv_annuity(_WACC_REF)
    fig = go.Figure()
    fig.add_scatter(x=xs, y=ys, mode="lines", line=dict(color=c["s2"], width=2.5),
                    hovertemplate="WACC %{x:.2f}%<br>Value INR %{y:,.0f} Cr<extra></extra>")
    fig.add_scatter(x=[_WACC_REF * 100], y=[ref], mode="markers+text", text=["Reference"],
                    textposition="bottom left", textfont=dict(family=ui_theme.MONO, color=c["muted"], size=11),
                    marker=dict(size=10, color=c["bg"], line=dict(color=c["s3"], width=2)), hoverinfo="skip")
    fig.add_scatter(x=[wacc * 100], y=[pv], mode="markers+text", text=[f"INR {pv:,.0f} Cr"],
                    textposition="top center", cliponaxis=False,
                    textfont=dict(family=ui_theme.MONO, color=c["ink"], size=12),
                    marker=dict(size=13, color=c["accent"], line=dict(color=c["bg"], width=2)), hoverinfo="skip")
    fig.update_layout(title_text="Value today of INR 100 Cr a year for 10 years", height=400,
                      showlegend=False, hovermode="closest")
    ui_theme.apply_plotly_theme(fig, mode=mode)
    fig.update_xaxes(title_text="WACC", ticksuffix="%", dtick=1, range=[7.7, 15.3], showgrid=False)
    fig.update_yaxes(title_text="Present value (INR Cr)", range=[440, 700], tickformat=",.0f")
    return fig


def _build_value_matrix(roic_pct: float, growth_pct: float, mode: str) -> go.Figure:
    c = ui_theme.PALETTES[mode]
    w = _MATRIX_WACC
    xs = list(range(5, 31))
    ys = [0.25 * i for i in range(33)]
    z = [[_growth_value_pct(x / 100, y / 100, w) for x in xs] for y in ys]
    fig = go.Figure(go.Heatmap(
        x=xs, y=ys, z=z, zmin=-100, zmax=100, showscale=False,
        colorscale=[[0.0, c["lo"]], [0.5, c["mid"]], [1.0, c["hi"]]],
        hovertemplate="ROIC %{x}%<br>Growth %{y:.2f}%<br>Value of growth %{z:+.0f}%<extra></extra>"))
    fig.add_vline(x=w * 100, line=dict(color=c["ink"], width=1, dash="dash"))
    fig.add_annotation(x=w * 100, y=1.0, yref="paper", yanchor="bottom", yshift=4, showarrow=False,
                       text=f"ROIC equals WACC ({w:.0%})", font=dict(family=ui_theme.MONO, size=11, color=c["ink"]))
    fig.add_annotation(x=8, y=7.4, text="Growth destroys value", showarrow=False, font=dict(color=c["ink"], size=12))
    fig.add_annotation(x=20.5, y=7.4, text="Growth creates value", showarrow=False, font=dict(color=c["ink"], size=12))
    fig.add_scatter(x=[roic_pct], y=[growth_pct], mode="markers",
                    marker=dict(symbol="diamond", size=15, color=c["accent"], line=dict(color=c["ink"], width=2)),
                    hovertemplate="Your pick<br>ROIC %{x:.1f}%<br>Growth %{y:.2f}%<extra></extra>")
    fig.update_layout(title_text="Value of growth versus a firm that stops growing", height=520, showlegend=False)
    ui_theme.apply_plotly_theme(fig, mode=mode)
    fig.update_xaxes(title_text="Terminal ROIC", ticksuffix="%", dtick=5, showgrid=False)
    fig.update_yaxes(title_text="Terminal growth", ticksuffix="%", dtick=1, showgrid=False)
    return fig.update_layout(margin_l=80)


# ---------------------------------------------------------------- Visualizers
def _render_wacc_visualizer(mode: str) -> None:
    st.markdown('<div class="g-viz-t">WACC sensitivity curve</div>'
                '<div class="g-viz-n">Drag the slider to see how the value of ten years of INR 100 Cr '
                'cash flows bends as the discount rate changes.</div>', unsafe_allow_html=True)
    wacc_pct = st.slider("WACC", 8.0, 15.0, 11.0, 0.25, format="%.2f%%", key="guide_wacc",
                         help=driver_help("wacc")[0])
    wacc = wacc_pct / 100
    pv, ref, bumped = _pv_annuity(wacc), _pv_annuity(_WACC_REF), _pv_annuity(wacc + 0.01)
    total = _CASH_FLOW * _YEARS
    cols = st.columns(3)
    cards = (
        ("Present value today", f"INR {pv:,.0f} Cr",
         f"{_signed(pv / ref - 1, '.1%')} vs reference WACC {_WACC_REF:.2%}", "Ten years of INR 100 Cr"),
        ("Share of face value kept", f"{pv / total:.1%}", "", f"Of INR {total:,.0f} Cr received over ten years"),
        ("Cost of one more point of WACC", _signed(bumped / pv - 1, ".1%"), "", f"Value at WACC {wacc + 0.01:.2%}"),
    )
    for col, (label, value, delta, note) in zip(cols, cards):
        col.markdown(ui_theme.render_metric_card(label, value, delta, note, mode), unsafe_allow_html=True)
    st.plotly_chart(_build_wacc_curve(wacc, mode), theme=None, key="guide_wacc_chart",
                    config=dict(displayModeBar=False))
    st.caption("The vertical axis starts at INR 440 Cr so the bend is easy to see. "
               "The curve is convex: each extra point of WACC costs a little less than the one before.")


def _render_roic_visualizer(mode: str) -> None:
    w = _MATRIX_WACC
    st.markdown('<div class="g-viz-t">ROIC versus WACC value matrix</div>'
                f'<div class="g-viz-n">Growth only creates value when the return on new investment beats '
                f'the cost of capital. WACC is held at {w:.0%} here. The colour shows how much terminal '
                f'value changes versus a firm that stops growing.</div>', unsafe_allow_html=True)
    left, right = st.columns(2, gap="large")
    roic_pct = left.slider("Terminal ROIC", 5.0, 30.0, 15.0, 0.5, format="%.1f%%", key="guide_roic",
                           help=driver_help("terminal_roic")[0])
    growth_pct = right.slider("Terminal growth", 0.0, 8.0, 4.0, 0.25, format="%.2f%%", key="guide_tg",
                              help="The steady growth rate after the forecast ends. In practice keep it at or "
                                   "below the risk free rate.")
    roic, growth = roic_pct / 100, growth_pct / 100
    tv, flat = _terminal_value(roic, growth, w), _NOPAT / w
    spread = roic_pct - w * 100
    if growth == 0 or abs(spread) < 0.25:
        verdict = "Neutral"
    else:
        verdict = "Creates value" if spread > 0 else "Destroys value"
    cols = st.columns(3)
    cards = (
        ("Terminal value of INR 100 Cr profit", f"INR {tv:,.0f} Cr",
         f"{_signed(tv / flat - 1, '.0%')} vs INR {flat:,.0f} Cr with no growth",
         "Worth of all cash flows after the forecast ends"),
        ("Reinvestment needed", f"{growth / roic:.0%}", "", "Share of profit ploughed back to fund the growth"),
        ("Verdict on growth", verdict, f"{_signed(spread, '.1f')} pts ROIC minus WACC",
         "No growth means ROIC cannot matter" if growth == 0 else ""),
    )
    for col, (label, value, delta, note) in zip(cols, cards):
        col.markdown(ui_theme.render_metric_card(label, value, delta, note, mode), unsafe_allow_html=True)
    st.plotly_chart(_build_value_matrix(roic_pct, growth_pct, mode), theme=None, key="guide_matrix_chart",
                    config=dict(displayModeBar=False))
    st.caption("Terminal value = NOPAT x (1 - growth / ROIC) / (WACC - growth). Where ROIC is below WACC, "
               "every extra point of growth shrinks value. Where ROIC equals WACC, growth changes nothing. "
               "Colours are capped at 100% either way.")


# ---------------------------------------------------------------- Page
def _chapter_picker(options: list[str]):
    if hasattr(st, "segmented_control"):
        return st.segmented_control("Chapter", options, key="guide_chapter", label_visibility="collapsed")
    return st.radio("Chapter", options, key="guide_chapter", horizontal=True, label_visibility="collapsed")


def _matches(var_id: str, entry: dict, tokens: list[str]) -> bool:
    hay = " ".join((var_id, var_id.replace("_", " "), entry["title"], entry["chapter"], entry["short_help"],
                    entry["plain_meaning"], entry["when_to_change"], entry["how_it_moves_value"])).lower()
    return all(t in hay for t in tokens)


def render_guide_page(mode: str = "ib", focus_var: str | None = None, focus_section: str = "guide") -> None:
    mode = mode if mode in ui_theme.PALETTES else "ib"
    focus_var = focus_var if focus_var in GUIDE_VARIABLES else None
    focus_section = focus_section if focus_section in ("guide", "impact") else "guide"
    _inject_css(mode)

    # A new focus request opens the right chapter, clears the search and scrolls once
    sig = (focus_var, focus_section) if focus_var else None
    new_focus = sig is not None and st.session_state.get("guide_focus_sig") != sig
    if new_focus:
        st.session_state["guide_chapter"] = GUIDE_VARIABLES[focus_var]["chapter"]
        st.session_state["guide_query"] = ""
    st.session_state["guide_focus_sig"] = sig
    st.session_state.setdefault("guide_chapter", "All")
    st.session_state.setdefault("guide_query", "")

    st.markdown(ui_theme.render_section_header(
        "Valuation guide and glossary",
        "Every MANTIS driver in plain English, with a rupee example, a rule for when to override "
        "Auto-Pilot and what it does to value", mode), unsafe_allow_html=True)

    names = [name for name, _ in GUIDE_CHAPTERS]
    picked = _chapter_picker(["All"] + names)
    search_col, _ = st.columns([3, 2], gap="large")
    query = search_col.text_input("Search drivers", key="guide_query", label_visibility="collapsed",
                                  placeholder="Search drivers, for example beta, leases or ROIC")

    tokens = query.lower().split()
    chapter = picked if picked in names else "All"
    shown: dict[str, list[str]] = {name: [] for name in names}
    for var_id, entry in GUIDE_VARIABLES.items():
        in_chapter = chapter == "All" or entry["chapter"] == chapter
        if (tokens and _matches(var_id, entry, tokens)) or (not tokens and in_chapter):
            shown[entry["chapter"]].append(var_id)
    count = sum(len(v) for v in shown.values())
    st.caption(f"{count} of {len(GUIDE_VARIABLES)} drivers" + (", searching all chapters" if tokens else ""))

    if count == 0:
        st.markdown(ui_theme.render_metric_card("No match", "0 drivers", "", "Clear the search or try another word", mode),
                    unsafe_allow_html=True)
    for name, intro in GUIDE_CHAPTERS:
        if shown[name]:
            st.markdown(ui_theme.render_section_header(name, intro, mode), unsafe_allow_html=True)
            st.markdown('<div class="g-bento">' + "".join(_card_html(v, GUIDE_VARIABLES[v], focus_var, focus_section)
                                                          for v in shown[name]) + "</div>",
                        unsafe_allow_html=True)
    if new_focus and focus_var and any(focus_var in v for v in shown.values()):
        _scroll_to(f"{'impact' if focus_section == 'impact' else 'guide'}-{focus_var}")

    st.markdown(ui_theme.render_section_header(
        "See it move", "Two small models with made up numbers. They teach the shape of each effect, not a forecast", mode),
        unsafe_allow_html=True)
    _render_wacc_visualizer(mode)
    st.markdown("<div style='height:32px'></div>", unsafe_allow_html=True)
    _render_roic_visualizer(mode)

    st.caption(ui_theme.EDUCATIONAL_FOOTER)


if __name__ == "__main__":  # preview on its own: streamlit run guide_page.py
    st.set_page_config(page_title="MANTIS Valuation Guide", layout="wide")
    _mode = st.sidebar.radio("Mode", ui_theme.MODES, format_func=lambda m: "IB Tool" if m == "ib" else "Equity Research")
    ui_theme.inject_theme(_mode)
    _var, _section = focus_from_query_params()
    render_guide_page(_mode, _var, _section)
