"""Shared definitions for the 'Cash locked in inventory' screen.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, defaults and decision rules.
"""

# ---------------------------------------------------------------------------
# SKU_Master: one row per SKU.
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
SKU_COLUMNS = [
    ("sku", "SKU", True, "Your SKU. Must match the SKU on the Inventory_by_Location tab"),
    ("name", "Product name", False, "Short name you recognise"),
    ("category", "Category", False, "Product line or collection"),
    ("supplier", "Supplier", False, "Who you buy it from. For your reference only"),
    ("lead_time_weeks", "Supplier lead time (weeks)", False,
     "PO placed to stock on hand. Sets target cover. Blank = your typical lead time from the Brand_Profile"),
    ("unit_cost", "Landed cost per unit ($)", True, "Product cost + inbound freight + duty to your warehouse"),
    ("net_price", "Average net selling price per unit ($)", True,
     "Revenue after discounts divided by units, last 90 days, across all channels. Exclude sales tax and shipping charged"),
    ("units_90d", "Units sold, last 90 days", True, "All channels, net of cancellations. Sets the current sales rate"),
    ("units_12m", "Units sold, last 12 months", False, "Optional. Used only to spot SKUs whose sales have collapsed"),
    ("on_order", "Units on order", False, "Optional. Open purchase orders not yet received. Lets the screen show POs worth cutting"),
    ("launch_date", "Launch date", False, "First sale date. SKUs younger than the 'too new' setting are left alone"),
    ("protect", "Protect? (Y)", False,
     "Y = never mark down or liquidate: hero product, retailer range commitment, seasonal stock you are deliberately holding"),
    ("notes", "Notes", False, "Anything unusual: stockouts, launches, one-off orders, a planned promotion"),
]
SKU_REQUIRED = [c[0] for c in SKU_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Inventory_by_Location: one row per SKU per location (snapshot as of today).
# ---------------------------------------------------------------------------
LOC_COLUMNS = [
    ("sku", "SKU", True, "Your SKU"),
    ("location", "Location", True, "Where it sits: e.g. 3PL Reno, Amazon FBA, Amazon AWD, Own warehouse, Wholesale consignment"),
    ("on_hand", "Units on hand", True, "Sellable units at this location. Enter 0 if none"),
    ("age_0_90", "Units aged 0-90 days", False, "From your aging report. Amazon: Inventory Age report (0-90 days)"),
    ("age_91_180", "Units aged 91-180 days", False, "From your aging report"),
    ("age_181_365", "Units aged 181-365 days", False, "From your aging report. Amazon reports 181-270 and 271-365: add them"),
    ("age_365_plus", "Units aged over 365 days", False, "From your aging report"),
]
LOC_REQUIRED = [c[0] for c in LOC_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'num' | 'x'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("holding_pct", "Holding cost: storage, insurance, shrink, obsolescence (% of inventory value per year)", 0.15, "pct",
     "Replace with your own estimate: storage and 3PL/FBA storage fees + insurance + shrink + write-offs, divided by "
     "average stock at cost. The cost of money is added from your profile answers."),
    ("var_cost_pct", "Selling costs per unit sold (% of net selling price)", 0.30, "pct",
     "Channel fees + pick/pack and shipping + returns, as a share of net price. Used to turn a sale into cash in hand. "
     "Replace with your own blended figure."),
    ("buffer_weeks", "Safety buffer on top of supplier lead time (weeks)", 4, "num",
     "Target cover = lead time + this buffer. Stock above target cover is counted as excess."),
    ("slow_days", "Slow stock: days of inventory above", 180, "num",
     "At the current sales rate, today's stock lasts longer than this."),
    ("dead_days", "Dead stock: days of inventory above (or no sales in 90 days)", 365, "num",
     "More than a year of stock, or nothing sold in the last 90 days."),
    ("aged_max", "Slow stock: share of units older than 180 days at or above", 0.50, "pct",
     "Half the stock sitting six months or more marks it slow even if the sales rate looks fine."),
    ("markdown_lift", "Sales rate at a markdown, as a multiple of today's rate", 2.0, "x",
     "How much faster stock moves once discounted. A guess until you test it: check your last promotion."),
    ("min_age_months", "New SKU: months since launch before it is judged", 3, "num",
     "Younger SKUs are rated 'Too new' and left alone."),
]

# ---------------------------------------------------------------------------
# Brand mental-model questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("goal", "What matters most for your stock over the next 6-12 months?",
     ["Free up cash", "Balance cash and margin", "Protect margin"], "Balance cash and margin"),
    ("cost_of_capital", "What does money cost you per year (loan or credit-line rate, or target return), as a %?",
     None, 0.10),
    ("lead_time", "Typical supplier lead time from placing a PO to stock on hand, in weeks? (used where SKU_Master has no lead time)",
     None, 12),
    ("markdown_depth", "How deep a discount do you usually need to move slow stock?",
     ["20%", "30%", "40%", "50%"], "30%"),
    ("liquidation_pct", "If you sold slow stock to a liquidator or off-price buyer, what % of landed cost would you get back? "
     "(use a real quote if you have one)", None, 0.20),
    ("protect_status", "Are there SKUs you never discount or liquidate (hero products, retailer commitments, deliberate seasonal holds)?",
     ["Yes, marked in the Protect column", "Yes, not marked yet", "No"], "No"),
]


def _float(v, default):
    try:
        v = float(str(v).replace("%", "").strip()) if isinstance(v, str) else float(v)
    except (TypeError, ValueError):
        return default
    return v


def _pct(v, default):
    v = _float(v, default)
    return v / 100.0 if v > 1 else v


def derive_parameters(profile: dict, a: dict) -> list:
    """Turn profile answers (and template assumptions) into effective parameters.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []
    goal = p["goal"]

    coc = _pct(p["cost_of_capital"], 0.10)
    carry = coc + a["holding_pct"]
    note = f"Cost of money {coc:.0%} + holding {a['holding_pct']:.0%}"
    if goal == "Free up cash":
        carry += 0.05
        note += " + 5 pts because freeing cash is the top goal"
    out.append(("carry_rate", "Inventory carrying cost (% of inventory value per year)", carry, "pct", note))

    hold = {"Free up cash": 6, "Balance cash and margin": 12, "Protect margin": 18}.get(goal, 12)
    out.append(("max_hold_months", "Longest you'll wait for excess stock to sell (months)", hold, "num",
                f"Goal '{goal}': 6 / 12 / 18 months for Free up cash / Balance / Protect margin. Beyond this, "
                "holding is not offered as an option, because the chance it never sells grows."))

    lt = _float(p["lead_time"], 12)
    out.append(("default_lead", "Default supplier lead time (weeks)", lt, "num", "Used where SKU_Master has no lead time"))

    md = _pct(p["markdown_depth"], 0.30)
    out.append(("markdown_pct", "Markdown needed to move slow stock (% off net price)", md, "pct", "Your answer"))

    liq = _pct(p["liquidation_pct"], 0.20)
    out.append(("liq_pct", "Liquidation recovery (% of landed cost)", liq, "pct",
                "Your answer" + (" (default placeholder: replace with a real quote)" if "liquidation_pct" not in profile else "")))
    return out
