"""Shared definitions for the Amazon 1P vs FBA ASIN screen.

Both make_template.py and analyze.py import from here so the template,
the analysis and the results workbook always agree on columns and defaults.
"""

# ---------------------------------------------------------------------------
# ASIN_Data columns: (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
ASIN_COLUMNS = [
    ("asin", "ASIN", True, "Child ASIN"),
    ("sku", "SKU", False, "Your SKU"),
    ("name", "Product name", False, "Short name you recognise"),
    ("pack", "Units per pack", False, "Pieces in the sellable box, e.g. 50 plates"),
    ("length", "Length (in)", True, "Packaged length, inches (from the FBA fee preview report)"),
    ("width", "Width (in)", True, "Packaged width, inches"),
    ("height", "Height (in)", True, "Packaged height, inches"),
    ("weight", "Weight (lb)", False, "Packaged weight, pounds"),
    ("units", "Units sold, last 90 days", True, "Business Reports > Detail Page Sales and Traffic by Child Item"),
    ("units_prior", "Units sold, prior 90 days", False, "Same report for the 90 days before; used for trend only"),
    ("sales", "Product sales, last 90 days ($)", True, "Ordered product sales for the same period"),
    ("cogs", "Landed cost per unit ($)", True, "Product + inbound ocean/air freight + duty to your US warehouse"),
    ("referral_pct", "Referral fee %", False, "Leave blank to use the default on the Assumptions tab"),
    ("fba_fee", "FBA fulfillment fee per unit ($)", True, "FBA fee preview report, or Payments > fulfillment fee / units"),
    ("storage_90", "FBA storage fees, last 90 days ($)", False, "Monthly + aged inventory + utilization surcharges for this ASIN"),
    ("placement_90", "Inbound placement & FBA inbound fees, last 90 days ($)", False, "Inbound placement service fee + inbound defect fees"),
    ("awd_90", "AWD fees, last 90 days ($)", False, "AWD storage + processing + transportation for this ASIN"),
    ("freight_90", "Freight into AWD/FBA, last 90 days ($)", False, "What you paid carriers to move goods from your warehouse/port into Amazon"),
    ("ads_90", "Advertising spend, last 90 days ($)", False, "Sponsored Products/Brands/Display spend attributed to this ASIN"),
    ("returns_90", "Returns & refund losses, last 90 days ($)", False, "Refunds not recovered + return processing + disposed units"),
    ("other_90", "Other Amazon fees, last 90 days ($)", False, "Coupons, deals, Vine, low-inventory fees, etc."),
    ("other_channel_price", "Lowest price on other channels ($)", False, "Lowest public price for the same pack anywhere else (own site, distributors). Blank if none"),
    ("offered_cost", "1P cost price offered by Amazon ($)", False, "Only if Amazon has made a Vendor offer. Otherwise leave blank"),
    ("notes", "Notes", False, "Anything unusual: stockouts, launches, promos"),
]

REQUIRED_KEYS = [c[0] for c in ASIN_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Assumptions the seller can edit on the template (key, label, default, fmt, why)
# fmt: 'pct' | 'money' | 'num' | 'x'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("referral_pct", "Default referral fee %", 0.15, "pct",
     "Amazon's standard referral fee for most kitchen/household categories. Used when the ASIN row is blank."),
    ("front_margin", "Amazon front margin you expect in 1P (% of retail price)", 0.35, "pct",
     "Amazon retail typically asks for 30-40%+ on bulky, low-price items. Ignored where you enter an offered cost price."),
    ("coop_pct", "Co-op / marketing allowance (% of cost price)", 0.05, "pct",
     "Negotiated each year. Often 3-10%."),
    ("damage_pct", "Damage allowance (% of cost price)", 0.02, "pct",
     "Covers Amazon's damaged and returned units. Often 1-4%."),
    ("other_allow_pct", "Other allowances (% of cost price)", 0.00, "pct",
     "Freight allowance, growth incentives, early-pay discount, etc."),
    ("payment_days", "Payment terms (days)", 60, "num",
     "Typical vendor terms are 60-90 days after invoice."),
    ("ad_ratio_1p", "1P ad spend as % of today's FBA ad spend per unit", 0.70, "pct",
     "You usually still advertise in 1P, but Amazon's retail placement does some of the work."),
    ("freight_mult_1p", "Freight to Amazon in 1P vs today (multiplier)", 1.00, "x",
     "1.0 = same cost per unit as moving goods into AWD/FBA today."),
    ("whs_pct_1p", "Your own warehousing & handling in 1P (% of landed cost)", 0.03, "pct",
     "In 1P you hold stock until Amazon orders it. AWD/FBA storage goes away, but this cost appears."),
    ("amazon_min_profit", "Minimum profit Amazon needs on an item (% of retail price)", 0.05, "pct",
     "Below this, Amazon retail tends to treat an item as 'Can't Realize a Profit' (CRaP)."),
    ("amazon_fc_mult", "Amazon's own fulfillment cost vs FBA fees (multiplier)", 0.90, "x",
     "Amazon's internal cost is not public. FBA fees are used as a proxy, discounted 10%."),
    ("value_density_min", "Value density warning level ($ per cubic foot)", 15.0, "money",
     "Items worth less than this per cubic foot of box are the classic CRaP profile."),
    ("min_units_90", "Minimum units per 90 days for 1P", 300, "num",
     "Below this, purchase orders are small and irregular and 1P overhead is rarely worth it."),
    ("channel_tolerance", "Channel price gap that triggers a conflict flag", 0.05, "pct",
     "If another channel sells more than this % below your Amazon price, Amazon will likely match it in 1P."),
]

# ---------------------------------------------------------------------------
# Seller mental-model questions (key, question, options, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("goal", "What matters most from Amazon over the next 12 months?",
     ["Profit per unit", "Volume growth", "Cash flow", "Less operational work"], "Profit per unit"),
    ("price_control", "How important is controlling your retail price on Amazon?",
     ["Critical", "Important", "Flexible"], "Important"),
    ("channel_protect", "Do other channels (own site, distributors, foodservice, retail) need their prices protected?",
     ["Yes", "Somewhat", "No"], "Somewhat"),
    ("cash_terms", "Can the business fund 60-90 day payment terms on larger purchase orders?",
     ["Comfortably", "With strain", "No"], "Comfortably"),
    ("ops_ready", "Is the team ready for vendor operations (EDI, ASNs, carton labels, routing, chargeback disputes)?",
     ["Ready", "Partly", "Not yet"], "Partly"),
    ("invite", "Has Amazon offered a Vendor Central invitation or cost prices?",
     ["Yes, with cost prices", "Yes, no terms yet", "No"], "No"),
    ("hurdle_choice", "How much better must 1P be (margin points of retail price) before you give up control?",
     ["0-2 points", "3-5 points", "6+ points"], "3-5 points"),
    ("po_comfort", "How comfortable are you with Amazon deciding order quantities (POs can swing 50% week to week)?",
     ["Comfortable", "Somewhat", "Uncomfortable"], "Somewhat"),
    ("cost_of_capital", "What does money cost you per year (loan rate or target return), as a %?",
     None, 0.10),
    ("uplift", "What volume lift do you expect from 'Ships from and sold by Amazon'?",
     ["None", "Small (~5%)", "Meaningful (~15%)"], "None"),
]


def derive_parameters(profile: dict) -> list:
    """Turn answers into effective model parameters.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []

    # Hurdle (margin points of retail price 1P must beat FBA by)
    base = {"0-2 points": 0.02, "3-5 points": 0.04, "6+ points": 0.07}.get(p["hurdle_choice"], 0.04)
    adj = 0.0
    notes = [f"{p['hurdle_choice']} -> {base:.0%}"]
    if p["price_control"] == "Critical":
        adj += 0.02; notes.append("price control critical +2 pts")
    elif p["price_control"] == "Important":
        adj += 0.01; notes.append("price control important +1 pt")
    if p["po_comfort"] == "Uncomfortable":
        adj += 0.01; notes.append("uncomfortable with PO swings +1 pt")
    if p["goal"] == "Volume growth":
        adj -= 0.01; notes.append("goal is volume growth -1 pt")
    hurdle = max(0.0, base + adj)
    out.append(("hurdle", "Decision hurdle: 1P must beat FBA by (pts of retail price)", hurdle, "pct",
                "From your answers: " + "; ".join(notes)))

    cb = {"Ready": 0.02, "Partly": 0.03, "Not yet": 0.04}.get(p["ops_ready"], 0.03)
    out.append(("chargeback_pct", "Chargebacks & shortage deductions (% of cost price)", cb, "pct",
                f"Ops readiness '{p['ops_ready']}'. Less ready teams lose more to compliance chargebacks."))

    coc = p["cost_of_capital"]
    try:
        coc = float(coc)
        if coc > 1:
            coc = coc / 100.0
    except (TypeError, ValueError):
        coc = 0.10
    note = f"You said {coc:.0%}"
    if p["cash_terms"] == "With strain":
        coc += 0.05; note += "; +5 pts because longer terms would strain cash"
    if p["goal"] == "Cash flow":
        coc += 0.03; note += "; +3 pts because cash flow is the top goal"
    out.append(("coc", "Annual cost of money", coc, "pct", note))

    uplift = {"None": 0.0, "Small (~5%)": 0.05, "Meaningful (~15%)": 0.15}.get(p["uplift"], 0.0)
    out.append(("uplift", "Volume lift in 1P", uplift, "pct",
                f"'{p['uplift']}'. Only changes the dollar totals, never the per-unit verdict."))

    block = 1 if (p["price_control"] == "Critical" or p["channel_protect"] == "Yes") else 0
    out.append(("channel_block", "Channel conflict blocks 1P? (1 = yes)", block, "num",
                f"Price control '{p['price_control']}', channel protection '{p['channel_protect']}'."))

    cash_cap = 1 if p["cash_terms"] == "No" else 0
    out.append(("cash_cap", "Cash constraint caps verdict at Borderline? (1 = yes)", cash_cap, "num",
                f"Can fund vendor terms: '{p['cash_terms']}'."))
    return out
