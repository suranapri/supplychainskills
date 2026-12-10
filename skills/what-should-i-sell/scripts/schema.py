"""Shared definitions for the 'What should I sell?' SKU screen (Push / Keep / Fix / Cut).

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, defaults and verdict rules.
"""

# ---------------------------------------------------------------------------
# Sales_by_Channel: one row per SKU per channel, last 12 months.
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
SALES_COLUMNS = [
    ("sku", "SKU", True, "Your SKU. Must match the SKU on the SKU_Inventory tab"),
    ("channel", "Channel", True, "Where it sold: e.g. Shopify, Amazon, Wholesale, Walmart, TikTok Shop"),
    ("units_12m", "Units sold, last 12 months", True, "Net of cancellations"),
    ("revenue_12m", "Net revenue, last 12 months ($)", True,
     "Product revenue after discounts and promos. Exclude sales tax. Exclude shipping charged to customers (it is netted in the fulfillment column)"),
    ("units_3m", "Units sold, last 3 months", True, "Used for current run rate and trend"),
    ("units_3m_ly", "Units sold, same 3 months last year", False, "Used for trend. Comparing to the same months last year removes seasonality. Blank if the SKU wasn't selling then"),
    ("fees_12m", "Channel fees, last 12 months ($)", False,
     "Marketplace referral/commission, payment processing, wholesale rep commission. Shopify: payment fees. Amazon: referral fees"),
    ("fulfill_12m", "Fulfillment & shipping, last 12 months ($)", False,
     "3PL pick/pack, shipping labels minus shipping charged to customers, FBA fees, FBA storage, freight to retailers"),
    ("ads_12m", "Advertising, last 12 months ($)", False,
     "Ad spend attributed to this SKU on this channel (Amazon Ads, Meta/Google product-level, retailer co-op). Unattributed spend goes on the Assumptions tab"),
    ("returns_12m", "Returns, refunds & chargebacks, last 12 months ($)", False,
     "Refunds not recovered, return shipping, written-off returns, retailer deductions"),
]
SALES_REQUIRED = [c[0] for c in SALES_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# SKU_Inventory: one row per SKU (snapshot as of today).
# ---------------------------------------------------------------------------
SKU_COLUMNS = [
    ("sku", "SKU", True, "Your SKU"),
    ("name", "Product name", False, "Short name you recognise"),
    ("category", "Category", False, "Product line or collection"),
    ("unit_cost", "Landed cost per unit ($)", True, "Product cost + inbound freight + duty to your warehouse"),
    ("on_hand", "Units on hand", True, "All locations: own warehouse, 3PL, FBA, AWD. Enter 0 if none"),
    ("aged_units", "Units on hand older than 180 days", False, "From your inventory aging report (3PL or ERP). Blank = unknown"),
    ("on_order", "Units on order", False, "Open purchase orders not yet received"),
    ("launch_date", "Launch date", False, "First sale date. New SKUs are not judged until they have enough history"),
    ("protect", "Protect? (Y)", False,
     "Y = keep even if it loses money: hero traffic driver, bundle component, retailer range commitment. The screen never cuts a protected SKU"),
    ("notes", "Notes", False, "Anything unusual: stockouts, launches, one-off orders, price changes"),
]
SKU_REQUIRED = [c[0] for c in SKU_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'num'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("holding_pct", "Holding cost: storage, insurance, shrink, obsolescence (% of inventory value per year)", 0.15, "pct",
     "Typical 12-20% before the cost of money. The cost of money is added from your profile answers."),
    ("unalloc_ads", "Ad spend NOT attributed to any SKU, last 12 months ($)", 0, "money",
     "Brand campaigns, Meta prospecting, influencers. Spread across SKUs by revenue share. Leave 0 if all spend is in the SKU rows."),
    ("push_cm", "Push: minimum contribution margin (% of revenue)", 0.20, "pct",
     "SKUs earning at least this after all variable costs, with steady or growing demand, are worth more spend."),
    ("push_trend", "Push: minimum unit trend vs same period last year", 0.00, "pct",
     "0% = demand at least holding. Raise it to push only growing SKUs."),
    ("min_cm", "Fix: contribution margin below this is too thin (% of revenue)", 0.10, "pct",
     "Below this, one price cut, freight increase or ad push wipes out the profit."),
    ("decline_trend", "Falling demand: unit trend at or below", -0.20, "pct",
     "Profitable SKUs falling this fast are kept, but reordered smaller."),
    ("growth_flag", "Growing demand: unit trend at or above", 0.10, "pct",
     "Used to spare growing loss-makers from Cut when you choose a cautious or balanced stance."),
    ("overstock_wos", "Overstock: weeks of cover (on hand + on order) above", 26, "num",
     "About six months. Lowered automatically if cash is your top goal."),
    ("target_wos", "Target weeks of cover", 12, "num",
     "Used to size how many units are excess on an overstocked SKU."),
    ("aged_max", "Overstock: share of units older than 180 days at or above", 0.25, "pct",
     "A quarter of the stock sitting six months or more is a sell-down signal on its own."),
    ("buffer_weeks", "Safety buffer on top of lead time (weeks)", 4, "num",
     "Low-cover warning fires when cover is below lead time + this buffer."),
    ("min_age_months", "New SKU: months since launch before it is judged", 6, "num",
     "Younger SKUs are rated 'Too new' and left alone."),
]

# ---------------------------------------------------------------------------
# Brand mental-model questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("goal", "What matters most for the product range over the next 12 months?",
     ["Profit", "Growth", "Cash (free up inventory)", "Simpler range"], "Profit"),
    ("cost_of_capital", "What does money cost you per year (loan or credit-line rate, or target return), as a %?",
     None, 0.10),
    ("sku_overhead", "Roughly what does keeping one more SKU live cost you a year in team time and fixed costs (listings, photos, planning, cycle counts, minimum orders)?",
     ["Low (~$500)", "Medium (~$1,500)", "High (~$3,000)"], "Medium (~$1,500)"),
    ("lead_time", "Typical supplier lead time from placing a PO to stock on hand, in weeks?",
     None, 10),
    ("cut_stance", "How readily should the screen recommend cutting a SKU?",
     ["Cautious", "Balanced", "Aggressive"], "Balanced"),
    ("protect_status", "Are there SKUs you keep even when they lose money (hero traffic drivers, bundle components, retailer range commitments)?",
     ["Yes, marked in the Protect column", "Yes, not marked yet", "No"], "No"),
]


def _float(v, default):
    try:
        v = float(v)
    except (TypeError, ValueError):
        return default
    return v


def derive_parameters(profile: dict, a: dict) -> list:
    """Turn profile answers (and template assumptions) into effective parameters.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []
    goal = p["goal"]

    coc = _float(p["cost_of_capital"], 0.10)
    if coc > 1:
        coc /= 100.0
    carry = coc + a["holding_pct"]
    note = f"Cost of money {coc:.0%} + holding {a['holding_pct']:.0%}"
    if goal == "Cash (free up inventory)":
        carry += 0.05
        note += " + 5 pts because cash is the top goal"
    out.append(("carry_rate", "Inventory carrying cost (% of inventory value per year)", carry, "pct", note))

    base = {"Low (~$500)": 500, "Medium (~$1,500)": 1500, "High (~$3,000)": 3000}.get(p["sku_overhead"], 1500)
    cx = base * (1.5 if goal == "Simpler range" else 1.0)
    out.append(("complexity", "Overhead per live SKU per year ($)", cx, "money",
                f"'{p['sku_overhead']}'" + (" x 1.5 because a simpler range is the top goal" if goal == "Simpler range" else "")))

    lt = _float(p["lead_time"], 10)
    out.append(("min_wos", "Low-cover warning below (weeks of cover)", lt + a["buffer_weeks"], "num",
                f"Lead time {lt:.0f} weeks + {a['buffer_weeks']:.0f}-week buffer"))

    push = a["push_cm"] + (0.05 if goal == "Profit" else (-0.03 if goal == "Growth" else 0.0))
    out.append(("push_cm_eff", "Push threshold in use: contribution margin at least", push, "pct",
                f"Template {a['push_cm']:.0%}" + {"Profit": " + 5 pts (profit is the top goal)",
                                                  "Growth": " - 3 pts (growth is the top goal)"}.get(goal, "")))

    mincm = a["min_cm"] + (-0.02 if goal == "Growth" else 0.0)
    out.append(("min_cm_eff", "Thin-margin threshold in use", mincm, "pct",
                f"Template {a['min_cm']:.0%}" + (" - 2 pts (growth is the top goal)" if goal == "Growth" else "")))

    over = min(a["overstock_wos"], 20) if goal == "Cash (free up inventory)" else a["overstock_wos"]
    out.append(("overstock_eff", "Overstock threshold in use (weeks of cover)", over, "num",
                f"Template {a['overstock_wos']:.0f}" + (" capped at 20 (cash is the top goal)" if goal == "Cash (free up inventory)" else "")))

    stance = p["cut_stance"]
    fix_gm = {"Cautious": 0.35, "Balanced": 0.40, "Aggressive": 0.50}.get(stance, 0.40)
    out.append(("fixable_gm", "Loss-makers are 'Fix' (not 'Cut') if product margin is at least", fix_gm, "pct",
                f"Cut stance '{stance}'. Product margin = (revenue - landed cost) / revenue. A healthy product margin "
                f"means the loss comes from fees, ads or returns, which can be fixed."))
    saves = 0 if stance == "Aggressive" else 1
    out.append(("growth_saves", "Growing loss-makers rated 'Fix' instead of 'Cut'? (1 = yes)", saves, "num",
                f"Cut stance '{stance}'."))
    return out
