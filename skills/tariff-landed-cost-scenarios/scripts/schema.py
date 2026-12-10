"""Shared definitions for the Tariff & Landed Cost Scenarios skill.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, defaults and rules.

Duty rates in this skill are always the brand's own inputs. Nothing here is a
current tariff rate, and nothing here classifies products. Confirm HTS codes and
rates with a licensed customs broker.
"""

# ---------------------------------------------------------------------------
# SKU_Costs: one row per SKU. What it costs to get one unit to your warehouse.
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
SKU_COLUMNS = [
    ("sku", "SKU", True, "Your SKU. Must match the SKU on the Channel_Prices tab"),
    ("name", "Product name", False, "Short name you recognise"),
    ("category", "Category", False, "Product line or collection"),
    ("origin", "Country of origin", True,
     "Country of origin as declared on the customs entry (e.g. China, Vietnam, India, Mexico). Not the port it shipped from"),
    ("hts", "HTS code", False,
     "From your broker's entry summary. Reference only: this skill does not classify products or check codes"),
    ("fob_cost", "Factory / FOB cost per unit ($)", True,
     "What you pay the supplier per unit (factory or FOB price). Usually the value duty is charged on. From the supplier invoice or PO"),
    ("freight_per_unit", "Inbound freight per unit ($)", True,
     "Ocean or air freight, insurance, drayage and trucking to your warehouse or 3PL, per unit. From forwarder invoices"),
    ("base_duty", "General duty rate (%)", True,
     "The normal (MFN / general) duty rate for this HTS code, e.g. 4.5%. From the entry summary (CBP Form 7501) or your broker. Enter 0% if duty-free"),
    ("extra_duty", "Additional tariffs (%)", False,
     "All extra tariffs stacked on top of the general rate, added together (e.g. Section 301, other surcharges). From the entry summary or broker. Blank = 0%"),
    ("fees_per_unit", "Brokerage & entry fees per unit ($)", False,
     "Customs broker fees, merchandise and harbor maintenance fees, bond, per unit. From broker invoices"),
    ("warehouse_per_unit", "Receiving & storage per unit ($)", False,
     "Receiving and storage until the unit sells, per unit. From 3PL or warehouse invoices"),
    ("notes", "Notes", False, "Anything unusual: new supplier, rate under review, exclusion applied"),
]
SKU_REQUIRED = [c[0] for c in SKU_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Channel_Prices: one row per SKU per channel. What happens after the warehouse.
# ---------------------------------------------------------------------------
CHANNEL_COLUMNS = [
    ("sku", "SKU", True, "Your SKU. Must match the SKU on the SKU_Costs tab"),
    ("channel", "Channel", True, "Where it sells: e.g. Shopify, Amazon, Wholesale, Walmart, TikTok Shop"),
    ("price", "Net selling price per unit ($)", True,
     "Average price you actually receive per unit after discounts, last 3-12 months. Wholesale = your price to the retailer. Exclude sales tax"),
    ("units_12m", "Units, 12 months", True,
     "Units sold in the last 12 months, or your plan for the next 12. Used to size the dollar impact"),
    ("fee_pct", "Channel fees (% of price)", False,
     "Marketplace referral or commission, payment processing, wholesale rep commission, as % of price. Shopify: payment fees. Amazon: referral fee"),
    ("fulfill_per_unit", "Fulfillment & shipping per unit ($)", False,
     "Pick, pack and outbound shipping minus shipping charged to the customer; FBA fulfillment fee; freight to the retailer. Per unit"),
    ("other_per_unit", "Other variable cost per unit ($)", False,
     "Optional: advertising, returns, retailer deductions per unit. Blank = 0. Leave out if you want margin before marketing"),
]
CHANNEL_REQUIRED = [c[0] for c in CHANNEL_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Scenarios: one or more rows per scenario. Rows with the same scenario name
# are applied together, top to bottom.
# ---------------------------------------------------------------------------
SCENARIO_COLUMNS = [
    ("scenario", "Scenario name", True, "Short name, e.g. 'China +20 pts'. Several rows with the same name are applied together"),
    ("origin", "Applies to origin", False, "Country of origin this row changes. Blank or All = every origin"),
    ("skus", "Applies to SKUs", False, "Optional: only these SKUs, separated by commas. Blank = every SKU from that origin"),
    ("extra_set", "Set additional tariffs to (%)", False,
     "Replace the additional tariff rate with this rate, e.g. 0% if extra tariffs are removed. Blank = leave as is"),
    ("extra_change", "Change additional tariffs by (pts)", False,
     "Add or subtract percentage points, e.g. 20% = 20 points more. Applied after 'Set'. Blank = no change"),
    ("base_set", "Set general duty rate to (%)", False,
     "Optional: new general duty rate, e.g. when moving origin changes the rate. Confirm with your broker. Blank = unchanged"),
    ("new_origin", "Move to origin", False, "Optional: the new country of origin if production moves. Blank = same origin"),
    ("fob_change", "Factory cost change (%)", False, "Optional: e.g. 8% if the new supplier is 8% more expensive. Blank = no change"),
    ("freight_change", "Freight change per unit ($)", False, "Optional: e.g. 0.30 if freight from the new origin costs $0.30 more per unit"),
]
SCENARIO_REQUIRED = [c[0] for c in SCENARIO_COLUMNS if c[2]]
CURRENT = "Current"

# Fields entered as percentages (stored as fractions, 25% = 0.25)
PCT_FIELDS = {"base_duty", "extra_duty", "fee_pct", "extra_set", "extra_change", "base_set", "fob_change"}

# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'num'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("landed_jump", "Flag SKUs whose landed cost per unit rises by at least (%)", 0.05, "pct",
     "A 5% rise in landed cost on a product with a 40% margin takes about 3 points of margin. Lower it to see smaller moves."),
    ("top_n", "Number of SKUs to list in each section of the memo", 10, "num",
     "The workbook always shows every SKU."),
]

# ---------------------------------------------------------------------------
# Brand questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("pass_through", "When your costs go up, how much of the increase can you usually pass on in price?",
     ["None (we absorb it)", "About half", "Most of it (~80%)", "All of it"], "About half"),
    ("cover_months", "How many months of stock do you usually have on hand or already on the water? "
                     "(Those units already paid today's duty, so a new tariff hits only after they sell through.)",
     None, 3),
    ("margin_floor", "Below what contribution margin (% of price) would you stop selling a SKU on a channel?",
     None, 0.10),
    ("rate_source", "Where do the duty rates in your file come from?",
     ["Broker entry summaries (CBP Form 7501)", "Broker or customs advisor estimate", "Our own estimate"],
     "Broker entry summaries (CBP Form 7501)"),
]

PASS_THROUGH = {"None (we absorb it)": 0.0, "About half": 0.5, "Most of it (~80%)": 0.8, "All of it": 1.0}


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
    pt = PASS_THROUGH.get(p["pass_through"], 0.5)
    out.append(("pass_through", "Share of any cost increase passed on in price", pt, "pct",
                f"Your answer: '{p['pass_through']}'. Used only in the 'with price pass-through' columns; "
                f"the main margin columns assume today's prices."))
    cover = max(0.0, min(12.0, _float(p["cover_months"], 3)))
    out.append(("cover_months", "Months of stock already landed at today's duty", cover, "num",
                f"Your answer: {cover:g} months. The first 12 months feel only {max(0.0, 12 - cover):g} months of a new rate."))
    floor = _float(p["margin_floor"], 0.10)
    if floor > 1:
        floor /= 100.0
    out.append(("margin_floor", "Contribution margin floor (% of price)", floor, "pct",
                "Below this a SKU on a channel is flagged 'Below floor'; below zero it is 'Loses money'."))
    confirmed = 1 if str(p["rate_source"]).startswith("Broker entry") else 0
    out.append(("rates_confirmed", "Duty rates taken from actual entry summaries? (1 = yes)", confirmed, "num",
                f"Your answer: '{p['rate_source']}'." + ("" if confirmed else
                                                         " Rates are estimates: confirm with a broker before acting.")))
    out.append(("landed_jump", "Landed cost rise that gets flagged", a["landed_jump"], "pct",
                "From the Assumptions tab of your input file."))
    return out
