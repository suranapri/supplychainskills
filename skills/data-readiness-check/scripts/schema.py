"""Shared definitions for the Data Readiness Check.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, defaults and decision areas.
"""

# ---------------------------------------------------------------------------
# Item_Master: one row per SKU, as exported from wherever product data lives.
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
ITEM_COLUMNS = [
    ("sku", "SKU", True, "Your SKU. Must match the SKU used on the Sales tab"),
    ("name", "Product name", False, "Title or short name. Used to spot possible duplicate records"),
    ("status", "Status", False, "Active or Discontinued. Discontinued SKUs with no sales are left out of the no-sales list"),
    ("upc", "UPC / GTIN / EAN", False, "Barcode. Two SKUs sharing a barcode is usually a duplicate record"),
    ("price", "List price ($)", False, "Your regular selling price (website or MSRP). Used to sanity-check cost"),
    ("unit_cost", "Unit cost ($)", False, "Landed cost per unit if you have it, otherwise product cost from the supplier"),
    ("weight", "Unit weight", False, "Packaged weight of one sellable unit, in the unit you chose on Brand_Profile (lb or kg)"),
    ("length", "Length", False, "Packaged length of one unit, in inches or cm (Brand_Profile)"),
    ("width", "Width", False, "Packaged width"),
    ("height", "Height", False, "Packaged height"),
    ("lead_time", "Supplier lead time", False, "PO placed to stock on hand, in days or weeks (Brand_Profile)"),
    ("origin", "Country of origin", False, "Where the product is made, e.g. China, Vietnam, USA"),
    ("hts", "HTS code", False, "Harmonized tariff code used on your customs entries, e.g. 4201.00.3000"),
    ("case_pack", "Case pack (units per carton)", False, "Units in one master carton from the supplier"),
    ("moq", "Supplier MOQ (units)", False, "Minimum order quantity per PO"),
    ("supplier", "Supplier", False, "Main supplier name"),
]
ITEM_REQUIRED = [c[0] for c in ITEM_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Sales: one row per SKU per channel, last 12 months.
# ---------------------------------------------------------------------------
SALES_COLUMNS = [
    ("sku", "SKU", True, "SKU exactly as it appears in the channel export"),
    ("channel", "Channel", True, "Shopify, Amazon, Wholesale, Walmart, TikTok Shop... Channels with 'Amazon' in the name are used for the Amazon check"),
    ("units_12m", "Units sold, last 12 months", True, "Net of cancellations"),
    ("revenue_12m", "Net revenue, last 12 months ($)", True, "After discounts, before fees. Excludes sales tax and shipping charged"),
]
SALES_REQUIRED = [c[0] for c in SALES_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Fields checked, in display order: (key, label, status column header)
# ---------------------------------------------------------------------------
FIELDS = [
    ("cost", "Unit cost"),
    ("price", "List price"),
    ("weight", "Unit weight"),
    ("dims", "Dimensions (L x W x H)"),
    ("lead", "Supplier lead time"),
    ("origin", "Country of origin"),
    ("hts", "HTS code"),
    ("case_pack", "Case pack"),
    ("moq", "Supplier MOQ"),
]
FIELD_LABEL = dict(FIELDS)

# ---------------------------------------------------------------------------
# Decision areas: what each decision needs, and which revenue it is judged on.
# (key, decision, skill that answers it, required field keys, supporting field keys, revenue scope)
#   scope: 'all' = all revenue, 'amazon' = revenue on channels with 'amazon' in the name
# ---------------------------------------------------------------------------
AREAS = [
    ("profit", "Which SKUs make money, and how much cash sits in stock",
     "What Should I Sell; Cash Locked in Inventory", ["cost"], ["price"], "all"),
    ("amazon", "Which Amazon fees can be avoided (size tier, storage, placement)",
     "Amazon Fee Leak Check", ["weight", "dims"], [], "amazon"),
    ("delivery", "What each order costs to deliver (dim weight, zones, service)",
     "Delivery Cost & Speed Check", ["weight", "dims"], [], "all"),
    ("tariff", "What tariff changes do to landed cost and margin",
     "Tariff & Landed Cost Scenarios", ["cost", "origin", "hts"], [], "all"),
    ("reorder", "When to reorder, and which SKUs will stock out or pile up",
     "Cover & Reorder Check", ["lead"], ["case_pack", "moq"], "all"),
    ("identity", "Whether sales, inventory and costs line up on the same SKU (every decision)",
     "All of the above", [], [], "all"),
]
AREA_KEYS = [a[0] for a in AREAS]

# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'num'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("usable_pct", "Usable with caveats: share of revenue with clean data at or above", 0.80, "pct",
     "Below this a decision is 'Not ready': the answer would rest on guesses for too much of the business."),
    ("max_weight_lb", "Check: unit weight above (lb)", 150, "num",
     "Above the usual parcel limit. Real for furniture or bulk items; often a carton weight or a kg/lb mix-up."),
    ("max_dim_in", "Check: longest side above (inches)", 108, "num",
     "The usual parcel length limit. Often a cm/inch mix-up or carton dims on a unit record."),
    ("dim_divisor", "Dimensional weight divisor (cubic inches per lb)", 139, "num",
     "The divisor most US parcel carriers use for dimensional weight."),
    ("dim_ratio_max", "Check: dimensional weight more than this many times actual weight", 15, "num",
     "A box that bills at 15x its real weight usually means dims are in cm or weight is in oz. Very light, bulky items can be real."),
    ("max_lead_days", "Check: lead time above (days)", 365, "num",
     "Over a year usually means a typo or weeks entered as days."),
    ("default_lead_share", "Warn: one lead time value used on at least this share of SKUs", 0.60, "pct",
     "When most SKUs share one lead time, it is usually a system default nobody has updated, not what suppliers deliver."),
    ("cost_price_max", "Check: unit cost at or above this share of list price", 1.00, "pct",
     "Cost at or above price usually means a case cost on a unit record, or a price that is out of date."),
    ("cost_price_min", "Check: unit cost below this share of list price", 0.03, "pct",
     "A cost under 3% of price often means a missing digit or a cost per component, not per unit."),
]

# ---------------------------------------------------------------------------
# Brand questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("urgent", "Which decision matters most to you in the next 6 months?",
     ["SKU profit and cash", "Amazon fees", "Delivery cost", "Tariffs and landed cost", "Reorders and stockouts"],
     "SKU profit and cash"),
    ("system", "Where does your product data officially live (the record you would fix first)?",
     ["ERP (NetSuite, Acumatica, etc.)", "Shopify", "Inventory app or 3PL portal", "A spreadsheet", "Several places, none is the master"],
     "Shopify"),
    ("imports", "Do you import any of your products into the US?",
     ["Yes, most of them", "Some of them", "No, everything is made in the US"], "Yes, most of them"),
    ("strictness", "How clean does data need to be before you call a decision 'Ready'?",
     ["Strict (98% of revenue)", "Standard (95% of revenue)", "Lenient (90% of revenue)"], "Standard (95% of revenue)"),
    ("lead_unit", "Is supplier lead time in your file in days or weeks?", ["Days", "Weeks"], "Days"),
    ("dim_unit", "Are weights and dimensions in pounds and inches, or kilograms and centimetres?",
     ["lb and inches", "kg and cm"], "lb and inches"),
]

URGENT_TO_AREA = {"SKU profit and cash": "profit", "Amazon fees": "amazon", "Delivery cost": "delivery",
                  "Tariffs and landed cost": "tariff", "Reorders and stockouts": "reorder"}


def derive_parameters(profile: dict, a: dict) -> list:
    """Turn profile answers (and template assumptions) into effective parameters.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []
    ready = {"Strict (98% of revenue)": 0.98, "Standard (95% of revenue)": 0.95,
             "Lenient (90% of revenue)": 0.90}.get(p["strictness"], 0.95)
    out.append(("ready_pct", "Ready: share of revenue with clean data at or above", ready, "pct",
                f"Strictness '{p['strictness']}'."))
    imports = 0 if str(p["imports"]).startswith("No") else 1
    out.append(("imports", "Imported products? (1 = yes: origin and HTS are checked)", imports, "num",
                f"'{p['imports']}'" + ("; tariff check and HTS codes are not applicable." if not imports else "")))
    lf = 7 if p["lead_unit"] == "Weeks" else 1
    out.append(("lead_factor", "Days per lead time unit in your file", lf, "num", f"Lead time in {p['lead_unit'].lower()}."))
    metric = p["dim_unit"] == "kg and cm"
    out.append(("weight_factor", "Pounds per weight unit in your file", 2.20462 if metric else 1.0, "num",
                f"Weights in {'kg' if metric else 'lb'}."))
    out.append(("dim_factor", "Inches per dimension unit in your file", 1 / 2.54 if metric else 1.0, "num",
                f"Dimensions in {'cm' if metric else 'inches'}."))
    out.append(("urgent_weight", "Priority multiplier for fixes that unblock your most urgent decision", 2, "num",
                f"Most urgent decision: '{p['urgent']}'."))
    return out
