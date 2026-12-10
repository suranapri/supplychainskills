"""Shared definitions for the Amazon Fee Leak Check.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, fee rates and parameters.

Fee rates are dated, editable assumptions. They come from Amazon's US 2026 FBA rate
card (as summarized by AMZ Prep, checked 21 Nov 2026). From 1 Feb 2027 Amazon folds
the aged inventory surcharge into a single age-based storage fee and changes how the
low-inventory-level fee is measured. Update RATES_AS_OF and the values below when the
2027 rate card is published in Seller Central.
"""

RATES_AS_OF = "US 2026 FBA rate card, checked 21 Nov 2026"
RATES_SOURCE = ("Amazon Seller Central US 2026 fee pages, as summarized at amzprep.com/amazon-fba-fees "
                "(checked 21 Nov 2026). 2027 changes (from 1 Feb 2027): novadata.io/resources/news/"
                "amazon-2027-fba-fee-changes-us")

# ---------------------------------------------------------------------------
# FBA_Inventory: one row per SKU (FNSKU) stocked at FBA. Snapshot as of today.
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
INV_COLUMNS = [
    ("sku", "SKU", True, "Your seller SKU. One row per SKU (FNSKU) stocked at FBA"),
    ("asin", "ASIN", False, "Amazon ASIN"),
    ("name", "Product name", False, "Short name you recognise"),
    ("available", "Units available at FBA", True,
     "FBA Inventory report: 'available'. Units that can be sold today"),
    ("inbound", "Units inbound to FBA", False,
     "FBA Inventory report: inbound working + shipped + received. Blank = 0"),
    ("aged_181_270", "Units aged 181-270 days", False,
     "FBA Inventory report: inv-age-181-to-270-days (add the 181-210, 211-240 and 241-270 columns if your report splits them)"),
    ("aged_271_365", "Units aged 271-365 days", False,
     "FBA Inventory report: inv-age-271-to-365-days (add the split columns if your report has them)"),
    ("aged_366_455", "Units aged 366-455 days", False,
     "FBA Inventory report: inv-age-365-plus-days. If your report does not split 456+, put all 365+ units here"),
    ("aged_456_plus", "Units aged 456+ days", False, "FBA Inventory report, if it shows a 456+ column. Blank = 0"),
    ("ais_est", "Estimated aged inventory surcharge next month ($)", False,
     "Optional. FBA Inventory report: add up the estimated-ais columns. If filled, this replaces the calculated surcharge"),
    ("units_t30", "Units shipped, last 30 days", True, "FBA Inventory report: units-shipped-t30"),
    ("units_t90", "Units shipped, last 90 days", True, "FBA Inventory report: units-shipped-t90"),
    ("amz_long", "Amazon longest side (in)", True, "Fee Preview report: longest-side. Amazon's own measurement"),
    ("amz_med", "Amazon median side (in)", True, "Fee Preview report: median-side"),
    ("amz_short", "Amazon shortest side (in)", True, "Fee Preview report: shortest-side"),
    ("amz_weight", "Amazon unit weight (lb)", True,
     "Fee Preview report: item-package-weight (convert to lb if shown in oz: divide by 16)"),
    ("your_long", "Your longest side (in)", False,
     "Packaged product as shipped, from your item master, packaging spec or a tape measure (NetSuite: item record dimensions)"),
    ("your_med", "Your median side (in)", False, "Packaged product as shipped"),
    ("your_short", "Your shortest side (in)", False, "Packaged product as shipped"),
    ("your_weight", "Your unit weight (lb)", False, "Packaged product as shipped"),
    ("fee_charged", "FBA fulfillment fee charged per unit ($)", False,
     "Fee Preview report: expected-fulfillment-fee-per-unit"),
    ("correct_fee", "Fulfillment fee at your dimensions, per unit ($)", False,
     "Optional. Enter your dimensions and weight in Amazon's FBA Revenue Calculator and copy the fulfillment fee. "
     "Needed to put a $ figure on a wrong size tier"),
    ("lil_fee_90d", "Low-inventory-level fee charged, last 90 days ($)", False,
     "Optional. Payments > Transaction view or Date Range report, fee type 'Low-inventory-level fee', this SKU. "
     "If filled, it replaces the estimate"),
    ("apparel", "Clothing, shoes, bags, jewelry or watches? (Y)", False,
     "Y = these categories are exempt from the 181-270 day aged surcharge"),
    ("notes", "Notes", False, "Anything unusual: a promo coming, a removal already in progress, a listing being merged"),
]
INV_REQUIRED = [c[0] for c in INV_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Inbound_Shipments: optional, one row per recent shipment plan in Send to Amazon.
# ---------------------------------------------------------------------------
SHIP_COLUMNS = [
    ("shipment", "Shipment name or ID", True, "From Send to Amazon"),
    ("ship_date", "Date created", False, "yyyy-mm-dd"),
    ("units", "Units", False, "Units in the shipment"),
    ("option_chosen", "Placement option chosen", True, "Minimal split, Partial split or Amazon-optimized split"),
    ("fee_chosen", "Placement fee, chosen option ($)", True, "Shown in Send to Amazon step 2 for the option you picked"),
    ("ship_chosen", "Shipping cost, chosen option ($)", True,
     "Partnered carrier estimate or your own carrier's quote for the option you picked"),
    ("option_alt", "Cheapest other option offered", False, "The other placement option Amazon showed"),
    ("fee_alt", "Placement fee, other option ($)", False, "Usually $0 for Amazon-optimized split"),
    ("ship_alt", "Shipping cost, other option ($)", False, "Shipping estimate shown for that option"),
    ("prep_alt", "Extra prep or labor for the other option ($)", False,
     "What your warehouse or 3PL charges to build the extra cartons or labels for more destinations. Blank = 0"),
]
SHIP_REQUIRED = [c[0] for c in SHIP_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Size tiers used for the low-inventory-level fee table (order matters).
# ---------------------------------------------------------------------------
LIL_TIERS = ["Small standard", "Large standard up to 3 lb", "Large standard 3-20 lb", "Small bulky", "Large bulky"]
LIL_BANDS = ["Under 14 days", "14-20 days", "21-27 days"]
LIL_RATES = [
    (0.89, 0.63, 0.32),
    (0.97, 0.70, 0.36),
    (1.11, 0.87, 0.47),
    (1.85, 1.02, 0.51),
    (2.09, 1.15, 0.57),
]

# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'money2' | 'num' | 'num2'
# ---------------------------------------------------------------------------
_R = f"Source: {RATES_AS_OF}. "
TEMPLATE_ASSUMPTIONS = [
    ("std_offpeak", "Storage, standard-size, Jan-Sep ($ per cubic foot per month)", 0.78, "money2",
     _R + "Monthly inventory storage fee."),
    ("std_peak", "Storage, standard-size, Oct-Dec ($ per cubic foot per month)", 2.40, "money2",
     _R + "Q4 peak rate, about 3x the rest of the year."),
    ("os_offpeak", "Storage, oversize, Jan-Sep ($ per cubic foot per month)", 0.56, "money2", _R),
    ("os_peak", "Storage, oversize, Oct-Dec ($ per cubic foot per month)", 1.40, "money2", _R),
    ("ais_181_270", "Aged surcharge, 181-270 days ($ per cubic foot per month)", 0.50, "money2",
     _R + "Amazon charges $0.50 / $1.00 / $1.50 across 181-210 / 211-240 / 241-270 days. The lowest tier is used "
          "because most reports give one 181-270 figure, so this is a floor."),
    ("ais_271_365", "Aged surcharge, 271-365 days ($ per cubic foot per month)", 5.45, "money2",
     _R + "Amazon charges $5.45 / $5.70 / $5.90 across 271-300 / 301-330 / 331-365 days. Lowest tier used (a floor)."),
    ("ais_366_455", "Aged surcharge, 366-455 days ($ per cubic foot per month)", 6.90, "money2", _R),
    ("ais_366_455_min", "Aged surcharge, 366-455 days: minimum per unit ($)", 0.30, "money2",
     _R + "Amazon charges the higher of the cubic-foot rate or this per-unit amount."),
    ("ais_456", "Aged surcharge, 456+ days ($ per cubic foot per month)", 7.90, "money2", _R),
    ("ais_456_min", "Aged surcharge, 456+ days: minimum per unit ($)", 0.35, "money2", _R),
] + [
    (f"lil_{i}_{j}", f"Low-inventory-level fee, {LIL_TIERS[i]}, {LIL_BANDS[j]} of supply ($ per unit)",
     LIL_RATES[i][j], "money2",
     _R + "Charged per unit shipped while the SKU has under 28 days of supply. From 1 Feb 2027 supply is measured "
          "on shipments four weeks before and after the assessment date.")
    for i in range(len(LIL_TIERS)) for j in range(len(LIL_BANDS))
] + [
    ("fuel", "Fuel and logistics surcharge on fulfillment fees", 0.035, "pct",
     _R + "3.5% on FBA fulfillment fees since 17 Apr 2026. Applied to the size-tier fee difference."),
    ("dim_tol", "Size check: tolerance on each side (inches)", 0.5, "num2",
     "Amazon's measurement can differ slightly from yours. Smaller gaps are ignored."),
    ("wt_tol", "Size check: tolerance on weight (lb)", 0.10, "num2", "About 1.6 oz."),
    ("ship_months", "Inbound_Shipments: months of shipments listed", 3, "num",
     "Used to turn the placement savings on the listed shipments into a yearly figure."),
]

# ---------------------------------------------------------------------------
# Brand mental-model questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("goal", "What matters most for your Amazon business over the next 12 months?",
     ["Margin", "Growth (stay in stock)", "Cash (less stock at Amazon)"], "Margin"),
    ("lead_time", "How many days from deciding to replenish FBA until the units are available to sell "
                  "(transfer or PO created to units available)?", None, 30),
    ("source", "Where does FBA replenishment come from?",
     ["Amazon Warehousing & Distribution (AWD)", "Own warehouse or 3PL", "Direct from supplier"],
     "Own warehouse or 3PL"),
    ("removal_stance", "How readily should the check recommend removing or liquidating aged stock?",
     ["Cautious", "Balanced", "Aggressive"], "Balanced"),
    ("new_seller", "Has your Professional selling account been using FBA for less than 365 days?",
     ["Yes", "No"], "No"),
]


def _float(v, default):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def derive_parameters(profile: dict, a: dict) -> list:
    """Turn profile answers into effective parameters. Returns (key, label, value, fmt, note)."""
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []
    goal = p["goal"]
    goal_days = {"Margin": 45, "Growth (stay in stock)": 60, "Cash (less stock at Amazon)": 35}.get(goal, 45)
    lt = _float(p["lead_time"], 30)
    target = max(goal_days, lt + 28)
    out.append(("target_days", "Target days of supply at FBA (stock above this is excess)", target, "num",
                f"The higher of {goal_days} days (goal '{goal}') and lead time {lt:.0f} days + 28 days, so the next "
                f"shipment lands before supply drops under Amazon's 28-day low-inventory line."))
    clear = {"Cautious": 6, "Balanced": 3, "Aggressive": 1.5}.get(p["removal_stance"], 3)
    out.append(("clear_months", "Aged stock that takes longer than this to sell is flagged for promotion or removal "
                                "(months)", clear, "num2", f"Removal stance '{p['removal_stance']}'."))
    src = {"Amazon Warehousing & Distribution (AWD)": 1, "Own warehouse or 3PL": 2, "Direct from supplier": 3}.get(p["source"], 2)
    out.append(("source_code", "Replenishment source (1 = AWD, 2 = own warehouse or 3PL, 3 = direct from supplier)",
                src, "num", f"'{p['source']}'. Changes the wording of the excess-stock fix."))
    exempt = 1 if p["new_seller"] == "Yes" else 0
    out.append(("lil_exempt", "Exempt from the low-inventory-level fee? (1 = yes)", exempt, "num",
                "New Professional sellers are exempt for their first 365 days." if exempt else
                "Not a new seller, so the fee applies."))
    return out
