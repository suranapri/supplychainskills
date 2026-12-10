"""Shared definitions for the Cover & Reorder Check.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, defaults and status rules.
"""

# ---------------------------------------------------------------------------
# SKU_Master: one row per SKU.
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
SKU_COLUMNS = [
    ("sku", "SKU", True, "Your SKU. Must match the SKU on every other tab"),
    ("name", "Product name", False, "Short name you recognise"),
    ("supplier", "Supplier", False, "Main supplier or factory"),
    ("unit_cost", "Landed cost per unit ($)", False,
     "Product cost + inbound freight + duty. Used only to put a $ value on overstock and transfers. Blank = units only"),
    ("system_lt", "Lead time in your system (weeks)", False,
     "The lead time your ERP, inventory app or planning sheet uses today, PO placed to stock on hand. Compared with what your POs actually took"),
    ("moq", "Minimum order quantity (units)", False, "Supplier MOQ. Shown next to suggested order quantities. Blank = none"),
    ("notes", "Notes", False, "Anything unusual: new supplier, stockouts, launches, discontinued"),
]
SKU_REQUIRED = [c[0] for c in SKU_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Inventory_by_Location: one row per SKU per location (snapshot as of today).
# ---------------------------------------------------------------------------
LOCATION_TYPES = ["FBA", "AWD", "3PL", "Own warehouse", "Retail / other"]
INV_COLUMNS = [
    ("sku", "SKU", True, "Your SKU"),
    ("location", "Location", True,
     "Short name for the place stock sits, e.g. FBA-US, AWD-US, 3PL-East, Warehouse-WA. Must match Sales_by_Location"),
    ("loc_type", "Location type", True, "FBA, AWD, 3PL, Own warehouse, or Retail / other"),
    ("feeds", "Feeds location", False,
     "Only for stock that doesn't sell from where it sits. AWD: enter the FBA location it replenishes (e.g. FBA-US). "
     "Its stock then counts as on the way to that location"),
    ("on_hand", "Units on hand (available)", True,
     "Sellable units now. FBA: 'Available' on the FBA Inventory report. Exclude unfulfillable and reserved-for-removal. Enter 0 if none"),
    ("inbound", "Units inbound to this location", False,
     "Already shipped and on the way to this location: FBA shipments in transit or receiving, transfers between your locations. "
     "Do NOT include open supplier POs here (they go on Purchase_Orders)"),
    ("inbound_eta", "Inbound expected date", False, "When the inbound units should be available. Blank = assumed within 2 weeks"),
]
INV_REQUIRED = [c[0] for c in INV_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Sales_by_Location: one row per SKU per selling location, last 12 weeks.
# ---------------------------------------------------------------------------
WEEKS = 12
SALES_COLUMNS = [
    ("sku", "SKU", True, "Your SKU"),
    ("location", "Location", True, "The location the units shipped from. Must match Inventory_by_Location"),
] + [
    (f"w{i}", f"Week {i}" + (" (oldest)" if i == 1 else (" (latest)" if i == WEEKS else "")), True,
     "Units shipped that week, net of cancellations. Week 12 is the most recent full week. "
     "Leave weeks blank before a SKU started selling here; use 0 for weeks it sold nothing")
    for i in range(1, WEEKS + 1)
] + [
    ("oos_days", "Days out of stock, last 12 weeks", False,
     "Days this SKU had zero sellable stock at this location. Used to correct demand that a stockout hid. Blank = 0"),
]
SALES_REQUIRED = [c[0] for c in SALES_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Purchase_Orders: one row per PO line, last 12-18 months, received and open.
# ---------------------------------------------------------------------------
PO_COLUMNS = [
    ("po", "PO number", False, "Your PO reference"),
    ("sku", "SKU", True, "Your SKU"),
    ("supplier", "Supplier", False, "Supplier name"),
    ("order_date", "Order date", True, "Date the PO was placed with the supplier"),
    ("receipt_date", "Receipt date", False,
     "Date the stock was received and available. Blank = still open. If received in parts, use the first receipt"),
    ("qty", "Units ordered", True, "Units on the PO line"),
    ("qty_received", "Units received", False, "Blank = all received (if a receipt date is given)"),
    ("destination", "Destination location", False,
     "Where the PO lands. Must match a location name. Blank = split across selling locations by demand"),
    ("expected_date", "Expected date (open POs)", False,
     "For open POs: when the supplier says it will arrive. Blank = order date + lead time"),
]
PO_REQUIRED = [c[0] for c in PO_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'num'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("min_po", "Minimum received POs before actual lead time is trusted", 3, "num",
     "With fewer received POs for a SKU, the screen falls back to the lead time in your system, then to your profile answer."),
    ("default_inbound_wk", "Inbound with no expected date: assume available in (weeks)", 2, "num",
     "Used when an inbound row has no date."),
    ("shift_flag", "Demand shift flag: last 4 weeks vs 12-week average, change of at least", 0.30, "pct",
     "Flags SKUs where recent demand moved enough that a 12-week average may mislead. It doesn't change the numbers."),
    ("min_transfer", "Smallest transfer worth suggesting (units)", 50, "num",
     "Transfers below this are not listed. Set it to your typical carton or pallet quantity."),
    ("holding_pct", "Holding cost: storage, insurance, shrink, obsolescence (% of inventory value per year)", 0.15, "pct",
     "Typical 12-20% before the cost of money. The cost of money is added from your profile answers. Used only for the $ cost of excess stock."),
]

# ---------------------------------------------------------------------------
# Brand profile questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
SERVICE_Z = {"90%": 1.2816, "95%": 1.6449, "97.5%": 1.9600, "99%": 2.3263}
PROFILE_QUESTIONS = [
    ("service_level", "How often do you want to get through a supplier lead time without running out? "
                      "(This sets safety stock. Higher = fewer stockouts, more stock.)",
     list(SERVICE_Z.keys()), "95%"),
    ("review_weeks", "How often do you place purchase orders for a typical SKU, in weeks? (e.g. 4 = monthly)",
     None, 4),
    ("max_cover", "Above how many weeks of cover (stock + on the way) does a SKU count as overstocked?",
     None, 26),
    ("default_lt", "Typical supplier lead time from placing a PO to stock on hand, in weeks? "
                   "(Used only for SKUs with too little PO history and no system lead time.)",
     None, 10),
    ("transfer_weeks", "How many weeks does it take to get stock from your warehouse or 3PL into Amazon (FBA or AWD)?",
     None, 2),
    ("cost_of_capital", "What does money cost you per year (loan or credit-line rate, or target return), as a %?",
     None, 0.10),
]


def _float(v, default):
    try:
        v = float(str(v).replace("%", "").strip()) if isinstance(v, str) else float(v)
    except (TypeError, ValueError):
        return default
    return v


def derive_parameters(profile: dict, a: dict) -> list:
    """Turn profile answers (and template assumptions) into effective parameters.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []
    sl = str(p["service_level"]).strip()
    if sl not in SERVICE_Z:
        f = _float(sl, 0.95)
        f = f / 100 if f > 1 else f
        sl = min(SERVICE_Z, key=lambda k: abs(float(k.rstrip("%")) / 100 - f))
    out.append(("z", f"Safety factor (z) for a {sl} chance of not running out during a lead time", SERVICE_Z[sl], "num2",
                f"Service level answer '{sl}'. z is the number of standard deviations of lead-time demand held as safety stock."))
    out.append(("service", "Service level target", float(sl.rstrip("%")) / 100, "pct", "Your answer"))
    out.append(("review", "Order cycle: weeks between POs", _float(p["review_weeks"], 4), "num1",
                "Your answer. Adds one cycle of demand on top of the reorder point to give the order-up-to level."))
    out.append(("max_cover", "Overstock above (weeks of cover incl. on the way)", _float(p["max_cover"], 26), "num1",
                "Your answer"))
    out.append(("default_lt", "Fallback supplier lead time (weeks)", _float(p["default_lt"], 10), "num1",
                "Your answer. Used only when PO history is thin and no system lead time is given."))
    out.append(("transfer_wk", "Extra weeks to get stock into FBA / AWD", _float(p["transfer_weeks"], 2), "num1",
                "Your answer. Added to the supplier lead time for FBA and AWD locations."))
    coc = _float(p["cost_of_capital"], 0.10)
    if coc > 1:
        coc /= 100.0
    out.append(("carry_rate", "Inventory carrying cost (% of inventory value per year)", coc + a["holding_pct"], "pct",
                f"Cost of money {coc:.0%} + holding {a['holding_pct']:.0%}"))
    return out
