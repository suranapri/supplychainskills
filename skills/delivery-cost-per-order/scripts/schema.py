"""Shared definitions for Delivery Cost per Order.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, defaults and rules.
"""
import re

# ---------------------------------------------------------------------------
# Shipments: one row per package (a multi-box order has one row per box).
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
SHIP_COLUMNS = [
    ("order_id", "Order ID", True, "Your order number. Packages from the same order share it, so cost per order adds them up"),
    ("ship_date", "Ship date", True, "Date the carrier picked the package up (label date is fine)"),
    ("delivery_date", "Delivery date", False,
     "Date delivered, from tracking. Used only to test whether ground arrives within your promise on each lane (for the premium-service check). Blank = not known (the rule of thumb on the Assumptions tab is used)"),
    ("origin", "Ship-from location", True, "Warehouse or 3PL node the package left from, e.g. Reno 3PL, Columbus warehouse"),
    ("carrier", "Carrier", True, "UPS, FedEx, USPS, OnTrac, Amazon Shipping, DHL eCommerce, ..."),
    ("service", "Service", True,
     "Exactly as on the label or invoice: UPS Ground, FedEx 2Day, USPS Ground Advantage. Service_Map tab says which speed tier each one is"),
    ("dest_zip", "Destination ZIP", False, "Ship-to ZIP code (5 digits)"),
    ("zone", "Zone", True,
     "Carrier zone from the invoice (2 to 8 for the lower 48). 'Zone 5', '005' and '5' all work. If missing, look it up on the carrier's zone chart for your ship-from ZIP"),
    ("channel", "Sales channel", False, "Shopify, Amazon MCF, wholesale, ... Optional, for filtering"),
    ("sku", "Main SKU in package", False, "The SKU (or bundle) that decided the box size. Used to find which products cause dim-weight charges"),
    ("box", "Box or mailer used", False, "Your packaging ID, e.g. BX-M 14x10x6 or Poly 10x13"),
    ("units", "Units in package", False, "Blank = 1"),
    ("actual_wt", "Actual weight (lb)", True, "Scale weight of the packed box, in pounds (ounces / 16)"),
    ("billed_wt", "Billed weight (lb)", False,
     "Weight the carrier charged for (also called rated weight). Blank = worked out from dimensions and the dim divisor"),
    ("length", "Length (in)", False, "Longest side of the packed box, inches"),
    ("width", "Width (in)", False, "Inches"),
    ("height", "Height (in)", False, "Inches"),
    ("cost", "Total shipping cost ($)", True,
     "Everything charged for this package after discounts: base rate, fuel, residential, delivery area and other surcharges. Use what you pay the 3PL if it re-bills postage"),
    ("cust_expedited", "Customer chose faster shipping? (Y)", False,
     "Y = the customer picked and paid for this faster service at checkout. Those packages are never counted as overspend"),
]
SHIP_REQUIRED = [c[0] for c in SHIP_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Service tiers. Premium tiers are compared against Ground.
# ---------------------------------------------------------------------------
TIERS = ["Ground", "Economy", "3-Day", "2-Day", "Overnight", "Other"]
PREMIUM_TIERS = ["3-Day", "2-Day", "Overnight"]
TIER_HELP = {
    "Ground": "Standard ground: UPS Ground, FedEx Ground / Home Delivery, USPS Ground Advantage, regional ground",
    "Economy": "Slower hand-off services: UPS Ground Saver, FedEx Ground Economy, DHL eCommerce",
    "3-Day": "Deferred air or priority: UPS 3 Day Select, FedEx Express Saver, USPS Priority Mail",
    "2-Day": "UPS 2nd Day Air, FedEx 2Day",
    "Overnight": "Next Day Air, Standard / Priority Overnight, Priority Mail Express",
    "Other": "Not recognised: set the tier yourself on the Service_Map tab",
}

# Common service names pre-filled on the Service_Map tab (name, tier)
SERVICE_MAP_DEFAULTS = [
    ("UPS Ground", "Ground"), ("UPS Ground Saver", "Economy"), ("UPS SurePost", "Economy"),
    ("UPS 3 Day Select", "3-Day"), ("UPS 2nd Day Air", "2-Day"), ("UPS 2nd Day Air A.M.", "2-Day"),
    ("UPS Next Day Air Saver", "Overnight"), ("UPS Next Day Air", "Overnight"),
    ("FedEx Ground", "Ground"), ("FedEx Home Delivery", "Ground"), ("FedEx Ground Economy", "Economy"),
    ("FedEx Express Saver", "3-Day"), ("FedEx 2Day", "2-Day"), ("FedEx 2Day A.M.", "2-Day"),
    ("FedEx Standard Overnight", "Overnight"), ("FedEx Priority Overnight", "Overnight"),
    ("USPS Ground Advantage", "Ground"), ("USPS Priority Mail", "3-Day"), ("USPS Priority Mail Express", "Overnight"),
    ("OnTrac Ground", "Ground"), ("Amazon Shipping Ground", "Ground"), ("DHL eCommerce", "Economy"),
]

# keyword rules for services not on the map; checked in order
_TIER_RULES = [
    (r"express saver|3 ?day|three day|priority mail(?! express)", "3-Day"),
    (r"overnight|next day|priority mail express|first overnight|1 ?day", "Overnight"),
    (r"2 ?day|2nd day|second day|two day", "2-Day"),
    (r"saver|economy|surepost|smartpost|ecommerce|parcel select", "Economy"),
    (r"ground|home delivery|advantage", "Ground"),
]


def classify_service(name, service_map):
    """Tier for a service name: exact (case-insensitive) match on the map, else keyword rules, else Other."""
    s = str(name or "").strip()
    low = s.lower()
    for k, v in service_map.items():
        if k.strip().lower() == low and v in TIERS:
            return v
    for pat, tier in _TIER_RULES:
        if re.search(pat, low):
            return tier
    return "Other"


def parse_zone(v):
    """'Zone 5', '005', 5, 5.0 -> 5. Anything else -> None."""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return int(v) if 1 <= v <= 99 else None
    m = re.search(r"(\d+)", str(v))
    if not m:
        return None
    z = int(m.group(1))
    return z if 1 <= z <= 99 else None


def weight_band(billed):
    if billed <= 1:
        return "1 lb"
    if billed <= 5:
        return "2-5 lb"
    if billed <= 10:
        return "6-10 lb"
    if billed <= 20:
        return "11-20 lb"
    if billed <= 50:
        return "21-50 lb"
    return "51+ lb"


# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'num'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("dim_divisor", "Dim divisor, UPS / FedEx / most regional carriers (cubic inches per lb)", 139, "num",
     "139 is the published divisor for UPS and FedEx daily rates since 2017; check your current service guide and contract, "
     "which may set a higher (cheaper) divisor. Your Brand_Profile answer overrides this."),
    ("dim_divisor_usps", "Dim divisor, USPS (cubic inches per lb; only boxes over 1 cubic foot)", 166, "num",
     "USPS charges dimensional weight only on packages larger than 1 cubic foot (1,728 cubic inches). Check the current USPS price list."),
    ("reach_threshold", "Ground counts as meeting your promise on a lane when at least this share of its ground packages arrive in time", 0.85, "pct",
     "Used only for the premium-service check. Adjusted by your answer on strictness (Brand_Profile tab)."),
    ("min_measured", "Minimum ground packages with a delivery date before a zone counts as measured", 10, "num",
     "Below this, the rules of thumb below are used instead of your own delivery data."),
    ("fallback_2day_zone", "Rule of thumb if a lane can't be measured and you promise 2 business days: highest zone ground reaches in time", 3, "num",
     "Rough rule for UPS / FedEx ground from a single origin; it varies by origin. Replace it with your carrier's "
     "time-in-transit map, or add delivery dates so your own data decides."),
    ("fallback_3day_zone", "Rule of thumb if a lane can't be measured and you promise 3 business days: highest zone ground reaches in time", 5, "num",
     "Same caveat as above. For a promise of 4+ business days every zone is assumed reachable by ground."),
]

# ---------------------------------------------------------------------------
# Brand mental-model questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("promise", "What delivery speed do you promise customers on your standard (free or cheapest) shipping option?",
     ["2 business days", "3 business days", "3-5 business days", "5+ business days or no promise"], "3-5 business days"),
    ("priority", "How sure must ground be of meeting your promise before premium service counts as unnecessary?",
     ["Usually (80% of ground packages on time)", "Most of the time (85%)", "Almost always (95%)"], "Most of the time (85%)"),
    ("cust_choice", "Can customers choose and pay for faster shipping at checkout?",
     ["Yes, and the export marks those orders", "Yes, but the export doesn't mark them", "No, we choose the service"],
     "No, we choose the service"),
    ("divisor", "What dim divisor is in your carrier contract (cubic inches per lb)? Leave blank if you're not sure.",
     None, None),
]

PROMISE_DAYS = {"2 business days": 2, "3 business days": 3, "3-5 business days": 5, "5+ business days or no promise": 7}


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
    days = PROMISE_DAYS.get(p["promise"], 5)
    out.append(("promise_days", "Delivery promise in use (business days)", days, "num",
                f"'{p['promise']}'" + (" (no promise: 7 days used)" if days == 7 else "")))

    pri = p["priority"]
    thr = {"Usually (80% of ground packages on time)": 0.80, "Almost always (95%)": 0.95}.get(pri, a["reach_threshold"])
    out.append(("reach_eff", "Ground counts as meeting your promise on a lane when this share arrives in time", thr, "pct",
                {"Usually (80% of ground packages on time)": "80%: you answered 'usually'",
                 "Almost always (95%)": "95%: you answered 'almost always'"}.get(
                    pri, f"Template value {a['reach_threshold']:.0%}")))

    div = _float(p["divisor"], None)
    if div and div > 0:
        out.append(("div_eff", "Dim divisor in use, UPS / FedEx / other (cubic inches per lb)", div, "num",
                    "From your contract (Brand_Profile answer)"))
    else:
        out.append(("div_eff", "Dim divisor in use, UPS / FedEx / other (cubic inches per lb)", a["dim_divisor"], "num",
                    "Template value; you weren't sure of your contract divisor"))
    return out


def fallback_zone(promise_days, a):
    """Rule-of-thumb highest zone ground reaches within the promise."""
    if promise_days <= 2:
        return a["fallback_2day_zone"]
    if promise_days <= 3:
        return a["fallback_3day_zone"]
    return 99
