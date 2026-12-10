"""Shared definitions for 2-Day Delivery Reach.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, defaults and rules.
"""
import re

# ---------------------------------------------------------------------------
# Shipments: one row per package (a multi-box order has one row per box).
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
SHIP_COLUMNS = [
    ("order_id", "Order ID", True, "Your order number. Packages from the same order share it; an order counts as delivered when its last package is"),
    ("tracking", "Tracking number", False, "Carrier tracking number. Used to spot the same package pasted in twice"),
    ("ship_date", "Ship date", True, "Date the carrier picked the package up (label date is fine)"),
    ("delivery_date", "Delivery date", False,
     "Date delivered, from tracking. Needed to measure actual speed. Blank = not known (left out of speed shares; reach then uses the rule of thumb on the Assumptions tab)"),
    ("origin", "Ship-from location", True, "Warehouse or 3PL node the package left from, e.g. Reno 3PL, Columbus warehouse"),
    ("carrier", "Carrier", True, "UPS, FedEx, USPS, OnTrac, Amazon Shipping, DHL eCommerce, ..."),
    ("service", "Service", True,
     "Exactly as on the label or invoice: UPS Ground, FedEx 2Day, USPS Ground Advantage. Service_Map tab says which speed tier each one is"),
    ("dest_zip", "Destination ZIP", False, "Ship-to ZIP code (5 digits). Used to find the state if the state column is blank"),
    ("dest_state", "Destination state", False, "Two-letter state code, e.g. NY. Blank = worked out from the ZIP"),
    ("zone", "Zone", True,
     "Carrier zone from the invoice or shipping app (2 to 8 for the lower 48). 'Zone 5', '005' and '5' all work. If missing, look it up on the carrier's zone chart for your ship-from ZIP"),
    ("channel", "Sales channel", False, "Shopify, Amazon MCF, wholesale, ... Optional, for filtering"),
    ("cust_expedited", "Customer chose faster shipping? (Y)", False,
     "Y = the customer picked and paid for this faster service at checkout. Counted separately from premium services you chose"),
]
SHIP_REQUIRED = [c[0] for c in SHIP_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Service tiers. Premium tiers are faster than ground and usually cost more.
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


def norm_zip(v):
    """Return a 5-character ZIP string, or None. 2134 -> '02134'; '02134-1234' -> '02134'."""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f"{int(v):05d}" if 0 < v < 100000 else None
    m = re.match(r"\s*(\d{3,5})", str(v))
    if not m:
        return None
    return m.group(1).zfill(5)


# ---------------------------------------------------------------------------
# ZIP3 -> state (USPS 3-digit ZIP prefixes). Ranges are inclusive and approximate:
# a handful of prefixes cross a state line. A state typed in the export always wins.
# (first ZIP3, last ZIP3, state)
# ---------------------------------------------------------------------------
ZIP3_RANGES = [
    (5, 5, "NY"), (6, 7, "PR"), (8, 8, "VI"), (9, 9, "PR"), (10, 27, "MA"), (28, 29, "RI"), (30, 38, "NH"),
    (39, 49, "ME"), (50, 59, "VT"), (60, 69, "CT"), (70, 89, "NJ"), (90, 99, "AE"), (100, 149, "NY"),
    (150, 196, "PA"), (197, 199, "DE"), (200, 200, "DC"), (201, 201, "VA"), (202, 205, "DC"), (206, 219, "MD"),
    (220, 246, "VA"), (247, 268, "WV"), (270, 289, "NC"), (290, 299, "SC"), (300, 319, "GA"), (320, 339, "FL"),
    (340, 340, "AA"), (341, 349, "FL"), (350, 369, "AL"), (370, 385, "TN"), (386, 397, "MS"), (398, 399, "GA"),
    (400, 427, "KY"), (430, 459, "OH"), (460, 479, "IN"), (480, 499, "MI"), (500, 528, "IA"), (530, 549, "WI"),
    (550, 567, "MN"), (569, 569, "DC"), (570, 577, "SD"), (580, 588, "ND"), (590, 599, "MT"), (600, 629, "IL"),
    (630, 658, "MO"), (660, 679, "KS"), (680, 693, "NE"), (700, 714, "LA"), (716, 729, "AR"), (730, 732, "OK"),
    (733, 733, "TX"), (734, 749, "OK"), (750, 799, "TX"), (800, 816, "CO"), (820, 831, "WY"), (832, 838, "ID"),
    (840, 847, "UT"), (850, 865, "AZ"), (870, 884, "NM"), (885, 885, "TX"), (889, 898, "NV"), (900, 961, "CA"),
    (962, 966, "AP"), (967, 968, "HI"), (969, 969, "GU"), (970, 979, "OR"), (980, 994, "WA"), (995, 999, "AK"),
]

# Census regions (plus 'Outside lower 48' for AK, HI, territories and military mail)
REGION_OF = {}
for _st in "CT ME MA NH RI VT NJ NY PA".split():
    REGION_OF[_st] = "Northeast"
for _st in "IL IN MI OH WI IA KS MN MO NE ND SD".split():
    REGION_OF[_st] = "Midwest"
for _st in "DE DC FL GA MD NC SC VA WV AL KY MS TN AR LA OK TX".split():
    REGION_OF[_st] = "South"
for _st in "AZ CO ID MT NV NM UT WY CA OR WA".split():
    REGION_OF[_st] = "West"
for _st in "AK HI PR VI GU AA AE AP".split():
    REGION_OF[_st] = "Outside lower 48"
REGIONS = ["Northeast", "Midwest", "South", "West", "Outside lower 48"]


def state_from_zip(z5):
    if not z5:
        return None
    try:
        z3 = int(z5[:3])
    except ValueError:
        return None
    for lo, hi, st in ZIP3_RANGES:
        if lo <= z3 <= hi:
            return st
    return None


# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'num'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("two_day", "Fast-delivery target for the '2-day' share (business days)", 2, "num",
     "Business days from ship date to delivery date, weekends excluded, holidays not excluded."),
    ("reach_threshold", "Ground 'reaches in time' when at least this share of ground packages to a zone arrive in time", 0.85, "pct",
     "Used when the strictness question on the Brand_Profile tab is not answered."),
    ("min_measured", "Minimum ground packages with a delivery date before a lane (ship-from + zone) counts as measured", 10, "num",
     "Below this, the rule of thumb below is used instead of your own delivery data."),
    ("fallback_2day_zone", "Rule of thumb if a lane can't be measured: highest zone ground reaches in 2 business days", 3, "num",
     "Rough rule for UPS / FedEx ground from one origin, as of Nov 2026; it varies by origin and changes when carriers re-time their "
     "networks. Replace it with your carrier's time-in-transit map, or add delivery dates so your own data decides."),
    ("fallback_3day_zone", "Rule of thumb if a lane can't be measured: highest zone ground reaches in 3 business days", 5, "num",
     "Same caveat and date as above. For a promise of 4+ business days every zone is assumed reachable by ground."),
    ("min_state_orders", "Minimum orders with a delivery date before a state is ranked in 'where you fall short'", 10, "num",
     "Keeps a state with 2 late orders out of the top of the list."),
]

# ---------------------------------------------------------------------------
# Brand mental-model questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("promise", "What delivery speed do you promise customers on your standard (free or cheapest) shipping option?",
     ["2 business days", "3 business days", "3-5 business days", "5+ business days or no promise"], "3-5 business days"),
    ("strictness", "How sure do you want to be before calling a zone 'reached by ground in time'?",
     ["Most packages arrive in time (80%)", "Nearly all arrive in time (85%)", "Almost every one arrives in time (95%)"],
     "Nearly all arrive in time (85%)"),
    ("cust_choice", "Can customers choose and pay for faster shipping at checkout?",
     ["Yes, and the export marks those orders", "Yes, but the export doesn't mark them", "No, we choose the service"],
     "No, we choose the service"),
]

PROMISE_DAYS = {"2 business days": 2, "3 business days": 3, "3-5 business days": 5, "5+ business days or no promise": 7}
STRICT = {"Most packages arrive in time (80%)": 0.80, "Nearly all arrive in time (85%)": 0.85,
          "Almost every one arrives in time (95%)": 0.95}


def derive_parameters(profile: dict, a: dict) -> list:
    """Turn profile answers (and template assumptions) into effective parameters.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []
    days = PROMISE_DAYS.get(p["promise"], 5)
    out.append(("promise_days", "Delivery promise in use (business days)", days, "num",
                f"'{p['promise']}'" + (" (no promise: 7 days used)" if days == 7 else "")))
    if "strictness" in profile and profile["strictness"] in STRICT:
        thr, note = STRICT[profile["strictness"]], f"From your answer '{profile['strictness']}'"
    else:
        thr, note = a["reach_threshold"], f"Template value {a['reach_threshold']:.0%} (strictness not answered)"
    out.append(("reach_eff", "Ground counts as reaching a lane in time when this share arrives in time", thr, "pct", note))
    return out


def fallback_zone(promise_days, a):
    """Rule-of-thumb highest zone ground reaches within the promise."""
    if promise_days <= 2:
        return a["fallback_2day_zone"]
    if promise_days <= 3:
        return a["fallback_3day_zone"]
    return 99
