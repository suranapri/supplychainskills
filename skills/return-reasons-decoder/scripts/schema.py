"""Shared definitions for the Return Reasons Decoder.

make_template.py and analyze.py both import from here so the template, the classification
step, the analysis and the results workbook always agree on columns, themes and defaults.
"""
import hashlib
import re

# ---------------------------------------------------------------------------
# Returns: one row per return line (one SKU on one return), any period.
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
RETURN_COLUMNS = [
    ("return_id", "Return ID", False, "RMA, return ID or license plate number. Blank = row number is used"),
    ("return_date", "Return date", False, "Date the return was requested or received. Used to show the period covered"),
    ("order_id", "Order ID", False, "Original order number. Not used in the maths; handy for tracing"),
    ("sku", "SKU", True, "Your SKU. Must match the SKU used on the Sales tab"),
    ("channel", "Channel", True, "Where the item was sold: e.g. Shopify, Amazon, Wholesale, Walmart, TikTok Shop"),
    ("units", "Units returned", True, "Units on this return line. Usually 1"),
    ("refund", "Refund value ($)", False,
     "Amount refunded to the customer for this line, excluding tax. Blank = estimated from the average selling price on the Sales tab"),
    ("reason_code", "Reason code", False,
     "The reason the customer picked from a list: Amazon 'reason', Shopify return reason, Loop/AfterShip/Happy Returns reason"),
    ("reason_text", "Customer comment", False,
     "Free text the customer typed: Amazon 'customer-comments', Shopify/Loop/AfterShip note. This is what gets read and classified"),
    ("condition", "Condition / disposition", False,
     "Optional: Sellable, Damaged, Customer damaged, Defective (Amazon 'detailed-disposition'). Shown for context only"),
]
RETURN_REQUIRED = [c[0] for c in RETURN_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# Sales: one row per SKU per channel, units sold in the SAME period as the returns.
# Optional, but without it there are no return rates.
# ---------------------------------------------------------------------------
SALES_COLUMNS = [
    ("sku", "SKU", True, "Your SKU"),
    ("channel", "Channel", True, "Spell channels exactly as on the Returns tab"),
    ("units_sold", "Units sold, same period as returns", True, "Net of cancellations. Same date range as the returns you pasted"),
    ("revenue", "Net revenue, same period ($)", False, "Product revenue after discounts, excluding tax and shipping. Used to estimate missing refund values"),
]
SALES_REQUIRED = [c[0] for c in SALES_COLUMNS if c[2]]

PRODUCT_COLUMNS = [
    ("sku", "SKU", True, "Your SKU"),
    ("name", "Product name", False, "Short name you recognise"),
    ("category", "Category", False, "Product line or collection"),
]

# ---------------------------------------------------------------------------
# Fixed theme taxonomy. Every return line ends up in exactly one theme.
# (code, label, default owner, fixability, definition, first fix to try)
# fixability: "Fixable" | "Partly" | "Not controllable"
# ---------------------------------------------------------------------------
THEMES = [
    ("SIZE_FIT", "Size or fit", "Listing content & size guidance", "Fixable",
     "Worn or sized product is too big, too small, too long, too tight, or the customer bought two sizes to compare.",
     "Fix the size chart and add fit notes ('runs small', model's size, measurements) on every channel listing."),
    ("NOT_AS_DESCRIBED", "Not as described", "Listing content", "Fixable",
     "Looks, measures, works or is made differently from what the listing said or showed: colour, size of a hard good, material, "
     "features, what's in the box, compatibility.",
     "Correct photos, colour, dimensions, materials and compatibility claims; say what is and isn't included."),
    ("QUALITY_DEFECT", "Defective or poor quality", "Product quality & supplier", "Fixable",
     "Broke, failed, leaked, tore, pilled, smells or doesn't work, through no fault of shipping.",
     "Send the verbatims and units to the supplier; tighten inspection on the failing component."),
    ("DAMAGED_IN_TRANSIT", "Arrived damaged", "Packaging & carrier", "Fixable",
     "Dented, crushed, scuffed, broken or torn when it arrived, or the box was damaged.",
     "Review the shipper box and inserts for this SKU; file carrier or marketplace claims where they apply."),
    ("WRONG_OR_MISSING", "Wrong item or missing parts", "Warehouse picking & packing", "Fixable",
     "Received a different SKU, size or colour than ordered, an extra item, or parts or pieces were missing.",
     "Check pick and pack accuracy for this SKU: barcode/label match, look-alike SKUs stored side by side, kit contents."),
    ("LATE_DELIVERY", "Arrived too late", "Fulfillment & carrier", "Partly",
     "Came after the promised date or after the customer needed it.",
     "Check ship-by cutoffs, carrier service and the delivery promise shown at checkout."),
    ("BETTER_PRICE", "Found a better price", "Pricing", "Partly",
     "Cheaper elsewhere, price dropped after purchase.",
     "Check price consistency across channels and resellers."),
    ("CHANGED_MIND", "Changed mind or ordered by mistake", "Customer", "Not controllable",
     "No longer needed, didn't like it, gift not wanted, bought the wrong thing by their own mistake, unauthorized purchase.",
     "Nothing to fix directly. If one SKU has far more of these than the rest, read its verbatims: it is often a listing issue."),
    ("NO_REASON", "No reason or too vague", "Returns process", "Not controllable",
     "No reason given, or a comment too vague to place ('not happy', 'meh', 'returning').",
     "Make a reason required in the returns portal so the next run can place these."),
]
THEME_CODES = [t[0] for t in THEMES]
THEME = {t[0]: t for t in THEMES}
UNCLASSIFIED = "UNCLASSIFIED"
PRODUCT_EXPERIENCE = ["SIZE_FIT", "NOT_AS_DESCRIBED", "QUALITY_DEFECT", "DAMAGED_IN_TRANSIT", "WRONG_OR_MISSING"]

# ---------------------------------------------------------------------------
# Reason-code map: used only for lines WITHOUT a customer comment.
# Keys are normalised (lower case, underscores and dashes as spaces).
# Covers common Amazon FBA customer-returns reasons, Shopify return reasons and
# typical returns-app wording. Anything not listed is sent for classification.
# ---------------------------------------------------------------------------
CODE_MAP = {
    # Amazon FBA customer returns report ('reason' column)
    "apparel too small": "SIZE_FIT", "apparel too large": "SIZE_FIT", "apparel style": "CHANGED_MIND",
    "defective": "QUALITY_DEFECT", "quality unacceptable": "QUALITY_DEFECT",
    "damaged by carrier": "DAMAGED_IN_TRANSIT", "damaged by fc": "DAMAGED_IN_TRANSIT",
    "not as described": "NOT_AS_DESCRIBED", "not compatible": "NOT_AS_DESCRIBED",
    "different product": "WRONG_OR_MISSING", "missing parts": "WRONG_OR_MISSING", "extra item": "WRONG_OR_MISSING",
    "missed estimated delivery": "LATE_DELIVERY", "found better price": "BETTER_PRICE",
    "unwanted item": "CHANGED_MIND", "ordered wrong item": "CHANGED_MIND", "misordered": "CHANGED_MIND",
    "unauthorized purchase": "CHANGED_MIND", "no reason given": "NO_REASON", "other": "NO_REASON",
    # Shopify return reasons
    "size too small": "SIZE_FIT", "size too large": "SIZE_FIT", "unwanted": "CHANGED_MIND", "style": "CHANGED_MIND",
    "color": "NOT_AS_DESCRIBED", "wrong item": "WRONG_OR_MISSING", "unknown": "NO_REASON",
    # Typical returns-app / portal wording (Loop, AfterShip, Happy Returns, custom portals)
    "too small": "SIZE_FIT", "too big": "SIZE_FIT", "too large": "SIZE_FIT", "too short": "SIZE_FIT", "too long": "SIZE_FIT",
    "doesn't fit": "SIZE_FIT", "doesnt fit": "SIZE_FIT", "fit": "SIZE_FIT", "size": "SIZE_FIT",
    "damaged": "DAMAGED_IN_TRANSIT", "arrived damaged": "DAMAGED_IN_TRANSIT", "damaged in shipping": "DAMAGED_IN_TRANSIT",
    "quality": "QUALITY_DEFECT", "poor quality": "QUALITY_DEFECT", "item is defective": "QUALITY_DEFECT",
    "not as pictured": "NOT_AS_DESCRIBED", "different from description": "NOT_AS_DESCRIBED",
    "received wrong item": "WRONG_OR_MISSING", "missing item": "WRONG_OR_MISSING",
    "arrived late": "LATE_DELIVERY", "arrived too late": "LATE_DELIVERY",
    "found a better price": "BETTER_PRICE", "better price": "BETTER_PRICE",
    "changed my mind": "CHANGED_MIND", "no longer needed": "CHANGED_MIND", "ordered by mistake": "CHANGED_MIND",
    "gift": "CHANGED_MIND", "didn't like it": "CHANGED_MIND", "no reason": "NO_REASON",
}

# Comments that carry no information: treated as no comment.
EMPTY_TEXT = {"", "n/a", "na", "none", "-", "--", ".", "no comment", "no comments", "nil", "null"}


def norm(s) -> str:
    s = "" if s is None else str(s)
    s = s.strip().lower().replace("_", " ").replace("-", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip(" .!,;:")


def has_text(s) -> bool:
    return norm(s) not in EMPTY_TEXT


def reason_key(code, text) -> str:
    """Stable key for a (reason code, comment) pair, so a classification file can be reused."""
    t = norm(text) if has_text(text) else ""
    raw = (norm(code) + "||" + t).encode("utf-8")
    return hashlib.sha1(raw).hexdigest()[:12]


# Keyword hints only pre-fill the 'suggested_theme' column of the classification file to
# speed up review. analyze.py never reads them: the 'theme' column Claude fills is what counts.
SUGGEST_RULES = [
    ("WRONG_OR_MISSING", ["instead of", "wrong colo", "wrong size", "received the wrong", "got the wrong", "missing",
                          "only came with", "someone else", "should be 5", "extra item", "not what i ordered"]),
    ("DAMAGED_IN_TRANSIT", ["dent", "crushed", "arrived broken", "arrived damaged", "damaged in ship", "box was",
                            "torn open", "scuffed", "cracked on arrival", "packaging", "scratched out of the box"]),
    ("SIZE_FIT", ["runs small", "runs large", "too small", "too big", "too tight", "too loose", "too long", "too short",
                  "size up", "size down", "size chart", "two sizes", "fits like", "fits much", "sleeves", "waist", "inseam",
                  "go small enough", "go big enough"]),
    ("QUALITY_DEFECT", ["broke", "broken", "snapped", "ripped", "tear", "torn", "stitch", "seam", "leak", "pill",
                        "doesn't work", "does not work", "don't work", "stopped working", "smell", "faded", "defect"]),
    ("NOT_AS_DESCRIBED", ["than pictured", "than the photo", "darker", "lighter", "colou", "not as described",
                          "listing", "description", "doesn't fit my", "not compatible", "thought it came", "material"]),
    ("LATE_DELIVERY", ["late", "after the", "arrived after", "took", "days to arrive", "delivery date", "too late"]),
    ("BETTER_PRICE", ["cheaper", "better price", "price drop", "price dropped", "less at", "found it for"]),
    ("CHANGED_MIND", ["changed my mind", "no longer", "by mistake", "don't need", "didn't like", "already had", "gift",
                      "not for me"]),
]


def suggest_theme(code, text) -> str:
    t = norm(text)
    for theme, words in SUGGEST_RULES:
        if any(w in t for w in words):
            return theme
    return CODE_MAP.get(norm(code), "")


# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'num' | 'x'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("handling_cost", "Cost to process one return: return label + receiving + inspection ($ per return line)", 0.0, "money",
     "Enter your own figure from 3PL and carrier invoices. Left at $0, the cost of returns only counts lost product value."),
    ("high_multiple", "Flag a SKU when its return rate is at least this multiple of your overall rate", 1.5, "x",
     "Compares each SKU with your own range, not an industry figure. 1.5 = half again your average."),
    ("top_n", "How many fixable causes to list", 10, "num", "SKU x theme pairs, ranked by your goal."),
    ("verbatims", "Customer comments shown per theme", 3, "num", "The most common comments for each theme."),
]

# ---------------------------------------------------------------------------
# Brand questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("goal", "What do you most want from fixing returns?",
     ["Cut the cost of returns", "Fewer returns", "Better reviews and ratings"], "Cut the cost of returns"),
    ("loss_share", "When an item comes back, how much of its value do you typically lose (can't resell as new, refurbish, markdown, write-off)?",
     ["Low (~20%: most go back on sale as new)", "Medium (~50%)", "High (~80%: most are written off or liquidated)"],
     "Medium (~50%)"),
    ("code_trust", "How much do you trust the reason customers pick from the list when they leave no comment?",
     ["Mostly", "Not much (customers pick whatever gets them free return shipping)"], "Mostly"),
    ("min_units", "How many units must a SKU sell in the period before its return rate is judged?", None, 50),
]

LOSS_SHARE = {"Low (~20%: most go back on sale as new)": 0.2, "Medium (~50%)": 0.5,
              "High (~80%: most are written off or liquidated)": 0.8}


def _float(v, default):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def derive_parameters(profile: dict, a: dict) -> list:
    """Turn profile answers (and template assumptions) into effective parameters.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []
    ls = LOSS_SHARE.get(p["loss_share"], 0.5)
    out.append(("loss_share", "Share of a returned item's refund value that is lost", ls, "pct", f"'{p['loss_share']}'"))
    goal = p["goal"]
    basis = {"Cut the cost of returns": 1, "Fewer returns": 2, "Better reviews and ratings": 3}.get(goal, 1)
    out.append(("rank_basis", "Fixable causes ranked by (1 = cost of returns, 2 = units, 3 = units, product-experience themes only)",
                basis, "num", f"Goal '{goal}'"))
    trust = 0 if str(p["code_trust"]).startswith("Not much") else 1
    out.append(("code_trust", "Lines with a reason code but no comment count toward fixable causes? (1 = yes)", trust, "num",
                f"'{p['code_trust']}'. They always count in theme totals."))
    mu = _float(p["min_units"], 50)
    out.append(("min_units", "Minimum units sold before a SKU's return rate is judged", mu, "num", "From your answer"))
    return out
