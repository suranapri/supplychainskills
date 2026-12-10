"""Shared definitions for the Weekly Supply Chain Scorecard.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, definitions and thresholds.
"""

# ---------------------------------------------------------------------------
# Input tabs. (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
SALES_COLUMNS = [
    ("date", "Week ending (or any date in the week)", True,
     "Any date inside the week works; it is rolled to the week-end day you chose. Daily rows are fine too"),
    ("sku", "SKU", True, "Your SKU. Must match the SKU on the Inventory tab"),
    ("channel", "Channel", True, "Where it sold: e.g. Shopify, Amazon, Wholesale, Walmart, TikTok Shop"),
    ("units", "Units sold", True, "Net of cancellations"),
    ("revenue", "Net revenue ($)", True, "Product revenue after discounts. Exclude sales tax and shipping charged to customers"),
]
INVENTORY_COLUMNS = [
    ("date", "Snapshot date (week end)", True,
     "The date the stock count was taken. One snapshot per week, taken at the end of the week"),
    ("sku", "SKU", True, "Your SKU"),
    ("location", "Location", True, "3PL warehouse, FBA, AWD, own warehouse, retailer consignment"),
    ("on_hand", "Units on hand", True, "Sellable units at that location. Exclude inbound / in-transit stock (that is on the PO tab)"),
    ("unit_cost", "Landed cost per unit ($)", True, "Product cost + inbound freight + duty"),
]
SHIP_COLUMNS = [
    ("order_id", "Order ID", True, "One row per shipped order"),
    ("channel", "Channel", False, "Shopify, Wholesale, Amazon MCF..."),
    ("location", "Ship-from location", False, "Which warehouse shipped it. Lets the scorecard show which node slipped"),
    ("order_date", "Order date", True, "Date the order was placed (or released to the warehouse)"),
    ("ship_by", "Promised ship-by date", False,
     "Blank = order date + the ship SLA in days on the Definitions tab"),
    ("ship_date", "Ship date", True, "Date the carrier scanned it / the 3PL marked it shipped"),
    ("fulfill_cost", "Fulfillment cost ($)", False,
     "Pick/pack + label + packaging for this order, from 3PL invoice detail. Blank = unknown (not zero)"),
]
PO_COLUMNS = [
    ("po", "PO number", True, "One row per PO line (PO + SKU)"),
    ("supplier", "Supplier", False, "Supplier name"),
    ("sku", "SKU", True, "Your SKU"),
    ("units", "Units ordered", True, "Units on this line"),
    ("unit_cost", "Unit cost ($)", False, "Used to put a $ value on late and open lines"),
    ("due_date", "Original due date", True,
     "The date the supplier first committed to. Do not overwrite it when the date slips: put the new date in Current ETA"),
    ("current_eta", "Current ETA", False, "Latest expected arrival date"),
    ("received_date", "Received date", False, "Date it was received into stock. Blank = still open"),
]

# ---------------------------------------------------------------------------
# Definitions tab: settings the brand confirms once and keeps fixed week to week.
# (key, label, default, fmt, meaning)   fmt: 'pct' | 'money' | 'num'
# ---------------------------------------------------------------------------
DEFINITION_SETTINGS = [
    ("in_stock_min", "In stock means at least this many units on hand (all locations combined)", 1, "num",
     "Raise it if a SKU with 2 units left is effectively out for you."),
    ("active_weeks", "Active SKU: sold at least one unit in the last N weeks", 8, "num",
     "Only active SKUs count in the in-stock rate, so long-discontinued items don't drag it down."),
    ("cover_basis_weeks", "Weeks of sales used for the weekly run rate", 4, "num",
     "Weeks of cover = units on hand / average weekly units over this many weeks."),
    ("ship_sla_days", "Ship SLA: days from order to ship when no ship-by date is given", 2, "num",
     "Calendar days. On time = shipped on or before the ship-by date."),
    ("po_tolerance_days", "PO on time: days of grace after the original due date", 0, "num",
     "0 = received on or before the original due date."),
    ("alert_pct", "Flag a $ or count KPI when it moves more than this vs its 4-week average", 0.10, "pct",
     "Used for revenue, units, cost per order, inventory $ and weeks of cover."),
    ("alert_pts", "Flag a % KPI when it moves more than this many points vs its 4-week average", 0.03, "pct",
     "Used for in-stock rate, sell-through, on-time ship and PO on-time. 0.03 = 3 points."),
    ("overstock_wos", "Overstock: weeks of cover above", 26, "num",
     "About six months. Lowered automatically if cash is your priority."),
    ("buffer_weeks", "Low-cover warning: weeks of buffer on top of supplier lead time", 2, "num",
     "Low cover fires when cover including open POs is below lead time + this buffer."),
    ("min_exception_value", "Only list an overstock if the excess is worth at least ($)", 500, "money",
     "Keeps small items off the decision list."),
]

# ---------------------------------------------------------------------------
# KPIs. (key, name, definition, fmt, better-when, kind)
#   fmt: 'money' | 'money2' | 'num' | 'num1' | 'pct'
#   better-when: 'higher' | 'lower' | 'neutral'   (brand can change on the Definitions tab)
#   kind: 'pts' = compared in percentage points, 'rel' = compared as % change
# ---------------------------------------------------------------------------
KPIS = [
    ("revenue", "Net revenue", "Net product revenue for the week, all channels.", "money", "higher", "rel"),
    ("units", "Units sold", "Units sold in the week, all channels, net of cancellations.", "num", "higher", "rel"),
    ("in_stock", "In-stock rate",
     "Share of active SKUs (sold in the last N weeks) with at least the in-stock minimum on hand at week end, all locations combined.",
     "pct", "higher", "pts"),
    ("wos", "Weeks of cover",
     "Units on hand at week end / average weekly units sold over the run-rate weeks. Excludes open POs.",
     "num1", "neutral", "rel"),
    ("sell_through", "Sell-through",
     "Units sold in the week / (units sold in the week + units on hand at week end).", "pct", "higher", "pts"),
    ("on_time_ship", "On-time ship",
     "Orders shipped in the week on or before their ship-by date / all orders shipped in the week.", "pct", "higher", "pts"),
    ("cost_per_order", "Fulfillment cost per order",
     "Fulfillment cost of orders shipped in the week / number of those orders that have a cost.", "money2", "lower", "rel"),
    ("po_on_time", "PO on-time",
     "PO lines received in the week on or before the original due date (+ grace days) / PO lines received in the week.",
     "pct", "higher", "pts"),
    ("inv_value", "Inventory at cost",
     "Units on hand at week end x landed cost, all locations. Week-on-week change shows in the Change column.",
     "money", "neutral", "rel"),
]

# ---------------------------------------------------------------------------
# Brand questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("week_end", "Which day does your reporting week end on?", ["Sunday", "Saturday"], "Sunday"),
    ("lead_time", "Typical supplier lead time from placing a PO to stock on hand, in weeks?", None, 10),
    ("priority", "What matters most this quarter? It sets the order of the decision list and two thresholds.",
     ["Availability (don't run out)", "Cash (don't overbuy)", "Cost (fulfillment and freight)", "Balanced"], "Balanced"),
    ("definitions_confirmed", "Have you read and confirmed the KPI definitions and targets on the Definitions tab?",
     ["Yes, confirmed", "Not yet"], "Not yet"),
]

WEEKDAY_EXCEL = {"Sunday": 1, "Saturday": 7}   # Excel WEEKDAY(date, 1): Sunday = 1 ... Saturday = 7


def _float(v, default):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def derive_parameters(profile: dict, s: dict) -> list:
    """Turn profile answers and Definitions settings into the thresholds in use.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    pri = p["priority"]
    out = []
    we = p["week_end"] if p["week_end"] in WEEKDAY_EXCEL else "Sunday"
    out.append(("week_end_weekday", "Week ends on (Excel weekday number, Sunday = 1, Saturday = 7)",
                WEEKDAY_EXCEL[we], "num", f"Week ends on {we}"))
    lt = _float(p["lead_time"], 10)
    buf = s["buffer_weeks"] + (2 if pri.startswith("Availability") else 0)
    out.append(("low_cover", "Low-cover warning below (weeks of cover incl. open POs)", lt + buf, "num",
                f"Lead time {lt:.0f} weeks + {buf:.0f}-week buffer"
                + (" (buffer +2 because availability is the priority)" if pri.startswith("Availability") else "")))
    over = min(s["overstock_wos"], 20) if pri.startswith("Cash") else s["overstock_wos"]
    out.append(("overstock_eff", "Overstock threshold in use (weeks of cover)", over, "num",
                f"Definitions tab {s['overstock_wos']:.0f}" + (" capped at 20 (cash is the priority)" if pri.startswith("Cash") else "")))
    cost_alert = s["alert_pct"] / 2 if pri.startswith("Cost") else s["alert_pct"]
    out.append(("alert_cost", "Flag fulfillment cost per order when it moves more than", cost_alert, "pct",
                f"Definitions tab {s['alert_pct']:.0%}" + (" halved (cost is the priority)" if pri.startswith("Cost") else "")))
    return out
