"""Shared definitions for the 'Supplier terms and cash cycle' screen.

make_template.py and analyze.py both import from here so the template, the analysis
and the results workbook always agree on columns, defaults and rules.
"""

# ---------------------------------------------------------------------------
# Supplier_Terms: one row per supplier.
# (key, header shown in Excel, required?, help text)
# ---------------------------------------------------------------------------
SUPPLIER_COLUMNS = [
    ("supplier", "Supplier", True, "Same name as on SKU_Master"),
    ("deposit_pct", "Deposit paid when the PO is placed (% of order)", False,
     "e.g. 30%. 0% if you pay nothing up front. 100% if you pay everything at order"),
    ("balance_days", "Balance paid: days after goods arrive (negative = before they arrive)", False,
     "Net 30 after arrival = 30. Balance due when goods ship, and they take 35 days to reach you = -35. "
     "Balance on arrival = 0. Leave blank if the deposit is 100%"),
    ("lead_time_weeks", "Lead time: PO placed to stock on hand (weeks)", False,
     "What you plan with. If PO_History has enough received POs for this supplier, the measured lead time is used "
     "instead and any big difference is flagged. Blank and no PO history = your typical lead time"),
    ("proposed_deposit_pct", "Proposed deposit (% of order), optional", False,
     "Terms you want to ask for. Blank = no proposal; the screen still tests a standard ask (see Assumptions)"),
    ("proposed_balance_days", "Proposed balance: days after goods arrive, optional", False,
     "Terms you want to ask for, same convention as the balance column"),
    ("notes", "Notes", False, "Early-pay discounts, letters of credit, terms under discussion"),
]
SUPPLIER_REQUIRED = ["supplier"]

# ---------------------------------------------------------------------------
# SKU_Master: one row per SKU.
# ---------------------------------------------------------------------------
SKU_COLUMNS = [
    ("sku", "SKU", True, "Your SKU"),
    ("name", "Product name", False, "Short name you recognise"),
    ("supplier", "Supplier", False,
     "Who you buy it from. Must match a name on Supplier_Terms. Blank = your default payment terms"),
    ("unit_cost", "Landed cost per unit ($)", True, "Product cost + inbound freight + duty to your warehouse"),
    ("units_90d", "Units sold, last 90 days", True, "All channels, net of cancellations. Sets the current sales rate"),
    ("on_hand", "Units on hand (all locations)", True,
     "Sellable units across your 3PL, Amazon FBA/AWD and own warehouse. Enter 0 if none"),
    ("on_order", "Units on open POs", False, "Ordered but not yet received. Used to show deposits already paid"),
    ("notes", "Notes", False, "Stockouts, launches, one-off orders"),
]
SKU_REQUIRED = [c[0] for c in SKU_COLUMNS if c[2]]

# ---------------------------------------------------------------------------
# PO_History (optional): one row per received PO. Used to measure actual lead time.
# ---------------------------------------------------------------------------
PO_COLUMNS = [
    ("po", "PO number", True, "Your PO reference"),
    ("supplier", "Supplier", True, "Same name as on Supplier_Terms"),
    ("po_date", "PO date", True, "Date the PO was placed"),
    ("received_date", "Date received (stock on hand)", False,
     "Date the goods were received and sellable. Blank = still open; not used for lead time"),
    ("po_value", "PO value ($)", False, "Optional. Shown for context"),
]

# ---------------------------------------------------------------------------
# Assumptions the brand can edit on the template.
# (key, label, default, fmt, why)   fmt: 'pct' | 'money' | 'num'
# ---------------------------------------------------------------------------
TEMPLATE_ASSUMPTIONS = [
    ("deposit_step", "Standard ask tested for every supplier: deposit lower by (percentage points)", 0.20, "pct",
     "e.g. 50% deposit tested at 30%. A deposit can't go below 0%."),
    ("days_step", "Standard ask tested for every supplier: balance paid later by (days)", 30, "num",
     "e.g. balance at shipment tested at 30 days later. Change to what you think a supplier would accept."),
    ("overstock_days", "Overstocked SKU: days of inventory above", 180, "num",
     "These SKUs have long cash cycles because of too much stock, not because of terms. They are flagged and "
     "left for the Cash Locked in Inventory screen."),
    ("min_pos", "Received POs needed before PO_History replaces your stated lead time", 3, "num",
     "With fewer received POs the measured lead time is shown but not used."),
    ("lead_gap", "Flag a supplier when measured lead time differs from stated by more than", 0.25, "pct",
     "Longer real lead times mean deposits are out longer than you plan for."),
]

# ---------------------------------------------------------------------------
# Default payment terms options (used for suppliers not on Supplier_Terms).
# label -> (deposit %, balance days after arrival)
# ---------------------------------------------------------------------------
TERMS_OPTIONS = {
    "30% deposit at order, balance when goods ship (about 35 days before arrival)": (0.30, -35),
    "50% deposit at order, balance when goods ship (about 35 days before arrival)": (0.50, -35),
    "Paid in full when the order is placed": (1.00, 0),
    "Paid in full when goods ship (about 35 days before arrival)": (0.0, -35),
    "Net 30 after goods arrive": (0.0, 30),
    "Net 60 after goods arrive": (0.0, 60),
}

ASK_OPTIONS = ["Smaller deposits", "More days to pay the balance", "Either"]

# ---------------------------------------------------------------------------
# Brand mental-model questions (key, question, options or None, default)
# ---------------------------------------------------------------------------
PROFILE_QUESTIONS = [
    ("cost_of_capital", "What does money cost you per year (loan or credit-line rate, or target return), as a %?",
     None, 0.10),
    ("lead_time", "Typical supplier lead time from placing a PO to stock on hand, in weeks? "
     "(used where neither Supplier_Terms nor PO_History gives one)", None, 12),
    ("default_terms", "How do you usually pay suppliers? (used for suppliers not listed on Supplier_Terms)",
     list(TERMS_OPTIONS.keys()), "30% deposit at order, balance when goods ship (about 35 days before arrival)"),
    ("dso_days", "On average, how many days from a sale until the cash is in your bank "
     "(marketplace payouts, wholesale terms)?", None, 14),
    ("cycle_limit", "How many days can you comfortably fund cash being out, from paying a supplier to cash from the sale?",
     None, 150),
    ("ask_type", "Which change is more realistic to ask your suppliers for?", ASK_OPTIONS, "Either"),
]


def _float(v, default):
    try:
        v = float(str(v).replace("%", "").strip()) if isinstance(v, str) else float(v)
    except (TypeError, ValueError):
        return default
    return v


def _pct(v, default):
    v = _float(v, default)
    return v / 100.0 if v > 1 else v


def derive_parameters(profile: dict, a: dict) -> list:
    """Turn profile answers into effective parameters.

    Returns a list of (key, label, value, fmt, source_note).
    """
    p = {k: profile.get(k, d) for k, _, _, d in PROFILE_QUESTIONS}
    out = []
    out.append(("coc", "Cost of money (% per year)", _pct(p["cost_of_capital"], 0.10), "pct", "Your answer"))
    out.append(("default_lead", "Default supplier lead time (weeks)", _float(p["lead_time"], 12), "num",
                "Used where Supplier_Terms and PO_History give no lead time"))
    dep, bal = TERMS_OPTIONS.get(p["default_terms"], (0.30, -35))
    out.append(("default_deposit", "Default deposit at order (% of PO)", dep, "pct", f"From '{p['default_terms']}'"))
    out.append(("default_balance", "Default balance paid (days after goods arrive)", bal, "num", f"From '{p['default_terms']}'"))
    out.append(("dso", "Days from sale to cash in the bank", _float(p["dso_days"], 14), "num", "Your answer"))
    out.append(("cycle_limit", "Cash cycle you can fund (days)", _float(p["cycle_limit"], 150), "num",
                "Your answer. Suppliers whose cash cycle runs past this are flagged"))
    ask = p["ask_type"] if p["ask_type"] in ASK_OPTIONS else "Either"
    out.append(("ask_deposit", "Rank deposit asks (1 = yes)", 0 if ask == "More days to pay the balance" else 1, "num",
                f"Your answer: '{ask}'"))
    out.append(("ask_days", "Rank balance-timing asks (1 = yes)", 0 if ask == "Smaller deposits" else 1, "num",
                f"Your answer: '{ask}'"))
    return out
