"""Amazon Fee Leak Check: avoidable FBA fees by type and SKU, in $ per year, with the fix for each.

Reads the filled input template, applies the brand's profile answers, and writes:
  1. <out_dir>/Fee_leak_results.xlsx  live, formula-driven workbook
  2. <out_dir>/Fee_leak_memo.docx     short memo: bottom line, leaks by type, fixes, caveats, open questions
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"] [--as-of YYYY-MM-DD]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"goal": "Margin", "lead_time": 30, "source": "Own warehouse or 3PL", "removal_stance": "Balanced", "new_seller": "No"}
"""
import argparse
import datetime as dt
import json
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (INV_COLUMNS, LIL_TIERS, PROFILE_QUESTIONS, RATES_AS_OF, RATES_SOURCE, SHIP_COLUMNS,
                    TEMPLATE_ASSUMPTIONS, derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "money2": "$#,##0.00", "num": "#,##0", "num2": "#,##0.00",
       "date": "yyyy-mm-dd"}
LEAKS = [
    ("aged_yr", "Aged inventory surcharge"),
    ("excess_yr", "Storage on stock above target cover"),
    ("lil_yr", "Low-inventory-level fee"),
    ("size_store_yr", "Size tier: extra storage from over-measured dimensions"),
    ("size_fee_yr", "Size tier: extra fulfillment fee"),
]
LEAK_SHORT = {"aged_yr": "Aged surcharge", "excess_yr": "Excess storage", "lil_yr": "Low-inventory fee",
              "size_store_yr": "Size tier: storage", "size_fee_yr": "Size tier: fulfillment fee"}
LEAK_FIX = {
    "aged_yr": "Promote, bundle, or create removal / liquidation orders before units reach the next age tier",
    "excess_yr": "Pause inbound and send smaller, more frequent shipments; keep the rest upstream",
    "lil_yr": "Send stock so days of supply stays above 28; set replenishment alerts",
    "size_store_yr": "Ask Seller Support to re-measure the product (or fix the dimensions on the listing)",
    "size_fee_yr": "Ask Seller Support to re-measure; claim the fee difference once corrected",
    "placement": "Pick the cheaper placement option in Send to Amazon, counting freight and prep",
}


# --------------------------------------------------------------------------- helpers
def _num(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _isnum(v):
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return True
    try:
        float(str(v).strip())
        return str(v).strip() != ""
    except ValueError:
        return False


def money(v):
    return f"${v:,.0f}" if v >= 0 else f"-${-v:,.0f}"


def r0(v):
    """Round half up like Excel TEXT(x, "0")."""
    return int(math.floor(v + 0.5)) if v >= 0 else -int(math.floor(-v + 0.5))


def n0(v):
    return f"{r0(v):,}"


def size_tier(L, M, S, W):
    if W <= 1 and L <= 15 and M <= 12 and S <= 0.75:
        return "Small standard"
    if W <= 20 and L <= 18 and M <= 14 and S <= 8:
        return "Large standard up to 3 lb" if W <= 3 else "Large standard 3-20 lb"
    girth = L + 2 * (M + S)
    if W <= 50 and L <= 37 and M <= 28 and S <= 20 and girth <= 130:
        return "Small bulky"
    if W <= 50 and L <= 59 and M <= 33 and S <= 33 and girth <= 130:
        return "Large bulky"
    return "Extra-large"


# --------------------------------------------------------------------------- reading
def _read_table(ws, columns, key0, skip_prefix="EXAMPLE"):
    header_to_key = {h: k for k, h, *_ in columns}
    col_map = {}
    for c in ws[1]:
        if c.value is None:
            continue
        h = str(c.value).replace(" *", "").strip()
        if h in header_to_key:
            col_map[c.column] = header_to_key[h]
    rows = []
    for r in ws.iter_rows(min_row=2):
        rec = {}
        for c in r:
            if c.column in col_map:
                rec[col_map[c.column]] = c.value
        k = str(rec.get(key0) or "").strip()
        if not k or k.upper().startswith(skip_prefix):
            continue
        rec[key0] = k
        rows.append(rec)
    return rows, set(col_map.values())


def read_input(path):
    wb = load_workbook(path, data_only=True)
    inv, inv_cols = _read_table(wb["FBA_Inventory"], INV_COLUMNS, "sku")
    ships, ship_cols = ([], set())
    if "Inbound_Shipments" in wb.sheetnames:
        ships, ship_cols = _read_table(wb["Inbound_Shipments"], SHIP_COLUMNS, "shipment")
    reordered = []
    for r in inv:
        for pre in ("amz", "your"):
            keys = [f"{pre}_long", f"{pre}_med", f"{pre}_short"]
            vals = [r.get(k) for k in keys]
            if all(_isnum(v) for v in vals):
                fv = [float(v) for v in vals]
                s = sorted(fv, reverse=True)
                if s != fv:
                    reordered.append(f"{r['sku']} ({'Amazon' if pre == 'amz' else 'your'} dimensions)")
                for k, v in zip(keys, s):
                    r[k] = v
    assumptions = {k: d for k, _, d, _, _ in TEMPLATE_ASSUMPTIONS}
    if "Assumptions" in wb.sheetnames:
        for row in wb["Assumptions"].iter_rows(min_row=5, values_only=True):
            if len(row) >= 4 and row[3] in assumptions and _isnum(row[1]):
                assumptions[row[3]] = float(row[1])
    profile = {}
    if "Brand_Profile" in wb.sheetnames:
        for row in wb["Brand_Profile"].iter_rows(min_row=5, values_only=True):
            if len(row) >= 5 and row[4] and row[2] not in (None, ""):
                profile[row[4]] = row[2]
    missing = [h for k, h, req, _ in INV_COLUMNS if req and k not in inv_cols]
    if ships:
        missing += [h for k, h, req, _ in SHIP_COLUMNS if req and k not in ship_cols]
    return inv, ships, assumptions, profile, missing, reordered


def data_checks(inv, ships, missing, reordered):
    w = []
    if missing:
        w.append("Required columns not found (check header names): " + ", ".join(missing))
    seen, dups = set(), set()
    for r in inv:
        if r["sku"] in seen:
            dups.add(r["sku"])
        seen.add(r["sku"])
    if dups:
        w.append("Duplicate SKU rows (each row is checked separately; combine them if they are the same FNSKU): "
                 + ", ".join(sorted(dups)[:10]))
    no_dims, no_yours, priced = [], [], []
    for r in inv:
        s = r["sku"]
        if not all(_isnum(r.get(k)) for k in ("available", "units_t30", "units_t90")):
            w.append(f"{s}: units available or units shipped (30/90 days) blank, rated Insufficient data.")
        if not all(_num(r.get(k)) > 0 for k in ("amz_long", "amz_med", "amz_short", "amz_weight")):
            no_dims.append(s)
        if _num(r.get("units_t30")) > _num(r.get("units_t90")) > 0:
            w.append(f"{s}: units shipped in 30 days exceed units shipped in 90 days.")
        aged = sum(_num(r.get(k)) for k in ("aged_181_270", "aged_271_365", "aged_366_455", "aged_456_plus"))
        if aged > _num(r.get("available")) + _num(r.get("inbound")):
            w.append(f"{s}: aged units ({aged:,.0f}) exceed available + inbound. Check the report columns "
                     "(aged bands can include reserved units).")
        if not all(_num(r.get(k)) > 0 for k in ("your_long", "your_med", "your_short", "your_weight")):
            no_yours.append(s)
        elif _num(r.get("correct_fee")) <= 0:
            L, M, S, W = (_num(r.get(k)) for k in ("amz_long", "amz_med", "amz_short", "amz_weight"))
            l, m, s_, wt = (_num(r.get(k)) for k in ("your_long", "your_med", "your_short", "your_weight"))
            if L > 0 and size_tier(L, M, S, W) != size_tier(l, m, s_, wt):
                priced.append(s)
        if _num(r.get("ais_est")) > 0:
            w.append(f"{s}: Amazon's estimated aged surcharge is used instead of the calculated figure.")
    if no_dims:
        w.append(f"{len(no_dims)} SKU(s) missing Amazon's dimensions or weight (Fee Preview report), rated "
                 "Insufficient data: " + ", ".join(no_dims[:15]))
    if no_yours:
        w.append(f"{len(no_yours)} SKU(s) have no dimensions of your own, so the size-tier check is skipped for them: "
                 + ", ".join(no_yours[:15]) + (" ..." if len(no_yours) > 15 else ""))
    if priced:
        w.append("Size tier differs but no 'fulfillment fee at your dimensions' entered, so only the storage part is "
                 "priced. Get it from the FBA Revenue Calculator: " + ", ".join(priced))
    if reordered:
        w.append("Dimensions re-ordered longest to shortest: " + ", ".join(reordered[:10]))
    if not ships:
        w.append("No inbound shipments listed, so placement fees are not checked.")
    else:
        for s in ships:
            if not (_isnum(s.get("fee_alt")) or _isnum(s.get("ship_alt"))) and \
                    str(s.get("option_chosen") or "").strip() != "Amazon-optimized split":
                w.append(f"Shipment {s['shipment']}: no other placement option entered, so it can't be compared.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def compute(inv, ships, a, p):
    std_yr = 9 * a["std_offpeak"] + 3 * a["std_peak"]
    os_yr = 9 * a["os_offpeak"] + 3 * a["os_peak"]
    res = []
    for r in inv:
        g = lambda k: _num(r.get(k))
        x = {"sku": r["sku"], "name": r.get("name") or ""}
        ok = all(_isnum(r.get(k)) for k in ("available", "units_t30", "units_t90")) and \
            all(g(k) > 0 for k in ("amz_long", "amz_med", "amz_short", "amz_weight"))
        x["data_ok"] = 1 if ok else 0
        if not ok:
            x.update(total=0.0, biggest="Insufficient data", fix="Missing units or Amazon's dimensions",
                     **{k: 0.0 for k, _ in LEAKS})
            res.append(x)
            continue
        L, M, S, W = g("amz_long"), g("amz_med"), g("amz_short"), g("amz_weight")
        vol = L * M * S / 1728
        tier = size_tier(L, M, S, W)
        has_yours = all(g(k) > 0 for k in ("your_long", "your_med", "your_short", "your_weight"))
        l, m, s_, wt = (g(k) for k in ("your_long", "your_med", "your_short", "your_weight"))
        tier_y = size_tier(l, m, s_, wt) if has_yours else ""
        std = "standard" in tier.lower()
        rate_yr = std_yr if std else os_yr
        avail, inb, t30, t90 = g("available"), g("inbound"), g("units_t30"), g("units_t90")
        daily = t30 / 30
        dos = avail / daily if daily > 0 else (999 if avail > 0 else 0)
        annual_units = t90 * 4
        a1, a2, a3, a4 = (g(k) for k in ("aged_181_270", "aged_271_365", "aged_366_455", "aged_456_plus"))
        apparel = str(r.get("apparel") or "").strip().upper() == "Y"
        if g("ais_est") > 0:
            aged_m = g("ais_est")
        else:
            aged_m = (0 if apparel else a1 * vol * a["ais_181_270"]) + a2 * vol * a["ais_271_365"] + \
                     a3 * max(vol * a["ais_366_455"], a["ais_366_455_min"]) + \
                     a4 * max(vol * a["ais_456"], a["ais_456_min"])
        aged_units = a1 + a2 + a3 + a4
        months_clear = aged_units / (t90 / 3) if t90 > 0 else 999
        target = p["target_days"]
        excess = max(0.0, avail + inb - target * daily) if daily > 0 else avail + inb
        excess_yr = excess * vol * rate_yr
        if p["lil_exempt"] == 1 or daily == 0 or dos >= 28 or tier not in LIL_TIERS:
            lil_rate = 0.0
        else:
            band = 0 if dos < 14 else (1 if dos < 21 else 2)
            lil_rate = a[f"lil_{LIL_TIERS.index(tier)}_{band}"]
        lil_actual = g("lil_fee_90d") > 0
        lil_yr = g("lil_fee_90d") * 4 if lil_actual else lil_rate * t30 * 12
        to_send = max(0.0, target * daily - avail - inb) if (daily > 0 and dos < 28) else 0.0
        if has_yours:
            tol, wtol = a["dim_tol"], a["wt_tol"]
            flag = "Check" if (L - l > tol or M - m > tol or S - s_ > tol or W - wt > wtol or tier != tier_y) else "OK"
        else:
            flag = ""
        vol_y = l * m * s_ / 1728 if has_yours else 0.0
        size_store = max(0.0, vol - vol_y) * avail * rate_yr if flag == "Check" else 0.0
        size_fee = (max(0.0, g("fee_charged") - g("correct_fee")) * (1 + a["fuel"]) * annual_units
                    if flag == "Check" and g("correct_fee") > 0 else 0.0)
        total = aged_m * 12 + excess_yr + lil_yr + size_store + size_fee
        vals = {"aged_yr": aged_m * 12, "excess_yr": excess_yr, "lil_yr": lil_yr,
                "size_store_yr": size_store, "size_fee_yr": size_fee}
        mx = max(vals.values())
        biggest = "None" if total == 0 else next(LEAK_SHORT[k] for k, _ in LEAKS if vals[k] == mx)

        fix = ""
        if aged_m * 12 > 0:
            if t90 == 0 or months_clear >= 24:
                fix += (f"Aged: {'no sales in 90 days' if t90 == 0 else 'over 2 years to sell at current rate'}; "
                        f"remove or liquidate {n0(aged_units)} aged units. ")
            elif months_clear > p["clear_months"]:
                fix += (f"Aged: {r0(months_clear)} months to clear at current sales; promote or remove before the "
                        f"next surcharge tier. ")
            else:
                fix += f"Aged: clears in about {r0(months_clear)} months; send no more until it does. "
        if excess_yr > 0:
            tail = {1: " and let AWD replenish in smaller lots", 2: " and hold the rest at your warehouse or 3PL",
                    3: ""}[int(p["source_code"])]
            fix += f"Excess: about {n0(excess)} units above {r0(target)} days of supply; pause inbound{tail}. "
        if lil_yr > 0:
            fix += (f"Low stock: {r0(dos)} days of supply; send about {n0(to_send)} units to stay above 28 days. "
                    if dos < 28 else "Low stock: fee charged in the last 90 days; keep supply above 28 days. ")
        if flag == "Check":
            fix += (f"Size: Amazon measures {L:.1f}x{M:.1f}x{S:.1f} in, {W:.2f} lb vs your {l:.1f}x{m:.1f}x{s_:.1f} in, "
                    f"{wt:.2f} lb; ask Seller Support to re-measure. ")
        x.update(vol=vol, tier=tier, tier_y=tier_y, rate_yr=rate_yr, daily=daily, dos=dos, annual_units=annual_units,
                 aged_m=aged_m, aged_units=aged_units, months_clear=months_clear, excess=excess, lil_rate=lil_rate,
                 lil_src=("Actual" if lil_actual else ("Estimated" if lil_yr > 0 else "")), to_send=to_send,
                 flag=flag, vol_y=vol_y, total=total, biggest=biggest, fix=fix.strip() or "No leak found",
                 available=avail, inbound=inb, dims=(L, M, S, W), dims_y=(l, m, s_, wt), **vals)
        res.append(x)

    sres = []
    for s in ships:
        g = lambda k: _num(s.get(k))
        chosen = g("fee_chosen") + g("ship_chosen")
        has_alt = _isnum(s.get("fee_alt")) or _isnum(s.get("ship_alt"))
        alt = g("fee_alt") + g("ship_alt") + g("prep_alt") if has_alt else None
        saving = max(0.0, chosen - alt) if has_alt else 0.0
        if not has_alt:
            note = ("Already Amazon-optimized (no placement fee)"
                    if str(s.get("option_chosen") or "").strip() == "Amazon-optimized split" else "No other option entered")
        elif saving > 0:
            note = f"{s.get('option_alt') or 'Other option'} was {money(saving)} cheaper including freight and prep"
        else:
            note = "Chosen option was the cheapest"
        sres.append(dict(s, chosen=chosen, alt=alt, saving=saving, note=note))
    placement_yr = sum(x["saving"] for x in sres) * 12 / a["ship_months"] if a["ship_months"] else 0.0
    return res, sres, placement_yr


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def write_workbook(path, inv, ships, res, sres, a, profile, params, brand, as_of):
    wb = Workbook()
    order = sorted(range(len(inv)), key=lambda i: (-res[i]["data_ok"], -res[i]["total"]))
    n = len(inv)
    first, last = 3, 2 + max(n, 1)

    # ---------------- Assumptions
    wa = wb.active
    wa.title = "Assumptions"
    wa.sheet_view.showGridLines = False
    wa["A1"] = "Fee rates and settings driving every formula (edit the blue values and the whole workbook updates)"
    wa["A1"].font = Font(name=FONT, bold=True, size=13, color="1F3A5F")
    wa["A2"] = f"Rates: {RATES_AS_OF}. Source: {RATES_SOURCE}"
    wa["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Source / note", "Key"], start=1):
        hdr(wa.cell(row=3, column=j, value=h))
    ref = {}

    def arow(r, key, label, val, fmt, note):
        wa.cell(row=r, column=1, value=label).font = Font(name=FONT, size=10)
        wa.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="center")
        c = wa.cell(row=r, column=2, value=val)
        c.font = Font(name=FONT, size=10, color="0000FF")
        c.number_format = FMT[fmt]
        nt = wa.cell(row=r, column=3, value=note)
        nt.font = Font(name=FONT, size=9, color="595959")
        nt.alignment = Alignment(wrap_text=True, vertical="center")
        wa.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        wa.row_dimensions[r].height = 28
        ref[key] = f"Assumptions!$B${r}"

    r = 4
    wa.cell(row=r, column=1, value="A. Amazon fee rates and check settings (from your input file)").font = Font(name=FONT, bold=True, size=10)
    r += 1
    arow(r, "as_of", "Data as of", as_of, "date", "Date of the FBA Inventory and Fee Preview snapshots.")
    r += 1
    for key, label, default, fmt, why in TEMPLATE_ASSUMPTIONS:
        changed = abs(float(a[key]) - float(default)) > 1e-9
        arow(r, key, label, a[key], fmt, ("Changed by you. " if changed else "") + why)
        r += 1
    r += 1
    wa.cell(row=r, column=1, value="B. Set from your Brand_Profile answers").font = Font(name=FONT, bold=True, size=10)
    r += 1
    for key, label, val, fmt, note in params:
        arow(r, key, label, val, fmt, note)
        r += 1
    wa.column_dimensions["A"].width = 64
    wa.column_dimensions["B"].width = 12
    wa.column_dimensions["C"].width = 95
    wa.column_dimensions["D"].width = 16
    A = ref

    # ---------------- SKU_Results
    ws = wb.create_sheet("SKU_Results", 0)
    ws.freeze_panes = "C3"
    in_keys = [k for k, *_ in INV_COLUMNS]
    Lc = {k: get_column_letter(i) for i, k in enumerate(in_keys, start=1)}
    calc = [
        ("data_ok", "Data complete? (1=yes)", "num0"),
        ("vol", "Unit volume, Amazon dims (cu ft)", "num3"),
        ("tier", "Size tier, Amazon's dimensions", None),
        ("tier_y", "Size tier, your dimensions", None),
        ("rate_yr", "Storage $ per cu ft per year (9 off-peak + 3 peak months)", "money2"),
        ("daily", "Units per day, last 30 days", "num1"),
        ("dos", "Days of supply at FBA", "num0"),
        ("annual_units", "Units per year, current rate (90 days x 4)", "num0"),
        ("aged_m", "Aged surcharge, per month ($)", "money0"),
        ("aged_yr", "Aged surcharge, per year at today's level ($)", "money0"),
        ("aged_units", "Aged units (181+ days)", "num0"),
        ("months_clear", "Months to sell aged units at current rate", "num1"),
        ("excess", "Units above target cover", "num0"),
        ("excess_yr", "Storage on excess units, per year ($)", "money0"),
        ("lil_rate", "Low-inventory fee per unit, at today's supply ($)", "money2"),
        ("lil_yr", "Low-inventory-level fee, per year ($)", "money0"),
        ("lil_src", "Low-inventory fee: actual or estimated", None),
        ("to_send", "Units to send to reach target cover", "num0"),
        ("flag", "Size check (Check = Amazon measures bigger or heavier)", None),
        ("vol_y", "Unit volume, your dims (cu ft)", "num3"),
        ("size_store_yr", "Extra storage from over-measured dims, per year ($)", "money0"),
        ("size_fee_yr", "Extra fulfillment fee from wrong size tier, per year ($)", "money0"),
        ("total", "Avoidable fees, per year ($)", "money0"),
        ("biggest", "Biggest leak", None),
        ("fix", "What to do", None),
    ]
    start = len(in_keys) + 1
    C = {k: get_column_letter(start + i) for i, (k, *_r) in enumerate(calc)}
    rng = lambda col: f"SKU_Results!${col}${first}:${col}${last}"

    ws.cell(row=1, column=1, value="YOUR FBA INVENTORY INPUTS")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_keys))
    hdr(ws.cell(row=1, column=1))
    ws.cell(row=1, column=start, value="CALCULATED (live formulas: change Assumptions or inputs and these update)")
    ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + len(calc) - 1)
    hdr(ws.cell(row=1, column=start), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(INV_COLUMNS, start=1):
        hdr(ws.cell(row=2, column=i, value=h))
        ws.column_dimensions[get_column_letter(i)].width = 26 if k in ("name", "notes") else 12
    for i, (k, h, f) in enumerate(calc):
        hdr(ws.cell(row=2, column=start + i, value=h), CALC_HEADER_FILL)
        ws.column_dimensions[C[k]].width = {"fix": 70, "tier": 20, "tier_y": 20, "biggest": 20}.get(k, 13)
    ws.row_dimensions[2].height = 74

    tiers_arr = "{" + ",".join(f'"{t}"' for t in LIL_TIERS) + "}"

    def tier_f(Lr, Mr, Sr, Wr):
        return (f'IF(AND({Wr}<=1,{Lr}<=15,{Mr}<=12,{Sr}<=0.75),"Small standard",'
                f'IF(AND({Wr}<=20,{Lr}<=18,{Mr}<=14,{Sr}<=8),IF({Wr}<=3,"Large standard up to 3 lb","Large standard 3-20 lb"),'
                f'IF(AND({Wr}<=50,{Lr}<=37,{Mr}<=28,{Sr}<=20,{Lr}+2*({Mr}+{Sr})<=130),"Small bulky",'
                f'IF(AND({Wr}<=50,{Lr}<=59,{Mr}<=33,{Sr}<=33,{Lr}+2*({Mr}+{Sr})<=130),"Large bulky","Extra-large"))))')

    def formulas(nr):
        x = lambda k: f"{Lc[k]}{nr}"
        N = lambda k: f"N({Lc[k]}{nr})"
        c = lambda k: f"{C[k]}{nr}"
        D = c("data_ok")
        g = lambda s: f'=IF({D}=0,"",{s})'
        f = {}
        f["data_ok"] = (f"=IF(AND(ISNUMBER({x('available')}),ISNUMBER({x('units_t30')}),ISNUMBER({x('units_t90')}),"
                        f"{N('amz_long')}>0,{N('amz_med')}>0,{N('amz_short')}>0,{N('amz_weight')}>0),1,0)")
        f["vol"] = g(f"{N('amz_long')}*{N('amz_med')}*{N('amz_short')}/1728")
        f["tier"] = g(tier_f(x("amz_long"), x("amz_med"), x("amz_short"), x("amz_weight")))
        has_y = f"AND({N('your_long')}>0,{N('your_med')}>0,{N('your_short')}>0,{N('your_weight')}>0)"
        f["tier_y"] = g(f'IF({has_y},{tier_f(x("your_long"), x("your_med"), x("your_short"), x("your_weight"))},"")')
        f["rate_yr"] = g(f'IF(ISNUMBER(SEARCH("standard",{c("tier")})),9*{A["std_offpeak"]}+3*{A["std_peak"]},'
                         f'9*{A["os_offpeak"]}+3*{A["os_peak"]})')
        f["daily"] = g(f"{N('units_t30')}/30")
        f["dos"] = g(f"IF({c('daily')}>0,{N('available')}/{c('daily')},IF({N('available')}>0,999,0))")
        f["annual_units"] = g(f"{N('units_t90')}*4")
        app = f'UPPER(TRIM({x("apparel")}))="Y"'
        V = c("vol")
        f["aged_m"] = g(f"IF({N('ais_est')}>0,{N('ais_est')},IF({app},0,{N('aged_181_270')}*{V}*{A['ais_181_270']})"
                        f"+{N('aged_271_365')}*{V}*{A['ais_271_365']}"
                        f"+{N('aged_366_455')}*MAX({V}*{A['ais_366_455']},{A['ais_366_455_min']})"
                        f"+{N('aged_456_plus')}*MAX({V}*{A['ais_456']},{A['ais_456_min']}))")
        f["aged_yr"] = g(f"{c('aged_m')}*12")
        f["aged_units"] = g(f"{N('aged_181_270')}+{N('aged_271_365')}+{N('aged_366_455')}+{N('aged_456_plus')}")
        f["months_clear"] = g(f"IF({N('units_t90')}>0,{c('aged_units')}/({N('units_t90')}/3),999)")
        T = A["target_days"]
        f["excess"] = g(f"IF({c('daily')}>0,MAX(0,{N('available')}+{N('inbound')}-{T}*{c('daily')}),"
                        f"{N('available')}+{N('inbound')})")
        f["excess_yr"] = g(f"{c('excess')}*{V}*{c('rate_yr')}")
        band = f"IF({c('dos')}<14,1,IF({c('dos')}<21,2,3))"
        grid = ",".join(f"CHOOSE({band},{A[f'lil_{i}_0']},{A[f'lil_{i}_1']},{A[f'lil_{i}_2']})"
                        for i in range(len(LIL_TIERS)))
        f["lil_rate"] = g(f"IF(OR({A['lil_exempt']}=1,{c('daily')}=0,{c('dos')}>=28),0,"
                          f"IFERROR(CHOOSE(MATCH({c('tier')},{tiers_arr},0),{grid}),0))")
        f["lil_yr"] = g(f"IF({N('lil_fee_90d')}>0,{N('lil_fee_90d')}*4,{c('lil_rate')}*{N('units_t30')}*12)")
        f["lil_src"] = g(f'IF({N("lil_fee_90d")}>0,"Actual",IF({c("lil_yr")}>0,"Estimated",""))')
        f["to_send"] = g(f"IF(AND({c('daily')}>0,{c('dos')}<28),MAX(0,{T}*{c('daily')}-{N('available')}-{N('inbound')}),0)")
        f["flag"] = g(f'IF({has_y},IF(OR({N("amz_long")}-{N("your_long")}>{A["dim_tol"]},'
                      f'{N("amz_med")}-{N("your_med")}>{A["dim_tol"]},{N("amz_short")}-{N("your_short")}>{A["dim_tol"]},'
                      f'{N("amz_weight")}-{N("your_weight")}>{A["wt_tol"]},{c("tier")}<>{c("tier_y")}),"Check","OK"),"")')
        f["vol_y"] = g(f"IF({has_y},{N('your_long')}*{N('your_med')}*{N('your_short')}/1728,0)")
        f["size_store_yr"] = g(f'IF({c("flag")}="Check",MAX(0,{V}-{c("vol_y")})*{N("available")}*{c("rate_yr")},0)')
        f["size_fee_yr"] = g(f'IF(AND({c("flag")}="Check",{N("correct_fee")}>0),'
                             f'MAX(0,{N("fee_charged")}-{N("correct_fee")})*(1+{A["fuel"]})*{c("annual_units")},0)')
        legs = [c(k) for k, _ in LEAKS]
        f["total"] = f"=IF({D}=0,0,{'+'.join(legs)})"
        mx = f"MAX({','.join(legs)})"
        nest = '"None"'
        for k, _ in reversed(LEAKS):
            nest = f'IF({c(k)}={mx},"{LEAK_SHORT[k]}",{nest})'
        f["biggest"] = f'=IF({D}=0,"Insufficient data",IF({c("total")}=0,"None",{nest}))'
        src = A["source_code"]
        tail = (f'IF({src}=1," and let AWD replenish in smaller lots",'
                f'IF({src}=2," and hold the rest at your warehouse or 3PL",""))')
        dims = lambda pre: (f'TEXT({x(pre + "_long")},"0.0")&"x"&TEXT({x(pre + "_med")},"0.0")&"x"&'
                            f'TEXT({x(pre + "_short")},"0.0")&" in, "&TEXT({x(pre + "_weight")},"0.00")&" lb"')
        fix = (
            f'IF({c("aged_yr")}>0,IF(OR({N("units_t90")}=0,{c("months_clear")}>=24),"Aged: "&IF({N("units_t90")}=0,"no sales in 90 days","over 2 years to sell at current rate")&"; remove or liquidate "'
            f'&TEXT({c("aged_units")},"#,##0")&" aged units. ",IF({c("months_clear")}>{A["clear_months"]},'
            f'"Aged: "&TEXT({c("months_clear")},"0")&" months to clear at current sales; promote or remove before the next surcharge tier. ",'
            f'"Aged: clears in about "&TEXT({c("months_clear")},"0")&" months; send no more until it does. ")),"")'
            f'&IF({c("excess_yr")}>0,"Excess: about "&TEXT({c("excess")},"#,##0")&" units above "&TEXT({T},"0")'
            f'&" days of supply; pause inbound"&{tail}&". ","")'
            f'&IF({c("lil_yr")}>0,IF({c("dos")}<28,"Low stock: "&TEXT({c("dos")},"0")&" days of supply; send about "'
            f'&TEXT({c("to_send")},"#,##0")&" units to stay above 28 days. ",'
            f'"Low stock: fee charged in the last 90 days; keep supply above 28 days. "),"")'
            f'&IF({c("flag")}="Check","Size: Amazon measures "&{dims("amz")}&" vs your "&{dims("your")}'
            f'&"; ask Seller Support to re-measure. ","")'
        )
        f["fix"] = f'=IF({D}=0,"Missing units or Amazon\'s dimensions",IF(TRIM({fix})="","No leak found",TRIM({fix})))'
        return f

    fmt_map = {"money0": "$#,##0;($#,##0)", "money2": "$#,##0.00", "num0": "#,##0", "num1": "#,##0.0",
               "num3": "0.000", None: "General"}
    in_fmt = {"available": "#,##0", "inbound": "#,##0", "aged_181_270": "#,##0", "aged_271_365": "#,##0",
              "aged_366_455": "#,##0", "aged_456_plus": "#,##0", "units_t30": "#,##0", "units_t90": "#,##0",
              "ais_est": "$#,##0.00", "fee_charged": "$#,##0.00", "correct_fee": "$#,##0.00", "lil_fee_90d": "$#,##0.00"}
    for idx, i in enumerate(order):
        nr = 3 + idx
        rec = inv[i]
        for j, k in enumerate(in_keys, start=1):
            cell = ws.cell(row=nr, column=j, value=rec.get(k))
            cell.font = Font(name=FONT, size=10, color="0000FF")
            cell.border = BOX
            cell.number_format = in_fmt.get(k, "0.00" if k.startswith(("amz_", "your_")) else "General")
        fs = formulas(nr)
        for ci, (k, h, fmt) in enumerate(calc):
            cell = ws.cell(row=nr, column=start + ci, value=fs[k])
            cell.font = Font(name=FONT, size=10, bold=(k in ("total", "biggest")))
            cell.border = BOX
            cell.number_format = fmt_map[fmt]
            if k == "fix":
                cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.conditional_formatting.add(f"{C['total']}3:{C['total']}{last}",
                                  FormulaRule(formula=[f"{C['total']}3>0"], fill=PatternFill("solid", fgColor="F8CBAD")))
    ws.conditional_formatting.add(f"{C['flag']}3:{C['flag']}{last}",
                                  FormulaRule(formula=[f'{C["flag"]}3="Check"'], fill=PatternFill("solid", fgColor="FFEB9C")))
    ws.auto_filter.ref = f"A2:{C['fix']}{last}"

    # ---------------- Inbound_Shipments
    sh = wb.create_sheet("Inbound_Shipments")
    sh.freeze_panes = "B3"
    s_keys = [k for k, *_ in SHIP_COLUMNS]
    SL = {k: get_column_letter(i) for i, k in enumerate(s_keys, start=1)}
    scalc = [("chosen", "Chosen option: placement + shipping ($)", "money0"),
             ("alt", "Other option: placement + shipping + prep ($)", "money0"),
             ("saving", "Avoidable cost on this shipment ($)", "money0"),
             ("note", "Result", None)]
    sstart = len(s_keys) + 1
    SC = {k: get_column_letter(sstart + i) for i, (k, *_r) in enumerate(scalc)}
    sh.cell(row=1, column=1, value="YOUR SHIPMENT PLANS (from Send to Amazon)")
    sh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(s_keys))
    hdr(sh.cell(row=1, column=1))
    sh.cell(row=1, column=sstart, value="CALCULATED")
    sh.merge_cells(start_row=1, start_column=sstart, end_row=1, end_column=sstart + len(scalc) - 1)
    hdr(sh.cell(row=1, column=sstart), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(SHIP_COLUMNS, start=1):
        hdr(sh.cell(row=2, column=i, value=h))
        sh.column_dimensions[get_column_letter(i)].width = 16
    for i, (k, h, f) in enumerate(scalc):
        hdr(sh.cell(row=2, column=sstart + i, value=h), CALC_HEADER_FILL)
        sh.column_dimensions[SC[k]].width = 48 if k == "note" else 16
    sh.row_dimensions[2].height = 58
    s_last = 2 + max(len(ships), 1)
    for idx, s in enumerate(ships):
        nr = 3 + idx
        for j, k in enumerate(s_keys, start=1):
            cell = sh.cell(row=nr, column=j, value=s.get(k))
            cell.font = Font(name=FONT, size=10, color="0000FF")
            cell.border = BOX
            if k in ("fee_chosen", "ship_chosen", "fee_alt", "ship_alt", "prep_alt"):
                cell.number_format = "$#,##0"
        x = lambda k: f"{SL[k]}{nr}"
        N = lambda k: f"N({SL[k]}{nr})"
        has_alt = f"OR(ISNUMBER({x('fee_alt')}),ISNUMBER({x('ship_alt')}))"
        fs = {
            "chosen": f"={N('fee_chosen')}+{N('ship_chosen')}",
            "alt": f'=IF({has_alt},{N("fee_alt")}+{N("ship_alt")}+{N("prep_alt")},"")',
            "saving": f'=IF({has_alt},MAX(0,{SC["chosen"]}{nr}-{SC["alt"]}{nr}),0)',
            "note": (f'=IF(NOT({has_alt}),IF(TRIM({x("option_chosen")})="Amazon-optimized split",'
                     f'"Already Amazon-optimized (no placement fee)","No other option entered"),IF({SC["saving"]}{nr}>0,'
                     f'IF({x("option_alt")}="","Other option",{x("option_alt")})&" was "&TEXT({SC["saving"]}{nr},"$#,##0")'
                     f'&" cheaper including freight and prep","Chosen option was the cheapest"))'),
        }
        for i, (k, h, fmt) in enumerate(scalc):
            cell = sh.cell(row=nr, column=sstart + i, value=fs[k])
            cell.font = Font(name=FONT, size=10)
            cell.border = BOX
            cell.number_format = fmt_map[fmt]
    saving_rng = f"Inbound_Shipments!${SC['saving']}$3:${SC['saving']}${s_last}"

    # ---------------- Summary
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Amazon Fee Leak Check"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = f"{brand}  ·  FBA inventory and fees as of {as_of:%b %d, %Y}  ·  fee rates: {RATES_AS_OF}"
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = ("Yearly figures assume today's stock, sales and fees carry on unchanged. They show where to act, "
                "not an exact saving. Read the caveats on the Notes tab.")
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    heads = ["Leak", "Avoidable fees, per year ($)", "SKUs / shipments affected", "What to do"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    R = lambda k: rng(C[k])
    rr = 6
    for k, label in LEAKS:
        sm.cell(row=rr, column=1, value=label)
        sm.cell(row=rr, column=2, value=f"=SUM({R(k)})")
        sm.cell(row=rr, column=3, value=f'=COUNTIF({R(k)},">0")')
        sm.cell(row=rr, column=4, value=LEAK_FIX[k])
        rr += 1
    sm.cell(row=rr, column=1, value="Inbound placement: costlier option chosen")
    sm.cell(row=rr, column=2, value=f"=SUM({saving_rng})*12/{A['ship_months']}")
    sm.cell(row=rr, column=3, value=f'=COUNTIF({saving_rng},">0")')
    sm.cell(row=rr, column=4, value=LEAK_FIX["placement"])
    rr += 1
    tot = rr
    sm.cell(row=tot, column=1, value="Total")
    sm.cell(row=tot, column=2, value=f"=SUM(B6:B{tot - 1})")
    for r_ in range(6, tot + 1):
        for col in range(1, 5):
            cell = sm.cell(row=r_, column=col)
            cell.font = Font(name=FONT, size=10, bold=(r_ == tot or col == 1))
            cell.border = BOX
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.number_format = {2: "$#,##0", 3: "#,##0"}.get(col, "General")
        sm.row_dimensions[r_].height = 30
    sm.row_dimensions[5].height = 34

    t0 = tot + 2
    sm.cell(row=t0, column=1, value="SKUs with the most to gain (as run; does not update)").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    for j, h in enumerate(["SKU", "Product", "Avoidable fees, per year ($)", "Biggest leak", "What to do"], start=1):
        hdr(sm.cell(row=t0 + 1, column=j, value=h))
    top = sorted([x for x in res if x["total"] > 0], key=lambda x: -x["total"])[:10]
    for i, x in enumerate(top, start=t0 + 2):
        for col, val, fmt in ((1, x["sku"], "General"), (2, x["name"], "General"), (3, x["total"], "$#,##0"),
                              (4, x["biggest"], "General"), (5, x["fix"], "General")):
            c = sm.cell(row=i, column=col, value=val)
            c.font = Font(name=FONT, size=9)
            c.number_format = fmt
            c.border = BOX
            c.alignment = Alignment(wrap_text=True, vertical="center")
        sm.row_dimensions[i].height = 40
    g0 = t0 + 3 + len(top)
    sm.cell(row=g0, column=1, value="How to read this").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    guide = [
        "Aged surcharge: what Amazon charges each month on units stored over 180 days, times 12. Units get older, so it grows unless they sell or leave.",
        "Excess storage: the yearly storage fee on units above your target days of supply (set on the Assumptions tab from your answers). Q4 storage is about three times the rest of the year.",
        "Low-inventory-level fee: charged per unit sold while a SKU has under 28 days of supply. Actual if you entered the fee charged, otherwise estimated from today's supply.",
        "Size tier: Amazon's measured dimensions or weight are bigger than yours. That raises storage on every unit and can push the SKU into a dearer fulfillment tier.",
        "Placement: the extra cost of the placement option you chose over the cheapest one offered, counting freight and prep, scaled to a year.",
    ]
    for i, t in enumerate(guide, start=g0 + 1):
        sm.cell(row=i, column=1, value="•  " + t).font = Font(name=FONT, size=10)
    sm.column_dimensions["A"].width = 46
    sm.column_dimensions["B"].width = 26
    sm.column_dimensions["C"].width = 18
    sm.column_dimensions["D"].width = 60
    sm.column_dimensions["E"].width = 70

    # ---------------- Brand_Profile
    sp = wb.create_sheet("Brand_Profile")
    sp.sheet_view.showGridLines = False
    for j, h in enumerate(["Question", "Your answer"], start=1):
        hdr(sp.cell(row=1, column=j, value=h))
    for i, (key, q, opts, d) in enumerate(PROFILE_QUESTIONS, start=2):
        sp.cell(row=i, column=1, value=q).font = Font(name=FONT, size=10)
        sp.cell(row=i, column=1).alignment = Alignment(wrap_text=True)
        c = sp.cell(row=i, column=2, value=profile.get(key, d))
        c.font = Font(name=FONT, size=10, color="0000FF")
        if key in profile.get("_defaulted", []):
            sp.cell(row=i, column=3, value="(not answered; default used)").font = Font(name=FONT, size=9, italic=True, color="C00000")
    sp.column_dimensions["A"].width = 90
    sp.column_dimensions["B"].width = 38
    sp.column_dimensions["C"].width = 30

    # ---------------- Notes
    nt = wb.create_sheet("Notes")
    nt.sheet_view.showGridLines = False
    r = 1
    for title, items in NOTES_SECTIONS:
        nt.cell(row=r, column=1, value=title).font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
        r += 1
        for t in items:
            c = nt.cell(row=r, column=1, value="•  " + t)
            c.font = Font(name=FONT, size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
        r += 1
    nt.column_dimensions["A"].width = 140

    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# --------------------------------------------------------------------------- shared text
HOW_BUILT = [
    "Unit volume = Amazon's longest x median x shortest side / 1,728 (cubic feet). Amazon bills storage on its own measurement, not yours.",
    "Storage per cubic foot per year = 9 off-peak months + 3 Q4 peak months at the rates on the Assumptions tab.",
    "Aged surcharge per month = units in each age band x volume x that band's rate (with Amazon's per-unit minimum for 366+ days). "
    "Clothing, shoes, bags, jewelry and watches skip the 181-270 day tiers. Shown per year at today's level (x 12).",
    "Excess units = available + inbound - target days of supply x units sold per day (last 30 days). Every unit is excess if nothing sold.",
    "Low-inventory-level fee = fee actually charged in the last 90 days x 4 if you entered it; otherwise today's per-unit rate "
    "(by size tier and days of supply) x units sold in 30 days x 12, only while supply is under 28 days.",
    "Size check: Amazon's dimensions or weight above yours by more than the tolerance, or a different size tier, flags the SKU. "
    "Extra storage = extra volume x units available x storage per cubic foot per year. Extra fulfillment fee = (fee charged - fee at "
    "your dimensions) x (1 + fuel surcharge) x units per year.",
    "Placement = (placement fee + shipping for the option chosen) - (fee + shipping + prep for the other option), if positive, scaled from "
    "the months of shipments listed to a year.",
]
CAVEATS = [
    "Yearly figures are run rates at today's stock, sales and fee levels. Stock that sells down costs less; stock that keeps ageing moves into dearer tiers and costs more.",
    "Fee rates are Amazon's US 2026 rate card, checked 21 Nov 2026. From 1 Feb 2027 Amazon folds the aged surcharge into an age-based storage fee, "
    "ends the storage utilization surcharge and measures the low-inventory fee on shipments four weeks either side of the assessment date. "
    "Update the Assumptions tab once the 2027 rates are published.",
    "Where your inventory report gives one 181-270 or 271-365 day figure, the lowest tier rate in that band is used, so the aged surcharge is a floor.",
    "Days of supply here is available units / sales per day over 30 days. Amazon's own calculation differs slightly, so a SKU near 28 days may or may not be charged.",
    "The storage utilization surcharge (account level, ending 31 Jan 2027) is not modelled.",
    "Size-tier rules are Amazon's US 2026 tiers based on unit weight. Amazon uses shipping weight (including dimensional weight) for some tiers, so check borderline SKUs in the Revenue Calculator.",
    "Placement savings count only the shipments you listed, and assume the other option's freight estimate holds.",
    "Fixing one leak can create another: sending more stock to avoid low-inventory fees adds storage, and pulling stock out to cut storage can trigger them. "
    "The target days of supply on the Assumptions tab is the balance point.",
]
NOT_INCLUDED = [
    "Advertising spend and ad efficiency (ACoS, TACoS).",
    "Referral fees and category disputes.",
    "Reimbursement claims for lost, damaged or mis-received units.",
    "Vendor Central (1P) deductions, chargebacks and shortage claims (planned as a later version).",
    "Returns processing fees, removal and disposal fees, and FBA prep or labeling fees.",
    "AWD storage and processing fees, and Multi-Channel Fulfillment fees.",
]
OPEN_QUESTIONS = [
    "How should replenishment cadence be set per SKU so stock stays between 28 days and the target without paying either fee?",
    "What is the right mix of stock in AWD, your own warehouse or 3PL, and FBA, and what does each cost per unit sold?",
    "Which inbound strategy (placement option, carton configuration, freight mode) is cheapest across a quarter of shipments, not one at a time?",
    "How much margin is lost to advertising, returns and referral fees, and which SKUs make money on Amazon after all of it?",
    "What reimbursements are owed for lost or damaged units, and are Vendor deductions eating 1P margin?",
    "What does the 2027 fee structure do to these numbers, SKU by SKU?",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this check does not include", NOT_INCLUDED),
    ("Questions a deeper analysis would answer", OPEN_QUESTIONS),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, res, sres, placement_yr, a, profile, params, brand, as_of):
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor

    doc = Document()
    for sec in doc.sections:
        sec.left_margin = sec.right_margin = Inches(0.7)
        sec.top_margin = sec.bottom_margin = Inches(0.7)
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(10.5)
    for s in ("Heading 1", "Heading 2"):
        doc.styles[s].font.name = FONT
        doc.styles[s].font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    doc.styles["Heading 1"].font.size = Pt(13)

    def shade(cell, hexcolor):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), hexcolor)
        tcPr.append(shd)

    def table(headers, data, widths):
        t = doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]
            c.text = ""
            run = c.paragraphs[0].add_run(h)
            run.bold = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            shade(c, "1F3A5F")
        for row in data:
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                cells[i].paragraphs[0].add_run(str(v)).font.size = Pt(9)
        t.autofit = False
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Inches(w)
        doc.add_paragraph()

    def bullets(items):
        for t in items:
            doc.add_paragraph(t, style="List Bullet")

    pmap = {k: v for k, _, v, _, _ in params}
    ok = [x for x in res if x["data_ok"]]
    by = {k: sum(x[k] for x in ok) for k, _ in LEAKS}
    total = sum(by.values()) + placement_yr
    lab = lambda x: f"{x['sku']}\n{x['name'][:30]}"

    t = doc.add_paragraph()
    run = t.add_run("Amazon Fee Leak Check")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  FBA inventory and fees as of {as_of:%B %d, %Y}  ·  fee rates: {RATES_AS_OF}")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    hit = [x for x in ok if x["total"] > 0]
    lines = [f"About {money(total)} a year in Amazon fees looks avoidable at today's stock and sales levels, across "
             f"{len(hit)} of {len(res)} SKUs" + (f" and {sum(1 for s in sres if s['saving'] > 0)} inbound shipment(s)"
                                               if placement_yr > 0 else "") + "."]
    ranked = sorted([(by[k], lbl) for k, lbl in LEAKS] + [(placement_yr, "Inbound placement")], reverse=True)
    big = [f"{lbl.lower()} ({money(v)})" for v, lbl in ranked if v > 0][:3]
    if big:
        lines.append("The biggest leaks are " + ", ".join(big) + ".")
    top = sorted(hit, key=lambda x: -x["total"])[:3]
    if top and total > 0:
        share = sum(x["total"] for x in top) / total
        lines.append(f"{len(top)} SKU(s) account for {share:.0%} of it: " +
                     "; ".join(f"{x['sku']} ({money(x['total'])}, mostly {x['biggest'].lower()})" for x in top) + ".")
    lines.append("These are run rates if nothing changes, not a guaranteed saving. They show where to act first.")
    for l in lines:
        doc.add_paragraph(l)

    # 2 By type
    doc.add_heading("2. Leaks by type", level=1)
    rows = [[lbl, money(by[k]), sum(1 for x in ok if x[k] > 0), LEAK_FIX[k]] for k, lbl in LEAKS]
    rows.append(["Inbound placement: costlier option chosen", money(placement_yr),
                 sum(1 for s in sres if s["saving"] > 0), LEAK_FIX["placement"]])
    rows.append(["Total", money(total), "", ""])
    table(["Leak", "Per year", "SKUs / shipments", "What to do"], rows, [2.0, 0.9, 0.8, 3.4])

    # 3 Aged
    doc.add_heading("3. Aged inventory", level=1)
    xs = sorted([x for x in ok if x["aged_yr"] > 0], key=lambda x: -x["aged_yr"])
    if xs:
        table(["SKU", "Aged units", "Surcharge / month", "Months to clear", "What to do"],
              [[lab(x), n0(x["aged_units"]), money(x["aged_m"]),
                "no sales" if x["months_clear"] >= 999 else f"{x['months_clear']:.1f}",
                x["fix"].split(". ")[0] + "."] for x in xs], [1.6, 0.8, 0.9, 0.9, 2.9])
    else:
        doc.add_paragraph("No units over 180 days old.")

    # 4 Excess
    doc.add_heading(f"4. Stock above {pmap['target_days']:.0f} days of supply", level=1)
    xs = sorted([x for x in ok if x["excess_yr"] > 0], key=lambda x: -x["excess_yr"])
    if xs:
        table(["SKU", "Days of supply", "Excess units", "Storage / year", "Size tier"],
              [[lab(x), "no sales" if x["dos"] >= 999 else n0(x["dos"]), n0(x["excess"]), money(x["excess_yr"]),
                x["tier"]] for x in xs], [1.8, 0.9, 0.9, 1.0, 2.0])
    else:
        doc.add_paragraph("No SKU is above target cover.")

    # 5 LIL
    doc.add_heading("5. Low-inventory-level fees", level=1)
    xs = sorted([x for x in ok if x["lil_yr"] > 0], key=lambda x: -x["lil_yr"])
    if pmap["lil_exempt"] == 1:
        doc.add_paragraph("Your account is in its first 365 days on FBA, so this fee does not apply yet.")
    elif xs:
        table(["SKU", "Days of supply", "Per year", "Actual or estimated", "Units to send"],
              [[lab(x), n0(x["dos"]), money(x["lil_yr"]), x["lil_src"], n0(x["to_send"])] for x in xs],
              [1.9, 0.9, 0.9, 1.2, 1.0])
        doc.add_paragraph("Sending more stock adds storage cost. The units to send bring supply up to the target, not beyond it.")
    else:
        doc.add_paragraph("No SKU is under 28 days of supply.")

    # 6 Size
    doc.add_heading("6. Size tier and dimensions", level=1)
    xs = [x for x in ok if x.get("flag") == "Check"]
    if xs:
        table(["SKU", "Amazon measures", "Your spec", "Tier: Amazon / yours", "Per year"],
              [[lab(x), "{:.1f}x{:.1f}x{:.1f} in, {:.2f} lb".format(*x["dims"]),
                "{:.1f}x{:.1f}x{:.1f} in, {:.2f} lb".format(*x["dims_y"]),
                f"{x['tier']} / {x['tier_y']}", money(x["size_store_yr"] + x["size_fee_yr"])] for x in xs],
              [1.4, 1.5, 1.5, 1.6, 0.8])
        unpriced = [x["sku"] for x in xs if x["size_fee_yr"] == 0 and x["tier"] != x["tier_y"]]
        if unpriced:
            doc.add_paragraph("Fulfillment fee difference not priced (no fee at your dimensions entered): "
                              + ", ".join(unpriced) + ". The FBA Revenue Calculator gives it.")
    else:
        doc.add_paragraph("No SKU where Amazon measures bigger or heavier than your spec"
                          + (" (or your dimensions were not provided)." if not any(x.get("tier_y") for x in ok) else "."))

    # 7 Placement
    doc.add_heading("7. Inbound placement", level=1)
    if sres:
        table(["Shipment", "Chosen", "Cost chosen", "Cost other", "Result"],
              [[s["shipment"], s.get("option_chosen") or "", money(s["chosen"]),
                money(s["alt"]) if s["alt"] is not None else "-", s["note"]] for s in sres],
              [1.2, 1.3, 0.9, 0.9, 2.7])
        doc.add_paragraph(f"Scaled from {a['ship_months']:.0f} month(s) of shipments: about {money(placement_yr)} a year.")
    else:
        doc.add_paragraph("No shipments listed, so placement was not checked.")

    # 8 Profile
    doc.add_heading("8. How your answers shaped the check", level=1)
    items = [
        f"Goal '{profile.get('goal', 'Margin')}' and a {float(profile.get('lead_time', 30)):.0f}-day replenishment lead time "
        f"set the target at {pmap['target_days']:.0f} days of supply at FBA. Stock above it counts as excess.",
        f"Removal stance '{profile.get('removal_stance', 'Balanced')}': aged stock that would take more than "
        f"{pmap['clear_months']:g} months to sell is flagged for promotion or removal.",
        f"Replenishment from '{profile.get('source', 'Own warehouse or 3PL')}' shapes the excess-stock fix.",
        "Low-inventory-level fee: " + ("exempt (first 365 days on FBA)." if pmap["lil_exempt"] == 1 else "applies."),
    ]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    doc.add_heading("9. How the numbers are built", level=1)
    bullets(HOW_BUILT)
    doc.add_heading("10. Caveats", level=1)
    bullets(CAVEATS)
    doc.add_heading("11. What this check does not include", level=1)
    doc.add_paragraph("Left out on purpose:")
    bullets(NOT_INCLUDED)
    doc.add_paragraph("Questions a deeper analysis would answer:")
    bullets(OPEN_QUESTIONS)
    doc.save(path)


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("out_dir", nargs="?")
    ap.add_argument("--profile", help="JSON file with profile answers (overrides the Brand_Profile tab)")
    ap.add_argument("--brand", default="Your brand")
    ap.add_argument("--as-of", help="Date of the data snapshot, YYYY-MM-DD (default today)")
    ap.add_argument("--check-only", action="store_true")
    args = ap.parse_args()

    inv, ships, assumptions, profile, missing, reordered = read_input(args.input)
    warnings = data_checks(inv, ships, missing, reordered)
    if args.check_only:
        print(json.dumps({"skus": len(inv), "shipments": len(ships), "warnings": warnings}, indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not inv:
        print(json.dumps({"error": "No SKU rows found on FBA_Inventory (rows starting with EXAMPLE are skipped)."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()

    res, sres, placement_yr = compute(inv, ships, assumptions, p)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Fee_leak_results.xlsx")
    memo = os.path.join(args.out_dir, "Fee_leak_memo.docx")
    write_workbook(xlsx, inv, ships, res, sres, assumptions, profile, params, args.brand, as_of)
    write_memo(memo, res, sres, placement_yr, assumptions, profile, params, args.brand, as_of)

    ok = [x for x in res if x["data_ok"]]
    by = {lbl: round(sum(x[k] for x in ok), 2) for k, lbl in LEAKS}
    by["Inbound placement"] = round(placement_yr, 2)
    summary = {
        "workbook": xlsx, "memo": memo, "skus": len(res), "fee_rates": RATES_AS_OF,
        "total_avoidable_per_year": round(sum(by.values()), 2), "by_leak": by,
        "warnings": warnings, "defaulted_answers": profile["_defaulted"],
        "parameters": {k: (round(v, 4) if isinstance(v, float) else v) for k, v in p.items()},
        "skus_by_leak": [{"sku": x["sku"], "total": round(x["total"]), "biggest": x["biggest"], "fix": x["fix"]}
                         for x in sorted(res, key=lambda x: -x["total"]) if x["total"] > 0 or not x["data_ok"]],
        "shipments": [{"shipment": s["shipment"], "saving": round(s["saving"]), "note": s["note"]} for s in sres],
    }
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
