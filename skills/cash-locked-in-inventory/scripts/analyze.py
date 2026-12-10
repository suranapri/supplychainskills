"""'Cash locked in inventory' screen.

Reads the filled input template, applies the brand's profile answers, and writes:
  1. <out_dir>/Cash_locked_results.xlsx   live, formula-driven workbook
  2. <out_dir>/Cash_locked_memo.docx      short memo: bottom line, calls, open POs, caveats, open questions
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"] [--as-of YYYY-MM-DD]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"goal": "Free up cash", "cost_of_capital": 0.1, "lead_time": 12, "markdown_depth": "30%", ...}
"""
import argparse
import datetime as dt
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (LOC_COLUMNS, PROFILE_QUESTIONS, SKU_COLUMNS, TEMPLATE_ASSUMPTIONS, derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0", "date": "yyyy-mm-dd", "x": "0.0\"x\""}
BANDS = ["Dead", "Slow", "Excess", "Healthy", "No stock", "Insufficient data"]
BAND_FILL = {"Dead": "F8CBAD", "Slow": "FFEB9C", "Excess": "DDEBF7", "Healthy": "C6EFCE", "No stock": "EDEDED",
             "Insufficient data": "EDEDED"}
CALLS = ["Liquidate", "Mark down", "Hold", "Hold (protected)", "Cut PO", "No action", "Too new", "No stock", ""]
CALL_ORDER = {c: i for i, c in enumerate(CALLS)}
CALL_FILL = {"Liquidate": "F8CBAD", "Mark down": "FFEB9C", "Hold": "DDEBF7", "Hold (protected)": "E4DFEC",
             "Cut PO": "FCE4D6", "No action": "C6EFCE", "Too new": "E4DFEC", "No stock": "EDEDED"}
BIG = 999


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


def _date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str) and v.strip():
        for f in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y"):
            try:
                return dt.datetime.strptime(v.strip(), f).date()
            except ValueError:
                pass
    return None


def months_between(d0, d1):
    """Whole months from d0 to d1, same as Excel DATEDIF(d0, d1, "m")."""
    m = (d1.year - d0.year) * 12 + (d1.month - d0.month)
    if d1.day < d0.day:
        m -= 1
    return m


def money(v):
    return f"${v:,.0f}" if v >= 0 else f"-${-v:,.0f}"


def pct(v, d=0):
    return f"{v:.{d}%}" if isinstance(v, (int, float)) else "-"


def mphrase(m):
    """Same wording as the workbook formula: 'in under a month' / 'in about a month' / 'in about N months'."""
    if m < 0.5:
        return "in under a month"
    n = int(m + 0.5)
    return "in about a month" if n == 1 else f"in about {n} months"


def days(v):
    return "no sales" if v >= 9999 else f"{v:,.0f}"


# --------------------------------------------------------------------------- reading
def _read_table(ws, columns, key="sku", skip_prefix="EXAMPLE"):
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
        k = str(rec.get(key) or "").strip()
        if not k or k.upper().startswith(skip_prefix):
            continue
        rec[key] = k
        rows.append(rec)
    return rows, set(col_map.values())


def read_input(path):
    wb = load_workbook(path, data_only=True)
    skus, sku_cols = _read_table(wb["SKU_Master"], SKU_COLUMNS)
    locs, loc_cols = _read_table(wb["Inventory_by_Location"], LOC_COLUMNS)
    for r in locs:
        r["location"] = str(r.get("location") or "").strip() or "(blank)"
    for r in skus:
        r["supplier"] = str(r.get("supplier") or "").strip()

    assumptions = {k: d for k, _, d, _, _ in TEMPLATE_ASSUMPTIONS}
    if "Assumptions" in wb.sheetnames:
        for r in wb["Assumptions"].iter_rows(min_row=5, values_only=True):
            if len(r) >= 4 and r[3] in assumptions and _isnum(r[1]):
                assumptions[r[3]] = float(r[1])

    profile = {}
    if "Brand_Profile" in wb.sheetnames:
        for r in wb["Brand_Profile"].iter_rows(min_row=5, values_only=True):
            if len(r) >= 5 and r[4] and r[2] not in (None, ""):
                profile[r[4]] = r[2]
    missing_cols = [h for k, h, req, _ in SKU_COLUMNS if req and k not in sku_cols] + \
                   [h for k, h, req, _ in LOC_COLUMNS if req and k not in loc_cols]
    return skus, locs, assumptions, profile, missing_cols


def data_checks(skus, locs, missing_cols):
    w = []
    if missing_cols:
        w.append("Required columns not found (check header names): " + ", ".join(missing_cols))
    sku_set = {k["sku"] for k in skus}
    loc_skus = {l["sku"] for l in locs}
    orphan = sorted(loc_skus - sku_set)
    if orphan:
        units = sum(_num(l.get("on_hand")) for l in locs if l["sku"] in orphan)
        w.append(f"{len(orphan)} SKU(s) have stock on Inventory_by_Location but no row on SKU_Master, so they are left out "
                 f"({units:,.0f} units): " + ", ".join(orphan[:15]) + (" ..." if len(orphan) > 15 else ""))
    nostock = sorted(sku_set - loc_skus)
    if nostock:
        w.append(f"{len(nostock)} SKU(s) on SKU_Master have no location rows and are treated as zero on hand: "
                 + ", ".join(nostock[:15]) + (" ..." if len(nostock) > 15 else ""))
    seen, dups = set(), set()
    for l in locs:
        key = (l["sku"], l["location"].lower())
        if key in seen:
            dups.add(f"{l['sku']} / {l['location']}")
        seen.add(key)
    if dups:
        w.append("Duplicate SKU + location rows (they will be added together): " + ", ".join(sorted(dups)[:10]))
    aged_keys = ("age_0_90", "age_91_180", "age_181_365", "age_365_plus")
    if locs and all(all(not _isnum(l.get(k)) for k in aged_keys) for l in locs):
        w.append("No aging buckets entered. Slow and dead stock will be judged on days of inventory only.")
    for l in locs:
        b = sum(_num(l.get(k)) for k in aged_keys)
        oh = _num(l.get("on_hand"))
        if b > oh + 0.5:
            w.append(f"{l['sku']} / {l['location']}: aging buckets add up to {b:,.0f}, more than {oh:,.0f} on hand.")
        if not _isnum(l.get("on_hand")):
            w.append(f"{l['sku']} / {l['location']}: units on hand blank (treated as 0).")
    no_lead = [k["sku"] for k in skus if not _num(k.get("lead_time_weeks")) > 0]
    if no_lead:
        w.append(f"{len(no_lead)} SKU(s) have no supplier lead time, so your typical lead time from the Brand_Profile is used.")
    for k in skus:
        lt = k.get("lead_time_weeks")
        if _isnum(lt) and float(lt) > 52:
            w.append(f"{k['sku']}: lead time {float(lt):g} weeks looks like days. Enter weeks.")
    for k in skus:
        c, p = _num(k.get("unit_cost")), _num(k.get("net_price"))
        if not c > 0:
            w.append(f"{k['sku']}: landed cost missing or zero, rated Insufficient data.")
        if not p > 0:
            w.append(f"{k['sku']}: net selling price missing or zero, rated Insufficient data.")
        if not _isnum(k.get("units_90d")):
            w.append(f"{k['sku']}: units sold in the last 90 days blank (enter 0 if none), rated Insufficient data.")
        if c > 0 and p > 0 and c >= p:
            w.append(f"{k['sku']}: landed cost (${c:.2f}) is at or above net price (${p:.2f}). Check cost or price.")
        u90, u12 = _num(k.get("units_90d")), _num(k.get("units_12m"))
        if u12 > 0 and u90 > u12:
            w.append(f"{k['sku']}: 90-day units exceed 12-month units.")
        if u12 > 0 and u90 < 0.25 * (u12 / 4) and u90 > 0:
            w.append(f"{k['sku']}: last 90 days sold under a quarter of its 12-month average pace. If that was a stockout "
                     "or its off-season, the sales rate is understated and its excess overstated.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def compute(skus, locs, a, p, as_of):
    sku_set = {k["sku"] for k in skus}
    locs = [l for l in locs if l["sku"] in sku_set]
    res = []
    for k in skus:
        rows = [l for l in locs if l["sku"] == k["sku"]]
        S = lambda key: sum(_num(r.get(key)) for r in rows)
        c, price = _num(k.get("unit_cost")), _num(k.get("net_price"))
        x = {"sku": k["sku"], "name": k.get("name") or "", "supplier": k["supplier"]}
        x["data_ok"] = 1 if (c > 0 and price > 0 and _isnum(k.get("units_90d"))) else 0
        on_hand = S("on_hand")
        b = [S("age_0_90"), S("age_91_180"), S("age_181_365"), S("age_365_plus")]
        aged = b[2] + b[3]
        x.update(on_hand=on_hand, aged=aged, aged_share=aged / on_hand if on_hand > 0 else 0.0,
                 locations=[r["location"] for r in rows])
        lt = _num(k.get("lead_time_weeks"))
        x["lead"] = lt if lt > 0 else p["default_lead"]
        lead = x["lead"]
        launch = _date(k.get("launch_date"))
        x["age"] = months_between(launch, as_of) if launch else None
        if not x["data_ok"]:
            x.update(band="Insufficient data", call="", reason="Missing landed cost, net price or 90-day units",
                     action="", inv=on_hand * c, excess_oh=0, excess_oo=0, excess_val=0, po_cut_val=0,
                     cash_rec=0, carry_excess=0, carry_avoided=0, doi=None,
                     months_to_cash=None, cogs_daily=0)
            res.append(x)
            continue
        on_order = _num(k.get("on_order"))
        u90 = _num(k.get("units_90d"))
        inv = on_hand * c
        daily = u90 / 90.0
        doi = on_hand / daily if daily > 0 else (9999 if on_hand > 0 else 0)
        target_days = (lead + a["buffer_weeks"]) * 7
        position = on_hand + on_order
        ex_tot = max(0.0, position - target_days * daily) if daily > 0 else position
        ex_oo = min(on_order, ex_tot)
        ex_oh = ex_tot - ex_oo
        ex_val, po_val = ex_oh * c, ex_oo * c
        if on_hand == 0:
            band = "No stock"
        elif daily == 0 or doi > a["dead_days"]:
            band = "Dead"
        elif doi > a["slow_days"] or x["aged_share"] >= a["aged_max"]:
            band = "Slow"
        elif ex_oh > 0:
            band = "Excess"
        else:
            band = "Healthy"
        carry = p["carry_rate"]
        carry_ex = ex_val * carry
        hold_m = ex_oh / daily / 30.4 if daily > 0 else BIG
        md_m = hold_m / a["markdown_lift"] if daily > 0 else BIG
        v = a["var_cost_pct"]
        hold_val = ex_oh * price * (1 - v) - ex_val * carry * hold_m / 12 / 2
        md_val = ex_oh * price * (1 - p["markdown_pct"]) * (1 - v) - ex_val * carry * md_m / 12 / 2
        liq_val = ex_val * p["liq_pct"]
        hold_ok, md_ok = hold_m <= p["max_hold_months"], md_m <= p["max_hold_months"]
        protect = str(k.get("protect") or "").strip().upper() == "Y"
        young = x["age"] is not None and x["age"] < a["min_age_months"]

        if young:
            call = "Too new"
        elif on_hand == 0:
            call = "Cut PO" if ex_oo > 0 else "No stock"
        elif ex_oh == 0:
            call = "Cut PO" if ex_oo > 0 else "No action"
        elif protect:
            call = "Hold (protected)"
        elif hold_ok and hold_val >= (md_val if md_ok else -1e9) and hold_val >= liq_val:
            call = "Hold"
        elif md_ok and md_val >= liq_val:
            call = "Mark down"
        else:
            call = "Liquidate"

        cash = {"Hold": hold_val, "Mark down": md_val, "Liquidate": liq_val}.get(call, 0.0)
        mtc = {"Hold": hold_m, "Mark down": md_m, "Liquidate": 0.0}.get(call)
        carry_av = carry_ex if call in ("Mark down", "Liquidate") else 0.0

        md_pct = p["markdown_pct"]
        if call == "Too new":
            why = f"Launched under {a['min_age_months']:.0f} months ago: too early to judge"
            act = "Watch: build history"
        elif call == "No stock":
            why, act = "Nothing on hand or on order", ""
        elif call == "No action":
            why, act = "Stock within target cover (lead time + buffer)", "No change"
        elif call == "Cut PO":
            why = "Stock on hand is fine, but open POs take cover above target"
            act = f"Reduce open POs by ~{ex_oo:,.0f} units ({money(po_val)} at cost)"
        elif call == "Hold (protected)":
            why = "Protected: held on purpose"
            act = "Hold as planned; review after the season"
        elif call == "Hold":
            why = (f"Excess sells through at full price {mphrase(hold_m)}; holding is worth more than "
                   f"discounting or liquidating")
            act = f"Pause reorders until cover is back to target (excess sells {mphrase(hold_m)})"
        elif call == "Mark down":
            why = (f"At today's rate the excess takes {hold_m:.0f} months to sell; a {md_pct:.0%} markdown clears it "
                   f"{mphrase(md_m)} and returns more than liquidating")
            act = f"Mark down ~{ex_oh:,.0f} units by {md_pct:.0%}; stop reorders"
        else:
            why = ("No sales in 90 days: nothing to mark down into" if daily == 0 else
                   f"Even marked down it takes about {md_m:.0f} months to clear; liquidating returns cash now")
            act = f"Get liquidation quotes for ~{ex_oh:,.0f} units ({money(ex_val)} at cost); stop reorders"
        if ex_oo > 0 and call not in ("Cut PO", "Too new", "No stock"):
            act += f"; also reduce open POs by ~{ex_oo:,.0f} units ({money(po_val)})"

        x.update(inv=inv, on_order=on_order, units_90d=u90, daily=daily, doi=doi, target_days=target_days,
                 position=position, excess_oh=ex_oh, excess_oo=ex_oo, excess_val=ex_val, po_cut_val=po_val,
                 band=band, carry_excess=carry_ex, hold_m=hold_m, md_m=md_m,
                 hold_val=hold_val, md_val=md_val, liq_val=liq_val, call=call, cash_rec=cash,
                 months_to_cash=mtc, carry_avoided=carry_av, reason=why, action=act, protect=protect,
                 cogs_daily=daily * c, unit_cost=c, net_price=price)
        res.append(x)

    loc_res = []
    cost = {k["sku"]: _num(k.get("unit_cost")) for k in skus}
    for l in locs:
        c = cost[l["sku"]]
        oh = _num(l.get("on_hand"))
        ag = _num(l.get("age_181_365")) + _num(l.get("age_365_plus"))
        loc_res.append({"sku": l["sku"], "location": l["location"], "on_hand": oh, "value": oh * c,
                        "aged": ag, "aged_val": ag * c})
    return res, loc_res


def brand_totals(res, p):
    inv = sum(x.get("inv", 0) for x in res)
    cogs_d = sum(x.get("cogs_daily", 0) for x in res)
    doi = inv / cogs_d if cogs_d > 0 else None
    return {"inv": inv, "doi": doi,
            "units": sum(x.get("on_hand", 0) for x in res),
            "excess_oh_val": sum(x.get("excess_val", 0) for x in res),
            "excess_oo_val": sum(x.get("po_cut_val", 0) for x in res),
            "carry_excess": sum(x.get("carry_excess", 0) for x in res),
            "cash_now": sum(x.get("cash_rec", 0) for x in res if x["call"] in ("Mark down", "Liquidate")),
            "carry_avoided": sum(x.get("carry_avoided", 0) for x in res)}


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def write_workbook(path, skus, locs, results, a, profile, params, brand, as_of):
    wb = Workbook()
    by_sku = {x["sku"]: x for x in results}
    order = sorted(range(len(skus)), key=lambda i: (CALL_ORDER.get(by_sku[skus[i]["sku"]]["call"], 99),
                                                    -by_sku[skus[i]["sku"]].get("excess_val", 0)))
    n_sku = len(skus)
    first, last = 3, 2 + max(n_sku, 1)

    # ---------------- Assumptions
    wa = wb.active
    wa.title = "Assumptions"
    wa.sheet_view.showGridLines = False
    wa["A1"] = "Assumptions driving every formula (edit the blue values and the whole workbook updates)"
    wa["A1"].font = Font(name=FONT, bold=True, size=13, color="1F3A5F")
    for j, h in enumerate(["Assumption", "Value", "Source / note", "Key"], start=1):
        hdr(wa.cell(row=3, column=j, value=h))
    ref = {}

    def arow(r, key, label, val, fmt, note):
        wa.cell(row=r, column=1, value=label).font = Font(name=FONT, size=10)
        wa.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="center")
        c = wa.cell(row=r, column=2, value=val)
        c.font = Font(name=FONT, size=10, color="0000FF")
        c.number_format = FMT[fmt]
        n = wa.cell(row=r, column=3, value=note)
        n.font = Font(name=FONT, size=9, color="595959")
        n.alignment = Alignment(wrap_text=True, vertical="center")
        wa.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        wa.row_dimensions[r].height = 30
        ref[key] = f"Assumptions!$B${r}"

    r = 4
    wa.cell(row=r, column=1, value="A. Thresholds and costs (from the Assumptions tab of your input file)").font = Font(name=FONT, bold=True, size=10)
    r += 1
    arow(r, "as_of", "Data as of", as_of, "date", "Used to work out how many months each SKU has been live.")
    r += 1
    for key, label, default, fmt, why in TEMPLATE_ASSUMPTIONS:
        changed = abs(float(a[key]) - float(default)) > 1e-9
        dflt = f"{default:.0%}" if fmt == "pct" else f"{default:g}"
        arow(r, key, label, a[key], fmt, (f"Changed by you (default {dflt}). " if changed else "Default. ") + why)
        r += 1
    r += 1
    wa.cell(row=r, column=1, value="B. Set from your Brand_Profile answers").font = Font(name=FONT, bold=True, size=10)
    r += 1
    for key, label, val, fmt, note in params:
        arow(r, key, label, val, fmt, note)
        r += 1
    wa.column_dimensions["A"].width = 64
    wa.column_dimensions["B"].width = 13
    wa.column_dimensions["C"].width = 90
    wa.column_dimensions["D"].width = 16
    A = ref

    # ---------------- layouts
    in_keys = [k for k, *_ in SKU_COLUMNS]
    L = {k: get_column_letter(i) for i, k in enumerate(in_keys, start=1)}
    calc = [
        ("data_ok", "Data complete? (1=yes)", "num0"),
        ("on_hand", "Units on hand, all locations", "num0"),
        ("b0", "Aged 0-90 days", "num0"),
        ("b1", "Aged 91-180 days", "num0"),
        ("b2", "Aged 181-365 days", "num0"),
        ("b3", "Aged over 365 days", "num0"),
        ("aged_share", "Share of stock over 180 days", "pct"),
        ("inv", "Inventory at cost ($)", "money0"),
        ("lead", "Supplier lead time (weeks)", "num0"),
        ("daily", "Units per day, last 90 days", "num1"),
        ("cogs_daily", "Cost of units sold per day ($)", "money0"),
        ("doi", "Days of inventory on hand", "num0"),
        ("target_days", "Target cover (days)", "num0"),
        ("position", "On hand + on order", "num0"),
        ("ex_tot", "Units above target cover", "num0"),
        ("excess_oo", "Excess on order (units)", "num0"),
        ("excess_oh", "Excess on hand (units)", "num0"),
        ("excess_val", "Excess on hand at cost ($)", "money0"),
        ("po_cut_val", "Excess on order at cost ($)", "money0"),
        ("age", "Months since launch", "num0"),
        ("band", "Stock band", None),
        ("carry_excess", "Carrying cost of excess, per year ($)", "money0"),
        ("hold_m", "Months to sell excess at full price", "num1"),
        ("md_m", "Months to sell excess at markdown", "num1"),
        ("hold_val", "Hold: cash back, net of selling and carrying cost ($)", "money0"),
        ("md_val", "Mark down: cash back, net ($)", "money0"),
        ("liq_val", "Liquidate: cash back ($)", "money0"),
        ("call", "Call", None),
        ("cash_rec", "Cash back from the call ($)", "money0"),
        ("mtc", "Months until that cash is in", "num1"),
        ("carry_avoided", "Carrying cost avoided, per year ($)", "money0"),
        ("reason", "Why", None),
        ("action", "Action", None),
    ]
    start = len(in_keys) + 1
    C = {k: get_column_letter(start + i) for i, (k, *_r) in enumerate(calc)}
    rng = lambda col: f"SKU_Results!${col}${first}:${col}${last}"

    # ---------------- Location_View
    lv = wb.create_sheet("Location_View")
    lv.freeze_panes = "C3"
    l_keys = [k for k, *_ in LOC_COLUMNS]
    LL = {k: get_column_letter(i) for i, k in enumerate(l_keys, start=1)}
    lcalc = [("unit_cost", "Landed cost per unit ($)", "money2"), ("value", "Stock at cost ($)", "money0"),
             ("aged", "Units over 180 days", "num0"), ("aged_val", "Over 180 days at cost ($)", "money0"),
             ("aged_share", "Share over 180 days", "pct")]
    lstart = len(l_keys) + 1
    LC = {k: get_column_letter(lstart + i) for i, (k, *_r) in enumerate(lcalc)}
    lv.cell(row=1, column=1, value="YOUR STOCK BY LOCATION (snapshot)")
    lv.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(l_keys))
    hdr(lv.cell(row=1, column=1))
    lv.cell(row=1, column=lstart, value="CALCULATED (live formulas)")
    lv.merge_cells(start_row=1, start_column=lstart, end_row=1, end_column=lstart + len(lcalc) - 1)
    hdr(lv.cell(row=1, column=lstart), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(LOC_COLUMNS, start=1):
        hdr(lv.cell(row=2, column=i, value=h))
        lv.column_dimensions[get_column_letter(i)].width = 16
    for i, (k, h, f) in enumerate(lcalc):
        hdr(lv.cell(row=2, column=lstart + i, value=h), CALC_HEADER_FILL)
        lv.column_dimensions[LC[k]].width = 14
    lv.row_dimensions[2].height = 46
    sku_list = {k["sku"] for k in skus}
    lrows = sorted([l for l in locs if l["sku"] in sku_list], key=lambda l: (l["sku"], l["location"]))
    l_last = 2 + max(len(lrows), 1)
    lrng = lambda col: f"Location_View!${col}$3:${col}${l_last}"
    for idx, l in enumerate(lrows):
        n = 3 + idx
        for j, k in enumerate(l_keys, start=1):
            cell = lv.cell(row=n, column=j, value=l.get(k))
            cell.font = Font(name=FONT, size=10, color="0000FF")
            cell.border = BOX
            if k not in ("sku", "location"):
                cell.number_format = "#,##0"
        x = lambda k: f"{LL[k]}{n}"
        lc = lambda k: f"{LC[k]}{n}"
        f = {
            "unit_cost": f'=IFERROR(INDEX({rng(L["unit_cost"])},MATCH({x("sku")},{rng(L["sku"])},0)),0)',
            "value": f"=N({x('on_hand')})*{lc('unit_cost')}",
            "aged": f"=N({x('age_181_365')})+N({x('age_365_plus')})",
            "aged_val": f"={lc('aged')}*{lc('unit_cost')}",
            "aged_share": f'=IF(N({x("on_hand")})>0,{lc("aged")}/{x("on_hand")},0)',
        }
        for i, (k, h, fmt) in enumerate(lcalc):
            cell = lv.cell(row=n, column=lstart + i, value=f[k])
            cell.font = Font(name=FONT, size=10)
            cell.border = BOX
            cell.number_format = {"money0": "$#,##0", "money2": "$#,##0.00", "pct": "0%", "num0": "#,##0"}[fmt]
    lv.auto_filter.ref = f"A2:{LC['aged_share']}{l_last}"

    # ---------------- SKU_Results
    ws = wb.create_sheet("SKU_Results", 0)
    ws.freeze_panes = "C3"
    ws.cell(row=1, column=1, value="YOUR SKU INPUTS")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_keys))
    hdr(ws.cell(row=1, column=1))
    ws.cell(row=1, column=start, value="CALCULATED (live formulas: change Assumptions or Location_View inputs and these update)")
    ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + len(calc) - 1)
    hdr(ws.cell(row=1, column=start), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(SKU_COLUMNS, start=1):
        hdr(ws.cell(row=2, column=i, value=h))
        ws.column_dimensions[get_column_letter(i)].width = 26 if k in ("name", "notes", "supplier") else 12
    for i, (k, h, f) in enumerate(calc):
        hdr(ws.cell(row=2, column=start + i, value=h), CALC_HEADER_FILL)
        ws.column_dimensions[C[k]].width = {"reason": 55, "action": 60, "call": 14, "band": 11}.get(k, 13)
    ws.row_dimensions[2].height = 74

    def formulas(n):
        x = lambda k: f"{L[k]}{n}"
        N = lambda k: f"N({L[k]}{n})"
        c = lambda k: f"{C[k]}{n}"
        D = c("data_ok")
        lsum = lambda col: f"SUMIFS({lrng(LL[col])},{lrng(LL['sku'])},{x('sku')})"
        f = {}
        f["data_ok"] = f"=IF(AND({N('unit_cost')}>0,{N('net_price')}>0,ISNUMBER({x('units_90d')})),1,0)"
        f["on_hand"] = f"={lsum('on_hand')}"
        f["b0"] = f"={lsum('age_0_90')}"
        f["b1"] = f"={lsum('age_91_180')}"
        f["b2"] = f"={lsum('age_181_365')}"
        f["b3"] = f"={lsum('age_365_plus')}"
        f["aged_share"] = f"=IF({c('on_hand')}>0,({c('b2')}+{c('b3')})/{c('on_hand')},0)"
        f["inv"] = f"={c('on_hand')}*{N('unit_cost')}"
        f["lead"] = f"=IF({N('lead_time_weeks')}>0,{N('lead_time_weeks')},{A['default_lead']})"
        f["daily"] = f"={N('units_90d')}/90"
        f["cogs_daily"] = f"=IF({D}=1,{c('daily')}*{N('unit_cost')},0)"
        f["doi"] = f"=IF({c('daily')}>0,{c('on_hand')}/{c('daily')},IF({c('on_hand')}>0,9999,0))"
        f["target_days"] = f"=({c('lead')}+{A['buffer_weeks']})*7"
        f["position"] = f"={c('on_hand')}+{N('on_order')}"
        f["ex_tot"] = f"=IF({D}=0,0,IF({c('daily')}>0,MAX(0,{c('position')}-{c('target_days')}*{c('daily')}),{c('position')}))"
        f["excess_oo"] = f"=MIN({N('on_order')},{c('ex_tot')})"
        f["excess_oh"] = f"={c('ex_tot')}-{c('excess_oo')}"
        f["excess_val"] = f"={c('excess_oh')}*{N('unit_cost')}"
        f["po_cut_val"] = f"={c('excess_oo')}*{N('unit_cost')}"
        f["age"] = f'=IF(ISNUMBER({x("launch_date")}),DATEDIF({x("launch_date")},{A["as_of"]},"m"),"")'
        f["band"] = (f'=IF({D}=0,"Insufficient data",IF({c("on_hand")}=0,"No stock",'
                     f'IF(OR({c("daily")}=0,{c("doi")}>{A["dead_days"]}),"Dead",'
                     f'IF(OR({c("doi")}>{A["slow_days"]},{c("aged_share")}>={A["aged_max"]}),"Slow",'
                     f'IF({c("excess_oh")}>0,"Excess","Healthy")))))')
        f["carry_excess"] = f"={c('excess_val')}*{A['carry_rate']}"
        f["hold_m"] = f"=IF({c('daily')}>0,{c('excess_oh')}/{c('daily')}/30.4,{BIG})"
        f["md_m"] = f"=IF({c('daily')}>0,{c('hold_m')}/{A['markdown_lift']},{BIG})"
        f["hold_val"] = (f"={c('excess_oh')}*{N('net_price')}*(1-{A['var_cost_pct']})"
                         f"-{c('excess_val')}*{A['carry_rate']}*{c('hold_m')}/12/2")
        f["md_val"] = (f"={c('excess_oh')}*{N('net_price')}*(1-{A['markdown_pct']})*(1-{A['var_cost_pct']})"
                       f"-{c('excess_val')}*{A['carry_rate']}*{c('md_m')}/12/2")
        f["liq_val"] = f"={c('excess_val')}*{A['liq_pct']}"
        young = f"AND(ISNUMBER({c('age')}),N({c('age')})<{A['min_age_months']})"
        PR = f'UPPER(TRIM({x("protect")}))="Y"'
        H_OK = f"{c('hold_m')}<={A['max_hold_months']}"
        M_OK = f"{c('md_m')}<={A['max_hold_months']}"
        best = (f'IF(AND({H_OK},{c("hold_val")}>=IF({M_OK},{c("md_val")},-1E+9),{c("hold_val")}>={c("liq_val")}),"Hold",'
                f'IF(AND({M_OK},{c("md_val")}>={c("liq_val")}),"Mark down","Liquidate"))')
        f["call"] = (f'=IF({D}=0,"",IF({young},"Too new",'
                     f'IF({c("on_hand")}=0,IF({c("excess_oo")}>0,"Cut PO","No stock"),'
                     f'IF({c("excess_oh")}=0,IF({c("excess_oo")}>0,"Cut PO","No action"),'
                     f'IF({PR},"Hold (protected)",{best})))))')
        V = c("call")
        f["cash_rec"] = (f'=IF({V}="Hold",{c("hold_val")},IF({V}="Mark down",{c("md_val")},'
                         f'IF({V}="Liquidate",{c("liq_val")},0)))')
        f["mtc"] = f'=IF({V}="Hold",{c("hold_m")},IF({V}="Mark down",{c("md_m")},IF({V}="Liquidate",0,"")))'
        f["carry_avoided"] = f'=IF(OR({V}="Mark down",{V}="Liquidate"),{c("carry_excess")},0)'
        mo = lambda col: f'TEXT({c(col)},"0")'
        ph = lambda col: (f'IF({c(col)}<0.5,"in under a month",IF(ROUND({c(col)},0)=1,"in about a month",'
                          f'"in about "&TEXT({c(col)},"0")&" months"))')
        f["reason"] = (
            f'=IF({D}=0,"Missing landed cost, net price or 90-day units",'
            f'IF({V}="Too new","Launched under "&{A["min_age_months"]}&" months ago: too early to judge",'
            f'IF({V}="No stock","Nothing on hand or on order",'
            f'IF({V}="No action","Stock within target cover (lead time + buffer)",'
            f'IF({V}="Cut PO","Stock on hand is fine, but open POs take cover above target",'
            f'IF({V}="Hold (protected)","Protected: held on purpose",'
            f'IF({V}="Hold","Excess sells through at full price "&{ph("hold_m")}&"; holding is worth more than discounting or liquidating",'
            f'IF({V}="Mark down","At today\'s rate the excess takes "&{mo("hold_m")}&" months to sell; a "&TEXT({A["markdown_pct"]},"0%")'
            f'&" markdown clears it "&{ph("md_m")}&" and returns more than liquidating",'
            f'IF({c("daily")}=0,"No sales in 90 days: nothing to mark down into",'
            f'"Even marked down it takes about "&{mo("md_m")}&" months to clear; liquidating returns cash now")))))))))'
        )
        oo_txt = (f'IF(AND({c("excess_oo")}>0,{V}<>"Cut PO",{V}<>"Too new",{V}<>"No stock"),'
                  f'"; also reduce open POs by ~"&TEXT({c("excess_oo")},"#,##0")&" units ("&TEXT({c("po_cut_val")},"$#,##0")&")","")')
        f["action"] = (
            f'=IF({D}=0,"",IF({V}="Too new","Watch: build history",'
            f'IF({V}="No stock","",'
            f'IF({V}="No action","No change",'
            f'IF({V}="Cut PO","Reduce open POs by ~"&TEXT({c("excess_oo")},"#,##0")&" units ("&TEXT({c("po_cut_val")},"$#,##0")&" at cost)",'
            f'IF({V}="Hold (protected)","Hold as planned; review after the season",'
            f'IF({V}="Hold","Pause reorders until cover is back to target (excess sells "&{ph("hold_m")}&")",'
            f'IF({V}="Mark down","Mark down ~"&TEXT({c("excess_oh")},"#,##0")&" units by "&TEXT({A["markdown_pct"]},"0%")&"; stop reorders",'
            f'"Get liquidation quotes for ~"&TEXT({c("excess_oh")},"#,##0")&" units ("&TEXT({c("excess_val")},"$#,##0")&" at cost); stop reorders"))))))))'
            f'&IF({D}=0,"",{oo_txt})'
        )
        return f

    fmt_map = {"money0": "$#,##0;($#,##0)", "pct": "0%", "num0": "#,##0", "num1": "#,##0.0", None: "General"}
    for idx, i in enumerate(order):
        n = 3 + idx
        rec = skus[i]
        for j, k in enumerate(in_keys, start=1):
            val = rec.get(k)
            if k == "launch_date":
                val = _date(val)
            if k == "supplier" and not val:
                val = None
            cell = ws.cell(row=n, column=j, value=val)
            cell.font = Font(name=FONT, size=10, color="0000FF")
            cell.border = BOX
            cell.number_format = {"unit_cost": "$#,##0.00", "net_price": "$#,##0.00", "units_90d": "#,##0",
                                  "units_12m": "#,##0", "on_order": "#,##0", "lead_time_weeks": "#,##0",
                                  "launch_date": "yyyy-mm-dd"}.get(k, "General")
        fs = formulas(n)
        for ci, (k, h, fmt) in enumerate(calc):
            cell = ws.cell(row=n, column=start + ci, value=fs[k])
            cell.font = Font(name=FONT, size=10, bold=(k == "call"))
            cell.border = BOX
            cell.number_format = fmt_map[fmt]
            if k in ("reason", "action"):
                cell.alignment = Alignment(wrap_text=True, vertical="center")
    for v, color in CALL_FILL.items():
        ws.conditional_formatting.add(f"{C['call']}3:{C['call']}{last}",
                                      FormulaRule(formula=[f'{C["call"]}3="{v}"'], fill=PatternFill("solid", fgColor=color)))
    for v, color in BAND_FILL.items():
        ws.conditional_formatting.add(f"{C['band']}3:{C['band']}{last}",
                                      FormulaRule(formula=[f'{C["band"]}3="{v}"'], fill=PatternFill("solid", fgColor=color)))
    ws.auto_filter.ref = f"A2:{C['action']}{last}"

    # ---------------- Summary
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Cash locked in inventory"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = f"{brand}  ·  stock as of {as_of:%b %d, %Y}; sales rate from the last 90 days"
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = ("A screen to decide where to look harder, not an instruction to discount or liquidate. Cash figures are "
                "estimates from your assumptions. Read the caveats on the Notes tab.")
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    R = lambda k: rng(C[k])
    kpis = [
        ("Inventory at cost", f"=SUM({R('inv')})", "$#,##0"),
        ("Units on hand", f"=SUM({R('on_hand')})", "#,##0"),
        ("Days of inventory (stock at cost / cost of units sold per day)", f'=IFERROR(SUM({R("inv")})/SUM({R("cogs_daily")}),"")', "#,##0"),
        ("Excess stock on hand at cost (above lead time + buffer)", f"=SUM({R('excess_val')})", "$#,##0"),
        ("Excess on open POs at cost (could be reduced or cancelled)", f"=SUM({R('po_cut_val')})", "$#,##0"),
        ("Carrying cost of the excess on hand, per year", f"=SUM({R('carry_excess')})", "$#,##0"),
        ("Cash back from Mark down + Liquidate calls (within months)",
         f'=SUMIF({R("call")},"Mark down",{R("cash_rec")})+SUMIF({R("call")},"Liquidate",{R("cash_rec")})', "$#,##0"),
        ("Carrying cost avoided by those calls, per year", f"=SUM({R('carry_avoided')})", "$#,##0"),
    ]
    for j, h in enumerate(["Headline", "Value"], start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    for i, (lab, fm, nf) in enumerate(kpis, start=6):
        a_ = sm.cell(row=i, column=1, value=lab)
        a_.font = Font(name=FONT, size=10)
        a_.border = BOX
        v = sm.cell(row=i, column=2, value=fm)
        v.font = Font(name=FONT, size=10, bold=True)
        v.number_format = nf
        v.border = BOX

    r0 = 6 + len(kpis) + 1
    sm.cell(row=r0, column=1, value="Where the cash sits, by stock band").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    heads = ["Band", "SKUs", "Inventory at cost ($)", "Share of inventory", "Excess on hand at cost ($)",
             "Carrying cost of excess / yr ($)", "Excess on order at cost ($)"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=r0 + 1, column=j, value=h))
    bt = r0 + 2 + len(BANDS)
    for i, b in enumerate(BANDS, start=r0 + 2):
        sm.cell(row=i, column=1, value=b).fill = PatternFill("solid", fgColor=BAND_FILL[b])
        sm.cell(row=i, column=2, value=f'=COUNTIF({R("band")},A{i})')
        sm.cell(row=i, column=3, value=f'=SUMIF({R("band")},A{i},{R("inv")})')
        sm.cell(row=i, column=4, value=f"=IFERROR(C{i}/$C${bt},0)")
        sm.cell(row=i, column=5, value=f'=SUMIF({R("band")},A{i},{R("excess_val")})')
        sm.cell(row=i, column=6, value=f'=SUMIF({R("band")},A{i},{R("carry_excess")})')
        sm.cell(row=i, column=7, value=f'=SUMIF({R("band")},A{i},{R("po_cut_val")})')
    sm.cell(row=bt, column=1, value="Total")
    for col in range(2, 8):
        Lc = get_column_letter(col)
        sm.cell(row=bt, column=col, value=f"=SUM({Lc}{r0 + 2}:{Lc}{bt - 1})")
    for rr in range(r0 + 2, bt + 1):
        for col in range(1, 8):
            cell = sm.cell(row=rr, column=col)
            cell.font = Font(name=FONT, size=10, bold=(rr == bt or col == 1))
            cell.border = BOX
            if col > 1:
                cell.number_format = {2: "#,##0", 4: "0%"}.get(col, "$#,##0")

    r1 = bt + 2
    sm.cell(row=r1, column=1, value="What to do with the excess, by call").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    heads = ["Call", "SKUs", "Excess units on hand", "Excess at cost ($)", "Cash back ($)", "Carrying cost avoided / yr ($)",
             "Excess on order at cost ($)"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=r1 + 1, column=j, value=h))
    calls = [c for c in CALLS if c]
    ct = r1 + 2 + len(calls)
    for i, cl in enumerate(calls, start=r1 + 2):
        sm.cell(row=i, column=1, value=cl).fill = PatternFill("solid", fgColor=CALL_FILL.get(cl, "FFFFFF"))
        sm.cell(row=i, column=2, value=f'=COUNTIF({R("call")},A{i})')
        sm.cell(row=i, column=3, value=f'=SUMIF({R("call")},A{i},{R("excess_oh")})')
        sm.cell(row=i, column=4, value=f'=SUMIF({R("call")},A{i},{R("excess_val")})')
        sm.cell(row=i, column=5, value=f'=SUMIF({R("call")},A{i},{R("cash_rec")})')
        sm.cell(row=i, column=6, value=f'=SUMIF({R("call")},A{i},{R("carry_avoided")})')
        sm.cell(row=i, column=7, value=f'=SUMIF({R("call")},A{i},{R("po_cut_val")})')
    sm.cell(row=ct, column=1, value="Total")
    for col in range(2, 8):
        Lc = get_column_letter(col)
        sm.cell(row=ct, column=col, value=f"=SUM({Lc}{r1 + 2}:{Lc}{ct - 1})")
    for rr in range(r1 + 2, ct + 1):
        for col in range(1, 8):
            cell = sm.cell(row=rr, column=col)
            cell.font = Font(name=FONT, size=10, bold=(rr == ct or col == 1))
            cell.border = BOX
            if col > 1:
                cell.number_format = {2: "#,##0", 3: "#,##0"}.get(col, "$#,##0")

    r2 = ct + 2
    sm.cell(row=r2, column=1, value="Where the stock sits, by location").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    heads = ["Location", "Units on hand", "Stock at cost ($)", "Over 180 days at cost ($)", "Share over 180 days"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=r2 + 1, column=j, value=h))
    loc_names = sorted({l["location"] for l in lrows})
    for i, ln in enumerate(loc_names, start=r2 + 2):
        sm.cell(row=i, column=1, value=ln)
        sm.cell(row=i, column=2, value=f'=SUMIF({lrng(LL["location"])},A{i},{lrng(LL["on_hand"])})')
        sm.cell(row=i, column=3, value=f'=SUMIF({lrng(LL["location"])},A{i},{lrng(LC["value"])})')
        sm.cell(row=i, column=4, value=f'=SUMIF({lrng(LL["location"])},A{i},{lrng(LC["aged_val"])})')
        sm.cell(row=i, column=5, value=f"=IFERROR(D{i}/C{i},0)")
        for col in range(1, 6):
            cell = sm.cell(row=i, column=col)
            cell.font = Font(name=FONT, size=10, bold=(col == 1))
            cell.border = BOX
            if col > 1:
                cell.number_format = {2: "#,##0", 5: "0%"}.get(col, "$#,##0")

    g0 = r2 + 3 + len(loc_names)
    sm.cell(row=g0, column=1, value="How to read this").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    guide = [
        "Target cover = supplier lead time + safety buffer. Stock above it is excess: on hand first, open POs second.",
        "Bands: Dead = no sales in 90 days or more than the dead-stock days of inventory; Slow = above the slow-stock days, "
        "or too much stock over 180 days old; Excess = above target cover but selling; Healthy = within target.",
        "Call, for the excess on hand only: Hold (sells at full price within the time you're willing to wait), Mark down "
        "(sells within that time at your usual discount), Liquidate (neither, or no sales at all). The option returning "
        "the most cash, net of selling and carrying cost, wins among those that are possible in time.",
        "Cut PO: stock on hand is fine but open POs push cover above target. Reducing them is the cheapest cash there is.",
        "Cash figures are estimates from your assumptions (selling costs, markdown depth, liquidation recovery). Check the "
        "blue cells on the Assumptions tab.",
    ]
    for i, t in enumerate(guide, start=g0 + 1):
        c_ = sm.cell(row=i, column=1, value="•  " + t)
        c_.font = Font(name=FONT, size=10)
    sm.column_dimensions["A"].width = 62
    for col in "BCDEFG":
        sm.column_dimensions[col].width = 16
    for rr in (r0 + 1, r1 + 1, r2 + 1):
        sm.row_dimensions[rr].height = 46

    # ---------------- Brand_Profile
    sp = wb.create_sheet("Brand_Profile")
    sp.sheet_view.showGridLines = False
    for j, h in enumerate(["Question", "Your answer"], start=1):
        hdr(sp.cell(row=1, column=j, value=h))
    for i, (key, q, opts, d) in enumerate(PROFILE_QUESTIONS, start=2):
        sp.cell(row=i, column=1, value=q).font = Font(name=FONT, size=10)
        sp.cell(row=i, column=1).alignment = Alignment(wrap_text=True)
        c_ = sp.cell(row=i, column=2, value=profile.get(key, d))
        c_.font = Font(name=FONT, size=10, color="0000FF")
        c_.alignment = Alignment(wrap_text=True)
        if key in ("cost_of_capital", "liquidation_pct") and isinstance(c_.value, (int, float)):
            c_.number_format = "0.0%"
        if key in profile.get("_defaulted", []):
            sp.cell(row=i, column=3, value="(not answered; default used)").font = Font(name=FONT, size=9, italic=True, color="C00000")
    sp.column_dimensions["A"].width = 90
    sp.column_dimensions["B"].width = 40
    sp.column_dimensions["C"].width = 30

    # ---------------- Notes
    nt = wb.create_sheet("Notes")
    nt.sheet_view.showGridLines = False
    r = 1
    for title, items in NOTES_SECTIONS:
        nt.cell(row=r, column=1, value=title).font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
        r += 1
        for t in items:
            c_ = nt.cell(row=r, column=1, value="•  " + t)
            c_.font = Font(name=FONT, size=10)
            c_.alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
        r += 1
    nt.column_dimensions["A"].width = 140

    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# --------------------------------------------------------------------------- shared text
HOW_BUILT = [
    "Sales rate = units sold in the last 90 days / 90. Days of inventory = units on hand / sales rate.",
    "Target cover = (supplier lead time + safety buffer) in days. Excess = on hand + on order - target cover x sales rate. "
    "Open POs absorb the excess first, because cutting an order is cheaper than clearing stock.",
    "Cash back if you hold = excess units x net price x (1 - selling costs %) - carrying cost while it sells "
    "(stock at cost x carrying rate x months to sell / 12, halved because the pile shrinks as it sells).",
    "Cash back if you mark down = the same at the discounted price and the faster sales rate. Cash back if you liquidate = "
    "excess at cost x your liquidation recovery %.",
    "Lead time is per SKU from SKU_Master; where blank, your typical lead time from the Brand_Profile is used.",
]
CAVEATS = [
    "This is a screen to decide where to look harder, not an instruction to discount or liquidate. Check each call with "
    "whoever owns the product and the channel.",
    "The sales rate is the last 90 days. A stockout, a promotion or a season in that window makes a SKU look slower or "
    "faster than it really is. Seasonal stock you are deliberately holding should be marked Protect.",
    "Markdown results depend on two guesses: how deep a discount moves the stock and how much faster it sells. Test on a "
    "few SKUs before marking down the whole list.",
    "Liquidation recovery is your estimate. Real offers vary by category, condition and lot size, and a liquidator may "
    "not take everything.",
    "Discounting can pull sales from full-price SKUs and train customers to wait for sales. That is not modelled.",
    "Amazon storage and aged-inventory fees are inside your holding % only if you included them. If they are high for "
    "some SKUs, those SKUs cost more to hold than shown.",
]
NOT_INCLUDED = [
    "Finding liquidation buyers or negotiating their offers",
    "Accounting write-downs, write-offs or inventory reserve entries (talk to your accountant)",
    "Financing options such as inventory loans, supplier finance or early-pay programs",
    "A demand forecast: the screen uses the last 90 days as the sales rate, not a forecast",
    "Supplier payment terms, deposits and the cash conversion cycle (covered by the Supplier Terms & Cash Cycle skill)",
]
OPEN_QUESTIONS = [
    "Who would actually buy the liquidation lots, at what price, and for which SKUs is a bundle or outlet channel better?",
    "How should the excess and dead stock be written down or reserved in your books? (A question for your accountant.)",
    "Would inventory financing or supplier finance free cash more cheaply than clearing stock, and at what cost?",
    "What will demand look like next quarter? Is the last 90 days the right sales rate for seasonal or launching SKUs?",
    "What buying policy and open-to-buy would stop excess building up again?",
    "Which supplier terms are worth renegotiating (deposit size, when the balance is due), and what could you offer in return?",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this skill does not include", NOT_INCLUDED),
    ("Questions a deeper analysis would answer", OPEN_QUESTIONS),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, skus, results, loc_res, a, profile, params, brand, as_of):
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

    def table(headers, data, widths=None):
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
                run = cells[i].paragraphs[0].add_run(str(v))
                run.font.size = Pt(9)
        if widths:
            t.autofit = False
            for row in t.rows:
                for i, w in enumerate(widths):
                    row.cells[i].width = Inches(w)
        doc.add_paragraph()

    def bullets(items):
        for t in items:
            doc.add_paragraph(t, style="List Bullet")

    pmap = {k: v for k, _, v, _, _ in params}
    T = brand_totals(results, pmap)
    lab = lambda x: f"{x['sku']}\n{x['name'][:30]}"
    g = {c: [x for x in results if x["call"] == c] for c in CALLS}

    t = doc.add_paragraph()
    run = t.add_run("Cash locked in inventory")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  stock as of {as_of:%B %d, %Y}; sales rate from the last 90 days")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    inv = T["inv"] or 1.0
    lines = [f"{money(T['inv'])} is tied up in {T['units']:,.0f} units of stock at cost"
             + (f", about {T['doi']:,.0f} days of sales at the current rate." if T["doi"] else ".")]
    lines.append(f"{money(T['excess_oh_val'])} of it ({T['excess_oh_val'] / inv:.0%}) is above target cover (lead time + "
                 f"{a['buffer_weeks']:.0f} weeks), costing about {money(T['carry_excess'])} a year to hold. A further "
                 f"{money(T['excess_oo_val'])} of excess sits on open POs that could still be reduced.")
    held = sum(x.get("excess_val", 0) for x in results if x["call"] in ("Hold (protected)", "Too new"))
    if held > 0:
        lines.append(f"Of that excess, {money(held)} is in protected or too-new SKUs and is left alone.")
    md, lq = g["Mark down"], g["Liquidate"]
    if md or lq:
        lines.append(f"Marking down {len(md)} SKU(s) and liquidating {len(lq)} would bring back about {money(T['cash_now'])} "
                     f"within {pmap['max_hold_months']:.0f} months and avoid {money(T['carry_avoided'])} a year of carrying "
                     f"cost. The rest of the unprotected excess sells at full price within that time, so holding it is worth more.")
    for l in lines:
        doc.add_paragraph(l)

    # 2 bands
    doc.add_heading("2. Where the cash sits", level=1)
    rows = []
    for b in BANDS:
        xs = [x for x in results if x["band"] == b]
        if not xs:
            continue
        iv = sum(x.get("inv", 0) for x in xs)
        rows.append([b, len(xs), money(iv), f"{iv / inv:.0%}", money(sum(x.get("excess_val", 0) for x in xs)),
                     money(sum(x.get("carry_excess", 0) for x in xs))])
    table(["Band", "SKUs", "Stock at cost", "Share", "Excess at cost", "Carrying cost of excess / yr"], rows,
          [1.2, 0.6, 1.2, 0.7, 1.3, 1.6])
    locs = sorted({l["location"] for l in loc_res})
    lrows = []
    for ln in locs:
        xs = [l for l in loc_res if l["location"] == ln]
        v = sum(l["value"] for l in xs)
        av = sum(l["aged_val"] for l in xs)
        lrows.append([ln, f"{sum(l['on_hand'] for l in xs):,.0f}", money(v), money(av), pct(av / v if v else 0)])
    if lrows:
        doc.add_paragraph("By location:")
        table(["Location", "Units", "Stock at cost", "Over 180 days at cost", "Share over 180 days"], lrows,
              [1.6, 0.9, 1.3, 1.6, 1.3])

    # 3 calls
    doc.add_heading("3. Liquidate: no realistic full-price or markdown path", level=1)
    if lq:
        table(["SKU", "Days of stock", "Excess units", "At cost", "Cash back", "Why"],
              [[lab(x), days(x["doi"]), f"{x['excess_oh']:,.0f}", money(x["excess_val"]), money(x["cash_rec"]), x["reason"]]
               for x in lq], [1.5, 0.7, 0.7, 0.8, 0.8, 2.6])
    else:
        doc.add_paragraph("None on these assumptions.")
    doc.add_heading("4. Mark down: sells in time only at a discount", level=1)
    if md:
        table(["SKU", "Days of stock", "Excess units", "At cost", "Cash back", "Months to clear"],
              [[lab(x), days(x["doi"]), f"{x['excess_oh']:,.0f}", money(x["excess_val"]), money(x["cash_rec"]),
                f"{x['md_m']:.0f}"] for x in md], [1.8, 0.9, 0.9, 1.0, 1.0, 1.0])
    else:
        doc.add_paragraph("None on these assumptions.")
    doc.add_heading("5. Hold, pause reorders, and cut open POs", level=1)
    hold = g["Hold"] + g["Hold (protected)"]
    if hold:
        table(["SKU", "Call", "Days of stock", "Excess at cost", "Months to sell", "Action"],
              [[lab(x), x["call"], days(x["doi"]), money(x["excess_val"]), f"{x['hold_m']:.0f}", x["action"]] for x in hold],
              [1.5, 0.9, 0.7, 0.9, 0.7, 2.4])
    pos = [x for x in results if x.get("excess_oo", 0) > 0]
    if pos:
        doc.add_paragraph(f"Open POs above target cover: {money(T['excess_oo_val'])} at cost across {len(pos)} SKU(s): "
                          + ", ".join(f"{x['sku']} ~{x['excess_oo']:,.0f} units ({money(x['po_cut_val'])})" for x in pos) + ".")
    if g["Too new"]:
        doc.add_paragraph("Too new to judge: " + ", ".join(x["sku"] for x in g["Too new"]) + ".")

    # 6 profile
    doc.add_heading("6. How your answers shaped the screen", level=1)
    items = [
        f"Top goal '{profile.get('goal', 'Balance cash and margin')}': excess is only held if it sells at full price within "
        f"{pmap['max_hold_months']:.0f} months.",
        f"Stock costs {pmap['carry_rate']:.0%} of its value a year to hold (cost of money plus holding).",
        f"Markdown {pmap['markdown_pct']:.0%} assumed to sell {a['markdown_lift']:.1f}x faster; liquidation returns "
        f"{pmap['liq_pct']:.0%} of landed cost; selling costs take {a['var_cost_pct']:.0%} of the net price.",
        f"Target cover = supplier lead time + {a['buffer_weeks']:.0f} weeks; SKUs with no lead time use your typical "
        f"{pmap['default_lead']:.0f} weeks.",
        f"{sum(1 for x in results if x.get('protect'))} SKU(s) marked Protect were never marked down or liquidated.",
    ]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    doc.add_heading("7. How the numbers are built", level=1)
    bullets(HOW_BUILT)
    doc.add_heading("8. Caveats", level=1)
    bullets(CAVEATS)
    doc.add_heading("9. What this skill does not include", level=1)
    doc.add_paragraph("These are outside this screen. The questions a deeper analysis would answer:")
    bullets(OPEN_QUESTIONS)
    doc.save(path)


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("out_dir", nargs="?")
    ap.add_argument("--profile", help="JSON file with profile answers (overrides the Brand_Profile tab)")
    ap.add_argument("--brand", default="Your brand")
    ap.add_argument("--as-of", help="Date of the stock snapshot, YYYY-MM-DD (default today)")
    ap.add_argument("--check-only", action="store_true")
    args = ap.parse_args()

    skus, locs, assumptions, profile, missing_cols = read_input(args.input)
    warnings = data_checks(skus, locs, missing_cols)
    if args.check_only:
        print(json.dumps({"skus": len(skus), "location_rows": len(locs),
                          "locations": sorted({l["location"] for l in locs}), "warnings": warnings}, indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not skus:
        print(json.dumps({"error": "No SKU rows found on SKU_Master (rows starting with EXAMPLE are skipped)."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()

    results, loc_res = compute(skus, locs, assumptions, p, as_of)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Cash_locked_results.xlsx")
    memo = os.path.join(args.out_dir, "Cash_locked_memo.docx")
    write_workbook(xlsx, skus, locs, results, assumptions, profile, params, args.brand, as_of)
    write_memo(memo, skus, results, loc_res, assumptions, profile, params, args.brand, as_of)

    T = brand_totals(results, p)
    r4 = lambda v: round(v, 4) if isinstance(v, float) else v
    summary = {"workbook": xlsx, "memo": memo, "skus": len(skus), "warnings": warnings,
               "defaulted_answers": profile["_defaulted"], "parameters": {k: r4(v) for k, v in p.items()},
               "totals": {k: (round(v) if isinstance(v, float) else v) for k, v in T.items()}, "by_call": {}}
    for cl in [c for c in CALLS if c]:
        xs = [x for x in results if x["call"] == cl]
        if not xs:
            continue
        summary["by_call"][cl] = {
            "count": len(xs),
            "excess_at_cost": round(sum(x.get("excess_val", 0) for x in xs)),
            "cash_back": round(sum(x.get("cash_rec", 0) for x in xs)),
            "skus": [{"sku": x["sku"], "band": x["band"], "days_of_inventory": round(x["doi"]) if x.get("doi") is not None else None,
                      "excess_units": round(x.get("excess_oh", 0)), "excess_on_order": round(x.get("excess_oo", 0)),
                      "cash_back": round(x.get("cash_rec", 0)),
                      "reason": x["reason"], "action": x["action"]} for x in xs],
        }
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
