"""Delivery Cost per Order.

Reads the filled input template (one row per package), applies the brand's profile answers, and writes:
  1. <out_dir>/Delivery_cost_per_order_results.xlsx  live, formula-driven workbook
  2. <out_dir>/Delivery_cost_per_order_memo.docx     short memo: bottom line, tables, caveats, what it doesn't cover
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"promise": "3 business days", "priority": "Usually (80% of ground packages on time)",
     "cust_choice": "Yes, and the export marks those orders", "divisor": 139}
"""
import argparse
import datetime as dt
import json
import math
import os
import sys
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (PREMIUM_TIERS, PROFILE_QUESTIONS, SERVICE_MAP_DEFAULTS, SHIP_COLUMNS, TEMPLATE_ASSUMPTIONS,
                    TIERS, classify_service, derive_parameters, fallback_zone, parse_zone, weight_band)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0", "date": "yyyy-mm-dd", "x2": "0.00"}
MIN_SLOPE_N = 10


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


def _opt(v):
    return float(v) if _isnum(v) else None


def _date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str) and v.strip():
        for f in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%m/%d/%y"):
            try:
                return dt.datetime.strptime(v.strip(), f).date()
            except ValueError:
                pass
    return None


def networkdays(d0, d1):
    """Weekdays from d0 to d1 inclusive, same as Excel NETWORKDAYS without holidays."""
    n, d = 0, d0
    while d <= d1:
        if d.weekday() < 5:
            n += 1
        d += dt.timedelta(days=1)
    return n


def money(v, d=0):
    return f"${v:,.{d}f}" if v >= 0 else f"-${-v:,.{d}f}"


def pct(v, d=0):
    return f"{v:.{d}%}" if isinstance(v, (int, float)) else "-"


# --------------------------------------------------------------------------- reading
def _read_table(ws, columns, skip_prefix="EXAMPLE"):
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
        oid = str(rec.get("order_id") or "").strip()
        if not oid or oid.upper().startswith(skip_prefix):
            continue
        rec["order_id"] = oid
        rows.append(rec)
    return rows, set(col_map.values())


def read_input(path):
    wb = load_workbook(path, data_only=True)
    rows, cols = _read_table(wb["Shipments"], SHIP_COLUMNS)
    smap = {}
    if "Service_Map" in wb.sheetnames:
        for r in wb["Service_Map"].iter_rows(min_row=2, max_col=2, values_only=True):
            if r[0] and r[1]:
                smap[str(r[0]).strip()] = str(r[1]).strip()
    else:
        smap = dict(SERVICE_MAP_DEFAULTS)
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
    missing_cols = [h for k, h, req, _ in SHIP_COLUMNS if req and k not in cols]
    return rows, cols, smap, assumptions, profile, missing_cols


def clean_rows(raw):
    """Normalise types. Rows with no ship date or no cost can't be used and are dropped (and reported)."""
    out, dropped = [], []
    for r in raw:
        x = dict(r)
        for k in ("origin", "carrier", "service", "channel", "sku", "box", "dest_zip"):
            v = x.get(k)
            x[k] = str(v).strip() if v not in (None, "") else None
        if x.get("dest_zip") and x["dest_zip"].endswith(".0"):
            x["dest_zip"] = x["dest_zip"][:-2]
        x["ship_date"] = _date(x.get("ship_date"))
        x["delivery_date"] = _date(x.get("delivery_date"))
        x["zone_raw"] = x.get("zone")
        x["zone"] = parse_zone(x.get("zone"))
        for k in ("units", "actual_wt", "billed_wt", "length", "width", "height", "cost"):
            x[k] = _opt(x.get(k))
        ce = str(x.get("cust_expedited") or "").strip().upper()
        x["cust_expedited"] = "Y" if ce in ("Y", "YES", "TRUE", "1") else None
        x["origin"] = x["origin"] or "(not recorded)"
        x["carrier"] = x["carrier"] or "(not recorded)"
        x["service"] = x["service"] or "(not recorded)"
        if x["ship_date"] is None or x["cost"] is None:
            dropped.append(x)
            continue
        out.append(x)
    return out, dropped


def data_checks(raw, rows, dropped, smap, missing_cols):
    w = []
    if missing_cols:
        w.append("Required columns not found (check header names): " + ", ".join(missing_cols))
    if dropped:
        w.append(f"{len(dropped)} row(s) have no ship date or no cost and are left out: "
                 + ", ".join(sorted({d['order_id'] for d in dropped})[:10]) + (" ..." if len(dropped) > 10 else ""))
    if not rows:
        return w
    d0, d1 = min(r["ship_date"] for r in rows), max(r["ship_date"] for r in rows)
    days = (d1 - d0).days + 1
    if days < 28:
        w.append(f"Only {days} days of shipments ({d0} to {d1}). Per-year figures are rough; 4+ weeks is better, a full quarter best.")
    nz = [r for r in rows if r["zone"] is None]
    if nz:
        w.append(f"{len(nz)} package(s) have no usable zone (e.g. {nz[0]['zone_raw']!r}). They count in totals but not in the "
                 "zone tables or the premium-service check.")
    nd = sum(1 for r in rows if r["delivery_date"] is None)
    if nd == len(rows):
        w.append("No delivery dates. Whether ground meets your promise on each lane (for the premium-service check) "
                 "falls back to the rule of thumb on the Assumptions tab.")
    elif nd / len(rows) > 0.2:
        w.append(f"{nd} package(s) ({nd / len(rows):.0%}) have no delivery date. The ground-in-time test uses only packages that have one.")
    bad = [r for r in rows if r["delivery_date"] and r["delivery_date"] < r["ship_date"]]
    if bad:
        w.append(f"{len(bad)} package(s) have a delivery date before the ship date; treated as unknown.")
    svc = sorted({r["service"] for r in rows})
    other = [s for s in svc if classify_service(s, smap) == "Other"]
    if other:
        w.append("Service names not recognised, rated 'Other' (set their tier on the Service_Map tab): " + ", ".join(other))
    na = [r for r in rows if not r["actual_wt"] or r["actual_wt"] <= 0]
    if na:
        w.append(f"{len(na)} package(s) have no actual weight: dim-weight excess can't be measured for them.")
    has_dims = any(all(r[k] for k in ("length", "width", "height")) for r in rows)
    has_billed = any(r["billed_wt"] for r in rows)
    if not has_dims and not has_billed:
        w.append("No dimensions and no billed weight: dim-weight leaks can't be found. Add either one.")
    low = [r for r in rows if r["billed_wt"] and r["actual_wt"] and r["billed_wt"] < math.ceil(r["actual_wt"]) - 0.01]
    if low:
        w.append(f"{len(low)} package(s) have billed weight below actual weight rounded up. Check units (ounces or kg?).")
    heavy = [r for r in rows if (r["actual_wt"] or 0) > 150]
    if heavy:
        w.append(f"{len(heavy)} package(s) weigh over 150 lb: that is freight, not parcel. Consider removing them.")
    zc = [r for r in rows if r["cost"] <= 0]
    if zc:
        w.append(f"{len(zc)} package(s) have zero or negative cost (voided labels or credits?).")
    seen, dups = set(), 0
    for r in rows:
        key = (r["order_id"], r["ship_date"], r["service"], r["cost"], r["actual_wt"], r.get("sku"))
        if key in seen:
            dups += 1
        seen.add(key)
    if dups:
        w.append(f"{dups} row(s) look like exact duplicates (same order, date, service, cost and weight). "
                 "If two exports overlap, remove one copy.")
    if not any(r["cust_expedited"] for r in rows):
        w.append("No package is marked as customer-chosen faster shipping. If customers can pay for speed, mark those "
                 "packages Y or premium overspend will be overstated.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def _ols_slope(pts):
    n = len(pts)
    if n < MIN_SLOPE_N:
        return None
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    mx, my = sum(xs) / n, sum(ys) / n
    sxx = sum((x - mx) ** 2 for x in xs)
    if sxx <= 0 or len(set(xs)) < 2:
        return None
    s = sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / sxx
    return s if s > 0 else None


def compute(rows, smap, a, p):
    promise = p["promise_days"]
    div, div_usps = p["div_eff"], a["dim_divisor_usps"]
    fzp = fallback_zone(promise, a)
    thr, min_n = p["reach_eff"], a["min_measured"]

    for x in rows:
        x["tier"] = classify_service(x["service"], smap)
        x["ceil_act"] = math.ceil(x["actual_wt"] - 1e-9) if x["actual_wt"] and x["actual_wt"] > 0 else None
        dims = [x["length"], x["width"], x["height"]]
        x["vol"] = dims[0] * dims[1] * dims[2] if all(d and d > 0 for d in dims) else None
        if x["vol"] is None:
            x["dim_wt"] = 0
        elif "USPS" in (x["carrier"] or "").upper():
            x["dim_wt"] = math.ceil(x["vol"] / div_usps - 1e-9) if x["vol"] > 1728 else 0
        else:
            x["dim_wt"] = math.ceil(x["vol"] / div - 1e-9)
        x["billed_used"] = x["billed_wt"] if (x["billed_wt"] or 0) > 0 else max(x["ceil_act"] or 0, x["dim_wt"])
        x["excess"] = max(0, x["billed_used"] - x["ceil_act"]) if x["ceil_act"] is not None else 0
        x["band"] = weight_band(x["billed_used"])
        x["units_used"] = x["units"] if (x["units"] or 0) > 0 else 1
        d0, d1 = x["ship_date"], x["delivery_date"]
        x["transit"] = networkdays(d0, d1) - 1 if (d1 and d1 >= d0) else None
        x["inp"] = (1 if x["transit"] <= promise else 0) if x["transit"] is not None else None
        x["premium"] = 1 if x["tier"] in PREMIUM_TIERS else 0
        x["zone_lbl"] = f"Zone {x['zone']}" if x["zone"] is not None else "(no zone)"
        x["box_key"] = x["box"] or "(not recorded)"
        x["sku_key"] = x["sku"] or "(not recorded)"

    # cost per extra billed lb, by carrier + tier (static estimate the brand can overwrite)
    groups = defaultdict(list)
    for x in rows:
        groups[(x["carrier"], x["tier"])].append((x["billed_used"], x["cost"]))
    by_tier = defaultdict(list)
    for (c, t), pts in groups.items():
        by_tier[t].extend(pts)
    all_pts = [pt for pts in groups.values() for pt in pts]
    overall = _ols_slope(all_pts)
    rates = {}
    for (c, t), pts in sorted(groups.items()):
        s = _ols_slope(pts)
        if s is not None:
            rates[(c, t)] = (s, len(pts), f"Estimated from your {len(pts):,} {c} {t} packages (cost vs billed weight)")
        else:
            st = _ols_slope(by_tier[t])
            if st is not None:
                rates[(c, t)] = (st, len(pts), f"Too few or too similar {c} {t} packages; used all {t} packages")
            elif overall is not None:
                rates[(c, t)] = (overall, len(pts), "Too few packages; used the slope across all packages")
            else:
                rates[(c, t)] = (0.0, len(pts), "Could not estimate; enter your rate per extra lb")
    for x in rows:
        x["rate"] = rates[(x["carrier"], x["tier"])][0]
        x["leak"] = x["excess"] * x["rate"]

    # zone reach (ground, by origin + zone)
    zr = {}
    for x in rows:
        if x["zone"] is None:
            continue
        k = (x["origin"], x["zone"])
        z = zr.setdefault(k, {"origin": x["origin"], "zone": x["zone"], "pkgs": 0, "g_n": 0, "g_p": 0,
                              "g_cost": [], "prem": 0, "over": 0.0})
        z["pkgs"] += 1
        if x["tier"] == "Ground":
            z["g_cost"].append(x["cost"])
            if x["transit"] is not None:
                z["g_n"] += 1
                z["g_p"] += x["inp"]
        z["prem"] += x["premium"]
    for z in zr.values():
        z["sharep"] = z["g_p"] / z["g_n"] if z["g_n"] else None
        z["measured"] = z["g_n"] >= min_n
        z["reachp"] = (z["sharep"] >= thr) if z["measured"] else (z["zone"] <= fzp)
        z["avg_g"] = sum(z["g_cost"]) / len(z["g_cost"]) if z["g_cost"] else None

    # ground benchmark + overspend
    gidx = defaultdict(list)
    gidx2 = defaultdict(list)
    for x in rows:
        if x["tier"] == "Ground" and x["zone"] is not None:
            gidx[(x["origin"], x["zone"], x["band"])].append(x["cost"])
            gidx2[(x["zone"], x["band"])].append(x["cost"])
    for x in rows:
        x["bench"], x["over"], x["flag"] = None, 0.0, ""
        if not x["premium"]:
            continue
        if x["zone"] is not None:
            c = gidx.get((x["origin"], x["zone"], x["band"])) or gidx2.get((x["zone"], x["band"]))
            x["bench"] = sum(c) / len(c) if c else None
        z = zr.get((x["origin"], x["zone"])) if x["zone"] is not None else None
        reachp = z["reachp"] if z else None
        if x["cust_expedited"] == "Y":
            x["flag"] = "Customer paid for speed"
        elif reachp is not True:
            x["flag"] = "Ground too slow for this zone"
        elif x["bench"] is None:
            x["flag"] = "No ground comparison"
        else:
            x["over"] = max(0.0, x["cost"] - x["bench"])
            x["flag"] = "Ground would meet the promise" if x["over"] > 0 else "Premium cost no more than ground"
        if z:
            z["over"] += x["over"]

    # orders
    orders = {}
    for x in rows:
        o = orders.setdefault(x["order_id"], {"id": x["order_id"], "pkgs": [], "origin": x["origin"],
                                               "channel": x["channel"]})
        o["pkgs"].append(x)
    for o in orders.values():
        ps = o["pkgs"]
        o["n"] = len(ps)
        zs = [p_["zone"] for p_ in ps if p_["zone"] is not None]
        o["zone"] = max(zs) if zs else None
        o["zone_lbl"] = f"Zone {o['zone']}" if o["zone"] is not None else "(no zone)"
        o["units"] = sum(p_["units_used"] for p_ in ps)
        o["cost"] = sum(p_["cost"] for p_ in ps)
        o["prem"] = sum(p_["premium"] for p_ in ps)

    d0, d1 = min(x["ship_date"] for x in rows), max(x["ship_date"] for x in rows)
    annual = 365.0 / ((d1 - d0).days + 1)
    return {"rows": rows, "orders": list(orders.values()), "zr": zr, "rates": rates, "annual": annual,
            "d0": d0, "d1": d1, "fzp": fzp}


def headline(m):
    rows, orders = m["rows"], m["orders"]
    tot = sum(x["cost"] for x in rows)
    units = sum(x["units_used"] for x in rows)
    h = {
        "packages": len(rows), "orders": len(orders), "cost": tot,
        "cost_per_order": tot / len(orders), "cost_per_pkg": tot / len(rows), "cost_per_unit": tot / units,
        "leak": sum(x["leak"] for x in rows), "over": sum(x["over"] for x in rows),
        "no_date": sum(1 for x in rows if x["transit"] is None),
        "weeks": ((m["d1"] - m["d0"]).days + 1) / 7.0,
    }
    h["leak_yr"] = h["leak"] * m["annual"]
    h["over_yr"] = h["over"] * m["annual"]
    return h


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def body(cell, fmt="General", bold=False, blue=False, wrap=False):
    cell.font = Font(name=FONT, size=10, bold=bold, color="0000FF" if blue else "000000")
    cell.border = BOX
    cell.number_format = fmt
    if wrap:
        cell.alignment = Alignment(wrap_text=True, vertical="center")


MONEY0, MONEY2, PCT0, NUM0, NUM1 = "$#,##0;($#,##0)", "$#,##0.00", "0%", "#,##0", "#,##0.0"


def write_workbook(path, m, smap, a, profile, params, brand):
    rows, orders, zr, rates = m["rows"], m["orders"], m["zr"], m["rates"]
    wb = Workbook()

    # ---------------- Assumptions (refs used everywhere)
    wa = wb.active
    wa.title = "Assumptions"
    wa.sheet_view.showGridLines = False
    wa["A1"] = "Assumptions driving every formula (edit the blue values and the whole workbook updates)"
    wa["A1"].font = Font(name=FONT, bold=True, size=13, color="1F3A5F")
    for j, h in enumerate(["Assumption", "Value", "Source / note", "Key"], start=1):
        hdr(wa.cell(row=3, column=j, value=h))
    A = {}

    def arow(r, key, label, val, fmt, note):
        wa.cell(row=r, column=1, value=label).font = Font(name=FONT, size=10)
        wa.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="center")
        c = wa.cell(row=r, column=2, value=val)
        c.font = Font(name=FONT, size=10, color="000000" if isinstance(val, str) and val.startswith("=") else "0000FF")
        c.number_format = FMT[fmt]
        n = wa.cell(row=r, column=3, value=note)
        n.font = Font(name=FONT, size=9, color="595959")
        n.alignment = Alignment(wrap_text=True, vertical="center")
        wa.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        wa.row_dimensions[r].height = 30
        A[key] = f"Assumptions!$B${r}"

    n_last = 2 + len(rows)
    r = 4
    wa.cell(row=r, column=1, value="A. From the Assumptions tab of your input file").font = Font(name=FONT, bold=True, size=10)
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
    arow(r, "fallback_p", "Rule of thumb in use: highest zone ground reaches within your promise",
         f"=IF({A['promise_days']}<=2,{A['fallback_2day_zone']},IF({A['promise_days']}<=3,{A['fallback_3day_zone']},99))",
         "num", "Used only for zones without enough delivery dates. 99 = every zone.")
    r += 1
    r += 1
    wa.cell(row=r, column=1, value="C. Worked out from your data").font = Font(name=FONT, bold=True, size=10)
    r += 1
    arow(r, "annual", "Per-year factor (365 / days of shipments in the file)",
         f"=365/(MAX(Package_Results!$B$3:$B${n_last})-MIN(Package_Results!$B$3:$B${n_last})+1)", "x2",
         "Per-year figures = this period x this factor. Assumes the period is typical (no peak-season skew).")
    wa.column_dimensions["A"].width = 66
    wa.column_dimensions["B"].width = 13
    wa.column_dimensions["C"].width = 90
    wa.column_dimensions["D"].width = 18

    # ---------------- Package_Results layout
    in_keys = [k for k, *_ in SHIP_COLUMNS]
    L = {k: get_column_letter(i) for i, k in enumerate(in_keys, start=1)}
    assert L["ship_date"] == "B"
    calc = [
        ("tier", "Speed tier", None),
        ("units_used", "Units (blank = 1)", NUM0),
        ("ceil_act", "Actual weight rounded up (lb)", NUM0),
        ("vol", "Box volume (cubic in)", NUM0),
        ("dim_wt", "Dim weight (lb)", NUM0),
        ("billed_used", "Billed weight used (lb)", NUM0),
        ("excess", "Billed above actual (lb)", NUM0),
        ("rate", "Cost per extra billed lb ($)", MONEY2),
        ("leak", "Cost of extra billed lb ($)", MONEY2),
        ("band", "Weight band", None),
        ("zone_lbl", "Zone label", None),
        ("box_key", "Box (for grouping)", None),
        ("sku_key", "SKU (for grouping)", None),
        ("transit", "Business days in transit (for the ground check)", NUM0),
        ("inp", "Delivered within promise (1/0)", NUM0),
        ("premium", "Premium service (1/0)", NUM0),
        ("bench", "Avg ground cost, same node/zone/weight ($)", MONEY2),
        ("reachp", "Ground reaches this zone in time?", None),
        ("over", "Premium spend where ground would do ($)", MONEY2),
        ("flag", "Premium service check", None),
    ]
    start = len(in_keys) + 1
    C = {k: get_column_letter(start + i) for i, (k, *_r) in enumerate(calc)}
    P = lambda col: f"Package_Results!${col}$3:${col}${n_last}"
    PL = lambda key: P(L[key])
    PC = lambda key: P(C[key])

    # ---------------- Orders layout
    o_cols = [("id", "Order ID", None), ("origin", "Ship-from location", None), ("channel", "Sales channel", None),
              ("n", "Packages", NUM0), ("zone", "Zone (farthest package)", NUM0), ("zone_lbl", "Zone label", None),
              ("units", "Units", NUM0), ("cost", "Shipping cost ($)", MONEY2),
              ("cpu", "Cost per unit ($)", MONEY2), ("prem", "Premium packages", NUM0)]
    O = {k: get_column_letter(i) for i, (k, *_r) in enumerate(o_cols, start=1)}
    o_last = 1 + len(orders)
    OR = lambda key: f"Orders!${O[key]}$2:${O[key]}${o_last}"

    # ---------------- Ground_Check layout
    zr_keys = sorted(zr.keys(), key=lambda k: (k[0], k[1]))
    z_cols = [("key", "Key"), ("origin", "Ship-from location"), ("zone", "Zone"), ("pkgs", "Packages"),
              ("g_n", "Ground packages with a delivery date"),
              ("g_p", "Ground within your promise"), ("sharep", "Share within promise"),
              ("basis", "Basis"), ("reachp", "Ground meets your promise?"),
              ("avg_g", "Avg ground cost per package ($)"), ("prem", "Premium packages"),
              ("over", "Premium spend where ground would do ($)")]
    Z = {k: get_column_letter(i) for i, (k, _h) in enumerate(z_cols, start=1)}
    z_last = 2 + max(len(zr_keys), 1)
    ZR = lambda key: f"Ground_Check!${Z[key]}$3:${Z[key]}${z_last}"

    # ---------------- Rate_Estimates layout
    rate_keys = sorted(rates.keys())
    re_last = 2 + max(len(rate_keys), 1)

    # =============== Package_Results sheet
    ws = wb.create_sheet("Package_Results", 0)
    ws.freeze_panes = "B3"
    ws.cell(row=1, column=1, value="YOUR SHIPMENT INPUTS (one row per package)")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_keys))
    hdr(ws.cell(row=1, column=1))
    ws.cell(row=1, column=start, value="CALCULATED (live formulas: change Assumptions, Service_Map or Rate_Estimates and these update)")
    ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + len(calc) - 1)
    hdr(ws.cell(row=1, column=start), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(SHIP_COLUMNS, start=1):
        hdr(ws.cell(row=2, column=i, value=h))
        ws.column_dimensions[get_column_letter(i)].width = {"service": 22, "origin": 18, "box": 16}.get(k, 12)
    for i, (k, h, f) in enumerate(calc):
        hdr(ws.cell(row=2, column=start + i, value=h), CALC_HEADER_FILL)
        ws.column_dimensions[C[k]].width = {"flag": 30, "bench": 14}.get(k, 12)
    ws.row_dimensions[2].height = 62
    in_fmt = {"ship_date": "yyyy-mm-dd", "delivery_date": "yyyy-mm-dd", "cost": MONEY2, "actual_wt": "0.00",
              "billed_wt": "0.##", "length": "0.##", "width": "0.##", "height": "0.##", "zone": "0", "units": "0"}

    def pformulas(n):
        x = lambda k: f"{L[k]}{n}"
        c = lambda k: f"{C[k]}{n}"
        f = {}
        f["tier"] = f'=IFERROR(VLOOKUP({x("service")},Service_Map!$A:$B,2,FALSE),"Other")'
        f["units_used"] = f"=IF(N({x('units')})>0,{x('units')},1)"
        f["ceil_act"] = f'=IF(N({x("actual_wt")})>0,ROUNDUP({x("actual_wt")},0),"")'
        f["vol"] = (f'=IF(AND(N({x("length")})>0,N({x("width")})>0,N({x("height")})>0),'
                    f'{x("length")}*{x("width")}*{x("height")},"")')
        f["dim_wt"] = (f'=IF(ISNUMBER({c("vol")}),IF(ISNUMBER(SEARCH("USPS",{x("carrier")})),'
                       f'IF({c("vol")}>1728,ROUNDUP({c("vol")}/{A["dim_divisor_usps"]},0),0),'
                       f'ROUNDUP({c("vol")}/{A["div_eff"]},0)),0)')
        f["billed_used"] = f"=IF(N({x('billed_wt')})>0,{x('billed_wt')},MAX(N({c('ceil_act')}),{c('dim_wt')}))"
        f["excess"] = f"=IF(ISNUMBER({c('ceil_act')}),MAX(0,{c('billed_used')}-{c('ceil_act')}),0)"
        f["rate"] = (f'=IFERROR(INDEX(Rate_Estimates!$D$3:$D${re_last},MATCH({x("carrier")}&"|"&{c("tier")},'
                     f'Rate_Estimates!$A$3:$A${re_last},0)),0)')
        f["leak"] = f"={c('excess')}*{c('rate')}"
        b = c("billed_used")
        f["band"] = (f'=IF({b}<=1,"1 lb",IF({b}<=5,"2-5 lb",IF({b}<=10,"6-10 lb",IF({b}<=20,"11-20 lb",'
                     f'IF({b}<=50,"21-50 lb","51+ lb")))))')
        f["zone_lbl"] = f'=IF(ISNUMBER({x("zone")}),"Zone "&{x("zone")},"(no zone)")'
        f["box_key"] = f'=IF({x("box")}="","(not recorded)",{x("box")}&"")'
        f["sku_key"] = f'=IF({x("sku")}="","(not recorded)",{x("sku")}&"")'
        f["transit"] = (f'=IF(AND(ISNUMBER({x("ship_date")}),ISNUMBER({x("delivery_date")})),'
                        f'IF({x("delivery_date")}>={x("ship_date")},NETWORKDAYS({x("ship_date")},{x("delivery_date")})-1,""),"")')
        f["inp"] = f'=IF(ISNUMBER({c("transit")}),IF({c("transit")}<={A["promise_days"]},1,0),"")'
        f["premium"] = f'=IF(OR({c("tier")}="3-Day",{c("tier")}="2-Day",{c("tier")}="Overnight"),1,0)'
        f["bench"] = (f'=IF(AND({c("premium")}=1,ISNUMBER({x("zone")})),IFERROR(AVERAGEIFS({PL("cost")},{PC("tier")},"Ground",'
                      f'{PL("origin")},{x("origin")},{PL("zone")},{x("zone")},{PC("band")},{c("band")}),'
                      f'IFERROR(AVERAGEIFS({PL("cost")},{PC("tier")},"Ground",{PL("zone")},{x("zone")},{PC("band")},{c("band")}),"")),"")')
        f["reachp"] = (f'=IF(ISNUMBER({x("zone")}),IFERROR(INDEX({ZR("reachp")},MATCH({x("origin")}&"|"&{x("zone")},'
                       f'{ZR("key")},0)),""),"")')
        cust = f'UPPER(TRIM({x("cust_expedited")}&""))="Y"'
        f["over"] = (f'=IF(AND({c("premium")}=1,NOT({cust}),{c("reachp")}="Yes",ISNUMBER({c("bench")})),'
                     f'MAX(0,{x("cost")}-{c("bench")}),0)')
        f["flag"] = (f'=IF({c("premium")}=0,"",IF({cust},"Customer paid for speed",IF({c("reachp")}<>"Yes",'
                     f'"Ground too slow for this zone",IF(NOT(ISNUMBER({c("bench")})),"No ground comparison",'
                     f'IF({c("over")}>0,"Ground would meet the promise","Premium cost no more than ground")))))')
        return f

    for idx, rec in enumerate(rows):
        n = 3 + idx
        for j, k in enumerate(in_keys, start=1):
            val = rec.get(k)
            cell = ws.cell(row=n, column=j, value=val)
            body(cell, in_fmt.get(k, "General"), blue=True)
        fs = pformulas(n)
        for ci, (k, h, fmt) in enumerate(calc):
            body(ws.cell(row=n, column=start + ci, value=fs[k]), fmt or "General")
    ws.conditional_formatting.add(f"{C['over']}3:{C['over']}{n_last}",
                                  FormulaRule(formula=[f"{C['over']}3>0"], fill=PatternFill("solid", fgColor="FFEB9C")))
    ws.conditional_formatting.add(f"{C['excess']}3:{C['excess']}{n_last}",
                                  FormulaRule(formula=[f"{C['excess']}3>=3"], fill=PatternFill("solid", fgColor="F8CBAD")))
    ws.auto_filter.ref = f"A2:{C['flag']}{n_last}"

    # =============== Orders sheet
    wo = wb.create_sheet("Orders", 1)
    wo.freeze_panes = "B2"
    for i, (k, h, f) in enumerate(o_cols, start=1):
        hdr(wo.cell(row=1, column=i, value=h), HEADER_FILL if k == "id" else CALC_HEADER_FILL)
        wo.column_dimensions[get_column_letter(i)].width = {"origin": 18, "id": 14}.get(k, 12)
    wo.row_dimensions[1].height = 58
    for idx, o in enumerate(sorted(orders, key=lambda o: o["id"])):
        n = 2 + idx
        q = lambda k: f"{O[k]}{n}"
        f = {
            "id": o["id"],
            "origin": f'=INDEX({PL("origin")},MATCH({q("id")},{PL("order_id")},0))',
            "channel": f'=INDEX({PL("channel")},MATCH({q("id")},{PL("order_id")},0))&""',
            "n": f'=COUNTIF({PL("order_id")},{q("id")})',
            "zone": f'=IF(_xlfn.MAXIFS({PL("zone")},{PL("order_id")},{q("id")})>0,_xlfn.MAXIFS({PL("zone")},{PL("order_id")},{q("id")}),"")',
            "zone_lbl": f'=IF(ISNUMBER({q("zone")}),"Zone "&{q("zone")},"(no zone)")',
            "units": f'=SUMIFS({PC("units_used")},{PL("order_id")},{q("id")})',
            "cost": f'=SUMIFS({PL("cost")},{PL("order_id")},{q("id")})',
            "cpu": f'=IFERROR({q("cost")}/{q("units")},"")',
            "prem": f'=SUMIFS({PC("premium")},{PL("order_id")},{q("id")})',
        }
        for i, (k, h, fmt) in enumerate(o_cols, start=1):
            body(wo.cell(row=n, column=i, value=f[k]), fmt or "General", blue=(k == "id"))
    wo.auto_filter.ref = f"A1:{O['prem']}{o_last}"

    # =============== Ground_Check sheet
    wz = wb.create_sheet("Ground_Check", 2)
    wz.freeze_panes = "D3"
    wz["A1"] = ("Does ground meet your promise on each lane? Used only to judge premium services. Measured from your own "
                "delivery dates where there are enough ground packages; otherwise the rule of thumb on the Assumptions tab.")
    wz["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    for i, (k, h) in enumerate(z_cols, start=1):
        hdr(wz.cell(row=2, column=i, value=h), HEADER_FILL if k in ("key", "origin", "zone") else CALC_HEADER_FILL)
        wz.column_dimensions[get_column_letter(i)].width = {"key": 22, "origin": 20, "basis": 14}.get(k, 12)
    wz.row_dimensions[2].height = 58
    for idx, kz in enumerate(zr_keys):
        n = 3 + idx
        zc = lambda k: f"{Z[k]}{n}"
        crit = f'{PL("origin")},{zc("origin")},{PL("zone")},{zc("zone")}'
        g = f'{crit},{PC("tier")},"Ground"'
        f = {
            "key": f'={zc("origin")}&"|"&{zc("zone")}',
            "origin": kz[0], "zone": kz[1],
            "pkgs": f"=COUNTIFS({crit})",
            "g_n": f'=COUNTIFS({g},{PC("transit")},">=0")',
            "g_p": f'=COUNTIFS({g},{PC("inp")},1)',
            "sharep": f'=IF({zc("g_n")}>0,{zc("g_p")}/{zc("g_n")},"")',
            "basis": f'=IF({zc("g_n")}>={A["min_measured"]},"Measured","Rule of thumb")',
            "reachp": (f'=IF({zc("g_n")}>={A["min_measured"]},IF({zc("sharep")}>={A["reach_eff"]},"Yes","No"),'
                       f'IF({zc("zone")}<={A["fallback_p"]},"Yes","No"))'),
            "avg_g": f'=IFERROR(AVERAGEIFS({PL("cost")},{g}),"")',
            "prem": f'=SUMIFS({PC("premium")},{crit})',
            "over": f'=SUMIFS({PC("over")},{crit})',
        }
        fm = {"pkgs": NUM0, "g_n": NUM0, "g_p": NUM0, "sharep": PCT0, "zone": "0",
              "avg_g": MONEY2, "prem": NUM0, "over": MONEY0}
        for i, (k, h) in enumerate(z_cols, start=1):
            body(wz.cell(row=n, column=i, value=f[k]), fm.get(k, "General"), blue=k in ("origin", "zone"))
    for col in ("reachp",):
        rg = f"{Z[col]}3:{Z[col]}{z_last}"
        wz.conditional_formatting.add(rg, FormulaRule(formula=[f'{Z[col]}3="Yes"'], fill=PatternFill("solid", fgColor="C6EFCE")))
        wz.conditional_formatting.add(rg, FormulaRule(formula=[f'{Z[col]}3="No"'], fill=PatternFill("solid", fgColor="F8CBAD")))

    # =============== Dim_Weight sheet
    wd = wb.create_sheet("Dim_Weight", 3)
    wd.sheet_view.showGridLines = False
    wd["A1"] = "Where you pay for air: billed weight above actual weight (rounded up), by box and by SKU"
    wd["A1"].font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
    wd["A2"] = ("Cost = extra billed lb x your cost per extra lb for that carrier and service (Rate_Estimates tab). "
                "A box that is often billed well above its contents is a right-sizing candidate.")
    wd["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")
    dheads = ["Packages", "Avg actual lb", "Avg billed lb", "Packages billed above actual", "Share billed above actual",
              "Extra billed lb", "Cost of extra lb, this period ($)", "Per year ($)"]

    def leak_table(r0, title, key, keycol):
        wd.cell(row=r0, column=1, value=title).font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
        hdr(wd.cell(row=r0 + 1, column=1, value=key))
        for j, h in enumerate(dheads, start=2):
            hdr(wd.cell(row=r0 + 1, column=j, value=h), CALC_HEADER_FILL)
        agg = defaultdict(float)
        for x in rows:
            agg[x[keycol]] += x["leak"]
        keys = sorted(agg, key=lambda k: -agg[k])
        for i, kv in enumerate(keys):
            n = r0 + 2 + i
            a_ = f"$A{n}"
            kr = PC(keycol)
            f = [kv, f"=COUNTIF({kr},{a_})", f"=IFERROR(AVERAGEIF({kr},{a_},{PL('actual_wt')}),\"\")",
                 f"=IFERROR(AVERAGEIF({kr},{a_},{PC('billed_used')}),\"\")", f'=COUNTIFS({kr},{a_},{PC("excess")},">0")',
                 f"=IFERROR(E{n}/B{n},0)", f"=SUMIF({kr},{a_},{PC('excess')})", f"=SUMIF({kr},{a_},{PC('leak')})",
                 f"=H{n}*{A['annual']}"]
            fm = ["General", NUM0, "0.0", "0.0", NUM0, PCT0, NUM0, MONEY0, MONEY0]
            for j, (v, fmt) in enumerate(zip(f, fm), start=1):
                body(wd.cell(row=n, column=j, value=v), fmt, bold=(j == 1))
        return r0 + 2 + len(keys)

    nxt = leak_table(4, "By box or mailer", "Box or mailer", "box_key")
    leak_table(nxt + 2, "By main SKU in the package", "Main SKU", "sku_key")
    wd.column_dimensions["A"].width = 26
    for col in "BCDEFGHI":
        wd.column_dimensions[col].width = 14
    wd.row_dimensions[5].height = 46

    # =============== Rate_Estimates sheet
    wr = wb.create_sheet("Rate_Estimates")
    wr["A1"] = ("What one extra billed pound costs, by carrier and speed tier. Estimated from your own invoices "
                "(slope of cost against billed weight). Overwrite the blue values with your rate card if you have it.")
    wr["A1"].font = Font(name=FONT, bold=True, size=10, color="1F3A5F")
    for i, h in enumerate(["Key", "Carrier", "Speed tier", "Cost per extra billed lb ($)", "Packages", "How it was estimated"], start=1):
        hdr(wr.cell(row=2, column=i, value=h))
    for idx, (ck, tk) in enumerate(rate_keys):
        n = 3 + idx
        s, cnt, note = rates[(ck, tk)]
        vals = [f'=B{n}&"|"&C{n}', ck, tk, round(s, 4), cnt, note]
        fm = ["General", "General", "General", MONEY2, NUM0, "General"]
        for j, (v, fmt) in enumerate(zip(vals, fm), start=1):
            body(wr.cell(row=n, column=j, value=v), fmt, blue=(j == 4))
    for col, wdt in zip("ABCDEF", (24, 16, 12, 16, 10, 70)):
        wr.column_dimensions[col].width = wdt
    wr.row_dimensions[2].height = 40

    # =============== Service_Map sheet
    wm = wb.create_sheet("Service_Map")
    hdr(wm.cell(row=1, column=1, value="Service name (as in your export)"))
    hdr(wm.cell(row=1, column=2, value="Speed tier"))
    hdr(wm.cell(row=1, column=3, value="Packages"))
    svcs = sorted({x["service"] for x in rows})
    for i, s in enumerate(svcs, start=2):
        body(wm.cell(row=i, column=1, value=s), blue=True)
        body(wm.cell(row=i, column=2, value=classify_service(s, smap)), blue=True)
        body(wm.cell(row=i, column=3, value=f"=COUNTIF({PL('service')},A{i})"), NUM0)
    wm.cell(row=len(svcs) + 3, column=1, value="Tiers: " + ", ".join(TIERS) + ". Premium = " + ", ".join(PREMIUM_TIERS)
            + ". Change a tier here and the whole workbook updates.").font = Font(name=FONT, size=9, italic=True, color="595959")
    wm.column_dimensions["A"].width = 34
    wm.column_dimensions["B"].width = 14

    # =============== Summary sheet
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Delivery Cost per Order"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = (f"{brand}  ·  {len(rows):,} packages shipped {m['d0']:%b %d, %Y} to {m['d1']:%b %d, %Y}  ·  "
                "per-year figures scale this period up")
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = "A first read from one shipment export, not an audit of your carrier contracts. Caveats are on the Notes tab."
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    r = 5
    hdr(sm.cell(row=r, column=1, value="Headline"))
    hdr(sm.cell(row=r, column=2, value="Value"))
    sm.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    hdr(sm.cell(row=r, column=3, value="What it means"))
    kpis = [
        ("Packages", f"=COUNTA({PL('order_id')})", NUM0, ""),
        ("Orders", f"=COUNTA({OR('id')})", NUM0, ""),
        ("Shipping cost, this period", f"=SUM({PL('cost')})", MONEY0, "Everything charged per package, after discounts"),
        ("Cost per order", f"=B8/B7", MONEY2, "All packages in the order added together"),
        ("Cost per unit shipped", f"=B8/SUM({PC('units_used')})", MONEY2, "Blank units counted as 1 per package"),
        ("Shipping cost per year", f"=B8*{A['annual']}", MONEY0, "This period scaled to a year"),
        ("Paid for air: billed above actual weight, this period", f"=SUM({PC('leak')})", MONEY0, "Dim_Weight tab"),
        ("   per year", f"=B12*{A['annual']}", MONEY0, ""),
        ("Premium service where ground meets the promise, this period", f"=SUM({PC('over')})", MONEY0,
         "Excludes packages the customer paid to speed up (Ground_Check tab)"),
        ("   per year", f"=B14*{A['annual']}", MONEY0, ""),
        ("Overpaying in total, per year", "=B13+B15", MONEY0, "Paid for air + premium where ground would do"),
    ]
    for i, (lab, f, fmt, note) in enumerate(kpis, start=r + 1):
        body(sm.cell(row=i, column=1, value=lab), bold=True)
        body(sm.cell(row=i, column=2, value=f), fmt)
        sm.merge_cells(start_row=i, start_column=3, end_row=i, end_column=6)
        c = sm.cell(row=i, column=3, value=note)
        c.font = Font(name=FONT, size=9, color="595959")
    assert sm.cell(row=8, column=1).value == "Shipping cost, this period"
    assert sm.cell(row=12, column=1).value.startswith("Paid for air")
    assert sm.cell(row=14, column=1).value.startswith("Premium service")
    r = r + 1 + len(kpis) + 1

    def table(r0, title, heads, keys, fns, fmts, label_fmt="General"):
        sm.cell(row=r0, column=1, value=title).font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
        for j, h in enumerate(heads, start=1):
            hdr(sm.cell(row=r0 + 1, column=j, value=h))
        sm.row_dimensions[r0 + 1].height = 46
        for i, kv in enumerate(keys):
            n = r0 + 2 + i
            body(sm.cell(row=n, column=1, value=kv), label_fmt, bold=True)
            for j, (fn, fmt) in enumerate(zip(fns, fmts), start=2):
                body(sm.cell(row=n, column=j, value=fn(n)), fmt)
        return r0 + 2 + len(keys) + 1

    zlabels = sorted({x["zone_lbl"] for x in rows}, key=lambda s: (s == "(no zone)", int(s.split()[1]) if s != "(no zone)" else 0))
    zl = lambda col: PC("zone_lbl")
    r = table(r, "By zone (farther zones cost more)",
              ["Zone", "Packages", "Orders", "Shipping cost ($)", "Cost per order ($)", "Cost per unit ($)", "Avg billed lb",
               "Premium service share", "Paid for air ($)", "Premium spend where ground would do ($)"],
              zlabels,
              [lambda n: f"=COUNTIF({PC('zone_lbl')},$A{n})",
               lambda n: f"=COUNTIF({OR('zone_lbl')},$A{n})",
               lambda n: f"=SUMIF({PC('zone_lbl')},$A{n},{PL('cost')})",
               lambda n: f'=IFERROR(SUMIF({OR("zone_lbl")},$A{n},{OR("cost")})/C{n},"")',
               lambda n: f'=IFERROR(D{n}/SUMIF({PC("zone_lbl")},$A{n},{PC("units_used")}),"")',
               lambda n: f'=IFERROR(AVERAGEIF({PC("zone_lbl")},$A{n},{PC("billed_used")}),"")',
               lambda n: f'=IFERROR(SUMIF({PC("zone_lbl")},$A{n},{PC("premium")})/B{n},"")',
               lambda n: f"=SUMIF({PC('zone_lbl')},$A{n},{PC('leak')})",
               lambda n: f"=SUMIF({PC('zone_lbl')},$A{n},{PC('over')})"],
              [NUM0, NUM0, MONEY0, MONEY2, MONEY2, "0.0", PCT0, MONEY0, MONEY0])
    tiers_present = [t for t in TIERS if any(x["tier"] == t for x in rows)]
    r = table(r, "By speed tier",
              ["Speed tier", "Packages", "Share of packages", "Shipping cost ($)", "Cost per package ($)",
               "Avg billed lb", "Paid for air ($)", "Premium spend where ground would do ($)"],
              tiers_present,
              [lambda n: f"=COUNTIF({PC('tier')},$A{n})",
               lambda n: f"=IFERROR(B{n}/COUNTA({PL('order_id')}),0)",
               lambda n: f"=SUMIF({PC('tier')},$A{n},{PL('cost')})",
               lambda n: f'=IFERROR(D{n}/B{n},"")',
               lambda n: f'=IFERROR(AVERAGEIF({PC("tier")},$A{n},{PC("billed_used")}),"")',
               lambda n: f"=SUMIF({PC('tier')},$A{n},{PC('leak')})",
               lambda n: f"=SUMIF({PC('tier')},$A{n},{PC('over')})"],
              [NUM0, PCT0, MONEY0, MONEY2, "0.0", MONEY0, MONEY0])
    origins = sorted({x["origin"] for x in rows})
    r = table(r, "By ship-from location",
              ["Ship-from location", "Packages", "Orders", "Shipping cost ($)", "Cost per order ($)", "Cost per unit ($)",
               "Premium service share", "Premium spend where ground would do ($)", "Paid for air ($)"],
              origins,
              [lambda n: f"=COUNTIF({PL('origin')},$A{n})",
               lambda n: f"=COUNTIF({OR('origin')},$A{n})",
               lambda n: f"=SUMIF({PL('origin')},$A{n},{PL('cost')})",
               lambda n: f'=IFERROR(SUMIF({OR("origin")},$A{n},{OR("cost")})/C{n},"")',
               lambda n: f'=IFERROR(D{n}/SUMIF({PL("origin")},$A{n},{PC("units_used")}),"")',
               lambda n: f'=IFERROR(SUMIF({PL("origin")},$A{n},{PC("premium")})/B{n},"")',
               lambda n: f"=SUMIF({PL('origin')},$A{n},{PC('over')})",
               lambda n: f"=SUMIF({PL('origin')},$A{n},{PC('leak')})"],
              [NUM0, NUM0, MONEY0, MONEY2, MONEY2, PCT0, MONEY0, MONEY0])
    carriers = sorted({x["carrier"] for x in rows})
    r = table(r, "By carrier",
              ["Carrier", "Packages", "Shipping cost ($)", "Cost per package ($)", "Avg billed lb", "Paid for air ($)",
               "Premium spend where ground would do ($)"],
              carriers,
              [lambda n: f"=COUNTIF({PL('carrier')},$A{n})",
               lambda n: f"=SUMIF({PL('carrier')},$A{n},{PL('cost')})",
               lambda n: f'=IFERROR(C{n}/B{n},"")',
               lambda n: f'=IFERROR(AVERAGEIF({PL("carrier")},$A{n},{PC("billed_used")}),"")',
               lambda n: f"=SUMIF({PL('carrier')},$A{n},{PC('leak')})",
               lambda n: f"=SUMIF({PL('carrier')},$A{n},{PC('over')})"],
              [NUM0, MONEY0, MONEY2, "0.0", MONEY0, MONEY0])
    r = table(r, "By carrier service",
              ["Service", "Packages", "Shipping cost ($)", "Cost per package ($)", "Avg billed lb",
               "Paid for air ($)", "Premium spend where ground would do ($)"],
              svcs,
              [lambda n: f"=COUNTIF({PL('service')},$A{n})",
               lambda n: f"=SUMIF({PL('service')},$A{n},{PL('cost')})",
               lambda n: f'=IFERROR(C{n}/B{n},"")',
               lambda n: f'=IFERROR(AVERAGEIF({PL("service")},$A{n},{PC("billed_used")}),"")',
               lambda n: f"=SUMIF({PL('service')},$A{n},{PC('leak')})",
               lambda n: f"=SUMIF({PL('service')},$A{n},{PC('over')})"],
              [NUM0, MONEY0, MONEY2, "0.0", MONEY0, MONEY0])
    sm.column_dimensions["A"].width = 44
    for col in "BCDEFGHIJ":
        sm.column_dimensions[col].width = 15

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
    sp.column_dimensions["B"].width = 36
    sp.column_dimensions["C"].width = 30

    # ---------------- Notes
    nt = wb.create_sheet("Notes")
    nt.sheet_view.showGridLines = False
    rr = 1
    for title, items in NOTES_SECTIONS:
        nt.cell(row=rr, column=1, value=title).font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
        rr += 1
        for t in items:
            c = nt.cell(row=rr, column=1, value="•  " + t)
            c.font = Font(name=FONT, size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            rr += 1
        rr += 1
    nt.column_dimensions["A"].width = 140

    wb.move_sheet("Assumptions", offset=len(wb.sheetnames))
    wb.move_sheet("Brand_Profile", offset=len(wb.sheetnames))
    wb.move_sheet("Notes", offset=len(wb.sheetnames))
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# --------------------------------------------------------------------------- shared text
HOW_BUILT = [
    "Cost per order = all packages in the order added together. Cost per unit = shipping cost / units shipped (blank units count as 1 per package).",
    "Cost per order, per unit and per package are shown by zone, speed tier, ship-from location, carrier and service, so you can see where the money goes.",
    "Ground check (Ground_Check tab), used only to judge premium services: for each ship-from location and zone, the share of ground packages delivered within "
    "your promise (business days, weekends excluded). With enough packages it is measured; otherwise the rule of thumb on the Assumptions tab decides. "
    "Ground 'meets your promise' when the share is at or above the threshold from your strictness answer.",
    "Billed weight used = billed weight from the invoice, or (if blank) the larger of actual weight rounded up and dim weight (length x width x height / divisor, rounded up). "
    "USPS charges dim weight only above 1 cubic foot.",
    "Paid for air = (billed weight used - actual weight rounded up) x the cost of one extra billed lb for that carrier and tier. That cost is the slope of cost against billed "
    "weight in your own data (Rate_Estimates tab), not a rate card.",
    "Premium spend where ground would do = for 3-Day, 2-Day and Overnight packages the customer didn't pay to speed up, going to a zone ground reaches within your promise: "
    "cost minus the average ground cost for the same ship-from location, zone and weight band (or the same zone and band from any location).",
]
CAVEATS = [
    "This is a first read from one export, not a carrier invoice audit. It doesn't check that each charge matches your contract.",
    "Per-year figures scale the period in the file. A peak-season quarter overstates the year; a quiet one understates it.",
    "Cost per extra billed lb is estimated from your own invoices. Zone, surcharges and rate tiers blur it; your rate card is better if you have it.",
    "Not every extra billed pound can be removed: some products need a bigger box or void fill to arrive intact. Treat the box list as right-sizing candidates to test.",
    "The ground check uses the zones and nodes you shipped from in this period. A lane with few ground packages falls back to a rough rule of thumb.",
    "Premium shipments sometimes have reasons the data can't see: a late order, a VIP customer, a retailer deadline, a service failure being made good. "
    "The overspend figure is an upper bound on what a ground-first rule would save.",
    "Delivery dates come from tracking. Carrier exceptions, weather and failed delivery attempts are counted as they happened.",
    "A 3PL charge that already includes pick and pack fees makes shipping look more expensive than it is. Use postage only if you can split it out.",
]
NOT_INCLUDED = [
    "Delivery speed: how many customers get their order within 2 days, and how far your current network reaches on ground? "
    "(covered by the 2-Day Delivery Reach skill)",
    "Carrier contract negotiation: what rates, discounts and dim divisor could you get at your volume, and is it time to run a carrier bid?",
    "3PL invoice audit: is your 3PL billing pick, pack, storage, postage markup and surcharges correctly against its rate card? (planned add-on)",
    "Warehouse locations: would a second or different ship-from location cut cost per order, and would it pay for itself?",
    "Returns logistics: what do returns cost to ship back and process, and how quickly is the stock back on sale?",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this skill does not include (questions a deeper analysis would answer)", NOT_INCLUDED),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, m, h, a, profile, params, brand):
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor

    rows, orders, zr = m["rows"], m["orders"], m["zr"]
    pmap = {k: v for k, _, v, _, _ in params}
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
        for i, hh in enumerate(headers):
            c = t.rows[0].cells[i]
            c.text = ""
            run = c.paragraphs[0].add_run(hh)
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

    t = doc.add_paragraph()
    run = t.add_run("Delivery Cost per Order")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  {h['packages']:,} packages, {h['orders']:,} orders shipped "
                     f"{m['d0']:%b %d} to {m['d1']:%b %d, %Y} ({h['weeks']:.0f} weeks)")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    promise = pmap["promise_days"]
    zlist = sorted({x["zone"] for x in rows if x["zone"] is not None})
    zstat = {}
    for z in zlist:
        ps = [x for x in rows if x["zone"] == z]
        os_ = [o for o in orders if o["zone"] == z]
        zstat[z] = {"pk": len(ps), "orders": len(os_), "cost": sum(x["cost"] for x in ps),
                    "cpo": sum(o["cost"] for o in os_) / len(os_) if os_ else 0,
                    "cpu": sum(x["cost"] for x in ps) / sum(x["units_used"] for x in ps),
                    "leak": sum(x["leak"] for x in ps), "over": sum(x["over"] for x in ps),
                    "prem": sum(x["premium"] for x in ps) / len(ps)}

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    lines = [f"Each order costs {money(h['cost_per_order'], 2)} to deliver on average ({money(h['cost_per_unit'], 2)} per unit), "
             f"{money(h['cost'])} over the period, or about {money(h['cost'] * m['annual'])} a year."]
    if zlist:
        far, near = max(zlist), min(zlist)
        lines.append(f"Distance drives cost: a Zone {near} order costs {money(zstat[near]['cpo'], 2)}, a Zone {far} order "
                     f"{money(zstat[far]['cpo'], 2)}.")
    lines.append(f"Where you overpay: about {money(h['leak_yr'] + h['over_yr'])} a year, made up of "
                 f"{money(h['leak_yr'])} for billed weight above actual weight (dim weight) and "
                 f"{money(h['over_yr'])} for premium services where ground already meets your {promise:.0f}-day promise "
                 "(packages customers paid to speed up are left out).")
    for l in lines:
        doc.add_paragraph(l)

    # 2 Zone table
    doc.add_heading("2. Cost per order by zone", level=1)
    table(["Zone", "Orders", "Cost per order", "Cost per unit", "Premium share", "Paid for air /yr", "Premium overspend /yr"],
          [[f"Zone {z}", f"{zstat[z]['orders']:,}", money(zstat[z]["cpo"], 2), money(zstat[z]["cpu"], 2), pct(zstat[z]["prem"]),
            money(zstat[z]["leak"] * m["annual"]), money(zstat[z]["over"] * m["annual"])] for z in zlist],
          [0.7, 0.7, 1.0, 0.9, 0.9, 1.1, 1.3])

    # 3 By origin and carrier
    doc.add_heading("3. Cost by ship-from location and carrier", level=1)
    orows = []
    for og in sorted({x["origin"] for x in rows}):
        os_ = [o for o in orders if o["origin"] == og]
        ps = [x for x in rows if x["origin"] == og]
        orows.append([og, f"{len(os_):,}", money(sum(o["cost"] for o in os_) / len(os_), 2) if os_ else "-",
                      pct(sum(x["premium"] for x in ps) / len(ps)),
                      money(sum(x["leak"] for x in ps) * m["annual"]), money(sum(x["over"] for x in ps) * m["annual"])])
    table(["Ship-from", "Orders", "Cost per order", "Premium share", "Paid for air /yr", "Premium overspend /yr"],
          orows, [1.6, 0.8, 1.0, 1.0, 1.2, 1.4])
    crows = []
    for cr in sorted({x["carrier"] for x in rows}):
        ps = [x for x in rows if x["carrier"] == cr]
        crows.append([cr, f"{len(ps):,}", money(sum(x["cost"] for x in ps) / len(ps), 2),
                      f"{sum(x['billed_used'] for x in ps) / len(ps):.1f}", money(sum(x["leak"] for x in ps) * m["annual"])])
    table(["Carrier", "Packages", "Cost per package", "Avg billed lb", "Paid for air /yr"], crows, [1.6, 0.9, 1.2, 1.0, 1.2])

    # 4 Dim weight
    doc.add_heading("4. Paying for air: dim weight by box and product", level=1)
    for keycol, label in (("box_key", "Box or mailer"), ("sku_key", "Main SKU")):
        agg = defaultdict(lambda: {"n": 0, "act": 0.0, "bill": 0.0, "ex": 0, "leak": 0.0})
        for x in rows:
            g = agg[x[keycol]]
            g["n"] += 1
            g["act"] += x["actual_wt"] or 0
            g["bill"] += x["billed_used"]
            g["ex"] += 1 if x["excess"] > 0 else 0
            g["leak"] += x["leak"]
        top = sorted(agg.items(), key=lambda kv: -kv[1]["leak"])[:6]
        top = [kv for kv in top if kv[1]["leak"] > 0]
        if top:
            table([label, "Packages", "Avg actual lb", "Avg billed lb", "Billed above actual", "Cost per year"],
                  [[k, f"{g['n']:,}", f"{g['act'] / g['n']:.1f}", f"{g['bill'] / g['n']:.1f}", pct(g["ex"] / g["n"]),
                    money(g["leak"] * m["annual"])] for k, g in top], [1.8, 0.8, 0.9, 0.9, 1.1, 1.0])
    doc.add_paragraph("A box whose billed weight is well above what's inside is a right-sizing candidate: a smaller box, or "
                      "packing that product differently. Test it before switching: some products need the space to arrive intact.")

    # 5 Premium
    doc.add_heading("5. Premium services where ground would do", level=1)
    prem = [x for x in rows if x["premium"]]
    if prem:
        fl = defaultdict(lambda: [0, 0.0])
        for x in prem:
            fl[x["flag"]][0] += 1
            fl[x["flag"]][1] += x["cost"]
        table(["Premium packages", "Packages", "Shipping cost"],
              [[k, f"{v[0]:,}", money(v[1])] for k, v in sorted(fl.items(), key=lambda kv: -kv[1][0])], [3.0, 1.0, 1.2])
        lanes = sorted([z for z in zr.values() if z["over"] > 0], key=lambda z: -z["over"])[:6]
        if lanes:
            table(["Lane", "Premium packages", "Avg ground cost", "Extra spend, per year"],
                  [[f"{z['origin']} to Zone {z['zone']}", f"{z['prem']:,}", money(z["avg_g"], 2) if z["avg_g"] else "-",
                    money(z["over"] * m["annual"])] for z in lanes], [2.4, 1.2, 1.2, 1.4])
        if profile.get("cust_choice") == "Yes, but the export doesn't mark them":
            doc.add_paragraph("Customers can pay for faster shipping but the export doesn't mark those orders, so some of "
                              "this spend was paid for by customers. Treat it as an upper bound.")
    else:
        doc.add_paragraph("No 3-Day, 2-Day or Overnight packages in this export.")

    # 6 Profile
    doc.add_heading("6. How your answers shaped the check", level=1)
    items = [
        f"Promise '{profile.get('promise', '3-5 business days')}': premium service only counts as unnecessary where ground "
        f"arrives within {promise:.0f} business days.",
        f"Strictness '{profile.get('priority', 'Most of the time (85%)')}': ground counts as meeting the promise on a lane when at least "
        f"{pmap['reach_eff']:.0%} of its ground packages arrive in time.",
        f"Dim divisor {pmap['div_eff']:g} for UPS, FedEx and other carriers; {a['dim_divisor_usps']:g} for USPS above 1 cubic foot.",
    ]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    doc.add_heading("7. How the numbers are built", level=1)
    bullets(HOW_BUILT)
    doc.add_heading("8. Caveats", level=1)
    bullets(CAVEATS)
    doc.add_heading("9. What this skill does not include", level=1)
    doc.add_paragraph("Questions a deeper analysis would answer:")
    bullets(NOT_INCLUDED)
    doc.save(path)


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("out_dir", nargs="?")
    ap.add_argument("--profile", help="JSON file with profile answers (overrides the Brand_Profile tab)")
    ap.add_argument("--brand", default="Your brand")
    ap.add_argument("--check-only", action="store_true")
    args = ap.parse_args()

    raw, cols, smap, assumptions, profile, missing_cols = read_input(args.input)
    rows, dropped = clean_rows(raw)
    warnings = data_checks(raw, rows, dropped, smap, missing_cols)
    if args.check_only:
        print(json.dumps({"packages": len(rows), "orders": len({r["order_id"] for r in rows}),
                          "ship_from": sorted({r["origin"] for r in rows}),
                          "services": sorted({r["service"] for r in rows}), "warnings": warnings}, indent=2, default=str))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not rows:
        print(json.dumps({"error": "No usable shipment rows found (rows starting with EXAMPLE are skipped; ship date and cost are required)."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, d in PROFILE_QUESTIONS if k not in profile and k != "divisor"]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}

    m = compute(rows, smap, assumptions, p)
    h = headline(m)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Delivery_cost_per_order_results.xlsx")
    memo = os.path.join(args.out_dir, "Delivery_cost_per_order_memo.docx")
    write_workbook(xlsx, m, smap, assumptions, profile, params, args.brand)
    write_memo(memo, m, h, assumptions, profile, params, args.brand)

    r2 = lambda v: round(v, 4) if isinstance(v, float) else v
    zones = {}
    for z in m["zr"].values():
        zones[f"{z['origin']} | Zone {z['zone']}"] = {
            "packages": z["pkgs"], "ground_with_dates": z["g_n"],
            "share_promise": r2(z["sharep"]), "basis": "Measured" if z["measured"] else "Rule of thumb",
            "ground_meets_promise": z["reachp"], "premium_overspend": round(z["over"], 2)}
    summary = {"workbook": xlsx, "memo": memo, "warnings": warnings, "defaulted_answers": profile["_defaulted"],
               "parameters": {k: r2(v) for k, v in p.items()}, "per_year_factor": round(m["annual"], 3),
               "headline": {k: (round(v, 4) if isinstance(v, float) else v) for k, v in h.items()},
               "rates_per_extra_lb": {f"{c}|{t}": round(v[0], 3) for (c, t), v in m["rates"].items()},
               "lanes": zones}
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
