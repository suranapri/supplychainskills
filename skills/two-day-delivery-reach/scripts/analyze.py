"""2-Day Delivery Reach.

Reads the filled input template (one row per package), applies the brand's profile answers, and writes:
  1. <out_dir>/Two_day_reach_results.xlsx  live, formula-driven workbook
  2. <out_dir>/Two_day_reach_memo.docx     short memo: bottom line, tables, caveats, what it doesn't cover
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"promise": "3 business days", "strictness": "Nearly all arrive in time (85%)",
     "cust_choice": "Yes, and the export marks those orders"}
"""
import argparse
import datetime as dt
import json
import os
import sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (PREMIUM_TIERS, PROFILE_QUESTIONS, REGION_OF, REGIONS, SERVICE_MAP_DEFAULTS, SHIP_COLUMNS,
                    TEMPLATE_ASSUMPTIONS, TIERS, ZIP3_RANGES, classify_service, derive_parameters, fallback_zone,
                    norm_zip, parse_zone, state_from_zip)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "num": "#,##0", "x2": "0.00"}
PCT0, NUM0, NUM1 = "0%", "#,##0", "0.0"
DAY_BUCKETS = ["0", "1", "2", "3", "4", "5", "6+"]


# --------------------------------------------------------------------------- helpers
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


def pct(v, d=0):
    return f"{v:.{d}%}" if isinstance(v, (int, float)) else "-"


def share(num, den):
    return num / den if den else None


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
    """Normalise types. Rows with no ship date can't be used and are dropped (and reported)."""
    out, dropped = [], []
    for r in raw:
        x = dict(r)
        for k in ("origin", "carrier", "service", "channel", "dest_state", "tracking"):
            v = x.get(k)
            x[k] = str(v).strip() if v not in (None, "") else None
        x["dest_zip"] = norm_zip(x.get("dest_zip"))
        x["dest_state"] = x["dest_state"].upper() if x["dest_state"] else None
        x["ship_date"] = _date(x.get("ship_date"))
        x["delivery_date"] = _date(x.get("delivery_date"))
        x["zone_raw"] = x.get("zone")
        x["zone"] = parse_zone(x.get("zone"))
        ce = str(x.get("cust_expedited") or "").strip().upper()
        x["cust_expedited"] = "Y" if ce in ("Y", "YES", "TRUE", "1") else None
        x["origin"] = x["origin"] or "(not recorded)"
        x["carrier"] = x["carrier"] or "(not recorded)"
        x["service"] = x["service"] or "(not recorded)"
        if x["ship_date"] is None:
            dropped.append(x)
            continue
        out.append(x)
    return out, dropped


def data_checks(raw, rows, dropped, smap, missing_cols):
    w = []
    if missing_cols:
        w.append("Required columns not found (check header names): " + ", ".join(missing_cols))
    if dropped:
        w.append(f"{len(dropped)} row(s) have no ship date and are left out: "
                 + ", ".join(sorted({d['order_id'] for d in dropped})[:10]) + (" ..." if len(dropped) > 10 else ""))
    if not rows:
        return w
    d0, d1 = min(r["ship_date"] for r in rows), max(r["ship_date"] for r in rows)
    days = (d1 - d0).days + 1
    if days < 28:
        w.append(f"Only {days} days of shipments ({d0} to {d1}). 4+ weeks is better, a full quarter best.")
    nz = [r for r in rows if r["zone"] is None]
    if nz:
        w.append(f"{len(nz)} package(s) have no usable zone (e.g. {nz[0]['zone_raw']!r}). They count in speed shares but not in the "
                 "zone tables or the ground-reach test.")
    nd = sum(1 for r in rows if r["delivery_date"] is None)
    if nd == len(rows):
        w.append("No delivery dates at all. Actual speed can't be measured, and ground reach falls back to the rule of thumb on "
                 "the Assumptions tab for every lane.")
    elif nd / len(rows) > 0.2:
        w.append(f"{nd} package(s) ({nd / len(rows):.0%}) have no delivery date. Speed shares use only orders where every package has one.")
    bad = [r for r in rows if r["delivery_date"] and r["delivery_date"] < r["ship_date"]]
    if bad:
        w.append(f"{len(bad)} package(s) have a delivery date before the ship date; treated as unknown.")
    slow = [r for r in rows if r["delivery_date"] and r["delivery_date"] >= r["ship_date"]
            and networkdays(r["ship_date"], r["delivery_date"]) - 1 > 15]
    if slow:
        w.append(f"{len(slow)} package(s) took more than 15 business days. Check for lost-and-found parcels or a date in the wrong format.")
    svc = sorted({r["service"] for r in rows})
    other = [s for s in svc if classify_service(s, smap) == "Other"]
    if other:
        w.append("Service names not recognised, rated 'Other' (set their tier on the Service_Map tab): " + ", ".join(other))
    nostate = [r for r in rows if not r["dest_state"] and not state_from_zip(r["dest_zip"])]
    if nostate:
        w.append(f"{len(nostate)} package(s) have no state and no usable ZIP. They count in totals but not in the state and region tables.")
    trk = Counter(r["tracking"] for r in rows if r.get("tracking"))
    dups = sum(c - 1 for c in trk.values() if c > 1)
    if dups:
        w.append(f"{dups} row(s) repeat a tracking number already in the file. If two exports overlap, remove one copy.")
    elif not trk:
        w.append("No tracking numbers, so packages pasted in twice can't be spotted. Check that exports don't overlap in dates.")
    if not any(r["cust_expedited"] for r in rows):
        w.append("No package is marked as customer-chosen faster shipping. If customers can pay for speed, mark those "
                 "packages Y, or premium services you chose will be overstated.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def compute(rows, smap, a, p):
    two, promise = a["two_day"], p["promise_days"]
    fz2 = a["fallback_2day_zone"]
    fzp = fallback_zone(promise, a)
    thr, min_n = p["reach_eff"], a["min_measured"]

    for x in rows:
        x["tier"] = classify_service(x["service"], smap)
        x["state"] = x["dest_state"] or state_from_zip(x["dest_zip"]) or "(unknown)"
        x["region"] = REGION_OF.get(x["state"], "(unknown)")
        d0, d1 = x["ship_date"], x["delivery_date"]
        x["transit"] = networkdays(d0, d1) - 1 if (d1 and d1 >= d0) else None
        x["in2"] = (1 if x["transit"] <= two else 0) if x["transit"] is not None else None
        x["inp"] = (1 if x["transit"] <= promise else 0) if x["transit"] is not None else None
        x["premium"] = 1 if x["tier"] in PREMIUM_TIERS else 0
        x["prem_brand"] = 1 if (x["premium"] and x["cust_expedited"] != "Y") else 0
        x["prem_cust"] = 1 if (x["premium"] and x["cust_expedited"] == "Y") else 0
        x["zone_lbl"] = f"Zone {x['zone']}" if x["zone"] is not None else "(no zone)"

    # lane reach (ground, by origin + zone)
    zr = {}
    for x in rows:
        if x["zone"] is None:
            continue
        k = (x["origin"], x["zone"])
        z = zr.setdefault(k, {"origin": x["origin"], "zone": x["zone"], "pkgs": 0, "g_n": 0, "g_2": 0, "g_p": 0,
                              "g_days": 0, "prem": 0})
        z["pkgs"] += 1
        if x["tier"] == "Ground" and x["transit"] is not None:
            z["g_n"] += 1
            z["g_2"] += x["in2"]
            z["g_p"] += x["inp"]
            z["g_days"] += x["transit"]
        z["prem"] += x["premium"]
    for z in zr.values():
        z["share2"] = share(z["g_2"], z["g_n"])
        z["sharep"] = share(z["g_p"], z["g_n"])
        z["avg_days"] = share(z["g_days"], z["g_n"])
        z["measured"] = z["g_n"] >= min_n
        z["reach2"] = (z["share2"] >= thr) if z["measured"] else (z["zone"] <= fz2)
        z["reachp"] = (z["sharep"] >= thr) if z["measured"] else (z["zone"] <= fzp)

    # orders (first package decides origin, state and channel; farthest package decides zone)
    orders = {}
    for x in rows:
        o = orders.setdefault(x["order_id"], {"id": x["order_id"], "pkgs": [], "origin": x["origin"],
                                               "state": x["state"], "region": x["region"], "channel": x["channel"]})
        o["pkgs"].append(x)
    for o in orders.values():
        ps = o["pkgs"]
        o["n"] = len(ps)
        zs = [p_["zone"] for p_ in ps if p_["zone"] is not None]
        o["zone"] = max(zs) if zs else None
        o["zone_lbl"] = f"Zone {o['zone']}" if o["zone"] is not None else "(no zone)"
        o["known"] = all(p_["transit"] is not None for p_ in ps)
        o["max_t"] = max(p_["transit"] for p_ in ps) if o["known"] else None
        yn = lambda c: ("Yes" if c else "No") if o["known"] else ""
        o["in1"] = yn(o["known"] and o["max_t"] <= 1)
        o["in2"] = yn(o["known"] and o["max_t"] <= two)
        o["in3"] = yn(o["known"] and o["max_t"] <= 3)
        o["inp"] = yn(o["known"] and o["max_t"] <= promise)
        o["late"] = max(0, o["max_t"] - promise) if o["known"] else None
        z = zr.get((o["origin"], o["zone"])) if o["zone"] is not None else None
        o["pot2"] = ("Yes" if z["reach2"] else "No") if z else ""
        o["prem_b"] = sum(p_["prem_brand"] for p_ in ps)
        o["prem_c"] = sum(p_["prem_cust"] for p_ in ps)
        o["prem2"] = ("Yes" if (o["in2"] == "Yes" and o["prem_b"] > 0) else "No") if o["known"] else ""
        o["needs"] = "Yes" if (o["prem2"] == "Yes" and o["pot2"] == "No") else ("No" if o["known"] else "")
        o["bucket"] = (str(o["max_t"]) if o["max_t"] < 6 else "6+") if o["known"] else None

    d0, d1 = min(x["ship_date"] for x in rows), max(x["ship_date"] for x in rows)
    return {"rows": rows, "orders": list(orders.values()), "zr": zr, "d0": d0, "d1": d1, "fzp": fzp}


def group_orders(orders, key):
    """Speed stats per group of orders (zone, origin, state, region, service...)."""
    g = defaultdict(list)
    for o in orders:
        g[o[key]].append(o)
    out = {}
    for k, os_ in g.items():
        kn = [o for o in os_ if o["known"]]
        kp = [o for o in os_ if o["pot2"] in ("Yes", "No")]
        out[k] = {"orders": len(os_), "known": len(kn),
                  "avg": share(sum(o["max_t"] for o in kn), len(kn)),
                  "in2": share(sum(1 for o in kn if o["in2"] == "Yes"), len(kn)),
                  "inp": share(sum(1 for o in kn if o["inp"] == "Yes"), len(kn)),
                  "miss2": sum(1 for o in kn if o["in2"] == "No"),
                  "missp": sum(1 for o in kn if o["inp"] == "No"),
                  "pot2": share(sum(1 for o in kp if o["pot2"] == "Yes"), len(kp)),
                  "prem2": sum(1 for o in kn if o["prem2"] == "Yes")}
    return out


def headline(m):
    orders = m["orders"]
    kn = [o for o in orders if o["known"]]
    kp = [o for o in orders if o["pot2"] in ("Yes", "No")]
    late = [o for o in kn if o["inp"] == "No"]
    in2 = [o for o in kn if o["in2"] == "Yes"]
    h = {
        "packages": len(m["rows"]), "orders": len(orders), "orders_with_dates": len(kn),
        "in1": share(sum(1 for o in kn if o["in1"] == "Yes"), len(kn)),
        "in2": share(len(in2), len(kn)),
        "in3": share(sum(1 for o in kn if o["in3"] == "Yes"), len(kn)),
        "inp": share(sum(1 for o in kn if o["inp"] == "Yes"), len(kn)),
        "pot2": share(sum(1 for o in kp if o["pot2"] == "Yes"), len(kp)),
        "late_orders": len(late),
        "avg_days_late": share(sum(o["late"] for o in late), len(late)),
        "prem2_orders": sum(1 for o in kn if o["prem2"] == "Yes"),
        "needs_orders": sum(1 for o in kn if o["needs"] == "Yes"),
        "cust_prem_orders": sum(1 for o in orders if o["prem_c"] > 0),
        "no_date_pkgs": sum(1 for x in m["rows"] if x["transit"] is None),
        "weeks": ((m["d1"] - m["d0"]).days + 1) / 7.0,
    }
    h["prem2_share_of_2day"] = share(h["prem2_orders"], len(in2))
    h["needs_share"] = share(h["needs_orders"], len(kn))
    h["gap"] = (h["in2"] - h["pot2"]) if (h["in2"] is not None and h["pot2"] is not None) else None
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


def write_workbook(path, m, smap, a, profile, params, brand):
    rows, orders, zr = m["rows"], m["orders"], m["zr"]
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
         "num", "Used only for lanes without enough delivery dates. 99 = every zone.")
    wa.column_dimensions["A"].width = 66
    wa.column_dimensions["B"].width = 13
    wa.column_dimensions["C"].width = 90
    wa.column_dimensions["D"].width = 18

    # ---------------- Regions reference
    wg = wb.create_sheet("Regions")
    wg["A1"] = "ZIP3 to state (approximate; a state typed in your export always wins)"
    wg["A1"].font = Font(name=FONT, bold=True, size=10, color="1F3A5F")
    for j, h in enumerate(["From ZIP3", "To ZIP3", "State"], start=1):
        hdr(wg.cell(row=2, column=j, value=h))
    for i, (lo, hi, st) in enumerate(ZIP3_RANGES, start=3):
        for j, v in enumerate((lo, hi, st), start=1):
            body(wg.cell(row=i, column=j, value=v), "000" if j < 3 else "General", blue=True)
    zlast = 2 + len(ZIP3_RANGES)
    for j, h in enumerate(["State", "Region"], start=5):
        hdr(wg.cell(row=2, column=j, value=h))
    states_sorted = sorted(REGION_OF)
    for i, st in enumerate(states_sorted, start=3):
        body(wg.cell(row=i, column=5, value=st), blue=True)
        body(wg.cell(row=i, column=6, value=REGION_OF[st]), blue=True)
    slast = 2 + len(states_sorted)
    for col, wdt in zip("ABCDEF", (10, 10, 8, 3, 8, 18)):
        wg.column_dimensions[col].width = wdt

    # ---------------- Package_Results layout
    in_keys = [k for k, *_ in SHIP_COLUMNS]
    L = {k: get_column_letter(i) for i, k in enumerate(in_keys, start=1)}
    calc = [
        ("tier", "Speed tier", None),
        ("state", "State", None),
        ("zone_lbl", "Zone label", None),
        ("transit", "Business days in transit", NUM0),
        ("in2", "Delivered within 2-day target (1/0)", NUM0),
        ("inp", "Delivered within promise (1/0)", NUM0),
        ("premium", "Premium service (1/0)", NUM0),
        ("prem_brand", "Premium you chose (1/0)", NUM0),
        ("prem_cust", "Premium the customer paid for (1/0)", NUM0),
    ]
    start = len(in_keys) + 1
    C = {k: get_column_letter(start + i) for i, (k, *_r) in enumerate(calc)}
    n_last = 2 + len(rows)
    P = lambda col: f"Package_Results!${col}$3:${col}${n_last}"
    PL = lambda key: P(L[key])
    PC = lambda key: P(C[key])

    # ---------------- Zone_Reach layout
    zr_keys = sorted(zr.keys(), key=lambda k: (k[0], k[1]))
    z_cols = [("key", "Key"), ("origin", "Ship-from location"), ("zone", "Zone"), ("pkgs", "Packages"),
              ("g_n", "Ground packages with a delivery date"), ("avg", "Ground avg business days"),
              ("g_2", "Ground within 2-day target"), ("share2", "Share within 2-day target"),
              ("g_p", "Ground within your promise"), ("sharep", "Share within promise"),
              ("basis", "Basis"), ("reach2", "Ground reaches in 2 days?"), ("reachp", "Ground reaches within promise?"),
              ("prem", "Premium packages")]
    Z = {k: get_column_letter(i) for i, (k, _h) in enumerate(z_cols, start=1)}
    z_last = 2 + max(len(zr_keys), 1)
    ZR = lambda key: f"Zone_Reach!${Z[key]}$3:${Z[key]}${z_last}"

    # ---------------- Orders layout
    o_cols = [("id", "Order ID", None), ("origin", "Ship-from location", None), ("state", "State", None),
              ("region", "Region", None), ("channel", "Sales channel", None), ("n", "Packages", NUM0),
              ("zone", "Zone (farthest package)", NUM0), ("zone_lbl", "Zone label", None),
              ("known", "All packages have a delivery date? (1/0)", NUM0),
              ("max_t", "Business days to deliver (last package)", NUM0),
              ("in1", "Within 1 day?", None), ("in2", "Within 2-day target?", None), ("in3", "Within 3 days?", None),
              ("inp", "Within promise?", None), ("late", "Business days past promise", NUM0),
              ("pot2", "Ground from this node reaches in 2 days?", None),
              ("prem_b", "Premium packages you chose", NUM0), ("prem_c", "Premium packages customer paid for", NUM0),
              ("prem2", "Hit 2 days using premium you chose?", None),
              ("needs", "...and ground from this node can't reach in 2 days?", None)]
    O = {k: get_column_letter(i) for i, (k, *_r) in enumerate(o_cols, start=1)}
    o_last = 1 + len(orders)
    OR = lambda key: f"Orders!${O[key]}$2:${O[key]}${o_last}"

    # =============== Package_Results sheet
    ws = wb.create_sheet("Package_Results", 0)
    ws.freeze_panes = "B3"
    ws.cell(row=1, column=1, value="YOUR SHIPMENT INPUTS (one row per package)")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_keys))
    hdr(ws.cell(row=1, column=1))
    ws.cell(row=1, column=start, value="CALCULATED (live formulas: change Assumptions, Service_Map or Regions and these update)")
    ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + len(calc) - 1)
    hdr(ws.cell(row=1, column=start), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(SHIP_COLUMNS, start=1):
        hdr(ws.cell(row=2, column=i, value=h))
        ws.column_dimensions[get_column_letter(i)].width = {"service": 22, "origin": 18}.get(k, 12)
    for i, (k, h, f) in enumerate(calc):
        hdr(ws.cell(row=2, column=start + i, value=h), CALC_HEADER_FILL)
        ws.column_dimensions[C[k]].width = 12
    ws.row_dimensions[2].height = 62
    in_fmt = {"ship_date": "yyyy-mm-dd", "delivery_date": "yyyy-mm-dd", "zone": "0", "dest_zip": "@"}

    def pformulas(n):
        x = lambda k: f"{L[k]}{n}"
        c = lambda k: f"{C[k]}{n}"
        f = {}
        f["tier"] = f'=IFERROR(VLOOKUP({x("service")},Service_Map!$A:$B,2,FALSE),"Other")'
        z3 = f'VALUE(LEFT({x("dest_zip")}&"",3))'
        rng = f"Regions!$A$3:$C${zlast}"
        f["state"] = (f'=IF(TRIM({x("dest_state")}&"")<>"",UPPER(TRIM({x("dest_state")}&"")),'
                      f'IFERROR(IF({z3}<=VLOOKUP({z3},{rng},2,TRUE),VLOOKUP({z3},{rng},3,TRUE),"(unknown)"),"(unknown)"))')
        f["zone_lbl"] = f'=IF(ISNUMBER({x("zone")}),"Zone "&{x("zone")},"(no zone)")'
        f["transit"] = (f'=IF(AND(ISNUMBER({x("ship_date")}),ISNUMBER({x("delivery_date")})),'
                        f'IF({x("delivery_date")}>={x("ship_date")},NETWORKDAYS({x("ship_date")},{x("delivery_date")})-1,""),"")')
        f["in2"] = f'=IF(ISNUMBER({c("transit")}),IF({c("transit")}<={A["two_day"]},1,0),"")'
        f["inp"] = f'=IF(ISNUMBER({c("transit")}),IF({c("transit")}<={A["promise_days"]},1,0),"")'
        f["premium"] = f'=IF(OR({c("tier")}="3-Day",{c("tier")}="2-Day",{c("tier")}="Overnight"),1,0)'
        cust = f'UPPER(TRIM({x("cust_expedited")}&""))="Y"'
        f["prem_brand"] = f'=IF(AND({c("premium")}=1,NOT({cust})),1,0)'
        f["prem_cust"] = f'=IF(AND({c("premium")}=1,{cust}),1,0)'
        return f

    for idx, rec in enumerate(rows):
        n = 3 + idx
        for j, k in enumerate(in_keys, start=1):
            val = rec.get(k)
            body(ws.cell(row=n, column=j, value=val), in_fmt.get(k, "General"), blue=True)
        fs = pformulas(n)
        for ci, (k, h, fmt) in enumerate(calc):
            body(ws.cell(row=n, column=start + ci, value=fs[k]), fmt or "General")
    ws.conditional_formatting.add(f"{C['in2']}3:{C['in2']}{n_last}",
                                  FormulaRule(formula=[f"{C['in2']}3=0"], fill=PatternFill("solid", fgColor="F8CBAD")))
    ws.auto_filter.ref = f"A2:{C['prem_cust']}{n_last}"

    # =============== Orders sheet
    wo = wb.create_sheet("Orders", 1)
    wo.freeze_panes = "B2"
    for i, (k, h, f) in enumerate(o_cols, start=1):
        hdr(wo.cell(row=1, column=i, value=h), HEADER_FILL if k == "id" else CALC_HEADER_FILL)
        wo.column_dimensions[get_column_letter(i)].width = {"origin": 18, "id": 14, "region": 14}.get(k, 11)
    wo.row_dimensions[1].height = 70
    for idx, o in enumerate(sorted(orders, key=lambda o: o["id"])):
        n = 2 + idx
        q = lambda k: f"{O[k]}{n}"
        first = lambda key: f'INDEX({key},MATCH({q("id")},{PL("order_id")},0))'
        yn = lambda cond: f'=IF({q("known")}=1,IF({cond},"Yes","No"),"")'
        f = {
            "id": o["id"],
            "origin": f"={first(PL('origin'))}",
            "state": f"={first(PC('state'))}",
            "region": f'=IFERROR(VLOOKUP({q("state")},Regions!$E$3:$F${slast},2,FALSE),"(unknown)")',
            "channel": f'={first(PL("channel"))}&""',
            "n": f'=COUNTIF({PL("order_id")},{q("id")})',
            "zone": f'=IF(_xlfn.MAXIFS({PL("zone")},{PL("order_id")},{q("id")})>0,_xlfn.MAXIFS({PL("zone")},{PL("order_id")},{q("id")}),"")',
            "zone_lbl": f'=IF(ISNUMBER({q("zone")}),"Zone "&{q("zone")},"(no zone)")',
            "known": f'=IF(COUNTIFS({PL("order_id")},{q("id")},{PC("transit")},">=0")={q("n")},1,0)',
            "max_t": f'=IF({q("known")}=1,_xlfn.MAXIFS({PC("transit")},{PL("order_id")},{q("id")}),"")',
            "in1": yn(f'{q("max_t")}<=1'),
            "in2": yn(f'{q("max_t")}<={A["two_day"]}'),
            "in3": yn(f'{q("max_t")}<=3'),
            "inp": yn(f'{q("max_t")}<={A["promise_days"]}'),
            "late": f'=IF({q("known")}=1,MAX(0,{q("max_t")}-{A["promise_days"]}),"")',
            "pot2": (f'=IF(ISNUMBER({q("zone")}),IFERROR(INDEX({ZR("reach2")},MATCH({q("origin")}&"|"&{q("zone")},'
                     f'{ZR("key")},0)),""),"")'),
            "prem_b": f'=SUMIFS({PC("prem_brand")},{PL("order_id")},{q("id")})',
            "prem_c": f'=SUMIFS({PC("prem_cust")},{PL("order_id")},{q("id")})',
            "prem2": f'=IF({q("known")}=1,IF(AND({q("in2")}="Yes",{q("prem_b")}>0),"Yes","No"),"")',
            "needs": f'=IF({q("known")}=1,IF(AND({q("prem2")}="Yes",{q("pot2")}="No"),"Yes","No"),"")',
        }
        for i, (k, h, fmt) in enumerate(o_cols, start=1):
            body(wo.cell(row=n, column=i, value=f[k]), fmt or "General", blue=(k == "id"))
    wo.auto_filter.ref = f"A1:{O['needs']}{o_last}"

    # =============== Zone_Reach sheet
    wz = wb.create_sheet("Zone_Reach", 2)
    wz.freeze_panes = "D3"
    wz["A1"] = ("Does ground get there in time? Measured from your own delivery dates where a lane has enough "
                "ground packages; otherwise the rule of thumb on the Assumptions tab.")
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
            "avg": f'=IFERROR(AVERAGEIFS({PC("transit")},{g}),"")',
            "g_2": f'=COUNTIFS({g},{PC("in2")},1)',
            "share2": f'=IF({zc("g_n")}>0,{zc("g_2")}/{zc("g_n")},"")',
            "g_p": f'=COUNTIFS({g},{PC("inp")},1)',
            "sharep": f'=IF({zc("g_n")}>0,{zc("g_p")}/{zc("g_n")},"")',
            "basis": f'=IF({zc("g_n")}>={A["min_measured"]},"Measured","Rule of thumb")',
            "reach2": (f'=IF({zc("g_n")}>={A["min_measured"]},IF({zc("share2")}>={A["reach_eff"]},"Yes","No"),'
                       f'IF({zc("zone")}<={A["fallback_2day_zone"]},"Yes","No"))'),
            "reachp": (f'=IF({zc("g_n")}>={A["min_measured"]},IF({zc("sharep")}>={A["reach_eff"]},"Yes","No"),'
                       f'IF({zc("zone")}<={A["fallback_p"]},"Yes","No"))'),
            "prem": f'=SUMIFS({PC("premium")},{crit})',
        }
        fm = {"pkgs": NUM0, "g_n": NUM0, "g_2": NUM0, "g_p": NUM0, "share2": PCT0, "sharep": PCT0, "zone": "0",
              "avg": NUM1, "prem": NUM0}
        for i, (k, h) in enumerate(z_cols, start=1):
            body(wz.cell(row=n, column=i, value=f[k]), fm.get(k, "General"), blue=k in ("origin", "zone"))
    for col in ("reach2", "reachp"):
        rg = f"{Z[col]}3:{Z[col]}{z_last}"
        wz.conditional_formatting.add(rg, FormulaRule(formula=[f'{Z[col]}3="Yes"'], fill=PatternFill("solid", fgColor="C6EFCE")))
        wz.conditional_formatting.add(rg, FormulaRule(formula=[f'{Z[col]}3="No"'], fill=PatternFill("solid", fgColor="F8CBAD")))

    # =============== By_State sheet (ranked by orders that missed 2 days, as run; numbers live)
    bs = wb.create_sheet("By_State", 3)
    bs.freeze_panes = "B3"
    bs["A1"] = ("Where you fall short, state by state. Ranked by orders that took longer than 2 business days (order as run; "
                "the numbers are live).")
    bs["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    sheads = ["State", "Region", "Orders", "Orders with a delivery date", "Avg business days", "Within 2 days",
              "Orders over 2 days", "Within promise", "Orders past promise", "Ground from the shipping node reaches in 2 days",
              "Hit 2 days using premium you chose", "Main ship-from location"]
    for j, h in enumerate(sheads, start=1):
        hdr(bs.cell(row=2, column=j, value=h), HEADER_FILL if j <= 2 else CALC_HEADER_FILL)
    bs.row_dimensions[2].height = 58
    gs = group_orders(orders, "state")
    main_origin = {}
    for st in gs:
        c_ = Counter(o["origin"] for o in orders if o["state"] == st)
        main_origin[st] = c_.most_common(1)[0][0]
    st_keys = sorted(gs, key=lambda s: (-gs[s]["miss2"], s))
    for i, st in enumerate(st_keys):
        n = 3 + i
        a_ = f"$A{n}"
        so = f'{OR("state")},{a_}'
        vals = [st, f'=IFERROR(VLOOKUP(A{n},Regions!$E$3:$F${slast},2,FALSE),"(unknown)")',
                f"=COUNTIF({OR('state')},{a_})",
                f"=COUNTIFS({so},{OR('known')},1)",
                f'=IFERROR(AVERAGEIFS({OR("max_t")},{so},{OR("known")},1),"")',
                f'=IFERROR(COUNTIFS({so},{OR("in2")},"Yes")/D{n},"")',
                f'=COUNTIFS({so},{OR("in2")},"No")',
                f'=IFERROR(COUNTIFS({so},{OR("inp")},"Yes")/D{n},"")',
                f'=COUNTIFS({so},{OR("inp")},"No")',
                f'=IFERROR(COUNTIFS({so},{OR("pot2")},"Yes")/(COUNTIFS({so},{OR("pot2")},"Yes")+COUNTIFS({so},{OR("pot2")},"No")),"")',
                f'=COUNTIFS({so},{OR("prem2")},"Yes")',
                main_origin[st]]
        fm = ["General", "General", NUM0, NUM0, NUM1, PCT0, NUM0, PCT0, NUM0, PCT0, NUM0, "General"]
        for j, (v, fmt) in enumerate(zip(vals, fm), start=1):
            body(bs.cell(row=n, column=j, value=v), fmt, bold=(j == 1))
    for col, wdt in zip("ABCDEFGHIJKL", (10, 16, 9, 12, 11, 10, 11, 10, 11, 16, 14, 20)):
        bs.column_dimensions[col].width = wdt
    bs.auto_filter.ref = f"A2:L{2 + max(len(st_keys), 1)}"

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
    sm["A1"] = "2-Day Delivery Reach"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = (f"{brand}  ·  {len(rows):,} packages shipped {m['d0']:%b %d, %Y} to {m['d1']:%b %d, %Y}")
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = ("Business days from ship date to delivery date, weekends excluded. An order counts when its last package arrives. "
                "Caveats are on the Notes tab.")
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    r = 5
    hdr(sm.cell(row=r, column=1, value="Headline"))
    hdr(sm.cell(row=r, column=2, value="Value"))
    sm.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    hdr(sm.cell(row=r, column=3, value="What it means"))
    known = f"COUNTIF({OR('known')},1)"
    oy = lambda col: f'COUNTIF({OR(col)},"Yes")'
    kpis = [
        ("Orders", f"=COUNTA({OR('id')})", NUM0, ""),
        ("Orders with a delivery date for every package", f"={known}", NUM0, "Speed shares below use these orders only"),
        ("Delivered within 1 business day", f'=IFERROR({oy("in1")}/{known},"")', PCT0, ""),
        ("Delivered within the 2-day target", f'=IFERROR({oy("in2")}/{known},"")', PCT0, "Target on the Assumptions tab"),
        ("Delivered within 3 business days", f'=IFERROR({oy("in3")}/{known},"")', PCT0, ""),
        ("Delivered within your promise", f'=IFERROR({oy("inp")}/{known},"")', PCT0, "Promise from the Brand_Profile tab"),
        ("Orders where ground from their node reaches in 2 days",
         f'=IFERROR({oy("pot2")}/({oy("pot2")}+COUNTIF({OR("pot2")},"No")),"")', PCT0,
         "The 2-day reach your current warehouses give you on plain ground (Zone_Reach tab)"),
        ("Orders past your promise", f'=COUNTIF({OR("inp")},"No")', NUM0, ""),
        ("   average business days late", f'=IFERROR(AVERAGEIF({OR("inp")},"No",{OR("late")}),"")', NUM1, ""),
        ("Orders that hit 2 days using a premium service you chose", f'={oy("prem2")}', NUM0,
         "2-Day, 3-Day or Overnight not paid for by the customer"),
        ("   share of all orders delivered in 2 days", f'=IFERROR(B15/{oy("in2")},"")', PCT0, ""),
        ("   of which ground from that node can't reach in 2 days", f'={oy("needs")}', NUM0,
         "These orders rely on premium service for their speed"),
        ("Orders where the customer paid for faster shipping", f'=COUNTIF({OR("prem_c")},">0")', NUM0, ""),
        ("Packages with no delivery date", f"=COUNTA({PL('order_id')})-COUNT({PC('transit')})", NUM0,
         "Their orders are left out of speed shares"),
    ]
    for i, (lab, f, fmt, note) in enumerate(kpis, start=r + 1):
        body(sm.cell(row=i, column=1, value=lab), bold=True)
        body(sm.cell(row=i, column=2, value=f), fmt)
        sm.merge_cells(start_row=i, start_column=3, end_row=i, end_column=6)
        c = sm.cell(row=i, column=3, value=note)
        c.font = Font(name=FONT, size=9, color="595959")
    assert sm.cell(row=15, column=1).value.startswith("Orders that hit 2 days")
    r = r + 1 + len(kpis) + 1

    def table(r0, title, heads, keys, fns, fmts):
        sm.cell(row=r0, column=1, value=title).font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
        for j, h in enumerate(heads, start=1):
            hdr(sm.cell(row=r0 + 1, column=j, value=h))
        sm.row_dimensions[r0 + 1].height = 46
        for i, kv in enumerate(keys):
            n = r0 + 2 + i
            body(sm.cell(row=n, column=1, value=kv), bold=True)
            for j, (fn, fmt) in enumerate(zip(fns, fmts), start=2):
                body(sm.cell(row=n, column=j, value=fn(n)), fmt)
        return r0 + 2 + len(keys) + 1

    # distribution
    def dist_count(n):
        return (f'=COUNTIFS({OR("known")},1,{OR("max_t")},">=6")' if sm.cell(row=n, column=1).value == "6+"
                else f'=COUNTIFS({OR("known")},1,{OR("max_t")},VALUE($A{n}))')
    r0 = r
    r = table(r, "How long orders took (business days, last package)",
              ["Business days", "Orders", "Share of orders", "Cumulative share"],
              DAY_BUCKETS,
              [dist_count, lambda n: f'=IFERROR(B{n}/{known},"")',
               lambda n: f'=SUM($C${r0 + 2}:C{n})'],
              [NUM0, PCT0, PCT0])

    def grp(col, n, what):
        a_ = f"$A{n}"
        so = f"{OR(col)},{a_}"
        kn = f"COUNTIFS({so},{OR('known')},1)"
        return {
            "orders": f"=COUNTIF({OR(col)},{a_})",
            "avg": f'=IFERROR(AVERAGEIFS({OR("max_t")},{so},{OR("known")},1),"")',
            "in2": f'=IFERROR(COUNTIFS({so},{OR("in2")},"Yes")/{kn},"")',
            "inp": f'=IFERROR(COUNTIFS({so},{OR("inp")},"Yes")/{kn},"")',
            "pot2": f'=IFERROR(COUNTIFS({so},{OR("pot2")},"Yes")/(COUNTIFS({so},{OR("pot2")},"Yes")+COUNTIFS({so},{OR("pot2")},"No")),"")',
            "miss2": f'=COUNTIFS({so},{OR("in2")},"No")',
            "prem2": f'=COUNTIFS({so},{OR("prem2")},"Yes")',
        }[what]

    std_heads = ["Orders", "Avg business days", "Within 2 days", "Within promise",
                 "Ground from the node reaches in 2 days", "Orders over 2 days", "Hit 2 days using premium you chose"]
    std_what = ["orders", "avg", "in2", "inp", "pot2", "miss2", "prem2"]
    std_fmt = [NUM0, NUM1, PCT0, PCT0, PCT0, NUM0, NUM0]
    zlabels = sorted({o["zone_lbl"] for o in orders},
                     key=lambda s: (s == "(no zone)", int(s.split()[1]) if s != "(no zone)" else 0))
    r = table(r, "By zone (zone of the farthest package in the order)", ["Zone"] + std_heads, zlabels,
              [lambda n, w=w: grp("zone_lbl", n, w) for w in std_what], std_fmt)
    origins = sorted({o["origin"] for o in orders})
    r = table(r, "By ship-from location", ["Ship-from location"] + std_heads, origins,
              [lambda n, w=w: grp("origin", n, w) for w in std_what], std_fmt)
    regs = [g for g in REGIONS + ["(unknown)"] if any(o["region"] == g for o in orders)]
    r = table(r, "By destination region (state by state on the By_State tab)", ["Region"] + std_heads, regs,
              [lambda n, w=w: grp("region", n, w) for w in std_what], std_fmt)
    svcs_p = sorted({x["service"] for x in rows})
    r = table(r, "By carrier service (packages)",
              ["Service", "Packages", "Speed tier", "Avg business days", "Within 2 days", "Within promise"],
              svcs_p,
              [lambda n: f"=COUNTIF({PL('service')},$A{n})",
               lambda n: f'=IFERROR(VLOOKUP($A{n},Service_Map!$A:$B,2,FALSE),"Other")',
               lambda n: f'=IFERROR(AVERAGEIF({PL("service")},$A{n},{PC("transit")}),"")',
               lambda n: f'=IFERROR(SUMIF({PL("service")},$A{n},{PC("in2")})/COUNTIFS({PL("service")},$A{n},{PC("in2")},">=0"),"")',
               lambda n: f'=IFERROR(SUMIF({PL("service")},$A{n},{PC("inp")})/COUNTIFS({PL("service")},$A{n},{PC("inp")},">=0"),"")'],
              [NUM0, "General", NUM1, PCT0, PCT0])
    sm.column_dimensions["A"].width = 46
    for col in "BCDEFGH":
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
    sp.column_dimensions["B"].width = 40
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

    for nm in ("Assumptions", "Regions", "Brand_Profile", "Notes"):
        wb.move_sheet(nm, offset=len(wb.sheetnames))
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# --------------------------------------------------------------------------- shared text
HOW_BUILT = [
    "Business days in transit = weekdays from ship date to delivery date, minus 1 (Excel NETWORKDAYS - 1). Shipped Monday, delivered "
    "Wednesday = 2. Holidays are not excluded.",
    "An order counts as delivered when its last package arrives. Orders with any package missing a delivery date are left out of speed shares.",
    "Ground reach: for each ship-from location and zone (a lane), the share of ground packages that arrived within the target. When a lane has "
    "enough ground packages with delivery dates it is measured; otherwise the rule of thumb on the Assumptions tab decides. 'Reaches' means "
    "the share is at or above the threshold set by your strictness answer.",
    "Orders where ground reaches in 2 days = orders going to a lane where ground from the node they actually shipped from reaches in 2 days. "
    "It shows what plain ground from your current warehouses can do, whichever service was used.",
    "Hit 2 days using premium you chose = order delivered within 2 days with at least one 3-Day, 2-Day or Overnight package that the "
    "customer didn't pay to speed up. If ground from that node can't reach the lane in 2 days, the order relies on premium for its speed.",
    "State comes from the state column if filled, otherwise from the first three digits of the ZIP (Regions tab). Regions are US Census regions.",
]
CAVEATS = [
    "Speed is measured from the ship date, not the order date. Time spent picking and packing before the label is printed isn't counted.",
    "Ground reach is measured from the lanes you shipped in this period. A lane with few ground packages falls back to a rough rule of thumb "
    "(dated Nov 2026, editable on the Assumptions tab).",
    "A peak-season quarter, weather or a carrier disruption slows delivery; the result shows what happened, not what usually happens.",
    "Zones are carrier distance bands from one ship-from ZIP, so the same zone can take different times from different warehouses.",
    "ZIP-to-state is approximate for a few prefixes that cross state lines. A state in the export always wins.",
    "If customers can pay for speed but the export doesn't mark it, premium services you chose are overstated.",
]
NOT_INCLUDED = [
    "Delivery cost and dim weight: what does each order cost to deliver, and where are you paying for box size or premium services you "
    "don't need? (covered by the Delivery Cost per Order skill)",
    "Warehouse locations: would a second or different ship-from location put more customers within 2 days, and would it pay for itself?",
    "Carrier negotiation: would another carrier, a regional carrier or a different ground service get there faster at your volume?",
    "Returns: how quickly do returns travel back and get processed, and how does that affect stock?",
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

    def avg(v):
        return f"{v:.1f}" if isinstance(v, (int, float)) else "-"

    t = doc.add_paragraph()
    run = t.add_run("2-Day Delivery Reach")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  {h['packages']:,} packages, {h['orders']:,} orders shipped "
                     f"{m['d0']:%b %d} to {m['d1']:%b %d, %Y} ({h['weeks']:.0f} weeks)")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    promise = pmap["promise_days"]
    gz = group_orders(orders, "zone_lbl")
    go = group_orders(orders, "origin")
    gs = group_orders(orders, "state")
    gr = group_orders(orders, "region")

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    lines = []
    if h["in2"] is not None:
        lines.append(f"{pct(h['in2'])} of orders arrived within 2 business days, and {pct(h['inp'])} within your "
                     f"{promise:.0f}-day promise ({h['orders_with_dates']:,} orders with delivery dates).")
        lines.append(f"On plain ground from the warehouse each order shipped from, {pct(h['pot2'])} of orders are in lanes ground "
                     "reaches in 2 days. That is the 2-day reach your current network gives you without paying for faster services.")
        if h["prem2_orders"]:
            lines.append(f"{h['prem2_orders']:,} orders ({pct(h['prem2_share_of_2day'])} of those delivered in 2 days) got there with a "
                         f"premium service you chose. For {h['needs_orders']:,} of them, ground from that warehouse can't reach the lane "
                         "in 2 days, so their speed depends on premium service.")
        if h["late_orders"]:
            lines.append(f"{h['late_orders']:,} orders arrived after your promise, on average {h['avg_days_late']:.1f} business days late.")
    else:
        lines.append(f"The export has no delivery dates, so actual speed can't be measured. By the rule of thumb on the Assumptions "
                     f"tab, {pct(h['pot2'])} of orders are in lanes ground reaches in 2 days from the warehouse they shipped from. "
                     "Add delivery dates to measure it.")
    for l in lines:
        doc.add_paragraph(l)

    # 2 Distribution
    if h["orders_with_dates"]:
        doc.add_heading("2. How long orders took", level=1)
        kn = [o for o in orders if o["known"]]
        cnt = Counter(o["bucket"] for o in kn)
        cum, data = 0, []
        for b in DAY_BUCKETS:
            cum += cnt.get(b, 0)
            data.append([b, f"{cnt.get(b, 0):,}", pct(cnt.get(b, 0) / len(kn)), pct(cum / len(kn))])
        table(["Business days", "Orders", "Share", "Cumulative"], data, [1.2, 1.0, 1.0, 1.0])

    # 3 Zone
    doc.add_heading("3. Speed by zone", level=1)
    zl = sorted([k for k in gz if k != "(no zone)"], key=lambda s: int(s.split()[1]))
    table(["Zone", "Orders", "Avg days", "Within 2 days", "Within promise", "Ground reaches in 2 days"],
          [[k, f"{gz[k]['orders']:,}", avg(gz[k]["avg"]), pct(gz[k]["in2"]), pct(gz[k]["inp"]), pct(gz[k]["pot2"])] for k in zl],
          [0.8, 0.8, 0.8, 1.0, 1.0, 1.5])

    # 4 Origin
    doc.add_heading("4. What each warehouse reaches by ground", level=1)
    orows = []
    for og in sorted(go):
        reach = sorted(z["zone"] for z in zr.values() if z["origin"] == og and z["reach2"])
        g = go[og]
        orows.append([og, f"{g['orders']:,}", avg(g["avg"]), pct(g["in2"]), pct(g["pot2"]),
                      ", ".join(str(z) for z in reach) or "none"])
    table(["Ship-from", "Orders", "Avg days", "Within 2 days", "Ground reaches in 2 days", "Zones ground covers in 2 days"],
          orows, [1.4, 0.7, 0.7, 0.9, 1.2, 1.7])
    measured = sum(1 for z in zr.values() if z["measured"])
    if measured == len(zr):
        doc.add_paragraph(f"All {len(zr)} lanes (ship-from and zone) had enough ground deliveries to be measured from your own data.")
    else:
        doc.add_paragraph(f"{measured} of {len(zr)} lanes had enough ground deliveries to be measured; the rest use the rule of "
                          "thumb on the Assumptions tab.")

    # 5 Where you fall short
    doc.add_heading("5. Where you fall short", level=1)
    slow = sorted([z for z in zr.values() if not z["reach2"]], key=lambda z: -z["pkgs"])[:5]
    if slow:
        doc.add_paragraph("Busiest lanes where ground does not reach in 2 days:")
        table(["Lane", "Packages", "Ground avg days", "Ground within 2 days", "Basis"],
              [[f"{z['origin']} to Zone {z['zone']}", f"{z['pkgs']:,}", avg(z["avg_days"]), pct(z["share2"]),
                "Measured" if z["measured"] else "Rule of thumb"] for z in slow], [2.4, 0.9, 1.1, 1.2, 1.1])
    rl = [g for g in REGIONS + ["(unknown)"] if g in gr]
    table(["Region", "Orders", "Within 2 days", "Orders over 2 days", "Within promise", "Ground reaches in 2 days"],
          [[g, f"{gr[g]['orders']:,}", pct(gr[g]["in2"]), f"{gr[g]['miss2']:,}", pct(gr[g]["inp"]), pct(gr[g]["pot2"])] for g in rl],
          [1.4, 0.8, 1.0, 1.1, 1.0, 1.4])
    minn = a["min_state_orders"]
    top = sorted([s for s in gs if gs[s]["known"] >= minn and s != "(unknown)"], key=lambda s: -gs[s]["miss2"])[:8]
    if top:
        doc.add_paragraph(f"States with the most orders over 2 days (at least {minn:.0f} orders with delivery dates):")
        table(["State", "Orders", "Avg days", "Within 2 days", "Orders over 2 days", "Orders past promise"],
              [[s, f"{gs[s]['orders']:,}", avg(gs[s]["avg"]), pct(gs[s]["in2"]), f"{gs[s]['miss2']:,}", f"{gs[s]['missp']:,}"]
               for s in top], [0.8, 0.8, 0.8, 1.0, 1.2, 1.2])

    # 6 Premium reliance
    doc.add_heading("6. Speed that depends on premium services", level=1)
    if h["prem2_orders"]:
        dep = defaultdict(int)
        for o in orders:
            if o["needs"] == "Yes":
                dep[(o["origin"], o["zone"])] += 1
        doc.add_paragraph(f"{h['prem2_orders']:,} orders reached customers within 2 days on a 3-Day, 2-Day or Overnight service you "
                          f"chose. {h['needs_orders']:,} of them ({pct(h['needs_share'])} of all orders with delivery dates) went to lanes "
                          "where ground from that warehouse doesn't reach in 2 days: on ground they would most likely have arrived later.")
        if dep:
            table(["Lane", "Orders that rely on premium for 2 days"],
                  [[f"{k[0]} to Zone {k[1]}", f"{v:,}"] for k, v in sorted(dep.items(), key=lambda kv: -kv[1])[:6]], [3.0, 2.0])
        if profile.get("cust_choice") == "Yes, but the export doesn't mark them":
            doc.add_paragraph("Customers can pay for faster shipping but the export doesn't mark those orders, so some premium "
                              "service counted here was the customer's choice.")
    else:
        doc.add_paragraph("No order reached 2 days on a premium service you chose.")
    if h["cust_prem_orders"]:
        doc.add_paragraph(f"Separately, customers paid for faster shipping on {h['cust_prem_orders']:,} orders.")

    # 7 Profile
    doc.add_heading("7. How your answers shaped the check", level=1)
    items = [
        f"Promise '{profile.get('promise', '3-5 business days')}': 'within promise' means {promise:.0f} business days or less.",
        f"Strictness: ground counts as reaching a lane when at least {pmap['reach_eff']:.0%} of its ground packages arrive in time.",
        f"Customers paying for speed: '{profile.get('cust_choice', 'No, we choose the service')}'. Packages marked Y are counted "
        "as the customer's choice, not yours.",
    ]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    doc.add_heading("8. How the numbers are built", level=1)
    bullets(HOW_BUILT)
    doc.add_heading("9. Caveats", level=1)
    bullets(CAVEATS)
    doc.add_heading("10. What this skill does not include", level=1)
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
        print(json.dumps({"error": "No usable shipment rows found (rows starting with EXAMPLE are skipped; ship date is required)."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, d in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}

    m = compute(rows, smap, assumptions, p)
    h = headline(m)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Two_day_reach_results.xlsx")
    memo = os.path.join(args.out_dir, "Two_day_reach_memo.docx")
    write_workbook(xlsx, m, smap, assumptions, profile, params, args.brand)
    write_memo(memo, m, h, assumptions, profile, params, args.brand)

    r2 = lambda v: round(v, 4) if isinstance(v, float) else v
    lanes = {}
    for z in m["zr"].values():
        lanes[f"{z['origin']} | Zone {z['zone']}"] = {
            "packages": z["pkgs"], "ground_with_dates": z["g_n"], "share_2day": r2(z["share2"]),
            "share_promise": r2(z["sharep"]), "basis": "Measured" if z["measured"] else "Rule of thumb",
            "reach_2day": z["reach2"], "reach_promise": z["reachp"]}
    gs = group_orders(m["orders"], "state")
    top_states = sorted([s for s in gs if gs[s]["known"] >= assumptions["min_state_orders"] and s != "(unknown)"],
                        key=lambda s: -gs[s]["miss2"])[:8]
    summary = {"workbook": xlsx, "memo": memo, "warnings": warnings, "defaulted_answers": profile["_defaulted"],
               "parameters": {k: r2(v) for k, v in p.items()},
               "headline": {k: r2(v) for k, v in h.items()},
               "lanes": lanes,
               "states_most_over_2_days": {s: {"orders": gs[s]["orders"], "within_2": r2(gs[s]["in2"]),
                                               "over_2": gs[s]["miss2"], "past_promise": gs[s]["missp"]} for s in top_states}}
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
