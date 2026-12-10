"""Cover & Reorder Check: which SKUs will stock out or pile up at each location, given real lead times.

Reads the filled input template, applies the brand's profile answers, and writes:
  1. <out_dir>/Cover_reorder_results.xlsx  live, formula-driven workbook
  2. <out_dir>/Cover_reorder_memo.docx     short memo: bottom line, lists, caveats, what's not included
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"] [--as-of YYYY-MM-DD]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"service_level": "95%", "review_weeks": 4, "max_cover": 26, "default_lt": 10, "transfer_weeks": 2, "cost_of_capital": 0.1}
"""
import argparse
import datetime as dt
import json
import math
import os
import statistics
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (INV_COLUMNS, PO_COLUMNS, PROFILE_QUESTIONS, SALES_COLUMNS, SKU_COLUMNS, TEMPLATE_ASSUMPTIONS,
                    WEEKS, derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0", "num1": "#,##0.0", "num2": "0.00", "date": "yyyy-mm-dd"}
STATUSES = ["Stockout risk", "Reorder now", "Overstock", "No sales, stock held", "Healthy", "Reserve", "Inactive"]
STATUS_ORDER = {s: i for i, s in enumerate(STATUSES)}
STATUS_FILL = {"Stockout risk": "F8CBAD", "Reorder now": "FFEB9C", "Overstock": "DDEBF7",
               "No sales, stock held": "E4DFEC", "Healthy": "C6EFCE", "Reserve": "EDEDED", "Inactive": "EDEDED"}
NONE = 999  # "no stock on the way" / "infinite cover" marker, same as the workbook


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


def _s(v):
    return str(v).strip() if v is not None else ""


def xround(x, d=0):
    """Excel ROUND (half away from zero)."""
    m = 10 ** d
    return math.floor(abs(x) * m + 0.5) / m * (1 if x >= 0 else -1)


def money(v):
    return f"${v:,.0f}" if v >= 0 else f"-${-v:,.0f}"


def wk(v):
    return "none" if v >= NONE else f"{v:.1f}"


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
        sku = _s(rec.get("sku"))
        if not sku or sku.upper().startswith(skip_prefix):
            continue
        rec["sku"] = sku
        rows.append(rec)
    return rows, set(col_map.values())


def read_input(path):
    wb = load_workbook(path, data_only=True)
    out, missing = {}, []
    for tab, cols in (("SKU_Master", SKU_COLUMNS), ("Inventory_by_Location", INV_COLUMNS),
                      ("Sales_by_Location", SALES_COLUMNS), ("Purchase_Orders", PO_COLUMNS)):
        if tab not in wb.sheetnames:
            out[tab] = []
            missing.append(f"tab {tab}")
            continue
        rows, found = _read_table(wb[tab], cols)
        out[tab] = rows
        missing += [f"{tab}: {h}" for k, h, req, _ in cols if req and k not in found]
    for r in out["Inventory_by_Location"] + out["Sales_by_Location"]:
        r["location"] = _s(r.get("location")) or "(blank)"
    for r in out["Inventory_by_Location"]:
        r["loc_type"] = _s(r.get("loc_type"))
        r["feeds"] = _s(r.get("feeds"))
    for r in out["Purchase_Orders"]:
        r["destination"] = _s(r.get("destination"))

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
    return out, assumptions, profile, missing


def data_checks(d, missing, as_of):
    w = []
    if missing:
        w.append("Required tabs or columns not found (check header names): " + ", ".join(missing))
    skus = {k["sku"] for k in d["SKU_Master"]}
    inv, sales, pos = d["Inventory_by_Location"], d["Sales_by_Location"], d["Purchase_Orders"]
    used = {r["sku"] for r in inv + sales + pos}
    nomaster = sorted(used - skus)
    if nomaster:
        w.append(f"{len(nomaster)} SKU(s) are not on SKU_Master, so they have no system lead time, MOQ or cost: "
                 + ", ".join(nomaster[:15]) + (" ..." if len(nomaster) > 15 else ""))
    inv_keys = {(r["sku"], r["location"]) for r in inv}
    sale_keys = {(r["sku"], r["location"]) for r in sales}
    for k in sorted(sale_keys - inv_keys):
        w.append(f"{k[0]} @ {k[1]}: sales but no Inventory_by_Location row, treated as 0 on hand.")
    feeders = {(r["sku"], r["location"]) for r in inv if r["feeds"]}
    for r in inv:
        if r["feeds"] and (r["sku"], r["feeds"]) not in inv_keys | sale_keys:
            w.append(f"{r['sku']} @ {r['location']}: feeds '{r['feeds']}', but that SKU has no row at '{r['feeds']}'.")
        if not r["feeds"] and r["loc_type"] == "AWD":
            w.append(f"{r['sku']} @ {r['location']}: AWD row with no 'Feeds location'. It will be judged on its own sales.")
        if r["loc_type"] and r["loc_type"] not in ("FBA", "AWD", "3PL", "Own warehouse", "Retail / other"):
            w.append(f"{r['sku']} @ {r['location']}: location type '{r['loc_type']}' not recognised.")
        if not _isnum(r.get("on_hand")):
            w.append(f"{r['sku']} @ {r['location']}: on hand blank, treated as 0.")
        if _num(r.get("on_hand")) < 0 or _num(r.get("inbound")) < 0:
            w.append(f"{r['sku']} @ {r['location']}: negative stock.")
        if _num(r.get("inbound")) > 0 and not _date(r.get("inbound_eta")):
            w.append(f"{r['sku']} @ {r['location']}: inbound units with no expected date, assumed available in "
                     "the default weeks on the Assumptions tab.")
    for r in sales:
        if (r["sku"], r["location"]) in feeders:
            w.append(f"{r['sku']} @ {r['location']}: has sales but is a reserve location (Feeds location filled). Its sales are ignored.")
        vals = [r.get(f"w{i}") for i in range(1, WEEKS + 1)]
        nums = [i for i, v in enumerate(vals) if _isnum(v)]
        if nums and any(not _isnum(vals[i]) for i in range(nums[0], nums[-1] + 1)):
            w.append(f"{r['sku']} @ {r['location']}: blank weeks between weeks with sales. Blanks are skipped; enter 0 if it sold nothing.")
        if nums and not _isnum(vals[-1]):
            w.append(f"{r['sku']} @ {r['location']}: latest week is blank. Is the data current?")
        if any(_num(v) < 0 for v in vals):
            w.append(f"{r['sku']} @ {r['location']}: negative weekly units (returns?).")
        if _num(r.get("oos_days")) > 7 * len(nums) > 0:
            w.append(f"{r['sku']} @ {r['location']}: days out of stock exceed the weeks of data.")
    locs = {r["location"] for r in inv} | {r["location"] for r in sales}
    for r in pos:
        od, rd, ed = _date(r.get("order_date")), _date(r.get("receipt_date")), _date(r.get("expected_date"))
        tag = f"{r.get('po') or '(no PO #)'} / {r['sku']}"
        if not od:
            w.append(f"PO {tag}: no order date, ignored for lead time.")
        if od and rd and rd < od:
            w.append(f"PO {tag}: receipt date before order date, ignored for lead time.")
        if od and od > as_of:
            w.append(f"PO {tag}: order date is in the future.")
        if not rd and ed and ed < as_of:
            w.append(f"PO {tag}: open and past its expected date ({ed}). Treated as arriving now; chase the supplier.")
        if r["destination"] and r["destination"] not in locs:
            w.append(f"PO {tag}: destination '{r['destination']}' doesn't match any location name.")
        if not _isnum(r.get("qty")):
            w.append(f"PO {tag}: units ordered blank.")
    for r in inv:
        ib = _num(r.get("inbound"))
        if ib > 0 and any(p["sku"] == r["sku"] and p["destination"] == r["location"] and not _date(p.get("receipt_date"))
                          and abs(_num(p.get("qty")) - ib) < 1 for p in pos):
            w.append(f"{r['sku']} @ {r['location']}: inbound units equal an open PO to the same location. Check they "
                     "aren't counted twice (inbound = already shipped; open PO = not yet shipped).")
    for k in d["SKU_Master"]:
        if not _isnum(k.get("unit_cost")):
            w.append(f"{k['sku']}: no landed cost, so excess stock is shown in units only.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def compute(d, a, p, as_of):
    master = {k["sku"]: k for k in d["SKU_Master"]}
    inv, sales, pos = d["Inventory_by_Location"], d["Sales_by_Location"], d["Purchase_Orders"]
    all_skus = list(master) + sorted({r["sku"] for r in inv + sales + pos} - set(master))

    # location -> location it feeds (first row with that location name decides, same as the workbook's MATCH)
    feed_of = {}
    for r in inv:
        feed_of.setdefault(r["location"], r["feeds"])

    # ---- PO rows
    po_rows = []
    for r in pos:
        od, rd, ed = _date(r.get("order_date")), _date(r.get("receipt_date")), _date(r.get("expected_date"))
        x = dict(r, od=od, rd=rd, ed=ed)
        x["received"] = rd is not None
        x["lt"] = (rd - od).days / 7.0 if (od and rd and rd >= od) else None
        dest = r["destination"]
        x["toward"] = (feed_of.get(dest) or dest) if dest else ""
        x["open_units"] = max(0.0, _num(r.get("qty")) - _num(r.get("qty_received"))) if not x["received"] else 0.0
        po_rows.append(x)

    # ---- SKU lead times
    sk = {}
    for s in all_skus:
        m = master.get(s, {})
        lts = [x["lt"] for x in po_rows if x["sku"] == s and x["lt"] is not None]
        n = len(lts)
        mean = sum(lts) / n if n else None
        sd = statistics.stdev(lts) if n > 1 else None
        sys_lt = _num(m.get("system_lt")) if _isnum(m.get("system_lt")) else None
        if n >= a["min_po"]:
            used, src, sdu = mean, f"PO history ({n} POs)", sd or 0.0
        elif sys_lt is not None:
            used, src, sdu = sys_lt, "Your system", 0.0
        else:
            used, src, sdu = p["default_lt"], "Profile default", 0.0
        sk[s] = dict(sku=s, name=_s(m.get("name")), supplier=_s(m.get("supplier")),
                     unit_cost=_num(m.get("unit_cost")) if _isnum(m.get("unit_cost")) else None,
                     system_lt=sys_lt, moq=_num(m.get("moq")) if _isnum(m.get("moq")) else None, notes=_s(m.get("notes")),
                     n_po=n, lt_mean=mean, lt_sd=sd, lt_gap=(mean - sys_lt) if (n and sys_lt is not None) else None,
                     lt_used=used, lt_src=src, lt_sd_used=sdu)

    # PO arrival (needs the SKU lead time used)
    for x in po_rows:
        x["arrives"] = None
        if not x["received"] and x["od"] is not None:
            base = x["ed"] or (x["od"] + dt.timedelta(days=7 * sk[x["sku"]]["lt_used"]))
            x["arrives"] = max(0.0, (base - as_of).days / 7.0)
            if x["toward"] and x["toward"] != x["destination"]:
                x["arrives"] += p["transfer_wk"]
        elif not x["received"]:
            x["arrives"] = max(0.0, sk[x["sku"]]["lt_used"])
        x["overdue"] = (not x["received"]) and x["ed"] is not None and x["ed"] < as_of

    # ---- location rows: inventory rows first (their order), then sales-only rows
    srow = {(r["sku"], r["location"]): r for r in sales}
    keys, seen = [], set()
    for r in inv:
        k = (r["sku"], r["location"])
        if k not in seen:
            keys.append(k)
            seen.add(k)
    for r in sales:
        k = (r["sku"], r["location"])
        if k not in seen:
            keys.append(k)
            seen.add(k)
    irow = {}
    for r in inv:
        irow.setdefault((r["sku"], r["location"]), r)

    rows = []
    for (s, loc) in keys:
        i = irow.get((s, loc), {"sku": s, "location": loc, "loc_type": "", "feeds": ""})
        sr = srow.get((s, loc), {})
        weeks = [sr.get(f"w{j}") for j in range(1, WEEKS + 1)]
        x = dict(sku=s, location=loc, loc_type=i.get("loc_type", ""), feeds=i.get("feeds", ""),
                 on_hand=_num(i.get("on_hand")), inbound=_num(i.get("inbound")), inbound_eta=_date(i.get("inbound_eta")),
                 weeks=weeks, oos=_num(sr.get("oos_days")) if _isnum(sr.get("oos_days")) else None)
        x["unit_cost"] = sk[s]["unit_cost"]
        vals = [_num(v) for v in weeks if _isnum(v)]
        n = len(vals)
        x["n_weeks"] = n
        x["units"] = sum(vals)
        x["d_raw"] = x["units"] / n if n else 0.0
        x["instock_wk"] = max(1.0, n - _num(x["oos"]) / 7.0) if n else 0.0
        x["d"] = x["units"] / x["instock_wk"] if x["instock_wk"] > 0 else 0.0
        x["d_sd"] = statistics.stdev(vals) if n > 1 else 0.0
        last4 = [_num(v) for v in weeks[-4:] if _isnum(v)]
        x["shift"] = (sum(last4) / len(last4) / x["d_raw"] - 1) if (n >= 8 and x["d_raw"] > 0 and last4) else None
        x["lt"] = sk[s]["lt_used"] + (p["transfer_wk"] if x["loc_type"] in ("FBA", "AWD") else 0.0)
        x["lt_sd"] = sk[s]["lt_sd_used"]
        x["ss"] = p["z"] * math.sqrt(x["lt"] * x["d_sd"] ** 2 + x["d"] ** 2 * x["lt_sd"] ** 2) if x["d"] > 0 else 0.0
        x["rop"] = x["d"] * x["lt"] + x["ss"]
        x["upto"] = x["rop"] + x["d"] * p["review"]
        x["reserve"] = sum(_num(r.get("on_hand")) + _num(r.get("inbound")) for r in inv if r["sku"] == s and r["feeds"] == loc)
        rows.append(x)

    # open POs: by 'counts toward' location, blank destination split by demand share of non-reserve rows
    for x in rows:
        s, loc = x["sku"], x["location"]
        direct = sum(po["open_units"] for po in po_rows if po["sku"] == s and po["toward"] == loc)
        blank = sum(po["open_units"] for po in po_rows if po["sku"] == s and po["toward"] == "")
        tot_d = sum(y["d"] for y in rows if y["sku"] == s and not y["feeds"])
        x["open_po"] = direct + (blank * x["d"] / tot_d if (x["d"] > 0 and tot_d > 0) else 0.0)
        x["position"] = x["on_hand"] + x["inbound"] + x["reserve"] + x["open_po"]
        dd = x["d"]
        x["cover_oh"] = x["on_hand"] / dd if dd > 0 else (NONE if x["on_hand"] > 0 else 0.0)
        x["cover"] = x["position"] / dd if dd > 0 else (NONE if x["position"] > 0 else 0.0)
        # when this location's own next stock lands: inbound, reserve (AWD), open PO; else a PO placed today
        inb = (max(0.0, (x["inbound_eta"] - as_of).days / 7.0) if x["inbound_eta"] else a["default_inbound_wk"]) \
            if x["inbound"] > 0 else NONE
        open_po = [po for po in po_rows if po["sku"] == s and not po["received"] and po["arrives"] is not None
                   and (po["toward"] == loc or po["toward"] == "")]
        x["inb_arr"] = inb
        x["po_arr"] = min([po["arrives"] for po in open_po], default=NONE)
        res = p["transfer_wk"] if x["reserve"] > 0 else NONE
        m = min(inb, res, x["po_arr"])
        x["relief"] = x["lt"] if m >= NONE else m
        x["nothing"] = m >= NONE
        x["relief_src"] = ("nothing on the way: a PO placed today" if m >= NONE else
                           "inbound shipment" if m == inb else "reserve stock (AWD)" if m == res else "open PO")
        # spare physical stock it could send elsewhere: never out of FBA / AWD; keep what it needs until its own
        # next stock lands, and never go below its own order-up-to level
        if x["loc_type"] in ("FBA", "AWD") or x["feeds"]:
            x["spare"] = 0.0
        elif dd == 0:
            x["spare"] = x["on_hand"]
        else:
            x["spare"] = max(0.0, min(xround(x["on_hand"] - dd * x["relief"]), xround(x["position"] - x["upto"])))
    for x in rows:
        dd = x["d"]
        x["spare_else"] = sum(y["spare"] for y in rows if y["sku"] == x["sku"]) - x["spare"]
        x["tr_in"] = p["transfer_wk"] if x["loc_type"] in ("FBA", "AWD") else a["default_inbound_wk"]
        # a transfer bridges the gap if enough spare stock exists, can arrive before it runs out, and lasts until own stock lands
        x["bridge"] = (dd > 0 and x["spare_else"] >= a["min_transfer"] and x["tr_in"] <= x["cover_oh"]
                       and (x["on_hand"] + x["spare_else"]) / dd >= x["relief"])
        # status
        if x["feeds"]:
            st = "Reserve"
        elif dd == 0:
            st = "No sales, stock held" if x["on_hand"] + x["inbound"] > 0 else "Inactive"
        elif x["cover_oh"] < x["relief"] and not x["bridge"]:
            st = "Stockout risk"
        elif x["position"] < x["rop"]:
            st = "Reorder now"
        elif x["cover"] > p["max_cover"] and x["position"] > x["upto"]:
            st = "Overstock"
        else:
            st = "Healthy"
        x["status"] = st
        x["short"] = float(math.ceil(max(0.0, x["upto"] - x["position"]) - 1e-9)) if st in ("Stockout risk", "Reorder now") else 0.0
        x["gap"] = x["relief"] - x["cover_oh"] if st == "Stockout risk" else None
        x["excess"] = (xround(x["position"] - x["upto"]) if st == "Overstock" else
                       (x["on_hand"] + x["inbound"]) if st == "No sales, stock held" else 0.0)
        x["excess_val"] = x["excess"] * (x["unit_cost"] or 0.0)
        x["carry"] = x["excess_val"] * p["carry_rate"]
    for x in rows:
        st = x["status"]
        short_else = any(y["sku"] == x["sku"] and y["status"] in ("Stockout risk", "Reorder now") for y in rows)
        mv = (f" Move up to {x['spare_else']:,.0f} spare units from your other locations first (Transfers tab), then order the rest"
              if x["spare_else"] >= a["min_transfer"] else "")
        if st == "Stockout risk":
            act = (f"Runs out in {x['cover_oh']:.1f} wks; next stock in {x['relief']:.1f} wks. "
                   + ("Nothing on the way" if x["nothing"] else "Expedite what's on order")
                   + (f"; {x['short']:,.0f} units short of the order-up-to level." + mv if x["short"] > 0
                      else "; what's on order covers the need once it lands"))
        elif st == "Reorder now":
            act = (f"Below reorder point ({x['position']:,.0f} vs {x['rop']:,.0f}): {x['short']:,.0f} units short."
                   + (mv if mv else " Order them"))
        elif st == "Overstock":
            act = (f"{x['cover']:.0f} wks of cover: ~{x['excess']:,.0f} units above order-up-to; "
                   + ("move spare stock or redirect open POs to locations that are short (Transfers tab)" if short_else else
                      "pause reorders" + (f"; push out or cut open POs ({x['open_po']:,.0f} units)" if x["open_po"] > 0 else "")))
        elif st == "No sales, stock held":
            act = (f"No sales in 12 weeks: " + ("move" if short_else else "move or clear") + f" {x['excess']:,.0f} units"
                   + (" to locations that are short (Transfers tab)" if short_else else ""))
        elif st == "Reserve":
            act = f"Counted as on the way to {x['feeds']}"
        elif st == "Healthy":
            act = "No change"
        else:
            act = ""
        x["action"] = act
        fl = ""
        if x["shift"] is not None and abs(x["shift"]) >= a["shift_flag"]:
            fl += f"Demand {'up' if x['shift'] > 0 else 'down'} {abs(x['shift']):.0%} in last 4 wks. "
        if _num(x["oos"]) > 0:
            fl += f"Demand corrected for {x['oos']:g} stockout days. "
        if 0 < x["n_weeks"] < 8:
            fl += f"Only {x['n_weeks']} weeks of sales. "
        x["flags"] = fl
    rows.sort(key=lambda x: (STATUS_ORDER[x["status"]], x["sku"], x["location"]))

    # ---- SKU network summary
    for s, v in sk.items():
        rs = [x for x in rows if x["sku"] == s]
        v["demand"] = sum(x["d"] for x in rs)
        v["on_hand"] = sum(x["on_hand"] for x in rs)
        v["inbound"] = sum(x["inbound"] for x in rs)
        v["open_po"] = sum(po["open_units"] for po in po_rows if po["sku"] == s)
        v["position"] = v["on_hand"] + v["inbound"] + v["open_po"]
        v["cover"] = v["position"] / v["demand"] if v["demand"] > 0 else (NONE if v["position"] > 0 else 0.0)
        sts = {x["status"] for x in rs}
        v["worst"] = next((t for t in ("Stockout risk", "Reorder now", "Overstock", "No sales, stock held") if t in sts), "Healthy")
        v["short"] = sum(x["short"] for x in rs)
        v["net_rop"] = sum(x["rop"] for x in rs)
        v["net_upto"] = sum(x["upto"] for x in rs)
        v["order"] = (float(max(math.ceil(v["net_upto"] - v["position"] - 1e-9), v["moq"] or 0.0))
                      if v["position"] < v["net_rop"] else 0.0)
        v["excess_val"] = sum(x["excess_val"] for x in rs)
    return rows, sk, po_rows


def suggest_transfers(rows, a, p):
    """Suggest-only: move excess physical stock from 3PL / own warehouse to locations short of stock, same SKU."""
    out = []
    by_sku = {}
    for x in rows:
        by_sku.setdefault(x["sku"], []).append(x)
    for s, rs in by_sku.items():
        need = sorted([x for x in rs if x["status"] in ("Stockout risk", "Reorder now")],
                      key=lambda x: (STATUS_ORDER[x["status"]], -x["short"]))
        donors = [dict(x=x, avail=x["spare"]) for x in rs if x["spare"] > 0]
        for r in need:
            want = r["short"]
            for dn in sorted(donors, key=lambda z: -z["avail"]):
                if want <= 0:
                    break
                units = xround(min(want, dn["avail"]))
                if units < a["min_transfer"]:
                    continue
                dn["avail"] -= units
                want -= units
                arrive = r["tr_in"]
                closes = (r["status"] != "Stockout risk") or (arrive <= r["cover_oh"])
                out.append(dict(sku=s, frm=dn["x"]["location"], to=r["location"], units=units,
                                value=units * (r["unit_cost"] or 0.0), to_status=r["status"], arrive=arrive,
                                note=("Arrives before it runs out" if closes else
                                      f"Arrives in ~{arrive:g} wks but runs out in {r['cover_oh']:.1f}: expect a short gap")
                                + ("; donor keeps enough for its own order cycle" if dn["x"]["status"] == "Healthy" else "")))
    return out


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def write_workbook(path, d, rows, sk, po_rows, transfers, a, profile, params, brand, as_of):
    wb = Workbook()
    nfmt = {"money0": "$#,##0;($#,##0)", "money2": "$#,##0.00", "pct": "0.0%", "num0": "#,##0", "num1": "#,##0.0",
            "num2": "0.00", "date": "yyyy-mm-dd", None: "General"}

    # ---------------- Assumptions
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
        c.font = Font(name=FONT, size=10, color="0000FF")
        c.number_format = FMT.get(fmt, "General")
        n = wa.cell(row=r, column=3, value=note)
        n.font = Font(name=FONT, size=9, color="595959")
        n.alignment = Alignment(wrap_text=True, vertical="center")
        wa.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        wa.row_dimensions[r].height = 28
        A[key] = f"Assumptions!$B${r}"

    r = 4
    wa.cell(row=r, column=1, value="A. From the Assumptions tab of your input file").font = Font(name=FONT, bold=True, size=10)
    r += 1
    arow(r, "as_of", "Data as of", as_of, "date", "Used to work out when open POs and inbound shipments arrive.")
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

    # ---------------- layouts (needed for cross-sheet references)
    # Location_Results
    li = ["sku", "location", "loc_type", "feeds", "on_hand", "inbound", "inbound_eta"] + \
         [f"w{j}" for j in range(1, WEEKS + 1)] + ["oos"]
    lhead = {"sku": "SKU", "location": "Location", "loc_type": "Location type", "feeds": "Feeds location",
             "on_hand": "Units on hand", "inbound": "Units inbound", "inbound_eta": "Inbound expected date",
             "oos": "Days out of stock"}
    lhead.update({f"w{j}": f"Wk {j}" for j in range(1, WEEKS + 1)})
    LI = {k: get_column_letter(i) for i, k in enumerate(li, start=1)}
    lcalc = [
        ("unit_cost", "Landed cost per unit ($)", "money2"),
        ("n_weeks", "Weeks with sales data", "num0"),
        ("units", "Units, last 12 wks", "num0"),
        ("d_raw", "Units per week (as recorded)", "num1"),
        ("instock_wk", "Weeks in stock", "num1"),
        ("d", "Units per week (stockouts corrected)", "num1"),
        ("d_sd", "Weekly demand std dev", "num1"),
        ("shift", "Last 4 wks vs 12-wk average", "pct"),
        ("lt", "Lead time to this location (wks)", "num1"),
        ("lt_sd", "Lead time std dev (wks)", "num1"),
        ("ss", "Safety stock (units)", "num0"),
        ("rop", "Reorder point (units)", "num0"),
        ("upto", "Order-up-to level (units)", "num0"),
        ("reserve", "Reserve stock feeding here (units)", "num0"),
        ("open_po", "Open PO units to here", "num0"),
        ("position", "Stock position: on hand + on the way", "num0"),
        ("spare", "Spare units it could send out", "num0"),
        ("spare_else", "Spare units at your other locations", "num0"),
        ("cover_oh", "Weeks of cover, on hand only", "num1"),
        ("cover", "Weeks of cover incl. on the way", "num1"),
        ("inb_arr", "Inbound arrives in (wks)", "num1"),
        ("po_arr", "Earliest open PO arrives in (wks)", "num1"),
        ("relief", "Next own stock arrives in (wks)", "num1"),
        ("bridge", "Spare stock elsewhere can bridge the gap?", None),
        ("status", "Status", None),
        ("short", "Units to order / move in", "num0"),
        ("gap", "Weeks without stock if nothing changes", "num1"),
        ("excess", "Excess units", "num0"),
        ("excess_val", "Excess at cost ($)", "money0"),
        ("carry", "Cost of holding the excess, per year ($)", "money0"),
        ("action", "What to do", None),
        ("flags", "Check", None),
    ]
    lstart = len(li) + 1
    LC = {k: get_column_letter(lstart + i) for i, (k, *_r) in enumerate(lcalc)}
    l_first, l_last = 3, 2 + max(len(rows), 1)
    LR = lambda col: f"Location_Results!${col}${l_first}:${col}${l_last}"

    # SKU_Summary
    si = [k for k, *_ in SKU_COLUMNS]
    SI = {k: get_column_letter(i) for i, k in enumerate(si, start=1)}
    scalc = [
        ("n_po", "Received POs", "num0"),
        ("lt_mean", "Actual lead time, avg (wks)", "num1"),
        ("lt_sd", "Actual lead time, std dev (wks)", "num1"),
        ("lt_gap", "Actual minus system lead time (wks)", "num1"),
        ("lt_used", "Lead time used (wks)", "num1"),
        ("lt_src", "Lead time source", None),
        ("lt_sd_used", "Lead time std dev used (wks)", "num1"),
        ("demand", "Units per week, all locations", "num1"),
        ("on_hand", "On hand, all locations", "num0"),
        ("inbound", "Inbound, all locations", "num0"),
        ("open_po", "Open PO units", "num0"),
        ("position", "Network stock position", "num0"),
        ("cover", "Network weeks of cover", "num1"),
        ("worst", "Worst location status", None),
        ("short", "Units short at locations", "num0"),
        ("net_rop", "Network reorder point (sum of locations)", "num0"),
        ("net_upto", "Network order-up-to level", "num0"),
        ("order", "Suggested supplier order (network below its reorder point; MOQ applied)", "num0"),
        ("excess_val", "Excess at cost ($)", "money0"),
    ]
    sstart = len(si) + 1
    SC = {k: get_column_letter(sstart + i) for i, (k, *_r) in enumerate(scalc)}
    skus_sorted = sorted(sk.values(), key=lambda v: (STATUS_ORDER.get(v["worst"], 9), v["sku"]))
    s_first, s_last = 3, 2 + max(len(skus_sorted), 1)
    SR = lambda col: f"SKU_Summary!${col}${s_first}:${col}${s_last}"

    # Purchase_Orders
    pi = [k for k, *_ in PO_COLUMNS]
    PI = {k: get_column_letter(i) for i, k in enumerate(pi, start=1)}
    pcalc = [("received", "Received?", None), ("lt", "Lead time (wks)", "num1"),
             ("toward", "Counts toward location", None), ("open_units", "Open units", "num0"),
             ("arrives", "Arrives in (wks)", "num1"), ("dev2", "Lead time deviation squared", "num2"),
             ("overdue", "Overdue?", None)]
    pstart = len(pi) + 1
    PC = {k: get_column_letter(pstart + i) for i, (k, *_r) in enumerate(pcalc)}
    p_first, p_last = 3, 2 + max(len(po_rows), 1)
    PR = lambda col: f"Purchase_Orders!${col}${p_first}:${col}${p_last}"

    def two_band(ws, inputs_label, n_in, calc_label, n_calc, start):
        ws.cell(row=1, column=1, value=inputs_label)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_in)
        hdr(ws.cell(row=1, column=1))
        ws.cell(row=1, column=start, value=calc_label)
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + n_calc - 1)
        hdr(ws.cell(row=1, column=start), CALC_HEADER_FILL)

    # ---------------- Purchase_Orders sheet
    wp = wb.create_sheet("Purchase_Orders")
    wp.freeze_panes = "C3"
    two_band(wp, "YOUR PO LINES", len(pi), "CALCULATED (live formulas)", len(pcalc), pstart)
    for j, (k, h, *_r) in enumerate(PO_COLUMNS, start=1):
        hdr(wp.cell(row=2, column=j, value=h))
        wp.column_dimensions[get_column_letter(j)].width = 13
    for j, (k, h, f) in enumerate(pcalc):
        hdr(wp.cell(row=2, column=pstart + j, value=h), CALC_HEADER_FILL)
        wp.column_dimensions[PC[k]].width = 13
    wp.row_dimensions[2].height = 46
    for idx, x in enumerate(po_rows):
        n = 3 + idx
        for j, k in enumerate(pi, start=1):
            v = x.get(k)
            if k in ("order_date", "receipt_date", "expected_date"):
                v = _date(v)
            c = wp.cell(row=n, column=j, value=v)
            c.font = Font(name=FONT, size=10, color="0000FF")
            c.border = BOX
            c.number_format = "yyyy-mm-dd" if k.endswith("date") else ("#,##0" if k.startswith("qty") else "General")
        X = lambda k: f"{PI[k]}{n}"
        Cc = lambda k: f"{PC[k]}{n}"
        skuidx = f"MATCH({X('sku')},{SR(SI['sku'])},0)"
        loc_match = f"MATCH({X('destination')},{LR(LI['location'])},0)"
        fz = {
            "received": f'=IF(ISNUMBER({X("receipt_date")}),"Yes","No")',
            "lt": f'=IF(AND(ISNUMBER({X("order_date")}),ISNUMBER({X("receipt_date")})),'
                  f'IF({X("receipt_date")}>={X("order_date")},({X("receipt_date")}-{X("order_date")})/7,""),"")',
            "toward": f'=IF(TRIM({X("destination")})="","",IFERROR(IF(T(INDEX({LR(LI["feeds"])},{loc_match}))="",'
                      f'{X("destination")},T(INDEX({LR(LI["feeds"])},{loc_match}))),{X("destination")}))',
            "open_units": f'=IF({Cc("received")}="No",MAX(0,N({X("qty")})-N({X("qty_received")})),0)',
            "arrives": f'=IF({Cc("received")}="No",IF(ISNUMBER({X("order_date")}),MAX(0,(IF(ISNUMBER({X("expected_date")}),'
                       f'{X("expected_date")},{X("order_date")}+7*INDEX({SR(SC["lt_used"])},{skuidx}))-{A["as_of"]})/7),'
                       f'INDEX({SR(SC["lt_used"])},{skuidx}))'
                       f'+IF(AND({Cc("toward")}<>"",{Cc("toward")}<>TRIM({X("destination")})),{A["transfer_wk"]},0),"")',
            "dev2": f'=IF(ISNUMBER({Cc("lt")}),({Cc("lt")}-INDEX({SR(SC["lt_mean"])},{skuidx}))^2,"")',
            "overdue": f'=IF(AND({Cc("received")}="No",ISNUMBER({X("expected_date")})),'
                       f'IF({X("expected_date")}<{A["as_of"]},"Overdue",""),"")',
        }
        for j, (k, h, f) in enumerate(pcalc):
            c = wp.cell(row=n, column=pstart + j, value=fz[k])
            c.font = Font(name=FONT, size=10)
            c.border = BOX
            c.number_format = nfmt[f]
    wp.auto_filter.ref = f"A2:{PC['overdue']}{p_last}"

    # ---------------- Location_Results sheet
    wl = wb.create_sheet("Location_Results", 0)
    wl.freeze_panes = "C3"
    two_band(wl, "YOUR STOCK AND SALES INPUTS", len(li),
             "CALCULATED (live formulas: change Assumptions, inputs or PO lines and these update)", len(lcalc), lstart)
    for j, k in enumerate(li, start=1):
        hdr(wl.cell(row=2, column=j, value=lhead[k]))
        wl.column_dimensions[get_column_letter(j)].width = 6 if k.startswith("w") and k[1:].isdigit() else 12
    for j, (k, h, f) in enumerate(lcalc):
        hdr(wl.cell(row=2, column=lstart + j, value=h), CALC_HEADER_FILL)
        wl.column_dimensions[LC[k]].width = {"action": 60, "flags": 40, "status": 16}.get(k, 12)
    wl.row_dimensions[2].height = 62

    for idx, x in enumerate(rows):
        n = 3 + idx
        vals = dict(sku=x["sku"], location=x["location"], loc_type=x["loc_type"] or None, feeds=x["feeds"] or None,
                    on_hand=x["on_hand"], inbound=x["inbound"] or None, inbound_eta=x["inbound_eta"], oos=x["oos"])
        vals.update({f"w{j}": (x["weeks"][j - 1] if _isnum(x["weeks"][j - 1]) else None) for j in range(1, WEEKS + 1)})
        for j, k in enumerate(li, start=1):
            v = vals.get(k)
            if k.startswith("w") and k[1:].isdigit() and v is not None:
                v = _num(v)
            c = wl.cell(row=n, column=j, value=v)
            c.font = Font(name=FONT, size=10, color="0000FF")
            c.border = BOX
            c.number_format = "yyyy-mm-dd" if k == "inbound_eta" else ("#,##0" if k not in ("sku", "location", "loc_type", "feeds") else "General")
        X = lambda k: f"{LI[k]}{n}"
        Cc = lambda k: f"{LC[k]}{n}"
        wrng = f"{LI['w1']}{n}:{LI['w' + str(WEEKS)]}{n}"
        last4 = f"{LI['w' + str(WEEKS - 3)]}{n}:{LI['w' + str(WEEKS)]}{n}"
        skuidx = f"MATCH({X('sku')},{SR(SI['sku'])},0)"
        po_open = lambda tgt: (f'IF(COUNTIFS({PR(PI["sku"])},{X("sku")},{PR(PC["toward"])},{tgt},{PR(PC["received"])},"No")>0,'
                               f'_xlfn.MINIFS({PR(PC["arrives"])},{PR(PI["sku"])},{X("sku")},{PR(PC["toward"])},{tgt},'
                               f'{PR(PC["received"])},"No"),{NONE})')
        amz = f'OR({X("loc_type")}="FBA",{X("loc_type")}="AWD")'
        relief_min = f'MIN({Cc("inb_arr")},IF({Cc("reserve")}>0,{A["transfer_wk"]},{NONE}),{Cc("po_arr")})'
        short_else = (f'(COUNTIFS({LR(LI["sku"])},{X("sku")},{LR(LC["status"])},"Stockout risk")'
                      f'+COUNTIFS({LR(LI["sku"])},{X("sku")},{LR(LC["status"])},"Reorder now"))>0')
        mv = (f'IF({Cc("spare_else")}>={A["min_transfer"]}," Move up to "&TEXT({Cc("spare_else")},"#,##0")'
              f'&" spare units from your other locations first (Transfers tab), then order the rest","")')
        D, ST = Cc("d"), Cc("status")
        fz = {
            "unit_cost": f'=IFERROR(INDEX({SR(SI["unit_cost"])},{skuidx})*1,"")',
            "n_weeks": f"=COUNT({wrng})",
            "units": f"=SUM({wrng})",
            "d_raw": f'=IF({Cc("n_weeks")}>0,{Cc("units")}/{Cc("n_weeks")},0)',
            "instock_wk": f'=IF({Cc("n_weeks")}=0,0,MAX(1,{Cc("n_weeks")}-N({X("oos")})/7))',
            "d": f'=IF({Cc("instock_wk")}>0,{Cc("units")}/{Cc("instock_wk")},0)',
            "d_sd": f'=IF({Cc("n_weeks")}>1,STDEV({wrng}),0)',
            "shift": f'=IF(AND({Cc("n_weeks")}>=8,{Cc("d_raw")}>0),AVERAGE({last4})/{Cc("d_raw")}-1,"")',
            "lt": f'=IFERROR(INDEX({SR(SC["lt_used"])},{skuidx}),{A["default_lt"]})'
                  f'+IF(OR({X("loc_type")}="FBA",{X("loc_type")}="AWD"),{A["transfer_wk"]},0)',
            "lt_sd": f'=IFERROR(INDEX({SR(SC["lt_sd_used"])},{skuidx}),0)',
            "ss": f'=IF({D}>0,{A["z"]}*SQRT({Cc("lt")}*{Cc("d_sd")}^2+{D}^2*{Cc("lt_sd")}^2),0)',
            "rop": f'={D}*{Cc("lt")}+{Cc("ss")}',
            "upto": f'={Cc("rop")}+{D}*{A["review"]}',
            "reserve": (f'=SUMIFS({LR(LI["on_hand"])},{LR(LI["sku"])},{X("sku")},{LR(LI["feeds"])},{X("location")})'
                        f'+SUMIFS({LR(LI["inbound"])},{LR(LI["sku"])},{X("sku")},{LR(LI["feeds"])},{X("location")})'),
            "open_po": (f'=SUMIFS({PR(PC["open_units"])},{PR(PI["sku"])},{X("sku")},{PR(PC["toward"])},{X("location")})'
                        f'+IF({D}>0,IFERROR(SUMIFS({PR(PC["open_units"])},{PR(PI["sku"])},{X("sku")},{PR(PC["toward"])},"")'
                        f'*{D}/SUMIFS({LR(LC["d"])},{LR(LI["sku"])},{X("sku")},{LR(LI["feeds"])},""),0),0)'),
            "position": f'={X("on_hand")}+N({X("inbound")})+{Cc("reserve")}+{Cc("open_po")}',
            "spare": (f'=IF(OR({amz},{X("feeds")}<>""),0,IF({D}=0,{X("on_hand")},'
                      f'MAX(0,MIN(ROUND({X("on_hand")}-{D}*{Cc("relief")},0),ROUND({Cc("position")}-{Cc("upto")},0)))))'),
            "spare_else": f'=SUMIFS({LR(LC["spare"])},{LR(LI["sku"])},{X("sku")})-{Cc("spare")}',
            "cover_oh": f'=IF({D}>0,{X("on_hand")}/{D},IF({X("on_hand")}>0,{NONE},0))',
            "cover": f'=IF({D}>0,{Cc("position")}/{D},IF({Cc("position")}>0,{NONE},0))',
            "inb_arr": (f'=IF(N({X("inbound")})>0,IF(ISNUMBER({X("inbound_eta")}),MAX(0,({X("inbound_eta")}-{A["as_of"]})/7),'
                        f'{A["default_inbound_wk"]}),{NONE})'),
            "po_arr": f'=MIN({po_open(X("location"))},{po_open(chr(34) * 2)})',
            "relief": f'=IF({relief_min}>={NONE},{Cc("lt")},{relief_min})',
            "bridge": (f'=IF({D}>0,IF(AND({Cc("spare_else")}>={A["min_transfer"]},'
                       f'IF({amz},{A["transfer_wk"]},{A["default_inbound_wk"]})<={Cc("cover_oh")},'
                       f'({X("on_hand")}+{Cc("spare_else")})/{D}>={Cc("relief")}),"Yes","No"),"No")'),
            "status": (f'=IF({X("feeds")}<>"","Reserve",IF({D}=0,IF({X("on_hand")}+N({X("inbound")})>0,"No sales, stock held","Inactive"),'
                       f'IF(AND({Cc("cover_oh")}<{Cc("relief")},{Cc("bridge")}<>"Yes"),"Stockout risk",IF({Cc("position")}<{Cc("rop")},"Reorder now",'
                       f'IF(AND({Cc("cover")}>{A["max_cover"]},{Cc("position")}>{Cc("upto")}),"Overstock","Healthy")))))'),
            "short": f'=IF(OR({ST}="Stockout risk",{ST}="Reorder now"),ROUNDUP(MAX(0,{Cc("upto")}-{Cc("position")}),0),0)',
            "gap": f'=IF({ST}="Stockout risk",{Cc("relief")}-{Cc("cover_oh")},"")',
            "excess": (f'=IF({ST}="Overstock",ROUND({Cc("position")}-{Cc("upto")},0),'
                       f'IF({ST}="No sales, stock held",{X("on_hand")}+N({X("inbound")}),0))'),
            "excess_val": f'={Cc("excess")}*N({Cc("unit_cost")})',
            "carry": f'={Cc("excess_val")}*{A["carry_rate"]}',
            "action": (f'=IF({ST}="Stockout risk","Runs out in "&TEXT({Cc("cover_oh")},"0.0")&" wks; next stock in "'
                       f'&TEXT({Cc("relief")},"0.0")&" wks. "&IF({relief_min}>={NONE},"Nothing on the way","Expedite what\'s on order")'
                       f'&IF({Cc("short")}>0,"; "&TEXT({Cc("short")},"#,##0")&" units short of the order-up-to level."&{mv},'
                       f'"; what\'s on order covers the need once it lands"),'
                       f'IF({ST}="Reorder now","Below reorder point ("&TEXT({Cc("position")},"#,##0")&" vs "&TEXT({Cc("rop")},"#,##0")'
                       f'&"): "&TEXT({Cc("short")},"#,##0")&" units short."&IF({Cc("spare_else")}>={A["min_transfer"]},{mv}," Order them"),'
                       f'IF({ST}="Overstock",TEXT({Cc("cover")},"0")&" wks of cover: ~"&TEXT({Cc("excess")},"#,##0")'
                       f'&" units above order-up-to; "&IF({short_else},"move spare stock or redirect open POs to locations that are short (Transfers tab)",'
                       f'"pause reorders"&IF({Cc("open_po")}>0,"; push out or cut open POs ("&TEXT({Cc("open_po")},"#,##0")&" units)","")),'
                       f'IF({ST}="No sales, stock held","No sales in 12 weeks: "&IF({short_else},"move","move or clear")&" "'
                       f'&TEXT({Cc("excess")},"#,##0")&" units"&IF({short_else}," to locations that are short (Transfers tab)",""),'
                       f'IF({ST}="Reserve","Counted as on the way to "&{X("feeds")},IF({ST}="Healthy","No change",""))))))'),
            "flags": (f'=IF(ISNUMBER({Cc("shift")}),IF(ABS({Cc("shift")})>={A["shift_flag"]},"Demand "&IF({Cc("shift")}>0,"up ","down ")'
                      f'&TEXT(ABS({Cc("shift")}),"0%")&" in last 4 wks. ",""),"")'
                      f'&IF(N({X("oos")})>0,"Demand corrected for "&{X("oos")}&" stockout days. ","")'
                      f'&IF(AND({Cc("n_weeks")}>0,{Cc("n_weeks")}<8),"Only "&{Cc("n_weeks")}&" weeks of sales. ","")'),
        }
        for j, (k, h, f) in enumerate(lcalc):
            c = wl.cell(row=n, column=lstart + j, value=fz[k])
            c.font = Font(name=FONT, size=10, bold=(k == "status"))
            c.border = BOX
            c.number_format = nfmt[f]
            if k in ("action", "flags"):
                c.alignment = Alignment(wrap_text=True, vertical="center")
    for s, color in STATUS_FILL.items():
        wl.conditional_formatting.add(f"{LC['status']}3:{LC['status']}{l_last}",
                                      FormulaRule(formula=[f'{LC["status"]}3="{s}"'], fill=PatternFill("solid", fgColor=color)))
    wl.auto_filter.ref = f"A2:{LC['flags']}{l_last}"

    # ---------------- SKU_Summary sheet
    wsu = wb.create_sheet("SKU_Summary", 1)
    wsu.freeze_panes = "C3"
    two_band(wsu, "YOUR SKU INPUTS", len(si), "CALCULATED (live formulas)", len(scalc), sstart)
    for j, (k, h, *_r) in enumerate(SKU_COLUMNS, start=1):
        hdr(wsu.cell(row=2, column=j, value=h))
        wsu.column_dimensions[get_column_letter(j)].width = 28 if k in ("name", "notes") else 13
    for j, (k, h, f) in enumerate(scalc):
        hdr(wsu.cell(row=2, column=sstart + j, value=h), CALC_HEADER_FILL)
        wsu.column_dimensions[SC[k]].width = {"lt_src": 20, "worst": 16}.get(k, 12)
    wsu.row_dimensions[2].height = 62
    for idx, v in enumerate(skus_sorted):
        n = 3 + idx
        for j, k in enumerate(si, start=1):
            val = v.get(k)
            if val == "":
                val = None
            c = wsu.cell(row=n, column=j, value=val)
            c.font = Font(name=FONT, size=10, color="0000FF")
            c.border = BOX
            c.number_format = {"unit_cost": "$#,##0.00", "system_lt": "0.0", "moq": "#,##0"}.get(k, "General")
        X = lambda k: f"{SI[k]}{n}"
        Cc = lambda k: f"{SC[k]}{n}"
        cnt = lambda st: f'COUNTIFS({LR(LI["sku"])},{X("sku")},{LR(LC["status"])},"{st}")'
        fz = {
            "n_po": f'=COUNTIFS({PR(PI["sku"])},{X("sku")},{PR(PC["lt"])},">=0")',
            "lt_mean": f'=IF({Cc("n_po")}>0,AVERAGEIFS({PR(PC["lt"])},{PR(PI["sku"])},{X("sku")}),"")',
            "lt_sd": f'=IF({Cc("n_po")}>1,SQRT(SUMIFS({PR(PC["dev2"])},{PR(PI["sku"])},{X("sku")})/({Cc("n_po")}-1)),"")',
            "lt_gap": f'=IF(AND({Cc("n_po")}>0,ISNUMBER({X("system_lt")})),{Cc("lt_mean")}-{X("system_lt")},"")',
            "lt_used": f'=IF({Cc("n_po")}>={A["min_po"]},{Cc("lt_mean")},IF(ISNUMBER({X("system_lt")}),{X("system_lt")},{A["default_lt"]}))',
            "lt_src": f'=IF({Cc("n_po")}>={A["min_po"]},"PO history ("&{Cc("n_po")}&" POs)",IF(ISNUMBER({X("system_lt")}),"Your system","Profile default"))',
            "lt_sd_used": f'=IF({Cc("n_po")}>={A["min_po"]},N({Cc("lt_sd")}),0)',
            "demand": f'=SUMIFS({LR(LC["d"])},{LR(LI["sku"])},{X("sku")})',
            "on_hand": f'=SUMIFS({LR(LI["on_hand"])},{LR(LI["sku"])},{X("sku")})',
            "inbound": f'=SUMIFS({LR(LI["inbound"])},{LR(LI["sku"])},{X("sku")})',
            "open_po": f'=SUMIFS({PR(PC["open_units"])},{PR(PI["sku"])},{X("sku")})',
            "position": f'={Cc("on_hand")}+{Cc("inbound")}+{Cc("open_po")}',
            "cover": f'=IF({Cc("demand")}>0,{Cc("position")}/{Cc("demand")},IF({Cc("position")}>0,{NONE},0))',
            "worst": (f'=IF({cnt("Stockout risk")}>0,"Stockout risk",IF({cnt("Reorder now")}>0,"Reorder now",'
                      f'IF({cnt("Overstock")}>0,"Overstock",IF({cnt("No sales, stock held")}>0,"No sales, stock held","Healthy"))))'),
            "short": f'=SUMIFS({LR(LC["short"])},{LR(LI["sku"])},{X("sku")})',
            "net_rop": f'=SUMIFS({LR(LC["rop"])},{LR(LI["sku"])},{X("sku")})',
            "net_upto": f'=SUMIFS({LR(LC["upto"])},{LR(LI["sku"])},{X("sku")})',
            "order": f'=IF({Cc("position")}<{Cc("net_rop")},MAX(ROUNDUP({Cc("net_upto")}-{Cc("position")},0),N({X("moq")})),0)',
            "excess_val": f'=SUMIFS({LR(LC["excess_val"])},{LR(LI["sku"])},{X("sku")})',
        }
        for j, (k, h, f) in enumerate(scalc):
            c = wsu.cell(row=n, column=sstart + j, value=fz[k])
            c.font = Font(name=FONT, size=10, bold=(k == "worst"))
            c.border = BOX
            c.number_format = nfmt[f]
    for s, color in STATUS_FILL.items():
        wsu.conditional_formatting.add(f"{SC['worst']}3:{SC['worst']}{s_last}",
                                       FormulaRule(formula=[f'{SC["worst"]}3="{s}"'], fill=PatternFill("solid", fgColor=color)))
    wsu.auto_filter.ref = f"A2:{SC['excess_val']}{s_last}"

    # ---------------- Transfers (static)
    wt = wb.create_sheet("Transfers", 2)
    wt.sheet_view.showGridLines = False
    wt["A1"] = "Suggested transfers between your locations (as run; suggestions only, does not update)"
    wt["A1"].font = Font(name=FONT, bold=True, size=13, color="1F3A5F")
    wt["A2"] = ("Excess stock at a 3PL or your own warehouse moved to a location of the same SKU that is short. "
                "Nothing is moved out of FBA or AWD: removals cost fees and time. Check carton sizes, inbound rules and freight before acting.")
    wt["A2"].font = Font(name=FONT, size=9, color="595959")
    th = ["SKU", "From", "To", "Units", "Value at cost ($)", "Shortage at destination", "Arrives in ~ (wks)", "Note"]
    for j, h in enumerate(th, start=1):
        hdr(wt.cell(row=4, column=j, value=h))
    for i, t in enumerate(transfers, start=5):
        for j, v in enumerate([t["sku"], t["frm"], t["to"], t["units"], t["value"], t["to_status"], t["arrive"], t["note"]], start=1):
            c = wt.cell(row=i, column=j, value=v)
            c.font = Font(name=FONT, size=10)
            c.border = BOX
            c.number_format = {4: "#,##0", 5: "$#,##0", 7: "0.0"}.get(j, "General")
    if not transfers:
        wt.cell(row=5, column=1, value="No transfers worth suggesting on these settings.").font = Font(name=FONT, size=10, italic=True)
    for col, wdt in zip("ABCDEFGH", (14, 12, 12, 9, 12, 16, 11, 60)):
        wt.column_dimensions[col].width = wdt

    # ---------------- Summary
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Cover & Reorder Check"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = f"{brand}  ·  stock as of {as_of:%b %d, %Y}  ·  last {WEEKS} weeks of sales"
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = "A screen to show where to act first, not a forecast. Read the caveats on the Notes tab."
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    heads = ["Status (by SKU and location)", "SKU-location rows", "Units to order / move in", "Excess units",
             "Excess at cost ($)", "Cost of holding the excess, per year ($)", "SKUs whose worst status is this"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    R = lambda k: LR(LC[k])
    show = STATUSES[:6]
    tot = 6 + len(show)
    for i, s in enumerate(show, start=6):
        sm.cell(row=i, column=1, value=s).fill = PatternFill("solid", fgColor=STATUS_FILL[s])
        sm.cell(row=i, column=2, value=f'=COUNTIF({R("status")},A{i})')
        sm.cell(row=i, column=3, value=f'=SUMIF({R("status")},A{i},{R("short")})')
        sm.cell(row=i, column=4, value=f'=SUMIF({R("status")},A{i},{R("excess")})')
        sm.cell(row=i, column=5, value=f'=SUMIF({R("status")},A{i},{R("excess_val")})')
        sm.cell(row=i, column=6, value=f'=SUMIF({R("status")},A{i},{R("carry")})')
        sm.cell(row=i, column=7, value=f'=COUNTIF({SR(SC["worst"])},A{i})' if s != "Reserve" else "")
    sm.cell(row=tot, column=1, value="Total")
    for col in range(2, 8):
        Lc = get_column_letter(col)
        sm.cell(row=tot, column=col, value=f"=SUM({Lc}6:{Lc}{tot - 1})")
    for rr in range(6, tot + 1):
        for col in range(1, 8):
            c = sm.cell(row=rr, column=col)
            c.font = Font(name=FONT, size=10, bold=(rr == tot or col == 1))
            c.border = BOX
            c.number_format = "$#,##0" if col in (5, 6) else ("#,##0" if col > 1 else "General")
    sm.row_dimensions[5].height = 46

    k0 = tot + 2
    sm.cell(row=k0, column=1, value="Lead time check").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    lt_lines = [
        ("SKUs where POs took 2+ weeks longer than your system says", f'=COUNTIF({SR(SC["lt_gap"])},">=2")'),
        ("SKUs where POs arrived 2+ weeks faster than your system says", f'=COUNTIF({SR(SC["lt_gap"])},"<=-2")'),
        ("SKUs judged on your system lead time (too few received POs)", f'=COUNTIF({SR(SC["lt_src"])},"Your system")'),
        ("SKUs judged on the profile default lead time", f'=COUNTIF({SR(SC["lt_src"])},"Profile default")'),
        ("Open POs past their expected date", f'=COUNTIF({PR(PC["overdue"])},"Overdue")'),
        ("Suggested transfers (see Transfers tab; as run)", len(transfers)),
    ]
    for i, (lab, f) in enumerate(lt_lines, start=k0 + 1):
        sm.cell(row=i, column=1, value=lab).font = Font(name=FONT, size=10)
        c = sm.cell(row=i, column=5, value=f)
        c.font = Font(name=FONT, size=10, bold=True)
        c.number_format = "#,##0"

    g0 = k0 + len(lt_lines) + 2
    sm.cell(row=g0, column=1, value="How to read this").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    guide = [
        "Stockout risk: stock on hand runs out before the next stock can arrive (inbound, reserve, open PO, or a PO placed today), and spare stock at your other locations can't bridge the gap.",
        "Reorder now: won't run out before the next arrival, but stock on hand plus everything on the way is below the reorder point.",
        "Overstock: more weeks of cover than your limit, and more than one full order cycle needs. Excess = units above the order-up-to level.",
        "No sales, stock held: stock at a location that sold nothing in 12 weeks. Reserve: AWD or other stock counted toward the location it feeds.",
        "Reorder point = weekly demand x lead time + safety stock. Order-up-to level = reorder point + one order cycle of demand.",
        "Safety stock covers both demand swings and lead time swings, at the service level you chose.",
        "The SKU_Summary tab adds locations up: actual vs system lead time, network cover, and a supplier order when the whole network is below its reorder point.",
    ]
    for i, t in enumerate(guide, start=g0 + 1):
        sm.cell(row=i, column=1, value="•  " + t).font = Font(name=FONT, size=10)
    sm.column_dimensions["A"].width = 30
    for col in "BCDEFG":
        sm.column_dimensions[col].width = 16

    # ---------------- Brand_Profile
    sp = wb.create_sheet("Brand_Profile")
    sp.sheet_view.showGridLines = False
    for j, h in enumerate(["Question", "Your answer"], start=1):
        hdr(sp.cell(row=1, column=j, value=h))
    for i, (key, q, opts, dflt) in enumerate(PROFILE_QUESTIONS, start=2):
        sp.cell(row=i, column=1, value=q).font = Font(name=FONT, size=10)
        sp.cell(row=i, column=1).alignment = Alignment(wrap_text=True)
        c = sp.cell(row=i, column=2, value=profile.get(key, dflt))
        c.font = Font(name=FONT, size=10, color="0000FF")
        if key == "cost_of_capital":
            c.number_format = "0.0%"
        if key in profile.get("_defaulted", []):
            sp.cell(row=i, column=3, value="(not answered; default used)").font = Font(name=FONT, size=9, italic=True, color="C00000")
    sp.column_dimensions["A"].width = 90
    sp.column_dimensions["B"].width = 20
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
    "Weekly demand = units in the last 12 weeks / weeks the SKU was in stock at that location. Days out of stock are taken off, so a stockout doesn't make demand look lower than it was.",
    "Lead time = order date to receipt date of each received PO, averaged per SKU, with its spread (standard deviation). With fewer received POs than your minimum, the lead time in your system is used; with neither, your profile answer. FBA and AWD add your warehouse-to-Amazon weeks.",
    "Safety stock = z x square root of (lead time x weekly demand spread squared + weekly demand squared x lead time spread squared). z comes from the service level you chose.",
    "Reorder point = weekly demand x lead time + safety stock. Order-up-to level = reorder point + weekly demand x weeks between orders.",
    "Stock position = on hand + inbound + reserve stock feeding the location (AWD) + open POs landing there. Open POs with no destination are split by demand.",
    "Next stock arrives = the earliest of: inbound expected date, reserve stock (warehouse-to-Amazon weeks), an open PO's expected date (or order date + lead time). If nothing is on the way, a PO placed today.",
    "Statuses are tested in order: Stockout risk, Reorder now, Overstock, Healthy. Full rules in the methodology.",
]
CAVEATS = [
    "This is a screen, not a forecast. It assumes the next weeks look like the average of the last 12. Seasonal peaks, promotions and launches need a forward view; the Check column flags SKUs whose last 4 weeks moved a lot.",
    "Safety stock assumes demand and lead time vary randomly around their averages. A supplier that is late in a pattern (every Chinese New Year, every peak) needs judgment on top.",
    "Lead time is measured from your PO dates. If your receipt dates are when stock was booked, not when it was sellable, real lead time is longer.",
    "Amazon can limit how much you send in (capacity limits, inbound placement). A reorder point the screen suggests may not be sendable in one go.",
    "Transfers are suggestions. Freight cost, carton quantities, Amazon inbound fees and prep are not checked.",
    "Excess is measured against what one order cycle needs, not against zero. Clearing it is a separate decision; the stock may still sell at full price later.",
    "Inbound vs open PO: if the same units were entered in both places, stock on the way is double counted and risks look smaller than they are.",
]
NOT_INCLUDED = [
    "A full demand forecast: seasonality, promotions, launches and trend are not projected forward.",
    "Executing transfers: freight, carton and pallet sizes, Amazon inbound rules and prep are not checked.",
    "Changing ERP or MRP settings: the suggested reorder points and lead times are not pushed into any system.",
    "Multi-echelon optimization: each location is judged on its own; the best split of stock across the whole network is not solved.",
]
OPEN_QUESTIONS = [
    "What will demand look like over the next season, with promotions, launches and peak built in, rather than the last 12 weeks repeated?",
    "Where should stock sit across FBA, AWD and your 3PLs to hit your delivery promise at the lowest total cost?",
    "What safety stock policy fits each SKU group (by value, volatility and margin) instead of one service level for all?",
    "How should the replenishment process run week to week: who reviews, what triggers a PO, and how system settings are kept current?",
    "Which suppliers' lead times can be shortened or made more reliable, and what is that worth in inventory?",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this skill does not include", NOT_INCLUDED),
    ("Questions this screen cannot answer", OPEN_QUESTIONS),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, rows, sk, po_rows, transfers, a, profile, params, brand, as_of):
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

    pm = {k: v for k, _, v, _, _ in params}
    g = {s: [x for x in rows if x["status"] == s] for s in STATUSES}
    lab = lambda x: f"{x['sku']} @ {x['location']}"

    t = doc.add_paragraph()
    run = t.add_run("Cover & Reorder Check")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  stock as of {as_of:%B %d, %Y}  ·  last {WEEKS} weeks of sales")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    judged = [x for x in rows if x["status"] not in ("Reserve", "Inactive")]
    n_sku = len({x["sku"] for x in judged})
    lines = [f"Across {n_sku} SKUs and {len(judged)} SKU-location combinations: {len(g['Stockout risk'])} are at risk of "
             f"running out before more stock can arrive, {len(g['Reorder now'])} are below their reorder point, "
             f"{len(g['Overstock'])} are overstocked and {len(g['No sales, stock held'])} "
             f"{'holds' if len(g['No sales, stock held']) == 1 else 'hold'} stock that isn't selling. "
             f"{len(g['Healthy'])} are fine."]
    if g["Stockout risk"]:
        worst = sorted(g["Stockout risk"], key=lambda x: -(x["gap"] or 0) * x["d"])[:3]
        lines.append("Most urgent: " + "; ".join(
            f"{lab(x)} runs out in {x['cover_oh']:.1f} weeks with the next stock {x['relief']:.1f} weeks away "
            f"(about {x['gap'] * x['d']:,.0f} units of demand at risk)" for x in worst) + ".")
    ex = sum(x["excess_val"] for x in rows)
    if ex > 0:
        lines.append(f"About {money(ex)} of stock at cost sits above what one order cycle needs, costing roughly "
                     f"{money(sum(x['carry'] for x in rows))} a year to hold.")
    long_lt = [v for v in sk.values() if v["lt_gap"] is not None and v["lt_gap"] >= 2]
    if long_lt:
        lines.append(f"Lead times: for {len(long_lt)} SKU(s), POs took 2+ weeks longer than your system says "
                     f"({', '.join(v['sku'] for v in long_lt)}). Reorder points set on the system number trigger too late.")
    if transfers:
        lines.append(f"{len(transfers)} transfer(s) between your own locations could cover "
                     f"{sum(t['units'] for t in transfers):,.0f} units of shortage before any new PO.")
    for l in lines:
        doc.add_paragraph(l)

    # 2 Stockout risk
    doc.add_heading("2. Stockout risk: act this week", level=1)
    if g["Stockout risk"]:
        table(["SKU @ location", "Units / wk", "Runs out in (wks)", "Next stock in (wks)", "From", "Units to order / move in"],
              [[lab(x), f"{x['d']:,.0f}", f"{x['cover_oh']:.1f}", f"{x['relief']:.1f}", x["relief_src"], f"{x['short']:,.0f}"]
               for x in g["Stockout risk"]], [1.9, 0.7, 0.8, 0.8, 1.6, 1.0])
    else:
        doc.add_paragraph("None.")

    # 3 Reorder now
    doc.add_heading("3. Below reorder point: place POs", level=1)
    if g["Reorder now"]:
        table(["SKU @ location", "Stock position", "Reorder point", "Safety stock", "Lead time (wks)", "Units to order"],
              [[lab(x), f"{x['position']:,.0f}", f"{x['rop']:,.0f}", f"{x['ss']:,.0f}", f"{x['lt']:.1f}", f"{x['short']:,.0f}"]
               for x in g["Reorder now"]], [1.9, 0.9, 0.9, 0.9, 0.8, 0.9])
    else:
        doc.add_paragraph("None.")
    orders = [v for v in sk.values() if v["order"] > 0]
    if orders:
        doc.add_paragraph("Suggested supplier orders: SKUs where stock across all locations, plus everything on order, is "
                          "below the sum of the locations' reorder points. Order up to the network order-up-to level, at least the MOQ. "
                          "Moving stock between locations comes first; see section 5.")
        table(["SKU", "Supplier", "Network position", "Network reorder point", "MOQ", "Suggested order"],
              [[v["sku"], v["supplier"] or "-", f"{v['position']:,.0f}", f"{v['net_rop']:,.0f}",
                f"{v['moq']:,.0f}" if v["moq"] else "-", f"{v['order']:,.0f}"] for v in orders],
              [1.2, 1.6, 0.9, 1.0, 0.7, 1.0])

    # 4 Overstock
    doc.add_heading("4. Overstock and stock that isn't selling", level=1)
    over = g["Overstock"] + g["No sales, stock held"]
    if over:
        table(["SKU @ location", "Status", "Weeks of cover", "Excess units", "Excess at cost", "What to do"],
              [[lab(x), x["status"], wk(x["cover"]), f"{x['excess']:,.0f}", money(x["excess_val"]), x["action"]]
               for x in over], [1.6, 0.9, 0.7, 0.7, 0.8, 2.3])
    else:
        doc.add_paragraph("None.")

    # 5 Transfers
    doc.add_heading("5. Transfers worth looking at", level=1)
    if transfers:
        table(["SKU", "From", "To", "Units", "Note"],
              [[t["sku"], t["frm"], t["to"], f"{t['units']:,.0f}", t["note"]] for t in transfers], [1.2, 1.0, 1.0, 0.7, 3.1])
    else:
        doc.add_paragraph("None worth suggesting on these settings.")

    # 6 Lead time check
    doc.add_heading("6. Lead times: what your POs actually took", level=1)
    lt_rows = [v for v in sk.values() if v["n_po"] or v["system_lt"] is not None]
    table(["SKU", "Received POs", "Actual avg (wks)", "Spread (wks)", "System (wks)", "Used (wks)", "Source"],
          [[v["sku"], v["n_po"], f"{v['lt_mean']:.1f}" if v["lt_mean"] is not None else "-",
            f"{v['lt_sd']:.1f}" if v["lt_sd"] is not None else "-",
            f"{v['system_lt']:g}" if v["system_lt"] is not None else "-", f"{v['lt_used']:.1f}", v["lt_src"]]
           for v in sorted(lt_rows, key=lambda v: -(v["lt_gap"] or 0))], [1.2, 0.7, 0.8, 0.7, 0.7, 0.7, 1.4])
    dflt = [v["sku"] for v in sk.values() if v["lt_src"] == "Profile default"]
    if dflt:
        doc.add_paragraph("No PO history and no system lead time, so your profile answer of "
                          f"{pm['default_lt']:g} weeks was used: " + ", ".join(dflt) + ".")
    od = [po for po in po_rows if po["overdue"]]
    if od:
        doc.add_paragraph(f"{len(od)} open PO(s) are past their expected date: "
                          + ", ".join(f"{po.get('po') or '-'} ({po['sku']})" for po in od) + ". Chase the supplier for a new date.")

    # 7 Data to check
    flagged = [x for x in rows if x["flags"]]
    if flagged:
        doc.add_heading("7. Check before acting", level=1)
        bullets([f"{lab(x)}: {x['flags'].strip()}" for x in flagged])

    # 8 Profile
    doc.add_heading("8. How your answers shaped the screen", level=1)
    items = [
        f"Service level {pm['service']:.0%}: safety stock is set so that about {pm['service']:.0%} of lead times pass without "
        f"running out (z = {pm['z']:.2f}).",
        f"You order every {pm['review']:g} weeks, so the order-up-to level adds {pm['review']:g} weeks of demand on top of the reorder point.",
        f"Above {pm['max_cover']:g} weeks of cover (and more than one order cycle needs) counts as overstock.",
        f"FBA and AWD lead times include {pm['transfer_wk']:g} weeks to get stock from your warehouse into Amazon.",
        f"Excess stock costs {pm['carry_rate']:.0%} of its value a year to hold (cost of money plus storage, insurance, shrink and obsolescence).",
    ]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    doc.add_heading("9. How the numbers are built", level=1)
    bullets(HOW_BUILT)
    doc.add_heading("10. Caveats", level=1)
    bullets(CAVEATS)
    doc.add_heading("11. What this skill does not include", level=1)
    doc.add_paragraph("This screen leaves out a full forecast, executing transfers, changing system settings and "
                      "network-wide optimization. The questions a deeper analysis would answer:")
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

    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()
    d, assumptions, profile, missing = read_input(args.input)
    warnings = data_checks(d, missing, as_of)
    if args.check_only:
        print(json.dumps({"skus": len(d["SKU_Master"]), "inventory_rows": len(d["Inventory_by_Location"]),
                          "sales_rows": len(d["Sales_by_Location"]), "po_lines": len(d["Purchase_Orders"]),
                          "locations": sorted({r["location"] for r in d["Inventory_by_Location"] + d["Sales_by_Location"]}),
                          "warnings": warnings}, indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not (d["Inventory_by_Location"] or d["Sales_by_Location"]):
        print(json.dumps({"error": "No rows on Inventory_by_Location or Sales_by_Location (rows starting with EXAMPLE are skipped)."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}

    rows, sk, po_rows = compute(d, assumptions, p, as_of)
    transfers = suggest_transfers(rows, assumptions, p)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Cover_reorder_results.xlsx")
    memo = os.path.join(args.out_dir, "Cover_reorder_memo.docx")
    write_workbook(xlsx, d, rows, sk, po_rows, transfers, assumptions, profile, params, args.brand, as_of)
    write_memo(memo, rows, sk, po_rows, transfers, assumptions, profile, params, args.brand, as_of)

    r2 = lambda v: round(v, 2) if isinstance(v, float) else v
    summary = {"workbook": xlsx, "memo": memo, "skus": len(sk), "location_rows": len(rows), "warnings": warnings,
               "defaulted_answers": profile["_defaulted"], "parameters": {k: r2(v) for k, v in p.items()},
               "excess_at_cost": round(sum(x["excess_val"] for x in rows)), "by_status": {},
               "lead_times": [{"sku": v["sku"], "used": r2(v["lt_used"]), "source": v["lt_src"], "actual": r2(v["lt_mean"]),
                               "system": v["system_lt"], "gap": r2(v["lt_gap"])} for v in sk.values()],
               "supplier_orders": [{"sku": v["sku"], "units": v["order"]} for v in sk.values() if v["order"] > 0],
               "transfers": [{k: r2(v) for k, v in t.items()} for t in transfers]}
    for s in STATUSES:
        xs = [x for x in rows if x["status"] == s]
        summary["by_status"][s] = {"count": len(xs), "rows": [
            {"sku": x["sku"], "location": x["location"], "weekly": r2(x["d"]), "cover_on_hand": r2(x["cover_oh"]),
             "next_stock_in": r2(x["relief"]), "rop": round(x["rop"]), "position": round(x["position"]),
             "units_short": x["short"], "excess": x["excess"], "action": x["action"], "flags": x["flags"]} for x in xs]}
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
