"""Weekly Supply Chain Scorecard.

Reads the filled input template, applies the brand's definitions and profile answers, and writes:
  1. <out_dir>/Weekly_scorecard_results.xlsx  one-page Scorecard + live, formula-driven KPI workbook
  2. <out_dir>/Weekly_scorecard_memo.docx     short memo: bottom line, decisions, KPI table, commentary
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"] [--as-of YYYY-MM-DD]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"week_end": "Sunday", "lead_time": 10, "priority": "Balanced", "definitions_confirmed": "Yes, confirmed"}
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

from schema import (DEFINITION_SETTINGS, INVENTORY_COLUMNS, KPIS, PO_COLUMNS, PROFILE_QUESTIONS,
                    SALES_COLUMNS, SHIP_COLUMNS, derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUMFMT = {"money": "$#,##0;($#,##0)", "money2": "$#,##0.00", "num": "#,##0", "num1": "#,##0.0", "pct": "0.0%",
          "date": "yyyy-mm-dd", "int": "0"}
CHGFMT = {"money": "+$#,##0;-$#,##0;$0", "money2": "+$#,##0.00;-$#,##0.00;$0.00", "num": "+#,##0;-#,##0;0",
          "num1": "+0.0;-0.0;0.0", "pct": "+0.0%;-0.0%;0.0%"}
BAD = ("Worse than 4-wk avg", "Below target", "Above target")
GOOD = ("Better than 4-wk avg", "On target")
TABLES = {"Sales": (SALES_COLUMNS, "sku"), "Inventory": (INVENTORY_COLUMNS, "sku"),
          "Shipments": (SHIP_COLUMNS, "order_id"), "PO_Lines": (PO_COLUMNS, "po")}
DATE_FIELDS = {"date", "order_date", "ship_by", "ship_date", "due_date", "current_eta", "received_date"}
TYPE_ORDER = {
    "Availability (don't run out)": ["Out of stock", "Low cover", "Late PO", "KPI", "Overstock"],
    "Cash (don't overbuy)": ["Overstock", "Out of stock", "Late PO", "Low cover", "KPI"],
    "Cost (fulfillment and freight)": ["KPI", "Out of stock", "Late PO", "Low cover", "Overstock"],
    "Balanced": ["Out of stock", "Late PO", "Low cover", "KPI", "Overstock"],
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


def _date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str) and v.strip():
        for f in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%m/%d/%y", "%Y/%m/%d"):
            try:
                return dt.datetime.strptime(v.strip(), f).date()
            except ValueError:
                pass
    return None


def excel_weekday(d):
    """Excel WEEKDAY(d, 1): Sunday = 1 ... Saturday = 7."""
    return d.isoweekday() % 7 + 1


def week_of(d, we):
    """Week-end date for date d, same as Excel d + MOD(we - WEEKDAY(d), 7)."""
    if d is None:
        return None
    return d + dt.timedelta(days=(we - excel_weekday(d)) % 7)


def money(v, d=0):
    if v is None:
        return "-"
    return f"${v:,.{d}f}" if v >= 0 else f"-${-v:,.{d}f}"


def fmt_val(v, fmt):
    if v is None or v == "":
        return "-"
    if fmt == "pct":
        return f"{v:.1%}"
    if fmt == "money":
        return money(v)
    if fmt == "money2":
        return money(v, 2)
    if fmt == "num1":
        return f"{v:,.1f}"
    return f"{v:,.0f}"


def fmt_chg(v, fmt):
    if v is None:
        return "-"
    if fmt == "pct":
        return f"{v * 100:+.1f} pts"
    if fmt in ("money", "money2"):
        s = money(abs(v), 2 if fmt == "money2" else 0)
        return ("+" if v >= 0 else "-") + s
    if fmt == "num1":
        return f"{v:+,.1f}"
    return f"{v:+,.0f}"


# --------------------------------------------------------------------------- reading
def _read_table(ws, columns, id_key):
    header_to_key = {h: k for k, h, *_ in columns}
    col_map = {}
    for c in ws[1]:
        if c.value is None:
            continue
        h = str(c.value).replace(" *", "").strip()
        if h in header_to_key:
            col_map[c.column] = header_to_key[h]
    rows, bad_dates = [], 0
    for r in ws.iter_rows(min_row=2):
        rec = {}
        for c in r:
            if c.column in col_map:
                rec[col_map[c.column]] = c.value
        ident = str(rec.get(id_key) or "").strip()
        if not ident or ident.upper().startswith("EXAMPLE"):
            continue
        for k in list(rec):
            if k in DATE_FIELDS:
                raw = rec[k]
                rec[k] = _date(raw)
                if raw not in (None, "") and rec[k] is None:
                    bad_dates += 1
            elif isinstance(rec[k], str):
                rec[k] = rec[k].strip()
        for k in ("sku", "channel", "location", "po", "order_id", "supplier"):
            if k in rec and rec[k] is not None:
                rec[k] = str(rec[k]).strip()
        rows.append(rec)
    return rows, set(col_map.values()), bad_dates


def read_input(path):
    wb = load_workbook(path, data_only=True)
    data, missing, bad = {}, [], {}
    for title, (cols, idk) in TABLES.items():
        if title not in wb.sheetnames:
            data[title] = []
            if title in ("Sales", "Inventory"):
                missing.append(f"tab {title}")
            continue
        rows, found, nbad = _read_table(wb[title], cols, idk)
        data[title] = rows
        bad[title] = nbad
        if rows or title in ("Sales", "Inventory"):
            missing += [f"{title}: {h}" for k, h, req, _ in cols if req and k not in found]

    settings = {k: d for k, _, d, _, _ in DEFINITION_SETTINGS}
    targets = {k: None for k, *_ in KPIS}
    better = {k: b for k, _, _, _, b, _ in KPIS}
    if "Definitions" in wb.sheetnames:
        for r in wb["Definitions"].iter_rows(min_row=5, values_only=True):
            if len(r) >= 4 and r[3] in settings and _isnum(r[1]):
                settings[r[3]] = float(r[1])
            if len(r) >= 5 and r[4] in targets:
                targets[r[4]] = float(r[2]) if _isnum(r[2]) else None
                if str(r[3] or "").strip().lower() in ("higher", "lower", "neutral"):
                    better[r[4]] = str(r[3]).strip().lower()
    profile = {}
    if "Brand_Profile" in wb.sheetnames:
        for r in wb["Brand_Profile"].iter_rows(min_row=5, values_only=True):
            if len(r) >= 5 and r[4] and r[2] not in (None, ""):
                profile[r[4]] = r[2]
    return data, settings, targets, better, profile, missing, bad


# --------------------------------------------------------------------------- checks
def data_checks(data, settings, profile, missing, bad, as_of=None):
    w = []
    we = {"Sunday": 1, "Saturday": 7}.get(profile.get("week_end", "Sunday"), 1)
    if missing:
        w.append("Required columns or tabs not found (check header names): " + ", ".join(missing))
    for t, n in bad.items():
        if n:
            w.append(f"{t}: {n} date cell(s) could not be read as dates. Use YYYY-MM-DD or a real Excel date.")
    S, I, SH, PO = data["Sales"], data["Inventory"], data["Shipments"], data["PO_Lines"]
    sweeks = sorted({week_of(r.get("date"), we) for r in S if r.get("date")})
    iweeks = sorted({week_of(r.get("date"), we) for r in I if r.get("date")})
    if len(sweeks) < 2:
        w.append(f"Only {len(sweeks)} week(s) of sales. Week-on-week comparison needs at least 2; the 4-week average needs 5.")
    elif len(sweeks) < 5:
        w.append(f"{len(sweeks)} weeks of sales: the '4-week average' uses the {len(sweeks) - 1} week(s) available before this week.")
    if sweeks:
        cur = max(sweeks + iweeks)
        miss = [d for d in sweeks if d not in iweeks]
        if miss:
            w.append("No inventory snapshot for week(s) ending " + ", ".join(f"{d:%b %d}" for d in miss)
                     + ". Stock KPIs for those weeks are left blank.")
        if as_of and cur > as_of:
            w.append(f"The latest week ends {cur:%b %d}, after the data date {as_of:%b %d}: this week is not complete yet, "
                     "so sales and shipments will look low. Run after the week closes, or remove the partial week.")
        if SH:
            shweeks = {week_of(r.get("ship_date"), we) for r in SH}
            if cur not in shweeks:
                w.append(f"No shipments dated in the week ending {cur:%b %d}. On-time ship and cost per order will be blank.")
    ssku = {r["sku"] for r in S}
    isku = {r["sku"] for r in I}
    orphan = sorted(ssku - isku)
    if orphan:
        w.append(f"{len(orphan)} SKU(s) sell but never appear on the Inventory tab (treated as zero stock, so they count as "
                 "out of stock): " + ", ".join(orphan[:12]) + (" ..." if len(orphan) > 12 else ""))
    for r in I:
        if not (_num(r.get("unit_cost")) > 0):
            w.append("Some inventory rows have no landed cost; inventory $ will be understated. First: "
                     f"{r['sku']} at {r.get('location')}.")
            break
    seen, dups = set(), set()
    for r in S:
        k = (week_of(r.get("date"), we), r["sku"], (r.get("channel") or "").lower())
        if k in seen and r.get("date") and k[0] == r.get("date"):
            dups.add(f"{r['sku']} / {r.get('channel')}")
        seen.add(k)
    if dups:
        w.append("Several sales rows share the same week-end date, SKU and channel (added together): " + ", ".join(sorted(dups)[:8]))
    seen, dups = set(), set()
    for r in I:
        k = (r.get("date"), r["sku"], (r.get("location") or "").lower())
        if k in seen:
            dups.add(f"{r['sku']} / {r.get('location')}")
        seen.add(k)
    if dups:
        w.append("Duplicate inventory rows for the same date, SKU and location (added together): " + ", ".join(sorted(dups)[:8]))
    if I:
        snaps = {}
        for r in I:
            if r.get("date"):
                snaps.setdefault(week_of(r["date"], we), set()).add(r["date"])
        multi = [k for k, v in snaps.items() if len(v) > 1]
        if multi:
            w.append("More than one inventory snapshot date inside the same week (they are added together, double-counting stock): "
                     + ", ".join(f"week ending {d:%b %d}" for d in sorted(multi)))
    if SH:
        neg = sum(1 for r in SH if r.get("ship_date") and r.get("order_date") and r["ship_date"] < r["order_date"])
        if neg:
            w.append(f"{neg} shipment(s) have a ship date before the order date.")
        nodate = sum(1 for r in SH if not r.get("ship_date"))
        if nodate:
            w.append(f"{nodate} shipment row(s) have no ship date and are ignored.")
        sla = sum(1 for r in SH if not r.get("ship_by"))
        if sla:
            w.append(f"{sla} of {len(SH)} shipments have no ship-by date; on time is judged as order date + "
                     f"{settings['ship_sla_days']:.0f} days (Definitions tab).")
        if all(r.get("fulfill_cost") in (None, "") for r in SH):
            w.append("No fulfillment cost on any shipment: cost per order will be blank.")
    else:
        w.append("Shipments tab is empty: on-time ship and cost per order will be blank.")
    if PO:
        nodue = [r["po"] for r in PO if not r.get("due_date")]
        if nodue:
            w.append(f"{len(nodue)} PO line(s) have no original due date and can't be judged on time: " + ", ".join(nodue[:8]))
        if as_of:
            fut = [r["po"] for r in PO if r.get("received_date") and r["received_date"] > as_of]
            if fut:
                w.append("PO line(s) with a received date in the future: " + ", ".join(fut[:8]))
    else:
        w.append("PO_Lines tab is empty: PO on-time and open-PO cover will be blank.")
    if str(profile.get("definitions_confirmed", "")).startswith("Not") or "definitions_confirmed" not in profile:
        w.append("Definitions not confirmed yet. Walk through the Definitions tab with the brand before the first run.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def compute(data, s, p, targets, better, profile):
    we = int(p["week_end_weekday"])
    S = [dict(r, wk=week_of(r.get("date"), we)) for r in data["Sales"] if r.get("date")]
    I = [dict(r, wk=week_of(r.get("date"), we)) for r in data["Inventory"] if r.get("date")]
    SH = []
    for r in data["Shipments"]:
        if not r.get("ship_date") or not r.get("order_date"):
            continue
        sb = r.get("ship_by") or (r["order_date"] + dt.timedelta(days=int(s["ship_sla_days"])))
        SH.append(dict(r, wk=week_of(r["ship_date"], we), ship_by_used=sb, on_time=1 if r["ship_date"] <= sb else 0))
    tol = dt.timedelta(days=int(s["po_tolerance_days"]))
    PO = []
    for r in data["PO_Lines"]:
        rd, dd = r.get("received_date"), r.get("due_date")
        PO.append(dict(r, rwk=week_of(rd, we) if rd else None,
                       on_time=(1 if (rd and dd and rd <= dd + tol) else (0 if rd else None)),
                       open_units=0 if rd else _num(r.get("units"))))
    weeks = sorted({r["wk"] for r in S} | {r["wk"] for r in I})
    if not weeks:
        raise SystemExit(json.dumps({"error": "No dated rows on the Sales or Inventory tabs."}))
    cur = weeks[-1]
    B, A = int(s["cover_basis_weeks"]), int(s["active_weeks"])
    skus = sorted({r["sku"] for r in S} | {r["sku"] for r in I})
    sku_cost = {}
    for r in sorted(I, key=lambda x: x["wk"]):
        if _num(r.get("unit_cost")) > 0:
            sku_cost[r["sku"]] = _num(r["unit_cost"])

    def in_window(wk, end, n):
        return end - dt.timedelta(days=7 * n) < wk <= end

    trend = []
    for w in weeks:
        k = {"week": w}
        k["units"] = sum(_num(r.get("units")) for r in S if r["wk"] == w)
        k["revenue"] = sum(_num(r.get("revenue")) for r in S if r["wk"] == w)
        inv = [r for r in I if r["wk"] == w]
        has = bool(inv)
        k["inv_units"] = sum(_num(r.get("on_hand")) for r in inv) if has else None
        k["inv_value"] = sum(_num(r.get("on_hand")) * _num(r.get("unit_cost")) for r in inv) if has else None
        nwin = sum(1 for x in weeks if in_window(x, w, B))
        k["basis_weeks"] = nwin
        k["rate"] = sum(_num(r.get("units")) for r in S if in_window(r["wk"], w, B)) / nwin if nwin else 0
        k["wos"] = k["inv_units"] / k["rate"] if has and k["rate"] > 0 else None
        if has:
            act = [x for x in skus if sum(_num(r.get("units")) for r in S if r["sku"] == x and in_window(r["wk"], w, A)) > 0]
            oh = {}
            for r in inv:
                oh[r["sku"]] = oh.get(r["sku"], 0) + _num(r.get("on_hand"))
            k["n_active"] = len(act)
            k["n_instock"] = sum(1 for x in act if oh.get(x, 0) >= s["in_stock_min"])
            k["in_stock"] = k["n_instock"] / len(act) if act else None
            tot = k["units"] + k["inv_units"]
            k["sell_through"] = k["units"] / tot if tot > 0 else None
        else:
            k["in_stock"] = k["sell_through"] = None
        sh = [r for r in SH if r["wk"] == w]
        k["orders"] = len(sh)
        k["on_time_ship"] = sum(r["on_time"] for r in sh) / len(sh) if sh else None
        withc = [r for r in sh if r.get("fulfill_cost") not in (None, "") and _isnum(r.get("fulfill_cost"))]
        k["fulfill_cost"] = sum(_num(r["fulfill_cost"]) for r in withc)
        k["cost_per_order"] = k["fulfill_cost"] / len(withc) if withc else None
        po = [r for r in PO if r["rwk"] == w]
        k["po_received"] = len(po)
        k["po_on_time"] = sum(r["on_time"] or 0 for r in po) / len(po) if po else None
        k["po_receipts_value"] = sum(_num(r.get("units")) * _num(r.get("unit_cost")) for r in po)
        trend.append(k)

    n = len(trend) - 1
    params = dict(p)
    rows = []
    for key, name, definition, fmt, _b, kind in KPIS:
        bw = better[key]
        cv = trend[n][key]
        pv = trend[n - 1][key] if n >= 1 else None
        prior = [trend[i][key] for i in range(max(0, n - 4), n) if trend[i][key] is not None]
        avg = sum(prior) / len(prior) if prior else None
        chg = cv - pv if (cv is not None and pv is not None) else None
        tgt = targets.get(key)
        thr = None
        if cv is None:
            status = "No data"
        elif tgt is not None:
            if bw == "lower":
                status = "On target" if cv <= tgt else "Above target"
            elif bw == "higher":
                status = "On target" if cv >= tgt else "Below target"
            else:
                status = "At/above target" if cv >= tgt else "Below target"
        elif avg is None:
            status = "No history"
        else:
            thr = s["alert_pts"] if kind == "pts" else abs(avg) * (p["alert_cost"] if key == "cost_per_order" else s["alert_pct"])
            if cv - avg > thr:
                status = {"higher": "Better than 4-wk avg", "lower": "Worse than 4-wk avg"}.get(bw, "Up vs 4-wk avg")
            elif avg - cv > thr:
                status = {"higher": "Worse than 4-wk avg", "lower": "Better than 4-wk avg"}.get(bw, "Down vs 4-wk avg")
            else:
                status = "In line with 4-wk avg"
        rows.append({"key": key, "name": name, "fmt": fmt, "cur": cv, "prior": pv, "change": chg, "avg": avg,
                     "target": tgt, "status": status, "better": bw, "kind": kind})

    # --- SKU status, current week
    def sku_sum(rows_, sku, field, cond):
        return sum(_num(r.get(field)) for r in rows_ if r["sku"] == sku and cond(r))

    nb = trend[n]["basis_weeks"]
    sku_rows = []
    for x in skus:
        oh = sku_sum(I, x, "on_hand", lambda r: r["wk"] == cur)
        val = sum(_num(r.get("on_hand")) * _num(r.get("unit_cost")) for r in I if r["sku"] == x and r["wk"] == cur)
        u_wk = sku_sum(S, x, "units", lambda r: r["wk"] == cur)
        r_wk = sku_sum(S, x, "revenue", lambda r: r["wk"] == cur)
        rate = sku_sum(S, x, "units", lambda r: in_window(r["wk"], cur, B)) / nb if nb else 0
        rrate = sku_sum(S, x, "revenue", lambda r: in_window(r["wk"], cur, B)) / nb if nb else 0
        wos = oh / rate if rate > 0 else (999 if oh > 0 else 0)
        open_u = sum(r["open_units"] for r in PO if r["sku"] == x)
        cover_po = (oh + open_u) / rate if rate > 0 else (999 if oh + open_u > 0 else 0)
        active = sku_sum(S, x, "units", lambda r: in_window(r["wk"], cur, A)) > 0
        excess = 0 if oh <= 0 else (max(0, oh - p["overstock_eff"] * rate) if rate > 0 else oh)
        excess_val = excess * val / oh if oh > 0 else 0
        if active and oh < s["in_stock_min"]:
            flag = "Out of stock"
        elif rate > 0 and cover_po < p["low_cover"]:
            flag = "Low cover"
        elif wos > p["overstock_eff"] and excess_val >= s["min_exception_value"]:
            flag = "Overstock"
        else:
            flag = ""
        etas = [r.get("current_eta") or r.get("due_date") for r in PO if r["sku"] == x and r["open_units"] > 0]
        etas = [e for e in etas if e]
        sku_rows.append({"sku": x, "on_hand": oh, "inv_value": val, "units_wk": u_wk, "rev_wk": r_wk, "rate": rate,
                         "rev_rate": rrate, "wos": wos, "open_po": open_u, "cover_po": cover_po, "active": int(active),
                         "excess": excess, "excess_val": excess_val, "flag": flag, "next_eta": min(etas) if etas else None,
                         "cost": sku_cost.get(x, 0)})

    # --- decisions
    dec = []
    for r in sku_rows:
        if r["flag"] == "Out of stock":
            eta = f"; next PO ETA {r['next_eta']:%b %d}" if r["next_eta"] else "; no open PO"
            dec.append({"type": "Out of stock", "item": r["sku"], "impact": r["rev_rate"],
                        "detail": f"0 sellable units vs ~{r['rate']:,.0f} units / {money(r['rev_rate'])} a week at its run rate"
                                  f"{eta}",
                        "decide": "Expedite the open PO, move stock from another location, or pause ads on it?"})
        elif r["flag"] == "Low cover":
            dec.append({"type": "Low cover", "item": r["sku"], "impact": r["rev_rate"],
                        "detail": f"{r['cover_po']:.1f} weeks of cover incl. {r['open_po']:,.0f} units on open POs "
                                  f"vs {p['low_cover']:.0f}-week lead time + buffer",
                        "decide": "Place or pull forward a PO this week?"})
        elif r["flag"] == "Overstock":
            wtxt = "no sales in the run-rate window" if r["rate"] == 0 else f"{r['wos']:.0f} weeks of cover"
            dec.append({"type": "Overstock", "item": r["sku"], "impact": r["excess_val"],
                        "detail": f"{wtxt}; ~{r['excess']:,.0f} units ({money(r['excess_val'])}) above the "
                                  f"{p['overstock_eff']:.0f}-week line",
                        "decide": "Pause reorders, cancel open POs, or plan a sell-down?"})
    late = []
    for r in PO:
        dd = r.get("due_date")
        if r["open_units"] > 0 and dd and cur > dd + tol:
            uc = _num(r.get("unit_cost")) or sku_cost.get(r["sku"], 0)
            v = r["open_units"] * uc
            days = (cur - dd).days
            eta = r.get("current_eta")
            late.append(dict(r, days_late=days, value=v))
            dec.append({"type": "Late PO", "item": f"{r['po']} / {r['sku']}", "impact": v,
                        "detail": f"{days} days past original due date ({dd:%b %d}); {r['open_units']:,.0f} units, {money(v)}"
                                  + (f"; ETA now {eta:%b %d}" if eta else "; no new ETA"),
                        "decide": "Chase the supplier, or plan around the new date?"})
    for k in rows:
        if k["status"] in BAD:
            ref = f"target {fmt_val(k['target'], k['fmt'])}" if k["target"] is not None else f"4-wk avg {fmt_val(k['avg'], k['fmt'])}"
            dec.append({"type": "KPI", "item": k["name"], "impact": 0,
                        "detail": f"{fmt_val(k['cur'], k['fmt'])} this week vs {ref} ({k['status'].lower()})",
                        "decide": "Find the cause before next week's review: one-off or a trend?"})
    order = TYPE_ORDER.get(profile.get("priority"), TYPE_ORDER["Balanced"])
    dec.sort(key=lambda d: (order.index(d["type"]), -d["impact"]))

    # --- commentary
    com = []
    t0, t1 = trend[n], trend[n - 1] if n >= 1 else None
    kr = {k["key"]: k for k in rows}
    if t1:
        rv = kr["revenue"]
        line = (f"Net revenue {money(t0['revenue'])}, {fmt_chg(rv['change'], 'money')} vs last week")
        if rv["avg"]:
            line += f" and {(t0['revenue'] / rv['avg'] - 1):+.1%} vs the 4-week average"
        line += f"; {t0['units']:,.0f} units sold."
        com.append(line)
        deltas = []
        for x in skus:
            a_ = sku_sum(S, x, "revenue", lambda r: r["wk"] == cur)
            b_ = sku_sum(S, x, "revenue", lambda r: r["wk"] == t1["week"])
            deltas.append((a_ - b_, x))
        deltas.sort()
        if deltas and deltas[0][0] < 0:
            com.append(f"Biggest revenue drop: {deltas[0][1]} ({money(deltas[0][0])} vs last week)"
                       + (f"; biggest gain: {deltas[-1][1]} (+{money(deltas[-1][0])})." if deltas[-1][0] > 0 else "."))
    if t0["inv_value"] is not None and t1 and t1["inv_value"] is not None:
        d = t0["inv_value"] - t1["inv_value"]
        cogs = sum(_num(r.get("units")) * sku_cost.get(r["sku"], 0) for r in S if r["wk"] == cur)
        com.append(f"Inventory at cost {money(t0['inv_value'])}, {fmt_chg(d, 'money')} vs last week "
                   f"({d / t1['inv_value']:+.1%}): {money(t0['po_receipts_value'])} of PO receipts in, about {money(cogs)} "
                   f"sold out at cost.")
    locs = sorted({r.get("location") for r in SH if r.get("location")})
    if len(locs) > 1:
        parts = []
        for lc in locs:
            a_ = [r for r in SH if r["wk"] == cur and r.get("location") == lc]
            b_ = [r for r in SH if t1 and r["wk"] == t1["week"] and r.get("location") == lc]
            if a_:
                pa = sum(r["on_time"] for r in a_) / len(a_)
                pb = sum(r["on_time"] for r in b_) / len(b_) if b_ else None
                parts.append((pa, lc, pb, len(a_)))
        if parts:
            parts.sort()
            pa, lc, pb, nn = parts[0]
            com.append(f"On-time ship by warehouse this week: " + ", ".join(f"{l} {a:.0%}" for a, l, _, _ in sorted(parts, key=lambda z: z[1]))
                       + f". Lowest is {lc} ({nn:,} orders" + (f", {pb:.0%} last week)." if pb is not None else ")."))
    cpo = kr["cost_per_order"]
    if cpo["cur"] is not None and cpo["avg"]:
        com.append(f"Fulfillment cost per order {money(cpo['cur'], 2)} vs {money(cpo['avg'], 2)} 4-week average "
                   f"({cpo['cur'] / cpo['avg'] - 1:+.1%}).")
    if late:
        com.append(f"{len(late)} PO line(s) are past their original due date and not received, worth {money(sum(x['value'] for x in late))} "
                   "at cost.")
    return {"weeks": weeks, "cur": cur, "trend": trend, "rows": rows, "skus": sku_rows, "decisions": dec,
            "commentary": com, "late": late, "params": params}


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _data_tab(wb, title, columns, rows, calc, widths=14):
    """Write raw input rows (blue) plus calculated columns (formulas). Returns (sheet, letters, last_row)."""
    ws = wb.create_sheet(title)
    ws.freeze_panes = "A2"
    keys = [k for k, *_ in columns]
    L = {k: get_column_letter(i) for i, k in enumerate(keys, start=1)}
    for i, (k, h, *_r) in enumerate(columns, start=1):
        hdr(ws.cell(row=1, column=i, value=h))
        ws.column_dimensions[get_column_letter(i)].width = widths
    start = len(keys) + 1
    for i, (k, h, _f, _fmt) in enumerate(calc):
        L[k] = get_column_letter(start + i)
        hdr(ws.cell(row=1, column=start + i, value=h), CALC_HEADER_FILL)
        ws.column_dimensions[L[k]].width = widths
    ws.row_dimensions[1].height = 44
    for ri, rec in enumerate(rows, start=2):
        for j, k in enumerate(keys, start=1):
            c = ws.cell(row=ri, column=j, value=rec.get(k))
            c.font = Font(name=FONT, size=10, color="0000FF")
            if k in DATE_FIELDS:
                c.number_format = "yyyy-mm-dd"
            elif k in ("revenue", "unit_cost", "fulfill_cost"):
                c.number_format = "$#,##0.00"
            elif k in ("units", "on_hand"):
                c.number_format = "#,##0"
        for i, (k, h, f, fmt) in enumerate(calc):
            c = ws.cell(row=ri, column=start + i, value=f(ri, L))
            c.font = Font(name=FONT, size=10)
            c.number_format = NUMFMT.get(fmt, "General")
    last = max(2, 1 + len(rows))
    ws.auto_filter.ref = f"A1:{get_column_letter(start + len(calc) - 1)}{last}"
    return ws, L, last


def write_workbook(path, data, res, s, p_list, targets, better, profile, brand):
    wb = Workbook()
    trend, rows, cur = res["trend"], res["rows"], res["cur"]
    nweeks = len(trend)

    # ---------------- Definitions (built first so every formula can point at it)
    dfn = wb.active
    dfn.title = "Definitions"
    dfn.sheet_view.showGridLines = False
    dfn["A1"] = "Definitions and settings in use (edit the blue values and the whole workbook updates)"
    dfn["A1"].font = Font(name=FONT, bold=True, size=13, color="1F3A5F")
    dfn["A2"] = "Keep these fixed week to week so this week compares like for like with earlier weeks."
    dfn["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")
    for j, h in enumerate(["Setting", "Value", "What it means", "Key"], start=1):
        hdr(dfn.cell(row=3, column=j, value=h))
    D = {}

    def drow(r, key, label, val, fmt, note, blue=True):
        dfn.cell(row=r, column=1, value=label).font = Font(name=FONT, size=10)
        dfn.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="center")
        c = dfn.cell(row=r, column=2, value=val)
        c.font = Font(name=FONT, size=10, color="0000FF" if blue else "000000")
        c.number_format = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0", "date": "yyyy-mm-dd"}.get(fmt, "General")
        m = dfn.cell(row=r, column=3, value=note)
        m.font = Font(name=FONT, size=9, color="595959")
        m.alignment = Alignment(wrap_text=True, vertical="center")
        dfn.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        dfn.row_dimensions[r].height = 28
        D[key] = f"Definitions!$B${r}"

    r = 4
    for key, label, default, fmt, meaning in DEFINITION_SETTINGS:
        changed = abs(float(s[key]) - float(default)) > 1e-9
        drow(r, key, label, s[key], fmt, ("Changed by you. " if changed else "Default. ") + meaning)
        r += 1
    for key, label, val, fmt, note in p_list:
        drow(r, key, label, val, fmt, "From your Brand_Profile answers: " + note)
        r += 1
    t_first, t_last = 3, 2 + nweeks
    drow(r, "current_week", "This week (week ending)", f"=MAX(KPI_Trend!$A${t_first}:$A${t_last})", "date",
         "Latest week in the data. Every 'this week' figure uses it.", blue=False)
    r += 2
    kh = r
    for j, h in enumerate(["KPI", "Definition", "Target", "Better when", "Key"], start=1):
        hdr(dfn.cell(row=kh, column=j, value=h))
    KT, KB = {}, {}
    for i, (key, name, definition, fmt, _b, kind) in enumerate(KPIS, start=kh + 1):
        dfn.cell(row=i, column=1, value=name).font = Font(name=FONT, size=10, bold=True)
        dd = dfn.cell(row=i, column=2, value=definition)
        dd.font = Font(name=FONT, size=9)
        dd.alignment = Alignment(wrap_text=True, vertical="center")
        t = dfn.cell(row=i, column=3, value=targets.get(key))
        t.font = Font(name=FONT, size=10, color="0000FF")
        t.number_format = NUMFMT[fmt]
        b = dfn.cell(row=i, column=4, value=better[key])
        b.font = Font(name=FONT, size=10, color="0000FF")
        dfn.cell(row=i, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        dfn.row_dimensions[i].height = 36
        KT[key], KB[key] = f"Definitions!$C${i}", f"Definitions!$D${i}"
    dfn.cell(row=kh + len(KPIS) + 2, column=1,
             value="Targets are yours to set. A blank target means each week is compared with your own 4-week average."
             ).font = Font(name=FONT, size=9, italic=True, color="595959")
    dfn.column_dimensions["A"].width = 58
    dfn.column_dimensions["B"].width = 60
    dfn.column_dimensions["C"].width = 60
    dfn.column_dimensions["D"].width = 14
    dfn.column_dimensions["E"].width = 18
    WE, CUR = D["week_end_weekday"], D["current_week"]
    wk = lambda cell: f'IF(ISNUMBER({cell}),{cell}+MOD({WE}-WEEKDAY({cell}),7),"")'

    # ---------------- data tabs
    S = data["Sales"]
    I = data["Inventory"]
    SH = [r for r in data["Shipments"]]
    PO = data["PO_Lines"]
    sales_ws, SL, s_last = _data_tab(wb, "Sales", SALES_COLUMNS, S,
                                     [("week", "Week ending", lambda n, L: "=" + wk(f"{L['date']}{n}"), "date")])
    inv_ws, IL, i_last = _data_tab(wb, "Inventory", INVENTORY_COLUMNS, I, [
        ("week", "Week ending", lambda n, L: "=" + wk(f"{L['date']}{n}"), "date"),
        ("value", "Value at cost ($)", lambda n, L: f"=N({L['on_hand']}{n})*N({L['unit_cost']}{n})", "money"),
    ])
    sh_ws, HL, h_last = _data_tab(wb, "Shipments", SHIP_COLUMNS, SH, [
        ("week", "Week shipped", lambda n, L: "=" + wk(f"{L['ship_date']}{n}"), "date"),
        ("sb_used", "Ship-by used", lambda n, L: f'=IF(ISNUMBER({L["ship_by"]}{n}),{L["ship_by"]}{n},'
                                                 f'IF(ISNUMBER({L["order_date"]}{n}),{L["order_date"]}{n}+{D["ship_sla_days"]},""))', "date"),
        ("on_time", "On time? (1=yes)", lambda n, L: f'=IF(AND(ISNUMBER({L["ship_date"]}{n}),ISNUMBER({L["sb_used"]}{n})),'
                                                     f'IF({L["ship_date"]}{n}<={L["sb_used"]}{n},1,0),"")', "int"),
    ])
    po_ws, PL, p_last = _data_tab(wb, "PO_Lines", PO_COLUMNS, PO, [
        ("rweek", "Week received", lambda n, L: "=" + wk(f"{L['received_date']}{n}"), "date"),
        ("on_time", "Received on time? (1=yes)", lambda n, L: f'=IF(ISNUMBER({L["received_date"]}{n}),'
                                                              f'IF({L["received_date"]}{n}<={L["due_date"]}{n}+{D["po_tolerance_days"]},1,0),"")', "int"),
        ("open", "Open units", lambda n, L: f'=IF(ISNUMBER({L["received_date"]}{n}),0,N({L["units"]}{n}))', "num"),
        ("late_days", "Days past original due (open lines)",
         lambda n, L: f'=IF(AND({L["open"]}{n}>0,ISNUMBER({L["due_date"]}{n})),IF({CUR}>{L["due_date"]}{n}+{D["po_tolerance_days"]},'
                      f'{CUR}-{L["due_date"]}{n},""),"")', "num"),
        ("open_value", "Open value at cost ($)", lambda n, L: f'={L["open"]}{n}*N({L["unit_cost"]}{n})', "money"),
        ("recv_value", "Received value at cost ($)",
         lambda n, L: f'=IF(ISNUMBER({L["received_date"]}{n}),N({L["units"]}{n})*N({L["unit_cost"]}{n}),0)', "money"),
    ])
    rg = lambda sheet, L, k, last: f"{sheet}!${L[k]}$2:${L[k]}${last}"
    sR = lambda k: rg("Sales", SL, k, s_last)
    iR = lambda k: rg("Inventory", IL, k, i_last)
    hR = lambda k: rg("Shipments", HL, k, h_last)
    pR = lambda k: rg("PO_Lines", PL, k, p_last)
    for ws_, L_, last_ in ((po_ws, PL, p_last),):
        ws_.conditional_formatting.add(f"{L_['late_days']}2:{L_['late_days']}{last_}",
                                       FormulaRule(formula=[f"ISNUMBER({L_['late_days']}2)"], fill=PatternFill("solid", fgColor="F8CBAD")))

    # ---------------- SKU_Week helper (for the in-stock rate)
    skus = [x["sku"] for x in res["skus"]]
    sw = wb.create_sheet("SKU_Week")
    for j, h in enumerate(["SKU", "Week ending", "On hand, all locations", "Units sold in active window", "Active? (1=yes)",
                           "In stock? (1=yes)"], start=1):
        hdr(sw.cell(row=1, column=j, value=h), CALC_HEADER_FILL if j > 2 else HEADER_FILL)
        sw.column_dimensions[get_column_letter(j)].width = 16
    sw.row_dimensions[1].height = 44
    rr = 2
    for x in skus:
        for t in trend:
            sw.cell(row=rr, column=1, value=x)
            c = sw.cell(row=rr, column=2, value=t["week"])
            c.number_format = "yyyy-mm-dd"
            sw.cell(row=rr, column=3, value=f"=SUMIFS({iR('on_hand')},{iR('sku')},$A{rr},{iR('week')},$B{rr})")
            sw.cell(row=rr, column=4, value=f'=SUMIFS({sR("units")},{sR("sku")},$A{rr},{sR("week")},"<="&$B{rr},'
                                            f'{sR("week")},">"&($B{rr}-7*{D["active_weeks"]}))')
            sw.cell(row=rr, column=5, value=f"=IF(D{rr}>0,1,0)")
            sw.cell(row=rr, column=6, value=f"=IF(AND(E{rr}=1,C{rr}>={D['in_stock_min']}),1,0)")
            rr += 1
    sw_last = max(2, rr - 1)
    swR = lambda col: f"SKU_Week!${col}$2:${col}${sw_last}"
    sw.freeze_panes = "A2"

    # ---------------- KPI_Trend
    kt = wb.create_sheet("KPI_Trend")
    kt.freeze_panes = "B3"
    kt["A1"] = "Every week in the data (live formulas: edit a data tab or a definition and these update)"
    kt["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    tcols = [("week", "Week ending", "date"), ("units", "Units sold", "num"), ("revenue", "Net revenue ($)", "money"),
             ("inv_units", "Units on hand, week end", "num"), ("inv_value", "Inventory at cost ($)", "money"),
             ("basis_weeks", "Weeks in run-rate window", "num"), ("rate", "Avg weekly units (run rate)", "num1"),
             ("wos", "Weeks of cover", "num1"), ("in_stock", "In-stock rate", "pct"), ("sell_through", "Sell-through", "pct"),
             ("orders", "Orders shipped", "num"), ("on_time_ship", "On-time ship", "pct"),
             ("fulfill_cost", "Fulfillment cost ($)", "money"), ("orders_cost", "Orders with a cost", "num"),
             ("cost_per_order", "Fulfillment cost per order ($)", "money2"), ("po_received", "PO lines received", "num"),
             ("po_on_time", "PO on-time", "pct"), ("po_receipts_value", "PO receipts at cost ($)", "money")]
    T = {k: get_column_letter(i) for i, (k, *_r) in enumerate(tcols, start=1)}
    for i, (k, h, f) in enumerate(tcols, start=1):
        hdr(kt.cell(row=2, column=i, value=h), HEADER_FILL if k == "week" else CALC_HEADER_FILL)
        kt.column_dimensions[get_column_letter(i)].width = 13
    kt.row_dimensions[2].height = 46
    for idx, t in enumerate(trend):
        n = t_first + idx
        A_ = f"$A{n}"
        c = lambda k: f"{T[k]}{n}"
        hasinv = f"COUNTIFS({iR('week')},{A_})>0"
        win = lambda rngw, nw: f'{rngw},"<="&{A_},{rngw},">"&({A_}-7*{nw})'
        f = {
            "week": t["week"],
            "units": f"=SUMIFS({sR('units')},{sR('week')},{A_})",
            "revenue": f"=SUMIFS({sR('revenue')},{sR('week')},{A_})",
            "inv_units": f'=IF({hasinv},SUMIFS({iR("on_hand")},{iR("week")},{A_}),"")',
            "inv_value": f'=IF({hasinv},SUMIFS({iR("value")},{iR("week")},{A_}),"")',
            "basis_weeks": f'=COUNTIFS({win(f"$A${t_first}:$A${t_last}", D["cover_basis_weeks"])})',
            "rate": f'=IF({c("basis_weeks")}>0,SUMIFS({sR("units")},{win(sR("week"), D["cover_basis_weeks"])})/{c("basis_weeks")},0)',
            "wos": f'=IF(AND(ISNUMBER({c("inv_units")}),{c("rate")}>0),{c("inv_units")}/{c("rate")},"")',
            "in_stock": f'=IF({hasinv},IFERROR(COUNTIFS({swR("B")},{A_},{swR("F")},1)/COUNTIFS({swR("B")},{A_},{swR("E")},1),""),"")',
            "sell_through": f'=IF(ISNUMBER({c("inv_units")}),IFERROR({c("units")}/({c("units")}+{c("inv_units")}),""),"")',
            "orders": f"=COUNTIFS({hR('week')},{A_})",
            "on_time_ship": f'=IF({c("orders")}>0,COUNTIFS({hR("week")},{A_},{hR("on_time")},1)/{c("orders")},"")',
            "fulfill_cost": f"=SUMIFS({hR('fulfill_cost')},{hR('week')},{A_})",
            "orders_cost": f'=COUNTIFS({hR("week")},{A_},{hR("fulfill_cost")},">=0")',
            "cost_per_order": f'=IF({c("orders_cost")}>0,{c("fulfill_cost")}/{c("orders_cost")},"")',
            "po_received": f"=COUNTIFS({pR('rweek')},{A_})",
            "po_on_time": f'=IF({c("po_received")}>0,COUNTIFS({pR("rweek")},{A_},{pR("on_time")},1)/{c("po_received")},"")',
            "po_receipts_value": f"=SUMIFS({pR('recv_value')},{pR('rweek')},{A_})",
        }
        for i, (k, h, fm) in enumerate(tcols, start=1):
            cell = kt.cell(row=n, column=i, value=f[k])
            cell.font = Font(name=FONT, size=10, bold=(idx == nweeks - 1))
            cell.number_format = NUMFMT[fm]
            cell.border = BOX

    # ---------------- SKU_Status
    st = wb.create_sheet("SKU_Status")
    st.freeze_panes = "B3"
    st["A1"] = "Every SKU, this week (live formulas). Flags feed the decision list."
    st["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    scols = [("sku", "SKU", None), ("on_hand", "On hand, all locations", "num"), ("inv_value", "Inventory at cost ($)", "money"),
             ("units_wk", "Units sold this week", "num"), ("rev_wk", "Revenue this week ($)", "money"),
             ("rate", "Avg weekly units (run rate)", "num1"), ("rev_rate", "Avg weekly revenue ($)", "money"),
             ("wos", "Weeks of cover", "num1"), ("open_po", "Units on open POs", "num"),
             ("cover_po", "Weeks of cover incl. open POs", "num1"), ("active", "Active? (1=yes)", "int"),
             ("excess", "Units above overstock line", "num"), ("excess_val", "Excess at cost ($)", "money"), ("flag", "Flag", None)]
    K = {k: get_column_letter(i) for i, (k, *_r) in enumerate(scols, start=1)}
    for i, (k, h, f) in enumerate(scols, start=1):
        hdr(st.cell(row=2, column=i, value=h), HEADER_FILL if k == "sku" else CALC_HEADER_FILL)
        st.column_dimensions[get_column_letter(i)].width = 16 if k != "flag" else 14
    st.row_dimensions[2].height = 46
    NB = f"KPI_Trend!${T['basis_weeks']}${t_last}"
    forder = {"Out of stock": 0, "Low cover": 1, "Overstock": 2, "": 3}
    srt = sorted(res["skus"], key=lambda x: (forder[x["flag"]], -x["rev_rate"]))
    for idx, x in enumerate(srt):
        n = 3 + idx
        a = f"$A{n}"
        c = lambda k: f"{K[k]}{n}"
        cw = lambda rngw, nw: f'{rngw},"<="&{CUR},{rngw},">"&({CUR}-7*{nw})'
        f = {
            "sku": x["sku"],
            "on_hand": f"=SUMIFS({iR('on_hand')},{iR('sku')},{a},{iR('week')},{CUR})",
            "inv_value": f"=SUMIFS({iR('value')},{iR('sku')},{a},{iR('week')},{CUR})",
            "units_wk": f"=SUMIFS({sR('units')},{sR('sku')},{a},{sR('week')},{CUR})",
            "rev_wk": f"=SUMIFS({sR('revenue')},{sR('sku')},{a},{sR('week')},{CUR})",
            "rate": f'=IF({NB}>0,SUMIFS({sR("units")},{sR("sku")},{a},{cw(sR("week"), D["cover_basis_weeks"])})/{NB},0)',
            "rev_rate": f'=IF({NB}>0,SUMIFS({sR("revenue")},{sR("sku")},{a},{cw(sR("week"), D["cover_basis_weeks"])})/{NB},0)',
            "wos": f'=IF({c("rate")}>0,{c("on_hand")}/{c("rate")},IF({c("on_hand")}>0,999,0))',
            "open_po": f"=SUMIFS({pR('open')},{pR('sku')},{a})",
            "cover_po": f'=IF({c("rate")}>0,({c("on_hand")}+{c("open_po")})/{c("rate")},IF({c("on_hand")}+{c("open_po")}>0,999,0))',
            "active": f'=IF(SUMIFS({sR("units")},{sR("sku")},{a},{cw(sR("week"), D["active_weeks"])})>0,1,0)',
            "excess": f'=IF({c("on_hand")}<=0,0,IF({c("rate")}>0,MAX(0,{c("on_hand")}-{D["overstock_eff"]}*{c("rate")}),{c("on_hand")}))',
            "excess_val": f'=IF({c("on_hand")}>0,{c("excess")}*{c("inv_value")}/{c("on_hand")},0)',
            "flag": (f'=IF(AND({c("active")}=1,{c("on_hand")}<{D["in_stock_min"]}),"Out of stock",'
                     f'IF(AND({c("rate")}>0,{c("cover_po")}<{D["low_cover"]}),"Low cover",'
                     f'IF(AND({c("wos")}>{D["overstock_eff"]},{c("excess_val")}>={D["min_exception_value"]}),"Overstock","")))'),
        }
        for i, (k, h, fm) in enumerate(scols, start=1):
            cell = st.cell(row=n, column=i, value=f[k])
            cell.font = Font(name=FONT, size=10, bold=(k == "flag"), color="0000FF" if k == "sku" else "000000")
            cell.number_format = NUMFMT.get(fm, "General")
            cell.border = BOX
    s_end = 2 + max(1, len(srt))
    fcol = K["flag"]
    for v, color in (("Out of stock", "F8CBAD"), ("Low cover", "FFEB9C"), ("Overstock", "DDEBF7")):
        st.conditional_formatting.add(f"{fcol}3:{fcol}{s_end}",
                                      FormulaRule(formula=[f'{fcol}3="{v}"'], fill=PatternFill("solid", fgColor=color)))
    st.auto_filter.ref = f"A2:{fcol}{s_end}"

    # ---------------- Scorecard (first tab)
    sc = wb.create_sheet("Scorecard", 0)
    sc.sheet_view.showGridLines = False
    sc["A1"] = "Weekly Supply Chain Scorecard"
    sc["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sc["A2"] = f"{brand}  ·  week ending {cur:%A %b %d, %Y}"
    sc["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sc["A3"] = ("Each KPI is compared with last week and with the average of the 4 weeks before. Definitions are on the "
                "Definitions tab and stay fixed week to week.")
    sc["A3"].font = Font(name=FONT, size=9, color="595959")
    r = 5
    sc.cell(row=r, column=1, value="Decisions needed this week").font = Font(name=FONT, bold=True, size=12, color="C00000")
    sc.cell(row=r, column=4, value="(as run; rerun the skill after you change the data)").font = Font(name=FONT, size=8, italic=True, color="808080")
    r += 1
    for j, h in enumerate(["#", "Type", "What", "Detail", "Decide"], start=1):
        hdr(sc.cell(row=r, column=j, value=h))
    decs = res["decisions"]
    shown = decs[:12]
    for i, d in enumerate(shown, start=1):
        r += 1
        for j, v in enumerate([i, d["type"], d["item"], d["detail"], d["decide"]], start=1):
            cell = sc.cell(row=r, column=j, value=v)
            cell.font = Font(name=FONT, size=9, bold=(j == 3))
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.border = BOX
        sc.cell(row=r, column=2).fill = PatternFill("solid", fgColor={"Out of stock": "F8CBAD", "Low cover": "FFEB9C",
                                                                       "Late PO": "FCE4D6", "KPI": "EDEDED",
                                                                       "Overstock": "DDEBF7"}[d["type"]])
        sc.row_dimensions[r].height = 30
    if not shown:
        r += 1
        sc.cell(row=r, column=2, value="Nothing crossed a threshold this week.").font = Font(name=FONT, size=10, italic=True)
    if len(decs) > len(shown):
        r += 1
        sc.cell(row=r, column=2, value=f"+ {len(decs) - len(shown)} more: see SKU_Status and PO_Lines.").font = Font(name=FONT, size=9, italic=True)
    r += 2
    sc.cell(row=r, column=1, value="KPIs (live formulas)").font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
    r += 1
    heads = ["KPI", "This week", "Last week", "Change", "4-wk avg", "Target", "Status"]
    for j, h in enumerate(heads, start=1):
        hdr(sc.cell(row=r, column=j, value=h))
    k_first = r + 1
    cur_row, prv_row = t_last, t_last - 1
    avg_from = max(t_first, t_last - 4)
    for k in KPIS:
        key, name, _d, fm, _b, kind = k
        r += 1
        col = T[key]
        B_, C_, E_, F_ = f"B{r}", f"C{r}", f"E{r}", f"F{r}"
        thr = (D["alert_pts"] if kind == "pts" else
               f"ABS({E_})*{D['alert_cost'] if key == 'cost_per_order' else D['alert_pct']}")
        bt = KB[key]
        status = (f'=IF(NOT(ISNUMBER({B_})),"No data",IF(ISNUMBER({F_}),'
                  f'IF({bt}="lower",IF({B_}<={F_},"On target","Above target"),IF({bt}="higher",IF({B_}>={F_},"On target","Below target"),'
                  f'IF({B_}>={F_},"At/above target","Below target"))),'
                  f'IF(NOT(ISNUMBER({E_})),"No history",'
                  f'IF({B_}-{E_}>{thr},IF({bt}="higher","Better than 4-wk avg",IF({bt}="lower","Worse than 4-wk avg","Up vs 4-wk avg")),'
                  f'IF({E_}-{B_}>{thr},IF({bt}="higher","Worse than 4-wk avg",IF({bt}="lower","Better than 4-wk avg","Down vs 4-wk avg")),'
                  f'"In line with 4-wk avg")))))')
        vals = [name, f"=KPI_Trend!{col}{cur_row}",
                f"=KPI_Trend!{col}{prv_row}" if prv_row >= t_first else "",
                f'=IF(AND(ISNUMBER({B_}),ISNUMBER({C_})),{B_}-{C_},"")',
                f'=IFERROR(AVERAGE(KPI_Trend!{col}{avg_from}:{col}{prv_row}),"")' if prv_row >= t_first else "",
                f'=IF({KT[key]}="","",{KT[key]})', status]
        for j, v in enumerate(vals, start=1):
            cell = sc.cell(row=r, column=j, value=v)
            cell.font = Font(name=FONT, size=10, bold=(j in (1, 2)))
            cell.border = BOX
            cell.number_format = CHGFMT[fm] if j == 4 else (NUMFMT[fm] if j in (2, 3, 5, 6) else "General")
            cell.alignment = Alignment(vertical="center", horizontal="left" if j in (1, 7) else "right")
    k_last = r
    for txt, color in (("Worse", "F8CBAD"), ("Below target", "F8CBAD"), ("Above target", "F8CBAD"),
                       ("Better", "C6EFCE"), ("On target", "C6EFCE")):
        sc.conditional_formatting.add(f"G{k_first}:G{k_last}",
                                      FormulaRule(formula=[f'ISNUMBER(SEARCH("{txt}",G{k_first}))'], fill=PatternFill("solid", fgColor=color)))
    r += 2
    sc.cell(row=r, column=1, value="Commentary (as run)").font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
    for t in res["commentary"]:
        r += 1
        c = sc.cell(row=r, column=1, value="•  " + t)
        c.font = Font(name=FONT, size=10)
        sc.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        sc.row_dimensions[r].height = 28
    for col, wdt in zip("ABCDEFG", (30, 14, 22, 58, 40, 12, 24)):
        sc.column_dimensions[col].width = wdt
    sc.page_setup.orientation = "landscape"
    sc.page_setup.fitToWidth = 1
    sc.page_setup.fitToHeight = 1
    sc.sheet_properties.pageSetUpPr.fitToPage = True

    # ---------------- Brand_Profile
    sp = wb.create_sheet("Brand_Profile")
    sp.sheet_view.showGridLines = False
    for j, h in enumerate(["Question", "Your answer"], start=1):
        hdr(sp.cell(row=1, column=j, value=h))
    for i, (key, q, opts, dflt) in enumerate(PROFILE_QUESTIONS, start=2):
        sp.cell(row=i, column=1, value=q).font = Font(name=FONT, size=10)
        sp.cell(row=i, column=1).alignment = Alignment(wrap_text=True)
        sp.cell(row=i, column=2, value=profile.get(key, dflt)).font = Font(name=FONT, size=10, color="0000FF")
        if key in profile.get("_defaulted", []):
            sp.cell(row=i, column=3, value="(not answered; default used)").font = Font(name=FONT, size=9, italic=True, color="C00000")
    sp.column_dimensions["A"].width = 90
    sp.column_dimensions["B"].width = 32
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

    # tab order: Scorecard, KPI_Trend, SKU_Status, Definitions, Brand_Profile, data tabs, helper, Notes
    order = ["Scorecard", "KPI_Trend", "SKU_Status", "Definitions", "Brand_Profile", "Sales", "Inventory", "Shipments",
             "PO_Lines", "SKU_Week", "Notes"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# --------------------------------------------------------------------------- shared text
HOW_BUILT = [
    "Every date is rolled to its week-end day (Brand_Profile). Sales and inventory are grouped by that week; shipments by the "
    "week they shipped; PO lines by the week they were received.",
    "This week = the latest week in the data. Last week = the week before. 4-week average = the average of the 4 weeks before "
    "this week (fewer if the data is shorter); this week is not part of its own average.",
    "In-stock rate counts only active SKUs (sold at least once in the last N weeks) and sums stock across all locations.",
    "Weeks of cover = units on hand / average weekly units over the run-rate weeks. The SKU view also shows cover including open POs.",
    "Sell-through = units sold in the week / (units sold + units left at week end).",
    "On-time ship uses the ship-by date when given, otherwise order date + the SLA days. Cost per order only counts orders that have a cost.",
    "PO on-time compares the received date with the original due date (+ grace days). Late open POs are lines not received "
    "whose original due date (+ grace) is before this week's end.",
    "A KPI is flagged when it is worse than its 4-week average by more than the alert threshold, or misses a target you set.",
]
CAVEATS = [
    "This is a weekly read of the numbers you gave it. It shows what moved, not why: the commentary points at where to look.",
    "The 4-week average is a reference point, not a target. A KPI 'in line' with a weak average can still be a problem; set targets "
    "on the Definitions tab when you have them.",
    "Out of stock means across all locations combined. A SKU can be in stock at the 3PL and out at FBA; check location detail on the "
    "Inventory tab before acting.",
    "Weeks of cover uses recent sales. After a stockout, sales (and so the run rate) are understated and cover looks longer than it is.",
    "Amazon FBA orders are shipped by Amazon. If they are not on the Shipments tab, on-time ship and cost per order describe your own "
    "warehouses only.",
    "Dollar figures on the decision list (revenue at risk, excess stock, late POs) are run-rate estimates, not forecasts.",
]
NOT_INCLUDED = [
    ("Building a dashboard or BI tool", "Should this pack run from a live dashboard instead of being rebuilt from exports each week, "
                                       "and which tool fits the systems you already have?"),
    ("Setting KPI targets", "What should each target be, given your margins, lead times, cash position and customer promises?"),
    ("S&OP process design", "How should this weekly review feed a monthly S&OP / planning cycle, and which decisions belong at which meeting?"),
    ("Automated data feeds", "Which exports could be pulled automatically from Shopify, Seller Central, the 3PL and the ERP so the "
                             "numbers are ready on Monday morning?"),
    ("Decision rights and metric ownership", "Who owns each KPI, and who is allowed to make the decisions on the list each week?"),
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this scorecard does not include", [f"{a}. {q}" for a, q in NOT_INCLUDED]),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, res, s, profile, brand):
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor

    doc = Document()
    for sec in doc.sections:
        sec.left_margin = sec.right_margin = Inches(0.7)
        sec.top_margin = sec.bottom_margin = Inches(0.6)
    stl = doc.styles["Normal"]
    stl.font.name = FONT
    stl.font.size = Pt(10)
    for nm in ("Heading 1", "Heading 2"):
        doc.styles[nm].font.name = FONT
        doc.styles[nm].font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    doc.styles["Heading 1"].font.size = Pt(12.5)

    def shade(cell, hexcolor):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), hexcolor)
        tcPr.append(shd)

    def table(headers, data, widths, fills=None):
        t = doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]
            c.text = ""
            run = c.paragraphs[0].add_run(h)
            run.bold = True
            run.font.size = Pt(8.5)
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            shade(c, "1F3A5F")
        for ri, row in enumerate(data):
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                run = cells[i].paragraphs[0].add_run(str(v))
                run.font.size = Pt(8.5)
                if fills and fills[ri] and fills[ri][i]:
                    shade(cells[i], fills[ri][i])
        t.autofit = False
        for i, w in enumerate(widths):
            t.columns[i].width = Inches(w)
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Inches(w)
        doc.add_paragraph()

    rows, cur = res["rows"], res["cur"]
    kr = {k["key"]: k for k in rows}
    t = doc.add_paragraph()
    run = t.add_run("Weekly Supply Chain Scorecard")
    run.bold = True
    run.font.size = Pt(17)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  week ending {cur:%A %B %d, %Y}")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    decs = res["decisions"]
    counts = {}
    for d in decs:
        counts[d["type"]] = counts.get(d["type"], 0) + 1
    bad = [k for k in rows if k["status"] in BAD]
    good = [k for k in rows if k["status"] in GOOD]
    lines = []
    rv = kr["revenue"]
    if rv["change"] is not None:
        lines.append(f"Net revenue was {money(rv['cur'])} ({fmt_chg(rv['change'], 'money')} vs last week"
                     + (f", {rv['cur'] / rv['avg'] - 1:+.1%} vs the 4-week average)." if rv["avg"] else ")."))
    if decs:
        lab = {"Out of stock": "out of stock", "Low cover": "low on cover", "Late PO": "late PO line(s)", "Overstock": "overstocked",
               "KPI": "KPI(s) off track"}
        lines.append(f"{len(decs)} item(s) need a decision this week: "
                     + ", ".join(f"{v} {lab[k]}" for k, v in sorted(counts.items(), key=lambda z: -z[1])) + ".")
    else:
        lines.append("Nothing crossed a threshold this week.")
    if bad:
        lines.append("Off track: " + "; ".join(f"{k['name']} {fmt_val(k['cur'], k['fmt'])} ({k['status'].lower()})" for k in bad) + ".")
    if good:
        lines.append("Improving or on target: " + ", ".join(k["name"] for k in good) + ".")
    for l in lines:
        doc.add_paragraph(l)

    # 2 Decisions
    doc.add_heading("2. Decisions needed this week", level=1)
    if decs:
        colors = {"Out of stock": "F8CBAD", "Low cover": "FFEB9C", "Late PO": "FCE4D6", "KPI": "EDEDED", "Overstock": "DDEBF7"}
        table(["Type", "What", "Detail", "Decide"], [[d["type"], d["item"], d["detail"], d["decide"]] for d in decs[:12]],
              [0.9, 1.4, 2.9, 1.9], fills=[[colors[d["type"]], None, None, None] for d in decs[:12]])
        if len(decs) > 12:
            doc.add_paragraph(f"+ {len(decs) - 12} more in the workbook (SKU_Status, PO_Lines).")
    else:
        doc.add_paragraph("None.")

    # 3 KPIs
    doc.add_heading("3. KPIs", level=1)
    fill = lambda st: "F8CBAD" if st in BAD else ("C6EFCE" if st in GOOD else None)
    table(["KPI", "This week", "Last week", "Change", "4-wk avg", "Target", "Status"],
          [[k["name"], fmt_val(k["cur"], k["fmt"]), fmt_val(k["prior"], k["fmt"]), fmt_chg(k["change"], k["fmt"]),
            fmt_val(k["avg"], k["fmt"]), fmt_val(k["target"], k["fmt"]), k["status"]] for k in rows],
          [1.6, 0.85, 0.85, 0.85, 0.85, 0.7, 1.4], fills=[[None] * 6 + [fill(k["status"])] for k in rows])

    # 4 Commentary
    doc.add_heading("4. What moved", level=1)
    for c in res["commentary"]:
        doc.add_paragraph(c, style="List Bullet")

    # 5 Definitions
    doc.add_heading("5. Definitions used", level=1)
    pr = res["params"]
    conf = str(profile.get("definitions_confirmed", "Not yet"))
    items = [
        f"Week ends on {profile.get('week_end', 'Sunday')}. Run rate = last {s['cover_basis_weeks']:.0f} weeks. Active SKU = sold in the "
        f"last {s['active_weeks']:.0f} weeks; in stock = at least {s['in_stock_min']:.0f} unit(s), all locations combined.",
        f"Low cover below {pr['low_cover']:.0f} weeks including open POs; overstock above {pr['overstock_eff']:.0f} weeks "
        f"(excess of {money(s['min_exception_value'])} or more). Priority '{profile.get('priority', 'Balanced')}' sets the order of the decision list.",
        f"KPIs are flagged when they move more than {s['alert_pct']:.0%} (or {s['alert_pts'] * 100:.0f} points for % KPIs) the wrong "
        "way vs their 4-week average, or miss a target you set.",
        ("Definitions confirmed by the brand." if conf.startswith("Yes") else
         "Definitions NOT yet confirmed: review the Definitions tab before relying on week-to-week comparisons."),
    ]
    for it in items:
        doc.add_paragraph(it, style="List Bullet")

    # 6 Caveats
    doc.add_heading("6. Caveats", level=1)
    for c in CAVEATS[:4]:
        doc.add_paragraph(c, style="List Bullet")

    # 7 Not included
    doc.add_heading("7. What this scorecard does not include", level=1)
    doc.add_paragraph("These are outside a weekly read of the numbers. Each is a question a deeper look would answer:")
    for a, q in NOT_INCLUDED:
        p = doc.add_paragraph(style="List Bullet")
        rr = p.add_run(a + ": ")
        rr.bold = True
        p.add_run(q)
    doc.save(path)


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("out_dir", nargs="?")
    ap.add_argument("--profile", help="JSON file with profile answers (overrides the Brand_Profile tab)")
    ap.add_argument("--brand", default="Your brand")
    ap.add_argument("--as-of", help="Date of the data pull, YYYY-MM-DD (default today); used to spot an incomplete week")
    ap.add_argument("--check-only", action="store_true")
    args = ap.parse_args()

    data, settings, targets, better, profile, missing, bad = read_input(args.input)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()
    warnings = data_checks(data, settings, profile, missing, bad, as_of)
    if args.check_only:
        print(json.dumps({k: len(v) for k, v in data.items()} | {"warnings": warnings}, indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not data["Sales"] and not data["Inventory"]:
        print(json.dumps({"error": "No rows on Sales or Inventory (rows starting with EXAMPLE are skipped)."}))
        sys.exit(1)
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    p_list = derive_parameters(profile, settings)
    p = {k: v for k, _, v, _, _ in p_list}

    res = compute(data, settings, p, targets, better, profile)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Weekly_scorecard_results.xlsx")
    memo = os.path.join(args.out_dir, "Weekly_scorecard_memo.docx")
    write_workbook(xlsx, data, res, settings, p_list, targets, better, profile, args.brand)
    write_memo(memo, res, settings, profile, args.brand)

    r4 = lambda v: round(v, 4) if isinstance(v, float) else v
    summary = {
        "workbook": xlsx, "memo": memo, "week_ending": str(res["cur"]), "weeks_in_data": len(res["weeks"]),
        "warnings": warnings, "defaulted_answers": profile["_defaulted"], "parameters": {k: r4(v) for k, v in p.items()},
        "kpis": [{k: (r4(v) if not isinstance(v, dt.date) else str(v)) for k, v in row.items() if k not in ("kind",)}
                 for row in res["rows"]],
        "decisions": [{k: (r4(v) if isinstance(v, float) else v) for k, v in d.items()} for d in res["decisions"]],
        "commentary": res["commentary"],
        "trend": [{k: (str(v) if isinstance(v, dt.date) else r4(v)) for k, v in t.items()} for t in res["trend"]],
    }
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
