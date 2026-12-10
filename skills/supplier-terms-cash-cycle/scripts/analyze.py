"""'Supplier terms and cash cycle' screen.

Reads the filled input template, applies the brand's profile answers, and writes:
  1. <out_dir>/Supplier_terms_results.xlsx   live, formula-driven workbook
  2. <out_dir>/Supplier_terms_memo.docx      short memo: bottom line, cash cycle by supplier, asks, caveats, open questions
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"] [--as-of YYYY-MM-DD]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"cost_of_capital": 0.1, "lead_time": 12, "dso_days": 14, "cycle_limit": 150, "ask_type": "Either", ...}
"""
import argparse
import datetime as dt
import json
import os
import statistics
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (PO_COLUMNS, PROFILE_QUESTIONS, SKU_COLUMNS, SUPPLIER_COLUMNS, TEMPLATE_ASSUMPTIONS,
                    derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0%", "money": "$#,##0", "num": "#,##0", "num1": "#,##0.0", "date": "yyyy-mm-dd"}
DEFAULT_SUP = "(no supplier given)"
RED, AMBER, GREEN = "F8CBAD", "FFEB9C", "C6EFCE"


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


def money(v):
    return f"${v:,.0f}" if v >= 0 else f"-${-v:,.0f}"


def daysf(v):
    return "-" if v is None else f"{v:,.0f}"


# --------------------------------------------------------------------------- reading
def _read_table(ws, columns, key, skip_prefix="EXAMPLE"):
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
    sups, _ = _read_table(wb["Supplier_Terms"], SUPPLIER_COLUMNS, key="supplier")
    skus, sku_cols = _read_table(wb["SKU_Master"], SKU_COLUMNS, key="sku")
    pos = []
    if "PO_History" in wb.sheetnames:
        pos, _ = _read_table(wb["PO_History"], PO_COLUMNS, key="po")
    for r in skus:
        r["supplier"] = str(r.get("supplier") or "").strip()
    for r in pos:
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
    missing_cols = [h for k, h, req, _ in SKU_COLUMNS if req and k not in sku_cols]
    return sups, skus, pos, assumptions, profile, missing_cols


def data_checks(sups, skus, pos, missing_cols):
    w = []
    if missing_cols:
        w.append("Required columns not found on SKU_Master (check header names): " + ", ".join(missing_cols))
    if not skus:
        w.append("No SKU rows found on SKU_Master (rows starting with EXAMPLE are skipped).")
    names = [s["supplier"] for s in sups]
    dup = sorted({n for n in names if names.count(n) > 1})
    if dup:
        w.append("Supplier listed twice on Supplier_Terms (the first row is used): " + ", ".join(dup))
    sup_names = set(names)
    unknown = sorted({k["supplier"] for k in skus if k["supplier"] and k["supplier"] not in sup_names})
    if unknown:
        w.append("Supplier(s) on SKU_Master not found on Supplier_Terms, so your default terms are used: " + ", ".join(unknown))
    blank_sup = [k["sku"] for k in skus if not k["supplier"]]
    if blank_sup:
        w.append(f"{len(blank_sup)} SKU(s) have no supplier, so your default terms are used: " + ", ".join(blank_sup[:10]))
    for s in sups:
        for col, label in (("deposit_pct", "deposit"), ("proposed_deposit_pct", "proposed deposit")):
            d = s.get(col)
            if _isnum(d) and not (0 <= float(d) <= 1):
                w.append(f"{s['supplier']}: {label} {d} is outside 0-100% (enter 30% as 30% or 0.3).")
        if not _isnum(s.get("deposit_pct")):
            w.append(f"{s['supplier']}: deposit blank, treated as 0%.")
        if _num(s.get("deposit_pct")) < 1 and not _isnum(s.get("balance_days")):
            w.append(f"{s['supplier']}: balance timing blank, treated as paid on arrival (0 days).")
        b = s.get("balance_days")
        if _isnum(b) and abs(float(b)) > 180:
            w.append(f"{s['supplier']}: balance timing of {float(b):,.0f} days looks unusual. Check the sign: "
                     "negative = before goods arrive.")
    for k in skus:
        if not _num(k.get("unit_cost")) > 0:
            w.append(f"{k['sku']}: landed cost missing or zero, so it carries no cash.")
        if not _isnum(k.get("units_90d")):
            w.append(f"{k['sku']}: units sold in the last 90 days blank (enter 0 if none).")
        if not _isnum(k.get("on_hand")):
            w.append(f"{k['sku']}: units on hand blank (treated as 0).")
    if not pos:
        w.append("No PO_History rows: stated lead times are used as given. Real lead times are often longer, "
                 "which keeps deposits out longer.")
    for p in pos:
        d0, d1 = _date(p.get("po_date")), _date(p.get("received_date"))
        if d0 is None:
            w.append(f"{p['po']}: PO date missing or not a date, row ignored.")
        elif d1 is not None and d1 < d0:
            w.append(f"{p['po']}: received before it was ordered, row ignored.")
        if p["supplier"] and p["supplier"] not in sup_names:
            w.append(f"{p['po']}: supplier '{p['supplier']}' is not on Supplier_Terms.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def pay_days(dep, lead_weeks, bal):
    """Days after goods arrive that the average dollar is paid (negative = before arrival)."""
    return -dep * lead_weeks * 7 + (1 - dep) * bal


def measured_leads(pos):
    by = {}
    for p in pos:
        d0, d1 = _date(p.get("po_date")), _date(p.get("received_date"))
        if d0 and d1 and d1 >= d0:
            by.setdefault(p["supplier"], []).append((d1 - d0).days / 7.0)
    return {s: (statistics.median(v), len(v)) for s, v in by.items()}


def compute(sups, skus, pos, a, p):
    sup_rows = {}
    for s in sups:
        sup_rows.setdefault(s["supplier"], s)
    meas = measured_leads(pos)

    # suppliers in order: listed on Supplier_Terms first, then defaults
    order = list(sup_rows.keys())
    for k in skus:
        name = k["supplier"] or DEFAULT_SUP
        k["sup_used"] = name
        if name not in order:
            order.append(name)

    S = {}
    for name in order:
        s = sup_rows.get(name)
        listed = s is not None
        dep = _num(s.get("deposit_pct")) if listed else p["default_deposit"]
        bal = _num(s.get("balance_days")) if listed else p["default_balance"]
        stated = _num(s.get("lead_time_weeks")) if (listed and _isnum(s.get("lead_time_weeks"))) else None
        m_lead, n_pos = meas.get(name, (None, 0))
        if m_lead is not None and n_pos >= a["min_pos"]:
            lead, lead_src = m_lead, f"Measured from {n_pos} POs"
        elif stated is not None:
            lead, lead_src = stated, "Stated"
        else:
            lead, lead_src = p["default_lead"], "Your typical lead time"
        gap = (m_lead is not None and stated and n_pos >= a["min_pos"] and abs(m_lead - stated) / stated > a["lead_gap"])
        pd = pay_days(dep, lead, bal)
        prop_dep = _num(s.get("proposed_deposit_pct")) if listed and _isnum(s.get("proposed_deposit_pct")) else None
        prop_bal = _num(s.get("proposed_balance_days")) if listed and _isnum(s.get("proposed_balance_days")) else None
        S[name] = dict(name=name, listed=listed, dep=dep, bal=bal, stated=stated, measured=m_lead, n_pos=n_pos, lead=lead,
                       lead_src=lead_src, gap=bool(gap), pay=pd, prop_dep=prop_dep, prop_bal=prop_bal,
                       notes=(s.get("notes") if listed else "Not on Supplier_Terms: your default terms"),
                       skus=0, cogs=0.0, inv=0.0, inv_n=0.0, cogs_n=0.0, dep_open=0.0)

    rows = []
    for k in skus:
        cost, u90, oh, oo = _num(k.get("unit_cost")), _num(k.get("units_90d")), _num(k.get("on_hand")), _num(k.get("on_order"))
        s = S[k["sup_used"]]
        daily = u90 / 90.0
        cogs = daily * cost
        inv = oh * cost
        dio = oh / daily if daily > 0 else None
        over = daily <= 0 or (dio is not None and dio > a["overstock_days"])
        x = dict(k, cost=cost, u90=u90, oh=oh, oo=oo, daily=daily, cogs=cogs, inv=inv, dio=dio, over=over,
                 dep=s["dep"], lead=s["lead"], bal=s["bal"], pay=s["pay"])
        x["before_sale"] = dio - s["pay"] if dio is not None else None
        x["cycle"] = dio + p["dso"] - s["pay"] if dio is not None else None
        x["prepaid"] = cogs * -s["pay"]
        x["dep_open"] = oo * cost * s["dep"]
        rows.append(x)
        s["skus"] += 1
        s["cogs"] += cogs
        s["inv"] += inv
        s["dep_open"] += x["dep_open"]
        if not over:
            s["inv_n"] += inv
            s["cogs_n"] += cogs

    for s in S.values():
        s["dio"] = s["inv_n"] / s["cogs_n"] if s["cogs_n"] > 0 else None
        s["cycle"] = s["dio"] + p["dso"] - s["pay"] if s["dio"] is not None else None
        s["over_limit"] = s["cycle"] is not None and s["cycle"] > p["cycle_limit"]
        s["prepaid"] = s["cogs"] * -s["pay"]
    tot_pre = sum(max(0.0, s["prepaid"]) for s in S.values())
    for s in S.values():
        s["share"] = max(0.0, s["prepaid"]) / tot_pre if tot_pre > 0 else 0.0

    # asks
    asks = []
    for s in S.values():
        if s["cogs"] <= 0:
            continue
        cands = []
        if s["prop_dep"] is not None or s["prop_bal"] is not None:
            nd = s["prop_dep"] if s["prop_dep"] is not None else s["dep"]
            nb = s["prop_bal"] if s["prop_bal"] is not None else s["bal"]
            cands.append(("Your proposed terms", nd, nb, True))
        if s["dep"] > 0 and p["ask_deposit"]:
            cands.append((f"Deposit {a['deposit_step'] * 100:.0f} points lower", max(0.0, s["dep"] - a["deposit_step"]), s["bal"], False))
        if s["dep"] < 1 and p["ask_days"]:
            cands.append((f"Balance paid {a['days_step']:.0f} days later", s["dep"], s["bal"] + a["days_step"], False))
        seen = set()
        for label, nd, nb, prop in cands:
            key = (round(nd, 6), round(nb, 6))
            if key in seen:
                continue  # a standard ask identical to the proposed terms adds nothing
            seen.add(key)
            new_pay = pay_days(nd, s["lead"], nb)
            gain = new_pay - s["pay"]
            freed = s["cogs"] * gain
            asks.append(dict(supplier=s["name"], ask=label, dep0=s["dep"], dep1=nd, bal0=s["bal"], bal1=nb, pay0=s["pay"],
                             pay1=new_pay, gain=gain, cogs=s["cogs"], freed=freed, saving=freed * p["coc"], proposed=prop))
    asks.sort(key=lambda x: -x["freed"])
    ranked = [x for x in asks if x["freed"] > 0.5]
    for i, x in enumerate(ranked, start=1):
        x["rank"] = i

    # brand totals
    cogs_all = sum(s["cogs"] for s in S.values())
    inv_all = sum(x["inv"] for x in rows)
    inv_n = sum(s["inv_n"] for s in S.values())
    cogs_n = sum(s["cogs_n"] for s in S.values())
    dio = inv_n / cogs_n if cogs_n > 0 else None
    pay_w = sum(s["cogs"] * s["pay"] for s in S.values()) / cogs_all if cogs_all > 0 else 0.0
    cycle = dio + p["dso"] - pay_w if dio is not None else None
    T = dict(cogs=cogs_all, inv=inv_all, dio=dio, pay=pay_w, dso=p["dso"], cycle=cycle,
             prepaid=sum(s["prepaid"] for s in S.values()), dep_open=sum(s["dep_open"] for s in S.values()),
             funded=(cogs_all * cycle if cycle is not None else None),
             over_inv=sum(x["inv"] for x in rows if x["over"]), n_over=sum(1 for x in rows if x["over"]),
             best=ranked[0] if ranked else None)
    return S, rows, asks, T


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def write_workbook(path, S, rows, asks, T, a, profile, params, brand, as_of, pos):
    wb = Workbook()
    pmap = {k: v for k, _, v, _, _ in params}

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
        nn = wa.cell(row=r, column=3, value=note)
        nn.font = Font(name=FONT, size=9, color="595959")
        nn.alignment = Alignment(wrap_text=True, vertical="center")
        wa.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        wa.row_dimensions[r].height = 30
        A[key] = f"Assumptions!$B${r}"

    r = 4
    wa.cell(row=r, column=1, value="A. Standard asks and thresholds (from your input file)").font = Font(name=FONT, bold=True, size=10)
    r += 1
    arow(r, "as_of", "Data as of", as_of, "date", "Date of the stock and sales snapshot.")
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
    wa.column_dimensions["A"].width = 62
    wa.column_dimensions["B"].width = 13
    wa.column_dimensions["C"].width = 90
    wa.column_dimensions["D"].width = 16

    # ---------------- Supplier_View (terms inputs + live calcs)
    names = list(S.keys())
    sv = wb.create_sheet("Supplier_View", 0)
    sv.freeze_panes = "B3"
    s_first, s_last = 3, 2 + max(len(names), 1)
    sv_cols = [
        ("name", "Supplier", "in"), ("listed", "Terms source", "in"), ("dep", "Deposit at PO", "in"),
        ("bal", "Balance paid (days after arrival)", "in"), ("stated", "Stated lead time (weeks)", "in"),
        ("measured", "Measured lead time (weeks, median of received POs)", "in"), ("n_pos", "Received POs", "in"),
        ("lead", "Lead time used (weeks)", "f"), ("gap", "Lead time off by more than the flag?", "f"),
        ("pay", "Average dollar paid (days after arrival; negative = before)", "f"), ("skus", "SKUs", "f"),
        ("cogs", "Cost of goods sold per day ($)", "f"), ("inv", "Stock at cost ($)", "f"),
        ("dio", "Days of inventory (excl. overstocked SKUs)", "f"), ("cycle", "Cash cycle (days)", "f"),
        ("over", "Over the cash cycle you can fund?", "f"),
        ("prepaid", "Cash out before stock arrives ($; negative = supplier credit)", "f"),
        ("share", "Share of cash out before arrival", "f"), ("dep_open", "Deposits already paid on open POs ($)", "f"),
        ("prop_dep", "Proposed deposit", "in"), ("prop_bal", "Proposed balance (days after arrival)", "in"),
        ("notes", "Notes", "in"),
    ]
    SVC = {k: get_column_letter(i) for i, (k, *_r) in enumerate(sv_cols, start=1)}
    sv["A1"] = "Supplier terms and cash cycle by supplier (blue = your inputs; black = live formulas)"
    sv["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    for j, (k, h, kind) in enumerate(sv_cols, start=1):
        hdr(sv.cell(row=2, column=j, value=h), CALC_HEADER_FILL if kind == "f" else HEADER_FILL)
        sv.column_dimensions[get_column_letter(j)].width = {"name": 24, "listed": 22, "notes": 44}.get(k, 13)
    sv.row_dimensions[2].height = 70
    SVR = lambda k: f"Supplier_View!${SVC[k]}${s_first}:${SVC[k]}${s_last}"

    # ---------------- SKU_Results
    ws = wb.create_sheet("SKU_Results", 1)
    ws.freeze_panes = "C3"
    k_first, k_last = 3, 2 + max(len(rows), 1)
    k_cols = [
        ("sku", "SKU", "in"), ("name", "Product name", "in"), ("sup_used", "Supplier (terms used)", "in"),
        ("cost", "Landed cost per unit ($)", "in"), ("u90", "Units sold, last 90 days", "in"), ("oh", "Units on hand", "in"),
        ("oo", "Units on open POs", "in"),
        ("daily", "Units sold per day", "f"), ("cogs", "Cost of goods sold per day ($)", "f"), ("inv", "Stock at cost ($)", "f"),
        ("dio", "Days of inventory", "f"), ("over", "Overstocked? (see Cash Locked in Inventory)", "f"),
        ("dep", "Deposit at PO", "f"), ("lead", "Lead time used (weeks)", "f"),
        ("pay", "Average dollar paid (days after arrival)", "f"),
        ("before_sale", "Days paid before the unit sells", "f"), ("cycle", "Cash cycle (days)", "f"),
        ("prepaid", "Cash out before stock arrives ($)", "f"), ("dep_open", "Deposits already paid on open POs ($)", "f"),
        ("inv_n", "helper: stock at cost, not overstocked", "f"), ("cogs_n", "helper: COGS per day, not overstocked", "f"),
    ]
    KC = {k: get_column_letter(i) for i, (k, *_r) in enumerate(k_cols, start=1)}
    KR = lambda k: f"SKU_Results!${KC[k]}${k_first}:${KC[k]}${k_last}"
    ws["A1"] = "Every SKU: how long its cash is out (blue = your inputs; black = live formulas; terms come from Supplier_View)"
    ws["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    for j, (k, h, kind) in enumerate(k_cols, start=1):
        hdr(ws.cell(row=2, column=j, value=h), CALC_HEADER_FILL if kind == "f" else HEADER_FILL)
        ws.column_dimensions[get_column_letter(j)].width = {"name": 26, "sup_used": 22}.get(k, 12)
    ws.row_dimensions[2].height = 64
    for k in ("inv_n", "cogs_n"):
        ws.column_dimensions[KC[k]].hidden = True

    lookup = lambda col, n: f"INDEX({SVR(col)},MATCH({KC['sup_used']}{n},{SVR('name')},0))"
    kfmt = {"cost": "$#,##0.00", "u90": "#,##0", "oh": "#,##0", "oo": "#,##0", "daily": "#,##0.0", "cogs": "$#,##0",
            "inv": "$#,##0", "dio": "#,##0", "dep": "0%", "lead": "#,##0.0", "pay": "#,##0", "before_sale": "#,##0",
            "cycle": "#,##0", "prepaid": "$#,##0", "dep_open": "$#,##0", "inv_n": "$#,##0", "cogs_n": "$#,##0"}
    for i, x in enumerate(rows):
        n = k_first + i
        c = lambda k: f"{KC[k]}{n}"
        f = {
            "daily": f"=N({c('u90')})/90",
            "cogs": f"={c('daily')}*N({c('cost')})",
            "inv": f"=N({c('oh')})*N({c('cost')})",
            "dio": f'=IF({c("daily")}>0,N({c("oh")})/{c("daily")},"")',
            "over": f'=IF(OR({c("daily")}<=0,N({c("dio")})>{A["overstock_days"]}),"Yes","No")',
            "dep": f"={lookup('dep', n)}",
            "lead": f"={lookup('lead', n)}",
            "pay": f"={lookup('pay', n)}",
            "before_sale": f'=IF({c("dio")}="","",{c("dio")}-{c("pay")})',
            "cycle": f'=IF({c("dio")}="","",{c("dio")}+{A["dso"]}-{c("pay")})',
            "prepaid": f"=-{c('cogs')}*{c('pay')}",
            "dep_open": f"=N({c('oo')})*N({c('cost')})*{c('dep')}",
            "inv_n": f'=IF({c("over")}="No",{c("inv")},0)',
            "cogs_n": f'=IF({c("over")}="No",{c("cogs")},0)',
        }
        for j, (k, h, kind) in enumerate(k_cols, start=1):
            v = f[k] if kind == "f" else x.get(k)
            cell = ws.cell(row=n, column=j, value=v)
            cell.font = Font(name=FONT, size=10, color="0000FF" if kind == "in" else ("A6A6A6" if k in ("inv_n", "cogs_n") else "000000"))
            cell.border = BOX
            cell.number_format = kfmt.get(k, "General")
    ws.conditional_formatting.add(f"{KC['over']}{k_first}:{KC['over']}{k_last}",
                                  FormulaRule(formula=[f'{KC["over"]}{k_first}="Yes"'], fill=PatternFill("solid", fgColor=AMBER)))
    ws.conditional_formatting.add(f"{KC['cycle']}{k_first}:{KC['cycle']}{k_last}",
                                  FormulaRule(formula=[f'AND(ISNUMBER({KC["cycle"]}{k_first}),{KC["cycle"]}{k_first}>{A["cycle_limit"]})'],
                                              fill=PatternFill("solid", fgColor=RED)))
    ws.auto_filter.ref = f"A2:{KC['dep_open']}{k_last}"

    # Supplier_View rows
    for i, name in enumerate(names):
        s = S[name]
        n = s_first + i
        c = lambda k: f"{SVC[k]}{n}"
        dep_cell = f"N({c('dep')})"
        f = {
            "lead": f'=IF(AND(ISNUMBER({c("measured")}),N({c("n_pos")})>={A["min_pos"]}),{c("measured")},'
                    f'IF(ISNUMBER({c("stated")}),{c("stated")},{A["default_lead"]}))',
            "gap": f'=IF(AND(ISNUMBER({c("measured")}),ISNUMBER({c("stated")}),N({c("n_pos")})>={A["min_pos"]}),'
                   f'IF(ABS({c("measured")}-{c("stated")})/{c("stated")}>{A["lead_gap"]},"Yes","No"),"")',
            "pay": f"=-{dep_cell}*{c('lead')}*7+(1-{dep_cell})*N({c('bal')})",
            "skus": f"=COUNTIF({KR('sup_used')},{c('name')})",
            "cogs": f"=SUMIF({KR('sup_used')},{c('name')},{KR('cogs')})",
            "inv": f"=SUMIF({KR('sup_used')},{c('name')},{KR('inv')})",
            "dio": f'=IFERROR(SUMIF({KR("sup_used")},{c("name")},{KR("inv_n")})/SUMIF({KR("sup_used")},{c("name")},{KR("cogs_n")}),"")',
            "cycle": f'=IF({c("dio")}="","",{c("dio")}+{A["dso"]}-{c("pay")})',
            "over": f'=IF(AND(ISNUMBER({c("cycle")}),N({c("cycle")})>{A["cycle_limit"]}),"Yes","No")',
            "prepaid": f"=-{c('cogs')}*{c('pay')}",
            "share": f'=IFERROR(MAX(0,{c("prepaid")})/SUMIF({SVR("prepaid")},">0"),0)',
            "dep_open": f"=SUMIF({KR('sup_used')},{c('name')},{KR('dep_open')})",
        }
        vals = {"name": name, "listed": "Supplier_Terms" if s["listed"] else "Default terms (not listed)",
                "dep": s["dep"], "bal": s["bal"], "stated": s["stated"], "measured": s["measured"],
                "n_pos": s["n_pos"], "prop_dep": s["prop_dep"], "prop_bal": s["prop_bal"], "notes": s["notes"]}
        sfmt = {"dep": "0%", "bal": "#,##0", "stated": "#,##0.0", "measured": "#,##0.0", "n_pos": "#,##0", "lead": "#,##0.0",
                "pay": "#,##0", "skus": "#,##0", "cogs": "$#,##0", "inv": "$#,##0", "dio": "#,##0", "cycle": "#,##0",
                "prepaid": "$#,##0", "share": "0%", "dep_open": "$#,##0", "prop_dep": "0%", "prop_bal": "#,##0"}
        for j, (k, h, kind) in enumerate(sv_cols, start=1):
            v = f[k] if kind == "f" else vals.get(k)
            cell = sv.cell(row=n, column=j, value=v)
            cell.font = Font(name=FONT, size=10, color="0000FF" if kind == "in" else "000000", bold=(k == "name"))
            cell.border = BOX
            cell.number_format = sfmt.get(k, "General")
            cell.alignment = Alignment(wrap_text=(k == "notes"), vertical="top")
    for col in ("over", "gap"):
        sv.conditional_formatting.add(f"{SVC[col]}{s_first}:{SVC[col]}{s_last}",
                                      FormulaRule(formula=[f'{SVC[col]}{s_first}="Yes"'], fill=PatternFill("solid", fgColor=RED)))
    sv.conditional_formatting.add(f"{SVC['pay']}{s_first}:{SVC['pay']}{s_last}",
                                  FormulaRule(formula=[f'{SVC["pay"]}{s_first}<0'], fill=PatternFill("solid", fgColor=AMBER)))

    # ---------------- Negotiation_Targets (live; rows in as-run order)
    nt = wb.create_sheet("Negotiation_Targets", 0)
    nt.freeze_panes = "C3"
    nt["A1"] = ("Which change to terms frees the most cash. Cash freed is one-time; the yearly saving is what that cash would "
                "otherwise cost you. Live: edit terms on Supplier_View or the asks on Assumptions.")
    nt["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    n_heads = ["Rank", "Supplier", "Ask", "Deposit now", "Deposit after", "Balance now (days after arrival)",
               "Balance after", "Lead time (weeks)", "Paid now (days after arrival)", "Paid after", "Days of cash gained",
               "COGS per day ($)", "Cash freed, one-time ($)", "Yearly financing saved ($)"]
    for j, h in enumerate(n_heads, start=1):
        hdr(nt.cell(row=2, column=j, value=h), CALC_HEADER_FILL if j in (1, 5, 7, 9, 10, 11, 12, 13, 14) else HEADER_FILL)
    nt.row_dimensions[2].height = 56
    n_first, n_last = 3, 2 + max(len(asks), 1)
    srow = {name: s_first + i for i, name in enumerate(names)}
    for i, x in enumerate(asks):
        n = n_first + i
        sr = srow[x["supplier"]]
        ref = lambda k: f"Supplier_View!${SVC[k]}${sr}"
        if x["proposed"]:
            d1 = f'=IF(ISNUMBER({ref("prop_dep")}),{ref("prop_dep")},N({ref("dep")}))'
            b1 = f'=IF(ISNUMBER({ref("prop_bal")}),{ref("prop_bal")},N({ref("bal")}))'
        elif x["ask"].startswith("Deposit"):
            d1 = f"=MAX(0,N({ref('dep')})-{A['deposit_step']})"
            b1 = f"=N({ref('bal')})"
        else:
            d1 = f"=N({ref('dep')})"
            b1 = f"=N({ref('bal')})+{A['days_step']}"
        vals = [f'=IF(M{n}>0.5,COUNTIF($M${n_first}:$M${n_last},">"&M{n})+1,"")', x["supplier"], x["ask"],
                f"=N({ref('dep')})", d1, f"=N({ref('bal')})", b1, f"={ref('lead')}", f"={ref('pay')}",
                f"=-E{n}*H{n}*7+(1-E{n})*G{n}", f"=J{n}-I{n}", f"={ref('cogs')}", f"=L{n}*K{n}", f"=M{n}*{A['coc']}"]
        for j, v in enumerate(vals, start=1):
            cell = nt.cell(row=n, column=j, value=v)
            cell.font = Font(name=FONT, size=10, bold=(j in (2, 13)))
            cell.border = BOX
            cell.number_format = {4: "0%", 5: "0%", 6: "#,##0", 7: "#,##0", 8: "#,##0.0", 9: "#,##0", 10: "#,##0",
                                  11: "#,##0", 12: "$#,##0", 13: "$#,##0", 14: "$#,##0"}.get(j, "General")
    for j, wdt in enumerate([7, 22, 30, 10, 10, 13, 11, 10, 12, 11, 11, 12, 14, 13], start=1):
        nt.column_dimensions[get_column_letter(j)].width = wdt
    if asks:
        nt.conditional_formatting.add(f"M{n_first}:M{n_last}", FormulaRule(formula=[f"M{n_first}>0.5"], fill=PatternFill("solid", fgColor=GREEN)))

    # ---------------- PO_Lead_Times (as run)
    pl = wb.create_sheet("PO_Lead_Times")
    pl["A1"] = "Received POs used to measure lead time (as run; does not update)"
    pl["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    for j, h in enumerate(["PO", "Supplier", "PO date", "Received", "Lead time (weeks)", "PO value ($)"], start=1):
        hdr(pl.cell(row=2, column=j, value=h))
    r = 3
    for p in sorted(pos, key=lambda p: (p["supplier"], str(p.get("po_date")))):
        d0, d1 = _date(p.get("po_date")), _date(p.get("received_date"))
        if not d0:
            continue
        vals = [p["po"], p["supplier"], d0, d1, ((d1 - d0).days / 7 if d1 and d1 >= d0 else "Open"), p.get("po_value")]
        for j, v in enumerate(vals, start=1):
            cell = pl.cell(row=r, column=j, value=v)
            cell.font = Font(name=FONT, size=10)
            cell.border = BOX
            cell.number_format = {3: "yyyy-mm-dd", 4: "yyyy-mm-dd", 5: "#,##0.0", 6: "$#,##0"}.get(j, "General")
        r += 1
    for j, wdt in enumerate([16, 24, 12, 12, 12, 12], start=1):
        pl.column_dimensions[get_column_letter(j)].width = wdt

    # ---------------- Summary (live)
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Supplier terms and cash cycle"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = f"{brand}  ·  stock and last 90 days of sales as of {as_of:%b %d, %Y}"
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = "A screen of where terms tie up cash, not financial advice. Read the caveats on the Notes tab."
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    for j, h in enumerate(["Measure", "Value", "What it means"], start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    head = [
        ("Stock at cost", f"=SUM({KR('inv')})", "$#,##0", "All SKUs, all locations."),
        ("Cost of goods sold per day", f"=SUM({KR('cogs')})", "$#,##0", "At the last 90 days' sales rate. Roughly what you buy each day to keep up."),
        ("Days of inventory", f'=IFERROR(SUM({KR("inv_n")})/SUM({KR("cogs_n")}),"")', "#,##0",
         "Excludes overstocked SKUs, so this reflects normal stocking."),
        ("Average dollar paid (days after arrival)", f"=IFERROR(SUMPRODUCT({SVR('cogs')},{SVR('pay')})/SUM({SVR('cogs')}),0)", "#,##0",
         "Weighted by what you buy from each supplier. Negative = paid before goods arrive."),
        ("Days from sale to cash in the bank", f"={A['dso']}", "#,##0", "Your answer."),
        ("Cash cycle (days)", '=IF(B8="","",B8+B10-B9)', "#,##0",
         "Days from paying the supplier to having the sale's cash: days of inventory + days to collect - days paid after arrival."),
        ("Cash out before stock arrives", f"=SUM({SVR('prepaid')})", "$#,##0",
         "Cash paid to suppliers for goods still being made or shipped, on average. This is the part terms decide."),
        ("Deposits already paid on open POs", f"=SUM({SVR('dep_open')})", "$#,##0", "From units on open POs x cost x deposit %."),
        ("Suppliers over the cash cycle you can fund", f'=COUNTIF({SVR("over")},"Yes")', "#,##0",
         f"Your limit: {pmap['cycle_limit']:.0f} days."),
        ("Biggest single ask: cash freed", f"=IFERROR(MAX(Negotiation_Targets!$M${n_first}:$M${n_last}),0)", "$#,##0",
         "One-time cash freed by the best single change on Negotiation_Targets."),
        ("Overstocked SKUs (left out of the cycle)", f'=COUNTIF({KR("over")},"Yes")', "#,##0",
         "Their long cycle is too much stock, not terms. See the Cash Locked in Inventory screen."),
    ]
    for i, (lbl, fml, fm, note) in enumerate(head, start=6):
        sm.cell(row=i, column=1, value=lbl).font = Font(name=FONT, size=10, bold=True)
        c = sm.cell(row=i, column=2, value=fml)
        c.font = Font(name=FONT, size=11, bold=True)
        c.number_format = fm
        sm.cell(row=i, column=3, value=note).font = Font(name=FONT, size=9, color="595959")
        for j in (1, 2, 3):
            sm.cell(row=i, column=j).border = BOX
            sm.cell(row=i, column=j).alignment = Alignment(wrap_text=True, vertical="center")
        sm.row_dimensions[i].height = 30
    r0 = 6 + len(head) + 1
    sm.cell(row=r0, column=1, value="Top asks (order as run; values live)").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    for j, h in enumerate(["Supplier", "Ask", "Cash freed, one-time ($)", "Yearly financing saved ($)"], start=1):
        hdr(sm.cell(row=r0 + 1, column=j, value=h))
    top = [i for i, x in enumerate(asks) if x["freed"] > 0.5][:5]
    for k, i in enumerate(top):
        n = n_first + i
        rr = r0 + 2 + k
        for j, v in enumerate([f"=Negotiation_Targets!B{n}", f"=Negotiation_Targets!C{n}", f"=Negotiation_Targets!M{n}",
                               f"=Negotiation_Targets!N{n}"], start=1):
            c = sm.cell(row=rr, column=j, value=v)
            c.font = Font(name=FONT, size=10)
            c.border = BOX
            c.number_format = "$#,##0" if j >= 3 else "General"
    sm.column_dimensions["A"].width = 40
    sm.column_dimensions["B"].width = 34
    sm.column_dimensions["C"].width = 70
    sm.column_dimensions["D"].width = 18

    # ---------------- Brand_Profile + Notes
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

    ntb = wb.create_sheet("Notes")
    ntb.sheet_view.showGridLines = False
    r = 1
    for title, items in NOTES_SECTIONS:
        ntb.cell(row=r, column=1, value=title).font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
        r += 1
        for t in items:
            c = ntb.cell(row=r, column=1, value="•  " + t)
            c.font = Font(name=FONT, size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
        r += 1
    ntb.column_dimensions["A"].width = 140

    order = ["Summary", "Negotiation_Targets", "Supplier_View", "SKU_Results", "PO_Lead_Times", "Assumptions",
             "Brand_Profile", "Notes"]
    wb._sheets = [wb[nm] for nm in order]
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# --------------------------------------------------------------------------- shared text
HOW_BUILT = [
    "Average dollar paid (days after arrival) = - deposit % x lead time in days + (1 - deposit %) x balance days. "
    "Negative means the average dollar leaves before the goods arrive.",
    "Lead time used = the median of received POs when PO_History has enough of them for that supplier, otherwise the stated "
    "lead time, otherwise your typical lead time.",
    "Days of inventory = units on hand / units sold per day (last 90 days / 90). Supplier and brand figures are weighted by stock and sales.",
    "Cash cycle = days of inventory + days from sale to cash - average dollar paid (days after arrival).",
    "Cash out before stock arrives = cost of goods sold per day x days paid before arrival. In a steady state, that is the cash "
    "you have on average sitting with suppliers for goods not yet on hand. Negative = the supplier is financing you.",
    "Cash freed by an ask = cost of goods sold per day x days of cash gained. It is one-time: you need that much less working "
    "capital once the new terms apply to all orders. The yearly saving is that cash x your cost of money.",
    "Overstocked SKUs (more days of inventory than the threshold, or no sales) are kept in stock and terms totals but left out "
    "of days of inventory and the cash cycle, so the cycle reflects terms, not overstock.",
]
CAVEATS = [
    "The sales rate is the last 90 days. A seasonal supplier's cost of goods per day, and so its cash figures, can be "
    "over- or understated.",
    "Purchases are assumed to run at the sales rate. If you are building or running down stock, the cash out before "
    "arrival is higher or lower than shown.",
    "Lead time is from PO to stock on hand. If PO dates or received dates in PO_History are port dates or invoice dates, "
    "the measured lead time is off.",
    "Early-pay discounts, letters of credit and currency are not modeled. A supplier offering 2% off for paying early "
    "may be worth more than longer terms.",
    "A standard ask is a test, not a forecast of what a supplier will accept. Change the asks on the Assumptions tab "
    "or enter your own proposed terms per supplier.",
]
NOT_INCLUDED = [
    "Negotiating with suppliers: what to offer in return, or how they will respond",
    "Financing: inventory loans, supplier finance, trade credit insurance or early-pay programs",
    "Supplier risk: whether a supplier can afford to give longer terms, or what changing supplier would cost",
    "Slow and dead stock: what to mark down, liquidate or stop reordering. That is the Cash Locked in Inventory screen",
    "Accounting or financial advice",
]
OPEN_QUESTIONS = [
    "What could you offer each supplier in return for better terms (volume commitments, forecasts, faster approvals)?",
    "Would supplier finance, an inventory loan or an early-pay discount program cost less than the cash these terms tie up?",
    "Can your largest suppliers afford longer terms, and what would switching or dual-sourcing cost?",
    "How much of your stock is slow or dead, and how much cash would clearing it free on top of better terms?",
    "How should a payment-terms policy be built into your buying process so new suppliers start on better terms?",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this skill does not include", NOT_INCLUDED),
    ("Questions a deeper review would answer", OPEN_QUESTIONS),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, S, rows, asks, T, a, profile, params, brand, as_of):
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
    for sname in ("Heading 1", "Heading 2"):
        doc.styles[sname].font.name = FONT
        doc.styles[sname].font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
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
    t = doc.add_paragraph()
    run = t.add_run("Supplier terms and cash cycle")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  stock and last 90 days of sales as of {as_of:%B %d, %Y}")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    active = [s for s in S.values() if s["cogs"] > 0]
    by_pre = sorted(active, key=lambda s: -s["prepaid"])
    ranked = [x for x in asks if x["freed"] > 0.5]

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    lines = []
    if T["cycle"] is not None:
        lines.append(f"Cash is out about {T['cycle']:,.0f} days per turn: stock sits {T['dio']:,.0f} days, takes {T['dso']:,.0f} days "
                     f"to turn into cash, and the average dollar is paid {abs(T['pay']):,.0f} days "
                     f"{'before' if T['pay'] < 0 else 'after'} the goods arrive.")
    if T["prepaid"] > 0:
        top = [s for s in by_pre if s["prepaid"] > 0][:2]
        lines.append(f"On average {money(T['prepaid'])} sits with suppliers for goods not yet on hand. "
                     + " and ".join(f"{s['name']} ({s['share']:.0%})" for s in top) + " account for most of it.")
    if T["dep_open"] > 0:
        lines.append(f"Right now, {money(T['dep_open'])} is already paid out as deposits on open POs.")
    if ranked:
        b = ranked[0]
        detail = (f" (deposit {b['dep0']:.0%} to {b['dep1']:.0%}, balance {b['bal0']:,.0f} to {b['bal1']:,.0f} days after arrival)"
                  if b["proposed"] else "")
        lines.append(f"The biggest single ask: {b['supplier']}, {b['ask'].lower()}{detail}, frees about {money(b['freed'])} one-time "
                     f"and saves about {money(b['saving'])} a year in financing.")
    over = [s for s in active if s["over_limit"]]
    if over:
        lines.append(f"{len(over)} supplier(s) keep cash out longer than the {pmap['cycle_limit']:.0f} days you can fund: "
                     + ", ".join(s["name"] for s in over) + ".")
    for l in lines:
        doc.add_paragraph(l)
    doc.add_paragraph("This is a screen of where terms tie up cash, not financial advice or a forecast of what suppliers will accept.")

    # 2 By supplier
    doc.add_heading("2. Cash cycle by supplier", level=1)
    table(["Supplier", "Deposit", "Balance (days after arrival)", "Lead time used (wks)", "Avg $ paid (days after arrival)",
           "Cash cycle (days)", "Cash out before arrival", "Share"],
          [[s["name"] + ("" if s["listed"] else " (default terms)"), f"{s['dep']:.0%}",
            ("-" if s["dep"] >= 1 else f"{s['bal']:,.0f}"), f"{s['lead']:,.1f}", f"{s['pay']:,.0f}", daysf(s["cycle"]),
            money(s["prepaid"]), f"{s['share']:.0%}"] for s in by_pre],
          [1.6, 0.6, 0.8, 0.7, 0.8, 0.7, 0.9, 0.5])
    doc.add_paragraph("A negative average paid figure means the average dollar leaves before the stock arrives. "
                      "Each extra day of terms shortens the cash cycle by a day on everything you buy from that supplier.")

    # 3 Where terms tie up cash
    doc.add_heading("3. Where terms tie up cash", level=1)
    items = []
    for s in by_pre:
        if s["prepaid"] <= 0:
            continue
        why = []
        if s["dep"] >= 1:
            why.append(f"paid in full at order, {s['lead']:,.1f} weeks before stock arrives")
        elif s["dep"] > 0:
            why.append(f"{s['dep']:.0%} deposit at order, {s['lead']:,.1f} weeks before stock arrives")
        if s["dep"] < 1 and s["bal"] < 0:
            why.append(f"balance due {abs(s['bal']):,.0f} days before arrival")
        items.append(f"{s['name']}: {money(s['prepaid'])} out before arrival on average ({'; '.join(why) or 'early payment'}).")
    credit = [s for s in active if s["prepaid"] < 0]
    if credit:
        items.append("Suppliers financing you (paid after arrival): " + ", ".join(f"{s['name']} ({money(-s['prepaid'])})" for s in credit) + ".")
    bullets(items or ["No supplier is paid before goods arrive."])

    # 4 Asks
    doc.add_heading("4. Which change frees the most cash", level=1)
    if ranked:
        table(["#", "Supplier", "Ask", "Days gained", "Cash freed (one-time)", "Yearly saving"],
              [[x["rank"], x["supplier"], x["ask"], f"{x['gain']:,.0f}", money(x["freed"]), money(x["saving"])] for x in ranked[:8]],
              [0.3, 1.6, 2.0, 0.8, 1.2, 0.9])
        doc.add_paragraph(f"Standard asks tested: deposit {a['deposit_step'] * 100:.0f} points lower and balance {a['days_step']:.0f} days "
                          "later, where you said that kind of ask is realistic. 'Your proposed terms' rows use what you entered "
                          "on Supplier_Terms. Asks on one supplier don't add up; pick one per supplier.")
    else:
        doc.add_paragraph("No ask frees cash at the current settings.")

    # 5 Lead times
    doc.add_heading("5. Lead times: planned vs what arrives", level=1)
    lt = [s for s in S.values() if s["measured"] is not None]
    if lt:
        table(["Supplier", "Stated (wks)", "Measured (wks)", "Received POs", "Used", "Flag"],
              [[s["name"], "-" if s["stated"] is None else f"{s['stated']:,.1f}", f"{s['measured']:,.1f}", s["n_pos"], s["lead_src"],
                "Off by more than " + f"{a['lead_gap']:.0%}" if s["gap"] else ""] for s in lt],
              [1.8, 0.8, 0.9, 0.8, 1.6, 1.4])
        gaps = [s for s in lt if s["gap"]]
        if gaps:
            doc.add_paragraph("Where real lead times run longer than planned, deposits are out longer than you think: "
                              + ", ".join(f"{s['name']} ({s['measured']:,.1f} vs {s['stated']:,.1f} weeks)" for s in gaps) + ".")
    else:
        doc.add_paragraph("No PO history given, so stated lead times were used as they are.")

    # 6 Overstock
    doc.add_heading("6. SKUs where overstock, not terms, drives the cycle", level=1)
    ov = [x for x in rows if x["over"]]
    if ov:
        table(["SKU", "Supplier", "Stock at cost", "Days of inventory"],
              [[x["sku"], x["sup_used"], money(x["inv"]), "no sales" if x["dio"] is None else f"{x['dio']:,.0f}"]
               for x in sorted(ov, key=lambda x: -x["inv"])], [1.6, 1.8, 1.2, 1.2])
        doc.add_paragraph(f"These {len(ov)} SKUs hold {money(T['over_inv'])} of stock and are left out of the cash cycle. "
                          "Better terms won't fix them; the Cash Locked in Inventory screen looks at what to do with that stock.")
    else:
        doc.add_paragraph("No SKU is overstocked at the current threshold.")

    # 7 Profile
    doc.add_heading("7. How your answers shaped the screen", level=1)
    pitems = [
        f"Cost of money {pmap['coc']:.0%} a year turns cash freed into a yearly saving.",
        f"Default terms ('{profile.get('default_terms', '')}') were used for suppliers not on Supplier_Terms.",
        f"{pmap['dso']:.0f} days from sale to cash is added to every cash cycle.",
        f"Suppliers whose cycle runs past {pmap['cycle_limit']:.0f} days are flagged.",
        f"Ask types ranked: {profile.get('ask_type', 'Either')}.",
    ]
    if profile.get("_defaulted"):
        pitems.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(pitems)

    doc.add_heading("8. How the numbers are built", level=1)
    bullets(HOW_BUILT)
    doc.add_heading("9. Caveats", level=1)
    bullets(CAVEATS)
    doc.add_heading("10. What this skill does not include", level=1)
    doc.add_paragraph("This screen shows where terms tie up cash. It leaves these questions open; a deeper review would answer them:")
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

    sups, skus, pos, assumptions, profile, missing_cols = read_input(args.input)
    warnings = data_checks(sups, skus, pos, missing_cols)
    if args.check_only:
        print(json.dumps({"suppliers": len(sups), "skus": len(skus), "po_rows": len(pos), "warnings": warnings}, indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not skus:
        print(json.dumps({"error": "No SKU rows found on SKU_Master."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()

    S, rows, asks, T = compute(sups, skus, pos, assumptions, p)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Supplier_terms_results.xlsx")
    memo = os.path.join(args.out_dir, "Supplier_terms_memo.docx")
    write_workbook(xlsx, S, rows, asks, T, assumptions, profile, params, args.brand, as_of, pos)
    write_memo(memo, S, rows, asks, T, assumptions, profile, params, args.brand, as_of)

    r1 = lambda v: round(v, 1) if isinstance(v, float) else v
    summary = {
        "workbook": xlsx, "memo": memo, "warnings": warnings, "defaulted_answers": profile["_defaulted"],
        "totals": {k: (round(v, 1) if isinstance(v, float) else v) for k, v in T.items() if k != "best"},
        "suppliers": [{"supplier": s["name"], "listed": s["listed"], "deposit": s["dep"], "balance_days": s["bal"],
                       "lead_weeks": r1(s["lead"]), "lead_source": s["lead_src"], "lead_gap": s["gap"], "paid_days": r1(s["pay"]),
                       "cogs_per_day": round(s["cogs"]), "cash_cycle": r1(s["cycle"]), "over_limit": s["over_limit"],
                       "cash_out_before_arrival": round(s["prepaid"]), "deposits_on_open_pos": round(s["dep_open"])}
                      for s in S.values()],
        "top_asks": [{"rank": x["rank"], "supplier": x["supplier"], "ask": x["ask"], "days_gained": r1(x["gain"]),
                      "cash_freed": round(x["freed"]), "yearly_saving": round(x["saving"])}
                     for x in asks if x.get("rank")][:8],
        "overstocked_skus": [x["sku"] for x in rows if x["over"]],
    }
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
