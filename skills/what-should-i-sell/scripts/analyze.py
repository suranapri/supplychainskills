"""'What should I sell?' SKU screen: Push / Keep / Fix / Cut.

Reads the filled input template, applies the brand's profile answers, and writes:
  1. <out_dir>/What_to_sell_results.xlsx  live, formula-driven workbook
  2. <out_dir>/What_to_sell_memo.docx     short memo: bottom line, lists, caveats, assumptions
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"] [--as-of YYYY-MM-DD]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"goal": "Profit", "cost_of_capital": 0.1, "sku_overhead": "Medium (~$1,500)", "lead_time": 10, ...}
"""
import argparse
import datetime as dt
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (PROFILE_QUESTIONS, SALES_COLUMNS, SKU_COLUMNS, TEMPLATE_ASSUMPTIONS,
                    derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0", "date": "yyyy-mm-dd"}
VERDICTS = ["Push", "Keep", "Fix", "Cut", "Too new", "Insufficient data"]
VERDICT_ORDER = {v: i for i, v in enumerate(VERDICTS)}
VERDICT_FILL = {"Push": "C6EFCE", "Keep": "DDEBF7", "Fix": "FFEB9C", "Cut": "F8CBAD",
                "Too new": "E4DFEC", "Insufficient data": "EDEDED"}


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


def pct(v, d=1):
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
        sku = str(rec.get("sku") or "").strip()
        if not sku or sku.upper().startswith(skip_prefix):
            continue
        rec["sku"] = sku
        rows.append(rec)
    return rows, set(col_map.values())


def read_input(path):
    wb = load_workbook(path, data_only=True)
    sales, sales_cols = _read_table(wb["Sales_by_Channel"], SALES_COLUMNS)
    skus, sku_cols = _read_table(wb["SKU_Inventory"], SKU_COLUMNS)
    for r in sales:
        r["channel"] = str(r.get("channel") or "").strip() or "(blank)"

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
    missing_cols = [h for k, h, req, _ in SALES_COLUMNS if req and k not in sales_cols] + \
                   [h for k, h, req, _ in SKU_COLUMNS if req and k not in sku_cols]
    return sales, skus, assumptions, profile, missing_cols


def data_checks(sales, skus, missing_cols):
    w = []
    if missing_cols:
        w.append("Required columns not found (check header names): " + ", ".join(missing_cols))
    sku_set = {k["sku"] for k in skus}
    sold = {s["sku"] for s in sales}
    orphan = sorted(sold - sku_set)
    if orphan:
        rev = sum(_num(s.get("revenue_12m")) for s in sales if s["sku"] in orphan)
        w.append(f"{len(orphan)} SKU(s) have sales but no row on SKU_Inventory, so they are left out "
                 f"({money(rev)} of revenue): " + ", ".join(orphan[:15]) + (" ..." if len(orphan) > 15 else ""))
    nosale = sorted(sku_set - sold)
    if nosale:
        w.append(f"{len(nosale)} SKU(s) on SKU_Inventory have no sales rows. They will be treated as zero sales "
                 "(likely Cut unless protected or new): " + ", ".join(nosale[:15]) + (" ..." if len(nosale) > 15 else ""))
    seen, dups = set(), set()
    for s in sales:
        key = (s["sku"], s["channel"].lower())
        if key in seen:
            dups.add(f"{s['sku']} / {s['channel']}")
        seen.add(key)
    if dups:
        w.append("Duplicate SKU + channel rows (they will be added together): " + ", ".join(sorted(dups)[:10]))
    channels = sorted({s["channel"] for s in sales})
    for ch in channels:
        rows = [s for s in sales if s["channel"] == ch]
        for k, label in (("fees_12m", "Channel fees"), ("fulfill_12m", "Fulfillment & shipping"),
                         ("returns_12m", "Returns")):
            if all(_num(r.get(k)) == 0 for r in rows):
                w.append(f"{label} is blank for every {ch} row. {ch} profit will look better than it is.")
    if sales and all(_num(s.get("ads_12m")) == 0 for s in sales):
        w.append("No advertising entered at SKU level. If you advertise, add it per SKU or as a total on the Assumptions tab.")
    for k in skus:
        if not (_num(k.get("unit_cost")) > 0):
            w.append(f"{k['sku']}: landed cost missing or zero, rated Insufficient data.")
        if not _isnum(k.get("on_hand")):
            w.append(f"{k['sku']}: on-hand units blank (enter 0 if none), rated Insufficient data.")
        if _num(k.get("aged_units")) > _num(k.get("on_hand")) > 0:
            w.append(f"{k['sku']}: aged units exceed units on hand.")
    for s in sales:
        u, r, u3 = _num(s.get("units_12m")), _num(s.get("revenue_12m")), _num(s.get("units_3m"))
        if u > 0 and r <= 0:
            w.append(f"{s['sku']} / {s['channel']}: units but no revenue.")
        if u3 > u > 0:
            w.append(f"{s['sku']} / {s['channel']}: last-3-month units exceed 12-month units.")
    cost = {k["sku"]: _num(k.get("unit_cost")) for k in skus}
    for s in sales:
        u, r = _num(s.get("units_12m")), _num(s.get("revenue_12m"))
        if u > 0 and r > 0 and cost.get(s["sku"], 0) > r / u:
            w.append(f"{s['sku']} / {s['channel']}: landed cost (${cost[s['sku']]:.2f}) is above the average selling "
                     f"price (${r / u:.2f}). Check units, revenue or cost.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def compute(sales, skus, a, p, as_of):
    sku_set = {k["sku"] for k in skus}
    sales = [s for s in sales if s["sku"] in sku_set]
    total_rev = sum(_num(s.get("revenue_12m")) for s in sales)
    cost = {k["sku"]: _num(k.get("unit_cost")) for k in skus}

    ch_rows = []
    for s in sales:
        g = lambda k: _num(s.get(k))
        c = cost[s["sku"]]
        cogs = g("units_12m") * c
        alloc = a["unalloc_ads"] * g("revenue_12m") / total_rev if total_rev else 0.0
        cm = g("revenue_12m") - cogs - g("fees_12m") - g("fulfill_12m") - g("ads_12m") - alloc - g("returns_12m")
        ch_rows.append(dict(s, cogs=cogs, alloc=alloc, cm=cm,
                            cm_pct=cm / g("revenue_12m") if g("revenue_12m") else None))

    res = []
    for k in skus:
        rows = [r for r in ch_rows if r["sku"] == k["sku"]]
        S = lambda key: sum(_num(r.get(key)) for r in rows)
        c = cost[k["sku"]]
        x = {"sku": k["sku"], "channels": rows}
        x["data_ok"] = 1 if (c > 0 and _isnum(k.get("on_hand"))) else 0
        rev, units, u3, u3ly = S("revenue_12m"), S("units_12m"), S("units_3m"), S("units_3m_ly")
        x.update(revenue=rev, units=units, units_3m=u3, units_3m_ly=u3ly)
        on_hand, on_order, aged = _num(k.get("on_hand")), _num(k.get("on_order")), _num(k.get("aged_units"))
        launch = _date(k.get("launch_date"))
        x["age"] = months_between(launch, as_of) if launch else None
        x["lose_ch"] = sum(1 for r in rows if r["cm"] < 0)
        x["lose_ch_names"] = [r["channel"] for r in rows if r["cm"] < 0]
        if not x["data_ok"]:
            x.update(verdict="Insufficient data", reason="Missing landed cost or on-hand units", action="")
            res.append(x)
            continue
        gm = rev - units * c
        cm = S("cm")
        inv = on_hand * c
        carrying = inv * p["carry_rate"]
        net = cm - carrying - p["complexity"]
        weekly = u3 / 13.0
        position = on_hand + on_order
        wos = position / weekly if weekly > 0 else (999 if position > 0 else 0)
        aged_share = aged / on_hand if on_hand > 0 else 0
        trend = (u3 / u3ly - 1) if u3ly > 0 else None
        tr = trend or 0.0
        over = position > 0 and (wos > p["overstock_eff"] or aged_share >= a["aged_max"])
        excess = (max(0.0, position - a["target_wos"] * weekly) if weekly > 0 else position) if over else 0.0
        x.update(gm=gm, gm_pct=gm / rev if rev > 0 else None, cm=cm, cm_pct=cm / rev if rev > 0 else None,
                 inv=inv, carrying=carrying, complexity=p["complexity"], net=net,
                 net_pct=net / rev if rev > 0 else None, weekly=weekly, position=position, wos=wos,
                 aged_share=aged_share, trend=trend, gmroi=gm / inv if inv > 0 else None,
                 over="Yes" if over else "No", excess=excess, excess_val=excess * c,
                 on_hand=on_hand, on_order=on_order)
        protect = str(k.get("protect") or "").strip().upper() == "Y"
        dec, grow, saves = a["decline_trend"], a["growth_flag"], p["growth_saves"]

        if x["age"] is not None and x["age"] < a["min_age_months"]:
            v, why = "Too new", f"Launched under {a['min_age_months']:.0f} months ago: too early to judge"
        elif rev <= 0:
            v, why = ("Fix", "Protected, but no sales in 12 months") if protect else ("Cut", "No sales in the last 12 months")
        elif net < 0:
            if protect:
                v, why = "Fix", "Protected, but loses money after all costs: reprice, repack or recost"
            elif cm <= 0:
                if saves == 1 and tr >= grow:
                    v, why = "Fix", "Loses money on every sale, but demand is growing: fix price or cost before deciding"
                elif x["gm_pct"] >= p["fixable_gm"] and tr > dec:
                    v, why = "Fix", "Product margin is healthy; channel fees, fulfillment, ads or returns eat it"
                else:
                    v, why = "Cut", ("Loses money on every sale and demand is falling" if tr <= dec
                                     else "Loses money on every sale; product margin too thin to fix with fees or ads")
            else:
                if tr <= dec:
                    v, why = "Cut", "Demand falling, and it no longer covers its stock and overhead cost"
                elif over:
                    v, why = "Fix", "Too much stock: carrying cost turns it negative. Sell down, then reorder to target"
                elif saves == 1 and tr >= grow:
                    v, why = "Keep", "Small but growing: review again next quarter"
                else:
                    v, why = "Cut", "Too small: covers its own costs but not the overhead of keeping it live"
        elif x["cm_pct"] < p["min_cm_eff"]:
            v, why = "Fix", "Makes money, but margin too thin to absorb a price, freight or ad change"
        elif x["cm_pct"] >= p["push_cm_eff"] and tr >= a["push_trend"]:
            v, why = "Push", "Strong margin and demand holding or growing" + (
                "; no prior-year data, trend assumed flat" if trend is None else "")
        elif tr <= dec:
            v, why = "Keep", "Profitable, but demand is falling: reorder smaller"
        else:
            v, why = "Keep", "Profitable; no case to invest more or cut"
        if x["lose_ch"] > 0 and rev > 0:
            why += f". Loses money on {x['lose_ch']} channel(s)"

        # inventory action
        if v == "Too new":
            act = "Watch: build history"
        elif v == "Cut":
            act = "Stop reorders"
            if on_hand > 0:
                act += f"; clear {on_hand:,.0f} units on hand ({money(inv)} at cost)"
            if on_order > 0:
                act += f"; cancel {on_order:,.0f} on order"
            if position == 0:
                act += "; delist"
        elif over:
            if excess > 0:
                act = (f"Overstocked: ~{excess:,.0f} units ({money(excess * c)}) above "
                       f"{a['target_wos']:.0f} weeks of cover; pause reorders")
            else:
                act = f"{aged_share:.0%} of stock is over 180 days old; clear aged units"
        elif v in ("Push", "Keep") and wos < p["min_wos"]:
            act = f"Low cover: {wos:.0f} weeks incl. on order vs {p['min_wos']:.0f}-week need; reorder before pushing"
        elif v == "Fix":
            act = "Hold reorders to minimum until fixed"
        else:
            act = "No change"
        x.update(verdict=v, reason=why, action=act, protect=protect)
        res.append(x)

    # profit class (share of cumulative positive net profit)
    pos_total = sum(r["net"] for r in res if r.get("net", 0) > 0)
    nets = [r["net"] for r in res if "net" in r]
    for r in res:
        if "net" not in r:
            r["pclass"] = ""
        elif r["net"] > 0 and pos_total > 0:
            share = (sum(n for n in nets if n > r["net"]) + r["net"]) / pos_total
            r["pclass"] = "A" if share <= 0.8 else ("B" if share <= 0.95 else "C")
        else:
            r["pclass"] = "Loss"
    return res, ch_rows, total_rev


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def write_workbook(path, sales_rows, skus, results, a, profile, params, brand, as_of):
    wb = Workbook()
    order = sorted(range(len(skus)), key=lambda i: (VERDICT_ORDER[results[i]["verdict"]],
                                                    -(results[i].get("net") or 0)))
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
        wa.row_dimensions[r].height = 28
        ref[key] = f"Assumptions!$B${r}"

    r = 4
    wa.cell(row=r, column=1, value="A. Thresholds and costs (from the Assumptions tab of your input file)").font = Font(name=FONT, bold=True, size=10)
    r += 1
    arow(r, "as_of", "Data as of", as_of, "date", "Used to work out how many months each SKU has been live.")
    r += 1
    for key, label, default, fmt, why in TEMPLATE_ASSUMPTIONS:
        changed = abs(float(a[key]) - float(default)) > 1e-9
        dflt = f"{default:.0%}" if fmt == "pct" else (f"${default:,.0f}" if fmt == "money" else f"{default:g}")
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

    # ---------------- SKU_Results layout (needed for Channel_View lookups)
    in_keys = [k for k, *_ in SKU_COLUMNS]
    L = {k: get_column_letter(i) for i, k in enumerate(in_keys, start=1)}
    calc = [
        ("data_ok", "Data complete? (1=yes)", "num0"),
        ("revenue", "Revenue, 12m ($)", "money0"),
        ("units", "Units, 12m", "num0"),
        ("units_3m", "Units, last 3m", "num0"),
        ("units_3m_ly", "Units, same 3m last year", "num0"),
        ("trend", "Unit trend vs last year", "pct"),
        ("age", "Months since launch", "num0"),
        ("gm", "Product margin ($)", "money0"),
        ("gm_pct", "Product margin %", "pct"),
        ("cm", "Contribution after channel costs ($)", "money0"),
        ("cm_pct", "Contribution margin %", "pct"),
        ("lose_ch", "Channels losing money", "num0"),
        ("inv", "Inventory value at cost ($)", "money0"),
        ("carrying", "Inventory carrying cost, per year ($)", "money0"),
        ("complexity", "SKU overhead, per year ($)", "money0"),
        ("net", "Net profit after stock & overhead ($)", "money0"),
        ("net_pct", "Net profit % of revenue", "pct"),
        ("pclass", "Profit class (A = top 80% of profit)", None),
        ("gmroi", "GMROI (product margin $ per $ of stock)", "x2"),
        ("weekly", "Units per week, current", "num1"),
        ("position", "On hand + on order", "num0"),
        ("wos", "Weeks of cover", "num0"),
        ("aged_share", "Share of stock over 180 days", "pct"),
        ("over", "Overstocked?", None),
        ("excess", "Excess units above target cover", "num0"),
        ("excess_val", "Excess stock at cost ($)", "money0"),
        ("verdict", "Verdict", None),
        ("reason", "Why", None),
        ("action", "Inventory action", None),
    ]
    start = len(in_keys) + 1
    C = {k: get_column_letter(start + i) for i, (k, *_r) in enumerate(calc)}
    rng = lambda col: f"SKU_Results!${col}${first}:${col}${last}"

    # ---------------- Channel_View
    cv = wb.create_sheet("Channel_View")
    cv.freeze_panes = "C3"
    s_keys = [k for k, *_ in SALES_COLUMNS]
    SL = {k: get_column_letter(i) for i, k in enumerate(s_keys, start=1)}
    ccalc = [("unit_cost", "Landed cost per unit ($)", "money2"), ("cogs", "Landed cost of units sold ($)", "money0"),
             ("alloc", "Share of unattributed ads ($)", "money0"), ("cm", "Contribution ($)", "money0"),
             ("cm_pct", "Contribution margin %", "pct"), ("asp", "Avg selling price ($)", "money2")]
    cstart = len(s_keys) + 1
    CC = {k: get_column_letter(cstart + i) for i, (k, *_r) in enumerate(ccalc)}
    cv.cell(row=1, column=1, value="YOUR SALES INPUTS (last 12 months, one row per SKU per channel)")
    cv.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(s_keys))
    hdr(cv.cell(row=1, column=1))
    cv.cell(row=1, column=cstart, value="CALCULATED (live formulas)")
    cv.merge_cells(start_row=1, start_column=cstart, end_row=1, end_column=cstart + len(ccalc) - 1)
    hdr(cv.cell(row=1, column=cstart), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(SALES_COLUMNS, start=1):
        hdr(cv.cell(row=2, column=i, value=h))
        cv.column_dimensions[get_column_letter(i)].width = 14
    for i, (k, h, f) in enumerate(ccalc):
        hdr(cv.cell(row=2, column=cstart + i, value=h), CALC_HEADER_FILL)
        cv.column_dimensions[CC[k]].width = 14
    cv.row_dimensions[2].height = 58
    sku_list = {k["sku"] for k in skus}
    srows = sorted([s for s in sales_rows if s["sku"] in sku_list], key=lambda s: (s["sku"], s["channel"]))
    c_last = 2 + max(len(srows), 1)
    crng = lambda col: f"Channel_View!${col}$3:${col}${c_last}"
    for idx, s in enumerate(srows):
        n = 3 + idx
        for j, k in enumerate(s_keys, start=1):
            cell = cv.cell(row=n, column=j, value=s.get(k))
            cell.font = Font(name=FONT, size=10, color="0000FF")
            cell.border = BOX
            if k in ("revenue_12m", "fees_12m", "fulfill_12m", "ads_12m", "returns_12m"):
                cell.number_format = "$#,##0"
            elif k.startswith("units"):
                cell.number_format = "#,##0"
        x = lambda k: f"{SL[k]}{n}"
        N = lambda k: f"N({SL[k]}{n})"
        cc = lambda k: f"{CC[k]}{n}"
        f = {
            "unit_cost": f'=IFERROR(INDEX({rng(L["unit_cost"])},MATCH({x("sku")},{rng(L["sku"])},0)),0)',
            "cogs": f"={N('units_12m')}*{cc('unit_cost')}",
            "alloc": f"=IFERROR({A['unalloc_ads']}*{N('revenue_12m')}/SUM({crng(SL['revenue_12m'])}),0)",
            "cm": (f"={N('revenue_12m')}-{cc('cogs')}-{N('fees_12m')}-{N('fulfill_12m')}-{N('ads_12m')}"
                   f"-{cc('alloc')}-{N('returns_12m')}"),
            "cm_pct": f'=IFERROR({cc("cm")}/{x("revenue_12m")},"")',
            "asp": f'=IFERROR({x("revenue_12m")}/{x("units_12m")},"")',
        }
        for i, (k, h, fmt) in enumerate(ccalc):
            cell = cv.cell(row=n, column=cstart + i, value=f[k])
            cell.font = Font(name=FONT, size=10)
            cell.border = BOX
            cell.number_format = {"money0": "$#,##0;($#,##0)", "money2": "$#,##0.00", "pct": "0.0%"}[fmt]
    cv.conditional_formatting.add(f"{CC['cm']}3:{CC['cm_pct']}{c_last}",
                                  FormulaRule(formula=[f"${CC['cm']}3<0"], fill=PatternFill("solid", fgColor="F8CBAD")))
    cv.auto_filter.ref = f"A2:{CC['asp']}{c_last}"

    # ---------------- SKU_Results
    ws = wb.create_sheet("SKU_Results", 0)
    ws.freeze_panes = "C3"
    ws.cell(row=1, column=1, value="YOUR SKU INPUTS")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_keys))
    hdr(ws.cell(row=1, column=1))
    ws.cell(row=1, column=start, value="CALCULATED (live formulas: change Assumptions or Channel_View inputs and these update)")
    ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + len(calc) - 1)
    hdr(ws.cell(row=1, column=start), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(SKU_COLUMNS, start=1):
        hdr(ws.cell(row=2, column=i, value=h))
        ws.column_dimensions[get_column_letter(i)].width = 28 if k in ("name", "notes") else 13
    for i, (k, h, f) in enumerate(calc):
        hdr(ws.cell(row=2, column=start + i, value=h), CALC_HEADER_FILL)
        ws.column_dimensions[C[k]].width = {"reason": 50, "action": 50, "verdict": 12}.get(k, 14)
    ws.row_dimensions[2].height = 62

    def formulas(n):
        x = lambda k: f"{L[k]}{n}"
        N = lambda k: f"N({L[k]}{n})"
        c = lambda k: f"{C[k]}{n}"
        sumifs = lambda col: f"SUMIFS({crng(SL[col])},{crng(SL['sku'])},{x('sku')})"
        D = c("data_ok")
        guard = lambda s: f'=IF({D}=0,"",{s})'
        f = {}
        f["data_ok"] = f"=IF(AND({N('unit_cost')}>0,ISNUMBER({x('on_hand')})),1,0)"
        f["revenue"] = f"={sumifs('revenue_12m')}"
        f["units"] = f"={sumifs('units_12m')}"
        f["units_3m"] = f"={sumifs('units_3m')}"
        f["units_3m_ly"] = f"={sumifs('units_3m_ly')}"
        f["trend"] = f'=IF({c("units_3m_ly")}>0,{c("units_3m")}/{c("units_3m_ly")}-1,"")'
        f["age"] = f'=IF(ISNUMBER({x("launch_date")}),DATEDIF({x("launch_date")},{A["as_of"]},"m"),"")'
        f["gm"] = guard(f"{c('revenue')}-{c('units')}*{x('unit_cost')}")
        f["gm_pct"] = guard(f'IF({c("revenue")}>0,{c("gm")}/{c("revenue")},"")')
        f["cm"] = guard(f"SUMIFS({crng(CC['cm'])},{crng(SL['sku'])},{x('sku')})")
        f["cm_pct"] = guard(f'IF({c("revenue")}>0,{c("cm")}/{c("revenue")},"")')
        f["lose_ch"] = f'=COUNTIFS({crng(SL["sku"])},{x("sku")},{crng(CC["cm"])},"<0")'
        f["inv"] = guard(f"{N('on_hand')}*{x('unit_cost')}")
        f["carrying"] = guard(f"{c('inv')}*{A['carry_rate']}")
        f["complexity"] = guard(f"{A['complexity']}")
        f["net"] = guard(f"{c('cm')}-{c('carrying')}-{c('complexity')}")
        f["net_pct"] = guard(f'IF({c("revenue")}>0,{c("net")}/{c("revenue")},"")')
        netr = rng(C["net"])
        f["pclass"] = guard(f'IF(AND({c("net")}>0,SUMIF({netr},">0")>0),'
                            f'IF((SUMIF({netr},">"&{c("net")})+{c("net")})/SUMIF({netr},">0")<=0.8,"A",'
                            f'IF((SUMIF({netr},">"&{c("net")})+{c("net")})/SUMIF({netr},">0")<=0.95,"B","C")),"Loss")')
        f["gmroi"] = guard(f'IF({c("inv")}>0,{c("gm")}/{c("inv")},"")')
        f["weekly"] = f"={c('units_3m')}/13"
        f["position"] = f"={N('on_hand')}+{N('on_order')}"
        f["wos"] = f"=IF({c('weekly')}>0,{c('position')}/{c('weekly')},IF({c('position')}>0,999,0))"
        f["aged_share"] = f"=IF({N('on_hand')}>0,{N('aged_units')}/{N('on_hand')},0)"
        f["over"] = (f'=IF(AND({c("position")}>0,OR({c("wos")}>{A["overstock_eff"]},'
                     f'{c("aged_share")}>={A["aged_max"]})),"Yes","No")')
        f["excess"] = (f'=IF({c("over")}="Yes",IF({c("weekly")}>0,MAX(0,{c("position")}-{A["target_wos"]}*{c("weekly")}),'
                       f'{c("position")}),0)')
        f["excess_val"] = f"={c('excess')}*{N('unit_cost')}"

        AGE, REV, NET, CM, GM, CMP = c("age"), c("revenue"), c("net"), c("cm"), c("gm_pct"), c("cm_pct")
        TR = f"N({c('trend')})"
        PR = f'UPPER(TRIM({x("protect")}))="Y"'
        OV = f'{c("over")}="Yes"'
        dec, grow, saves = A["decline_trend"], A["growth_flag"], A["growth_saves"]
        young = f"AND(ISNUMBER({AGE}),{AGE}<{A['min_age_months']})"
        f["verdict"] = (
            f'=IF({D}=0,"Insufficient data",IF({young},"Too new",'
            f'IF({REV}<=0,IF({PR},"Fix","Cut"),'
            f'IF({NET}<0,IF({PR},"Fix",'
            f'IF({CM}<=0,IF(AND({saves}=1,{TR}>={grow}),"Fix",IF(AND({GM}>={A["fixable_gm"]},{TR}>{dec}),"Fix","Cut")),'
            f'IF({TR}<={dec},"Cut",IF({OV},"Fix",IF(AND({saves}=1,{TR}>={grow}),"Keep","Cut"))))),'
            f'IF({CMP}<{A["min_cm_eff"]},"Fix",IF(AND({CMP}>={A["push_cm_eff"]},{TR}>={A["push_trend"]}),"Push","Keep"))))))'
        )
        chnote = f'IF(AND({c("lose_ch")}>0,{REV}>0),". Loses money on "&{c("lose_ch")}&" channel(s)","")'
        f["reason"] = (
            f'=IF({D}=0,"Missing landed cost or on-hand units",IF({young},"Launched under "&{A["min_age_months"]}&" months ago: too early to judge",'
            f'IF({REV}<=0,IF({PR},"Protected, but no sales in 12 months","No sales in the last 12 months"),'
            f'IF({NET}<0,IF({PR},"Protected, but loses money after all costs: reprice, repack or recost",'
            f'IF({CM}<=0,IF(AND({saves}=1,{TR}>={grow}),"Loses money on every sale, but demand is growing: fix price or cost before deciding",'
            f'IF(AND({GM}>={A["fixable_gm"]},{TR}>{dec}),"Product margin is healthy; channel fees, fulfillment, ads or returns eat it",'
            f'IF({TR}<={dec},"Loses money on every sale and demand is falling","Loses money on every sale; product margin too thin to fix with fees or ads"))),'
            f'IF({TR}<={dec},"Demand falling, and it no longer covers its stock and overhead cost",'
            f'IF({OV},"Too much stock: carrying cost turns it negative. Sell down, then reorder to target",'
            f'IF(AND({saves}=1,{TR}>={grow}),"Small but growing: review again next quarter",'
            f'"Too small: covers its own costs but not the overhead of keeping it live"))))),'
            f'IF({CMP}<{A["min_cm_eff"]},"Makes money, but margin too thin to absorb a price, freight or ad change",'
            f'IF(AND({CMP}>={A["push_cm_eff"]},{TR}>={A["push_trend"]}),"Strong margin and demand holding or growing"'
            f'&IF({c("trend")}="","; no prior-year data, trend assumed flat",""),'
            f'IF({TR}<={dec},"Profitable, but demand is falling: reorder smaller","Profitable; no case to invest more or cut")))))))'
            f'&IF({D}=0,"",IF({young},"",{chnote}))'
        )
        V = c("verdict")
        oh, oo = N("on_hand"), N("on_order")
        f["action"] = (
            f'=IF({D}=0,"",IF({V}="Too new","Watch: build history",'
            f'IF({V}="Cut","Stop reorders"&IF({oh}>0,"; clear "&TEXT({oh},"#,##0")&" units on hand ("&TEXT({c("inv")},"$#,##0")&" at cost)","")'
            f'&IF({oo}>0,"; cancel "&TEXT({oo},"#,##0")&" on order","")&IF({c("position")}=0,"; delist",""),'
            f'IF({OV},IF({c("excess")}>0,"Overstocked: ~"&TEXT({c("excess")},"#,##0")&" units ("&TEXT({c("excess_val")},"$#,##0")'
            f'&") above "&TEXT({A["target_wos"]},"0")&" weeks of cover; pause reorders",'
            f'TEXT({c("aged_share")},"0%")&" of stock is over 180 days old; clear aged units"),'
            f'IF(AND(OR({V}="Push",{V}="Keep"),{c("wos")}<{A["min_wos"]}),"Low cover: "&TEXT({c("wos")},"0")'
            f'&" weeks incl. on order vs "&TEXT({A["min_wos"]},"0")&"-week need; reorder before pushing",'
            f'IF({V}="Fix","Hold reorders to minimum until fixed","No change"))))))'
        )
        return f

    fmt_map = {"money0": "$#,##0;($#,##0)", "pct": "0.0%", "num0": "#,##0", "num1": "#,##0.0",
               "x2": "0.00", None: "General"}
    for idx, i in enumerate(order):
        n = 3 + idx
        rec = skus[i]
        for j, k in enumerate(in_keys, start=1):
            val = rec.get(k)
            if k == "launch_date":
                val = _date(val)
            cell = ws.cell(row=n, column=j, value=val)
            cell.font = Font(name=FONT, size=10, color="0000FF")
            cell.border = BOX
            cell.number_format = {"unit_cost": "$#,##0.00", "on_hand": "#,##0", "aged_units": "#,##0",
                                  "on_order": "#,##0", "launch_date": "yyyy-mm-dd"}.get(k, "General")
        fs = formulas(n)
        for ci, (k, h, fmt) in enumerate(calc):
            cell = ws.cell(row=n, column=start + ci, value=fs[k])
            cell.font = Font(name=FONT, size=10, bold=(k == "verdict"))
            cell.border = BOX
            cell.number_format = fmt_map[fmt]
            if k in ("reason", "action"):
                cell.alignment = Alignment(wrap_text=True, vertical="center")
    vcol = C["verdict"]
    for v, color in VERDICT_FILL.items():
        ws.conditional_formatting.add(f"{vcol}3:{vcol}{last}",
                                      FormulaRule(formula=[f'{vcol}3="{v}"'], fill=PatternFill("solid", fgColor=color)))
    ws.conditional_formatting.add(f"{C['net']}3:{C['net']}{last}",
                                  FormulaRule(formula=[f"AND(ISNUMBER({C['net']}3),{C['net']}3<0)"],
                                              font=Font(color="C00000")))
    ws.auto_filter.ref = f"A2:{C['action']}{last}"

    # ---------------- Summary
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "What should I sell? Push / Keep / Fix / Cut"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = f"{brand}  ·  last 12 months of sales, stock as of {as_of:%b %d, %Y}"
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = "A screen to decide where to look harder, not an instruction to delist. Read the caveats on the Notes tab."
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    heads = ["Verdict", "SKUs", "Revenue, 12m ($)", "Share of revenue", "Contribution ($)",
             "Net profit after stock & overhead ($)", "Share of net profit", "Inventory at cost ($)",
             "Cash to free up ($)"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    R = lambda k: rng(C[k])
    tot = 6 + len(VERDICTS)
    for i, v in enumerate(VERDICTS, start=6):
        sm.cell(row=i, column=1, value=v).fill = PatternFill("solid", fgColor=VERDICT_FILL[v])
        sm.cell(row=i, column=2, value=f'=COUNTIF({R("verdict")},A{i})')
        sm.cell(row=i, column=3, value=f'=SUMIF({R("verdict")},A{i},{R("revenue")})')
        sm.cell(row=i, column=4, value=f"=IFERROR(C{i}/$C${tot},0)")
        sm.cell(row=i, column=5, value=f'=SUMIF({R("verdict")},A{i},{R("cm")})')
        sm.cell(row=i, column=6, value=f'=SUMIF({R("verdict")},A{i},{R("net")})')
        sm.cell(row=i, column=7, value=f"=IFERROR(F{i}/$F${tot},0)")
        sm.cell(row=i, column=8, value=f'=SUMIF({R("verdict")},A{i},{R("inv")})')
        if v == "Cut":
            sm.cell(row=i, column=9, value=f"=H{i}")
        else:
            sm.cell(row=i, column=9, value=f'=SUMIF({R("verdict")},A{i},{R("excess_val")})')
    sm.cell(row=tot, column=1, value="Total")
    for col in range(2, 10):
        Lc = get_column_letter(col)
        sm.cell(row=tot, column=col, value=f"=SUM({Lc}6:{Lc}{tot - 1})")
    for rr in range(6, tot + 1):
        for col in range(1, 10):
            cell = sm.cell(row=rr, column=col)
            cell.font = Font(name=FONT, size=10, bold=(rr == tot or col == 1))
            cell.border = BOX
            cell.number_format = {2: "#,##0", 4: "0.0%", 7: "0.0%"}.get(col, "$#,##0;($#,##0)") if col > 1 else "General"
    sm.row_dimensions[5].height = 46

    g0 = tot + 2
    sm.cell(row=g0, column=1, value="How to read this").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    guide = [
        "Push: strong contribution margin and demand holding or growing. Extra ad spend, placement or range extensions go here first.",
        "Keep: profitable after every cost. Run it as is; reorder smaller where demand is falling.",
        "Fix: worth keeping only if something changes (price, pack, channel, ad spend, stock level). The Why column names the leak.",
        "Cut: loses money after stock and overhead cost with no fix in sight, or has stopped selling. Stop reorders and sell through.",
        "Too new: launched too recently to judge. Insufficient data: landed cost or on-hand units missing.",
        "Net profit = contribution after channel fees, fulfillment, ads and returns, minus the yearly cost of the stock on hand, minus SKU overhead.",
        "Cash to free up = stock at cost for Cut SKUs, plus the excess above target cover on everything else.",
        "Profit class A = the SKUs that together make 80% of net profit. The curve below shows how concentrated profit is.",
    ]
    for i, t in enumerate(guide, start=g0 + 1):
        sm.cell(row=i, column=1, value="•  " + t).font = Font(name=FONT, size=10)

    # static profit curve (sorted as run)
    pc0 = g0 + len(guide) + 2
    sm.cell(row=pc0, column=1, value="Where the profit comes from (as run; does not update)").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    for j, h in enumerate(["Rank", "SKU", "Net profit ($)", "Cumulative net profit ($)", "Cumulative % of total"], start=1):
        hdr(sm.cell(row=pc0 + 1, column=j, value=h))
    ranked = sorted([x for x in results if "net" in x], key=lambda x: -x["net"])
    total_net = sum(x["net"] for x in ranked) or 1.0
    cum = 0.0
    for i, x in enumerate(ranked, start=1):
        cum += x["net"]
        rr = pc0 + 1 + i
        for col, val, fmt in ((1, i, "0"), (2, x["sku"], "General"), (3, x["net"], "$#,##0;($#,##0)"),
                              (4, cum, "$#,##0;($#,##0)"), (5, cum / total_net, "0%")):
            c = sm.cell(row=rr, column=col, value=val)
            c.font = Font(name=FONT, size=9)
            c.number_format = fmt
            c.border = BOX
    if ranked:
        ch = LineChart()
        ch.title = "Cumulative net profit by SKU, best to worst"
        ch.y_axis.title = "Cumulative net profit ($)"
        ch.x_axis.title = "SKU rank"
        ch.height, ch.width = 8, 16
        ch.add_data(Reference(sm, min_col=4, min_row=pc0 + 1, max_row=pc0 + 1 + len(ranked)), titles_from_data=True)
        ch.set_categories(Reference(sm, min_col=1, min_row=pc0 + 2, max_row=pc0 + 1 + len(ranked)))
        ch.legend = None
        sm.add_chart(ch, f"G{pc0 + 1}")
    sm.column_dimensions["A"].width = 18
    for col in "BCDEFGHI":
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
        if key == "cost_of_capital":
            c.number_format = "0.0%"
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

    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# --------------------------------------------------------------------------- shared text
HOW_BUILT = [
    "Contribution = net revenue - landed cost of units sold - channel fees - fulfillment & shipping - advertising (attributed + a revenue share of unattributed) - returns. Worked out per channel, then added up per SKU.",
    "Product margin = (net revenue - landed cost of units sold) / net revenue. It shows whether the product itself is healthy before channel costs.",
    "Net profit = contribution - carrying cost of the stock on hand (stock at cost x carrying rate) - a fixed overhead per live SKU.",
    "Trend = units in the last 3 months vs the same 3 months a year earlier, so seasonality cancels out. No prior-year data = trend treated as flat.",
    "Weeks of cover = (on hand + on order) / current weekly rate (last 3 months / 13).",
    "Verdict rules are applied in order and listed in full in the methodology. The Why column says which rule decided each SKU.",
]
CAVEATS = [
    "This is a screen to decide where to look harder, not an instruction to delist. Talk to sales and customer service before cutting anything with a story behind it.",
    "Halo effects are not modelled. A SKU that loses money may bring in customers who buy other things (entry products, bundles, retailer range commitments). Mark those Protect = Y.",
    "Cutting a SKU removes its overhead only if the team actually stops spending time on it. Fixed costs like rent and salaries do not fall by themselves.",
    "Ad attribution is imperfect. If ad spend is spread by revenue share, a SKU that never gets advertised looks worse than it is, and vice versa.",
    "Twelve months may include stockouts, launches or one-off wholesale orders. A SKU that was out of stock for months will look weaker than its real demand.",
    "Carrying cost is charged on today's stock. A SKU that is temporarily overstocked can look worse than it will in steady state; the Fix verdict separates that case.",
    "Price, cost and fee changes in the last 12 months are averaged. If you changed price recently, the screen reflects the old economics for part of the year.",
    "Not included: one-time costs to discontinue (markdowns, liquidation loss, retailer returns), MOQ effects on the remaining range, and tax.",
]
CANT_ANSWER = [
    "Which SKUs bring in new customers who then buy other products (basket and cohort analysis)?",
    "What happens to the remaining range if a cut SKU's buyers switch rather than leave?",
    "What price, pack size or channel change would turn each Fix SKU positive, and by how much?",
    "Where should freed-up cash and ad budget go: deeper into Push SKUs, or new products?",
    "What does a clean sell-through plan for Cut SKUs look like (markdown cadence, outlet channel, liquidator)?",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("Is cutting reversible?", [
        "Mostly, but not cheaply. Relaunching a dropped SKU means a new minimum order, rebuilding listings, reviews and search rank, and possibly losing a retailer slot.",
        "Practical approach: stop reorders first, sell through, then delist. That keeps the option open until the stock is gone.",
    ]),
    ("Questions this screen cannot answer", CANT_ANSWER),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, skus, results, a, profile, params, brand, as_of, total_rev):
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
    doc.styles["Heading 2"].font.size = Pt(11.5)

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
            for i, w in enumerate(widths):
                t.columns[i].width = Inches(w)
            for row in t.rows:
                for i, w in enumerate(widths):
                    row.cells[i].width = Inches(w)
        doc.add_paragraph()
        return t

    def bullets(items):
        for t in items:
            doc.add_paragraph(t, style="List Bullet")

    name = {k["sku"]: (k.get("name") or "") for k in skus}
    lab = lambda x: f"{x['sku']}\n{name[x['sku']][:32]}"
    g = {v: [x for x in results if x["verdict"] == v] for v in VERDICTS}
    rev = lambda xs: sum(x.get("revenue", 0) for x in xs)
    net = lambda xs: sum(x.get("net", 0) for x in xs)
    tr = total_rev or 1.0
    judged = [x for x in results if "net" in x]
    tot_net = net(judged)
    pmap = {k: v for k, _, v, _, _ in params}

    t = doc.add_paragraph()
    run = t.add_run("What should I sell? Push / Keep / Fix / Cut")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  last 12 months of sales, stock as of {as_of:%B %d, %Y}")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    n = len(results)
    lines = [f"Of {n} SKUs, {len(g['Push'])} are worth pushing ({rev(g['Push']) / tr:.0%} of revenue), "
             f"{len(g['Keep'])} keep as they are, {len(g['Fix'])} need fixing and {len(g['Cut'])} look like cuts "
             f"({rev(g['Cut']) / tr:.0%} of revenue)"
             + (f"; {len(g['Too new'])} are too new to judge" if g["Too new"] else "")
             + (f"; {len(g['Insufficient data'])} had missing data" if g["Insufficient data"] else "") + "."]
    ranked = sorted(judged, key=lambda x: -x["net"])
    pos = sum(x["net"] for x in ranked if x["net"] > 0)
    if pos > 0:
        cum, k80 = 0.0, 0
        for x in ranked:
            if x["net"] <= 0:
                break
            cum += x["net"]
            k80 += 1
            if cum >= 0.8 * pos:
                break
        losers = [x for x in ranked if x["net"] < 0]
        lines.append(f"Profit is concentrated: {k80} SKU(s) ({k80 / max(len(judged), 1):.0%} of the range) make 80% of the profit. "
                     + (f"{len(losers)} SKU(s) lose a combined {money(-sum(x['net'] for x in losers))} a year after stock "
                        f"and overhead cost, so the range as a whole earns {money(tot_net)} instead of {money(pos)}."
                        if losers else "No SKU loses money after stock and overhead cost."))
    cut_inv = sum(x.get("inv", 0) for x in g["Cut"])
    excess = sum(x.get("excess_val", 0) for v in ("Push", "Keep", "Fix") for x in g[v])
    if cut_inv + excess > 0:
        lines.append(f"About {money(cut_inv + excess)} of stock at cost could be turned back into cash: "
                     f"{money(cut_inv)} in Cut SKUs and {money(excess)} of excess above {a['target_wos']:.0f} weeks of cover "
                     f"on SKUs you keep.")
    low = [x for x in g["Push"] if x.get("action", "").startswith("Low cover")]
    if low:
        lines.append(f"{len(low)} Push SKU(s) are short of stock: reorder before spending more to grow them "
                     f"({', '.join(x['sku'] for x in low)}).")
    for l in lines:
        doc.add_paragraph(l)

    # 2 Results by group
    doc.add_heading("2. Results by group", level=1)
    rows = []
    for v in VERDICTS:
        xs = g[v]
        if not xs:
            continue
        r_rev = rev(xs)
        cm_p = (sum(x.get("cm", 0) for x in xs) / r_rev) if r_rev else None
        rows.append([v, len(xs), money(r_rev), f"{r_rev / tr:.0%}", pct(cm_p), money(net(xs)),
                     money(sum(x.get("inv", 0) for x in xs))])
    table(["Verdict", "SKUs", "Revenue, 12m", "Share", "Contribution %", "Net profit", "Stock at cost"], rows,
          [1.1, 0.6, 1.1, 0.7, 1.1, 1.1, 1.1])

    # 3 Push
    doc.add_heading("3. Push: where extra spend should go first", level=1)
    if g["Push"]:
        table(["SKU", "Revenue", "Contribution %", "Trend", "Weeks of cover", "Inventory action"],
              [[lab(x), money(x["revenue"]), pct(x["cm_pct"]), pct(x["trend"], 0) if x["trend"] is not None else "n/a",
                f"{x['wos']:.0f}" if x["wos"] < 999 else "no sales", x["action"]] for x in g["Push"]],
              [1.7, 0.9, 0.9, 0.6, 0.7, 2.4])
    else:
        doc.add_paragraph("None on these thresholds.")

    # 4 Fix
    doc.add_heading("4. Fix: keep only if something changes", level=1)
    if g["Fix"]:
        table(["SKU", "Revenue", "Product margin", "Contribution %", "Net profit", "What's wrong"],
              [[lab(x), money(x.get("revenue", 0)), pct(x.get("gm_pct")), pct(x.get("cm_pct")), money(x.get("net", 0)),
                x["reason"] + (f" ({', '.join(x['lose_ch_names'])})" if x["lose_ch_names"] else "")] for x in g["Fix"]],
              [1.6, 0.8, 0.8, 0.9, 0.8, 2.3])
    else:
        doc.add_paragraph("None.")

    # 5 Cut
    doc.add_heading("5. Cut: stop reordering and sell through", level=1)
    if g["Cut"]:
        table(["SKU", "Revenue", "Net profit", "Trend", "Why", "Stock to clear"],
              [[lab(x), money(x.get("revenue", 0)), money(x.get("net", 0)),
                pct(x["trend"], 0) if x.get("trend") is not None else "n/a", x["reason"], money(x.get("inv", 0))]
               for x in g["Cut"]],
              [1.6, 0.8, 0.8, 0.6, 2.4, 0.9])
    else:
        doc.add_paragraph("None on these thresholds.")

    # 6 Keep (short)
    doc.add_heading("6. Keep, and stock to watch", level=1)
    if g["Keep"]:
        doc.add_paragraph("Keep: " + ", ".join(f"{x['sku']} ({name[x['sku']][:28]})" for x in g["Keep"]) + ".")
    watch = [x for x in results if x["verdict"] in ("Keep", "Fix") and x.get("over") == "Yes"]
    if watch:
        table(["SKU", "Verdict", "Weeks of cover", "Aged > 180d", "Inventory action"],
              [[lab(x), x["verdict"], f"{x['wos']:.0f}" if x["wos"] < 999 else "no sales", pct(x["aged_share"], 0),
                x["action"]] for x in watch], [1.7, 0.7, 0.8, 0.8, 3.2])
    if g["Too new"]:
        doc.add_paragraph("Too new to judge: " + ", ".join(x["sku"] for x in g["Too new"]) + ".")

    # 7 Profile
    doc.add_heading("7. How your answers shaped the screen", level=1)
    goal = profile.get("goal", "Profit")
    items = [
        f"Top goal '{goal}'. Push needs a contribution margin of at least {pmap['push_cm_eff']:.0%}; below "
        f"{pmap['min_cm_eff']:.0%} a profitable SKU is rated Fix.",
        f"Stock costs {pmap['carry_rate']:.0%} of its value a year to hold (cost of money plus storage, insurance, shrink "
        f"and obsolescence). Each live SKU carries {money(pmap['complexity'])} a year of overhead.",
        f"Lead time plus buffer is {pmap['min_wos']:.0f} weeks: Push and Keep SKUs with less cover get a reorder warning. "
        f"Above {pmap['overstock_eff']:.0f} weeks of cover counts as overstocked.",
        f"Cut stance '{profile.get('cut_stance', 'Balanced')}': loss-makers with product margin of {pmap['fixable_gm']:.0%} or "
        f"more are rated Fix (the leak is in fees, ads or returns)"
        + ("; growing loss-makers are given time." if pmap["growth_saves"] == 1 else "; growing loss-makers are not spared."),
        f"{sum(1 for x in results if x.get('protect'))} SKU(s) marked Protect were never cut.",
    ]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    # 8 Assumptions & caveats
    doc.add_heading("8. How the numbers are built", level=1)
    bullets(HOW_BUILT[:5] + ([f"{money(a['unalloc_ads'])} of unattributed ad spend was spread across SKUs by revenue share."]
                             if a["unalloc_ads"] else []))
    doc.add_heading("9. Caveats", level=1)
    bullets(CAVEATS)
    doc.add_heading("10. Questions this screen cannot answer", level=1)
    bullets(CANT_ANSWER)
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

    sales, skus, assumptions, profile, missing_cols = read_input(args.input)
    warnings = data_checks(sales, skus, missing_cols)
    if args.check_only:
        print(json.dumps({"skus": len(skus), "sales_rows": len(sales),
                          "channels": sorted({s["channel"] for s in sales}), "warnings": warnings}, indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not skus:
        print(json.dumps({"error": "No SKU rows found on SKU_Inventory (rows starting with EXAMPLE are skipped)."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()

    results, ch_rows, total_rev = compute(sales, skus, assumptions, p, as_of)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "What_to_sell_results.xlsx")
    memo = os.path.join(args.out_dir, "What_to_sell_memo.docx")
    write_workbook(xlsx, sales, skus, results, assumptions, profile, params, args.brand, as_of)
    write_memo(memo, skus, results, assumptions, profile, params, args.brand, as_of, total_rev)

    r4 = lambda v: round(v, 4) if isinstance(v, float) else v
    summary = {"workbook": xlsx, "memo": memo, "skus": len(skus), "total_revenue_12m": round(total_rev, 2),
               "warnings": warnings, "defaulted_answers": profile["_defaulted"],
               "parameters": {k: r4(v) for k, v in p.items()}, "by_verdict": {}}
    for v in VERDICTS:
        xs = [x for x in results if x["verdict"] == v]
        summary["by_verdict"][v] = {
            "count": len(xs),
            "revenue_12m": round(sum(x.get("revenue", 0) for x in xs), 2),
            "net_profit": round(sum(x.get("net", 0) for x in xs), 2),
            "skus": [{"sku": x["sku"], "revenue": round(x.get("revenue", 0)), "cm_pct": r4(x.get("cm_pct")),
                      "net": round(x.get("net", 0)), "trend": r4(x.get("trend")), "class": x.get("pclass"),
                      "losing_channels": x["lose_ch_names"], "reason": x["reason"], "action": x["action"]} for x in xs],
        }
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
