"""Amazon 1P vs FBA ASIN screen.

Reads the filled input template, applies the seller's profile answers, and writes:
  1. <out_dir>/1P_vs_FBA_results.xlsx  live, formula-driven workbook
  2. <out_dir>/1P_vs_FBA_memo.docx     short memo with the bottom line, caveats and assumptions
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"]

profile.json (optional) overrides answers on the Seller_Profile tab, e.g.
    {"goal": "Profit per unit", "price_control": "Important", "cost_of_capital": 0.1, ...}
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

from schema import (ASIN_COLUMNS, PROFILE_QUESTIONS, REQUIRED_KEYS, TEMPLATE_ASSUMPTIONS,
                    derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0.00", "num": "#,##0", "x": "0.00\"x\""}
VERDICT_ORDER = {"1P candidate": 0, "Borderline": 1, "Stay FBA": 2, "Insufficient data": 3}
VERDICT_FILL = {"1P candidate": "C6EFCE", "Borderline": "FFEB9C", "Stay FBA": "DDEBF7", "Insufficient data": "EDEDED"}


# --------------------------------------------------------------------------- reading
def _num(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def read_input(path):
    wb = load_workbook(path, data_only=True)

    # ASIN rows, matched by header text (tolerant of the trailing ' *')
    ws = wb["ASIN_Data"]
    header_to_key = {h: k for k, h, *_ in ASIN_COLUMNS}
    col_map = {}
    for c in ws[1]:
        if c.value is None:
            continue
        h = str(c.value).replace(" *", "").strip()
        if h in header_to_key:
            col_map[c.column] = header_to_key[h]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=False):
        rec = {}
        for c in r:
            if c.column in col_map:
                rec[col_map[c.column]] = c.value
        asin = str(rec.get("asin") or "").strip()
        if not asin or asin.upper().startswith("EXAMPLE"):
            continue
        rec["asin"] = asin
        rows.append(rec)

    # Assumptions by key (column D), value in column B
    assumptions = {k: d for k, _, d, _, _ in TEMPLATE_ASSUMPTIONS}
    if "Assumptions" in wb.sheetnames:
        ws = wb["Assumptions"]
        for r in ws.iter_rows(min_row=5, values_only=True):
            if len(r) >= 4 and r[3] in assumptions and r[1] is not None:
                assumptions[r[3]] = float(r[1])

    # Profile answers by key (column E), answer in column C
    profile = {}
    if "Seller_Profile" in wb.sheetnames:
        ws = wb["Seller_Profile"]
        for r in ws.iter_rows(min_row=5, values_only=True):
            if len(r) >= 5 and r[4] and r[2] not in (None, ""):
                profile[r[4]] = r[2]
    return rows, assumptions, profile


# --------------------------------------------------------------------------- model (python mirror)
def compute(rec, a, p):
    """Python mirror of the Excel formulas. Returns dict of calculated fields."""
    g = lambda k: _num(rec.get(k))
    units, sales = g("units"), g("sales")
    data_ok = all(g(k) > 0 for k in ("units", "sales", "cogs", "fba_fee", "length", "width", "height"))
    out = {"data_ok": data_ok}
    if not data_ok:
        out.update(verdict="Insufficient data", reason="Missing required inputs")
        return out
    asp = sales / units
    ref = g("referral_pct") if g("referral_pct") > 0 else a["referral_pct"]
    per = lambda k: g(k) / units
    fees_pu = asp * ref + g("fba_fee") + per("storage_90") + per("placement_90") + per("awd_90") + per("other_90")
    fba_net = asp - fees_pu - per("freight_90") - per("ads_90") - per("returns_90") - g("cogs")
    allow = a["coop_pct"] + a["damage_pct"] + a["other_allow_pct"]
    cb = p["chargeback_pct"]
    terms = p["coc"] * a["payment_days"] / 365.0
    offered = g("offered_cost")
    cp = offered if offered > 0 else asp * (1 - a["front_margin"])
    other_costs_1p = per("freight_90") * a["freight_mult_1p"] + per("ads_90") * a["ad_ratio_1p"] + g("cogs") * (1 + a["whs_pct_1p"])
    onep_net = cp * (1 - allow - cb) - cp * terms - other_costs_1p
    amz_fc = a["amazon_fc_mult"] * (g("fba_fee") + per("storage_90") + per("placement_90"))
    amz_profit = (asp - cp * (1 - allow) - amz_fc) / asp
    cuft = g("length") * g("width") * g("height") / 1728.0
    vd = asp / cuft
    crap = "High" if amz_profit < a["amazon_min_profit"] else (
        "Medium" if (amz_profit < a["amazon_min_profit"] + 0.05 or vd < a["value_density_min"]) else "Low")
    oc = g("other_channel_price")
    conflict = "Yes" if (oc > 0 and oc < asp * (1 - a["channel_tolerance"])) else "No"
    trend = (units / g("units_prior") - 1) if g("units_prior") > 0 else None
    be_cost = (fba_net + other_costs_1p) / (1 - allow - cb - terms)
    be_front = 1 - be_cost / asp
    amz_at_be = (asp - be_cost * (1 - allow) - amz_fc) / asp
    deal_zone = "Yes" if amz_at_be >= a["amazon_min_profit"] else "No"
    fba_m, onep_m = fba_net / asp, onep_net / asp
    delta = onep_m - fba_m
    impact90 = onep_net * units * (1 + p["uplift"]) - fba_net * units
    h = p["hurdle"]
    if crap == "High":
        v, why = "Stay FBA", "Amazon would likely lose money selling it (CRaP risk)"
    elif units < a["min_units_90"]:
        v, why = "Stay FBA", "Too few units for steady 1P orders"
    elif conflict == "Yes" and p["channel_block"] == 1:
        v, why = "Stay FBA", "Cheaper elsewhere: Amazon would match that price"
    elif delta >= h:
        if crap == "Medium":
            v, why = "Borderline", "1P wins on paper, but Amazon's own profit is thin"
        elif conflict == "Yes":
            v, why = "Borderline", "1P wins, but watch price matching to other channels"
        elif p["cash_cap"] == 1:
            v, why = "Borderline", "1P wins, but vendor payment terms strain cash"
        else:
            v, why = "1P candidate", "1P beats FBA by more than your hurdle"
    elif delta >= 0:
        v, why = "Borderline", "1P slightly better, but not by your hurdle"
    else:
        v, why = "Stay FBA", "FBA keeps more per unit"
    if fba_m < 0:
        why += ". Note: FBA is also losing money here; fix pack size, fees or ads first"
    out.update(asp=asp, ref=ref, fees_pu=fees_pu, fba_net=fba_net, fba_m=fba_m, cp=cp,
               cp_src="Offered" if offered > 0 else "Estimated", onep_net=onep_net, onep_m=onep_m,
               delta=delta, amz_profit=amz_profit, cuft=cuft, vd=vd, crap=crap, conflict=conflict,
               trend=trend, be_cost=be_cost, be_front=be_front, deal_zone=deal_zone,
               impact90=impact90, impact_annual=impact90 * 4, verdict=v, reason=why)
    return out


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def write_workbook(path, rows, results, a, profile, params, brand):
    wb = Workbook()

    # ---------------- Assumptions (built first so we know cell addresses)
    wa = wb.active
    wa.title = "Assumptions"
    wa.sheet_view.showGridLines = False
    wa["A1"] = "Assumptions driving every formula (edit the blue values and the whole workbook updates)"
    wa["A1"].font = Font(name=FONT, bold=True, size=13, color="1F3A5F")
    for j, h in enumerate(["Assumption", "Value", "Source / note", "Key"], start=1):
        hdr(wa.cell(row=3, column=j, value=h))
    ref = {}
    r = 4
    wa.cell(row=r, column=1, value="A. Expected 1P terms and thresholds (from the Assumptions tab of your input file)").font = Font(name=FONT, bold=True, size=10)
    r += 1
    for key, label, default, fmt, why in TEMPLATE_ASSUMPTIONS:
        val = a[key]
        changed = abs(float(val) - float(default)) > 1e-9
        wa.cell(row=r, column=1, value=label).font = Font(name=FONT, size=10)
        c = wa.cell(row=r, column=2, value=val)
        c.font = Font(name=FONT, size=10, color="0000FF")
        c.number_format = FMT[fmt]
        note = ("Changed by you (default " + (f"{default:.1%}" if fmt == "pct" else str(default)) + "). " if changed else "Default. ") + why
        n = wa.cell(row=r, column=3, value=note)
        n.font = Font(name=FONT, size=9, color="595959")
        n.alignment = Alignment(wrap_text=True, vertical="center")
        wa.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        ref[key] = f"Assumptions!$B${r}"
        r += 1
    r += 1
    wa.cell(row=r, column=1, value="B. Set from your Seller_Profile answers").font = Font(name=FONT, bold=True, size=10)
    r += 1
    for key, label, val, fmt, note in params:
        wa.cell(row=r, column=1, value=label).font = Font(name=FONT, size=10)
        c = wa.cell(row=r, column=2, value=val)
        c.font = Font(name=FONT, size=10, color="0000FF")
        c.number_format = FMT[fmt]
        n = wa.cell(row=r, column=3, value=note)
        n.font = Font(name=FONT, size=9, color="595959")
        n.alignment = Alignment(wrap_text=True, vertical="center")
        wa.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        ref[key] = f"Assumptions!$B${r}"
        r += 1
    for rr in range(5, r):
        wa.row_dimensions[rr].height = 26
    wa.column_dimensions["A"].width = 62
    wa.column_dimensions["B"].width = 12
    wa.column_dimensions["C"].width = 90
    wa.column_dimensions["D"].width = 18

    # ---------------- ASIN_Results
    ws = wb.create_sheet("ASIN_Results", 0)
    ws.freeze_panes = "D3"
    in_keys = [k for k, *_ in ASIN_COLUMNS]
    L = {k: get_column_letter(i) for i, k in enumerate(in_keys, start=1)}

    calc = [
        # key, header, fmt, formula builder(row) -> string
        ("data_ok", "Data complete? (1=yes)", "num"),
        ("asp", "Avg selling price ($)", "money"),
        ("fees_pu", "Amazon fees per unit, FBA ($)", "money"),
        ("fba_net", "FBA profit per unit ($)", "money"),
        ("fba_m", "FBA margin (% of price)", "pct"),
        ("cp", "1P cost price ($)", "money"),
        ("cp_src", "Cost price source", None),
        ("onep_net", "1P profit per unit ($)", "money"),
        ("onep_m", "1P margin (% of price)", "pct"),
        ("delta", "1P minus FBA (margin pts)", "pct"),
        ("amz_profit", "Amazon's own profit in 1P (% of price)", "pct"),
        ("cuft", "Box size (cu ft)", "x2"),
        ("vd", "Value density ($ per cu ft)", "money"),
        ("crap", "CRaP risk", None),
        ("conflict", "Channel price conflict", None),
        ("trend", "Units vs prior 90 days", "pct"),
        ("be_cost", "Lowest 1P cost price that matches FBA ($)", "money"),
        ("be_front", "Max Amazon margin where 1P still matches FBA", "pct"),
        ("deal_zone", "Win-win price exists?", None),
        ("impact90", "Profit change if moved to 1P, 90 days ($)", "money0"),
        ("impact_annual", "Profit change if moved to 1P, annualised ($)", "money0"),
        ("verdict", "Verdict", None),
        ("reason", "Why", None),
    ]
    start = len(in_keys) + 1
    C = {k: get_column_letter(start + i) for i, (k, *_r) in enumerate(calc)}

    # group header row
    ws.cell(row=1, column=1, value="YOUR INPUTS (last 90 days)")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_keys))
    hdr(ws.cell(row=1, column=1))
    ws.cell(row=1, column=start, value="CALCULATED (live formulas: change Assumptions and these update)")
    ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + len(calc) - 1)
    hdr(ws.cell(row=1, column=start), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(ASIN_COLUMNS, start=1):
        hdr(ws.cell(row=2, column=i, value=h))
        ws.column_dimensions[get_column_letter(i)].width = 28 if k in ("name", "notes") else 13
    for i, (k, h, f) in enumerate(calc):
        hdr(ws.cell(row=2, column=start + i, value=h), CALC_HEADER_FILL)
        ws.column_dimensions[C[k]].width = 44 if k == "reason" else (15 if k != "verdict" else 16)
    ws.row_dimensions[2].height = 58

    A = ref  # assumption refs

    def formulas(n):
        x = lambda k: f"{L[k]}{n}"
        N = lambda k: f"N({L[k]}{n})"
        c = lambda k: f"{C[k]}{n}"
        per = lambda k: f"{N(k)}/{x('units')}"
        allow = f"({A['coop_pct']}+{A['damage_pct']}+{A['other_allow_pct']})"
        terms = f"({A['coc']}*{A['payment_days']}/365)"
        other1p = (f"({per('freight_90')}*{A['freight_mult_1p']}+{per('ads_90')}*{A['ad_ratio_1p']}"
                   f"+{x('cogs')}*(1+{A['whs_pct_1p']}))")
        amz_fc = f"{A['amazon_fc_mult']}*({x('fba_fee')}+{per('storage_90')}+{per('placement_90')})"
        ref_eff = f"IF({N('referral_pct')}>0,{x('referral_pct')},{A['referral_pct']})"
        E = lambda s: f'=IFERROR({s},"")'
        f = {}
        f["data_ok"] = (f"=IF(AND({N('units')}>0,{N('sales')}>0,{N('cogs')}>0,{N('fba_fee')}>0,"
                        f"{N('length')}>0,{N('width')}>0,{N('height')}>0),1,0)")
        f["asp"] = E(f"{x('sales')}/{x('units')}")
        f["fees_pu"] = E(f"{c('asp')}*{ref_eff}+{x('fba_fee')}+{per('storage_90')}+{per('placement_90')}"
                         f"+{per('awd_90')}+{per('other_90')}")
        f["fba_net"] = E(f"{c('asp')}-{c('fees_pu')}-{per('freight_90')}-{per('ads_90')}-{per('returns_90')}-{x('cogs')}")
        f["fba_m"] = E(f"{c('fba_net')}/{c('asp')}")
        f["cp"] = E(f"IF({N('offered_cost')}>0,{x('offered_cost')},{c('asp')}*(1-{A['front_margin']}))")
        f["cp_src"] = f'=IF({N("offered_cost")}>0,"Offered","Estimated")'
        f["onep_net"] = E(f"{c('cp')}*(1-{allow}-{A['chargeback_pct']})-{c('cp')}*{terms}-{other1p}")
        f["onep_m"] = E(f"{c('onep_net')}/{c('asp')}")
        f["delta"] = E(f"{c('onep_m')}-{c('fba_m')}")
        f["amz_profit"] = E(f"({c('asp')}-{c('cp')}*(1-{allow})-{amz_fc})/{c('asp')}")
        f["cuft"] = E(f"{x('length')}*{x('width')}*{x('height')}/1728")
        f["vd"] = E(f"{c('asp')}/{c('cuft')}")
        f["crap"] = E(f'IF({c("amz_profit")}<{A["amazon_min_profit"]},"High",IF(OR({c("amz_profit")}<{A["amazon_min_profit"]}+0.05,'
                      f'{c("vd")}<{A["value_density_min"]}),"Medium","Low"))')
        f["conflict"] = f'=IFERROR(IF(AND({N("other_channel_price")}>0,{N("other_channel_price")}<{c("asp")}*(1-{A["channel_tolerance"]})),"Yes","No"),"")'
        f["trend"] = f'=IFERROR(IF({N("units_prior")}>0,{x("units")}/{x("units_prior")}-1,""),"")'
        f["be_cost"] = E(f"({c('fba_net')}+{other1p})/(1-{allow}-{A['chargeback_pct']}-{terms})")
        f["be_front"] = E(f"1-{c('be_cost')}/{c('asp')}")
        f["deal_zone"] = E(f'IF(({c("asp")}-{c("be_cost")}*(1-{allow})-{amz_fc})/{c("asp")}>={A["amazon_min_profit"]},"Yes","No")')
        f["impact90"] = E(f"{c('onep_net')}*{x('units')}*(1+{A['uplift']})-{c('fba_net')}*{x('units')}")
        f["impact_annual"] = E(f"{c('impact90')}*4")
        d, h, cr, cf = c("delta"), A["hurdle"], c("crap"), c("conflict")
        f["verdict"] = (f'=IF({c("data_ok")}=0,"Insufficient data",IF({cr}="High","Stay FBA",'
                        f'IF({x("units")}<{A["min_units_90"]},"Stay FBA",'
                        f'IF(AND({cf}="Yes",{A["channel_block"]}=1),"Stay FBA",'
                        f'IF({d}>={h},IF(OR({cr}="Medium",{cf}="Yes",{A["cash_cap"]}=1),"Borderline","1P candidate"),'
                        f'IF({d}>=0,"Borderline","Stay FBA"))))))')
        f["reason"] = (f'=IF({c("data_ok")}=0,"Missing required inputs",'
                       f'IF({cr}="High","Amazon would likely lose money selling it (CRaP risk)",'
                       f'IF({x("units")}<{A["min_units_90"]},"Too few units for steady 1P orders",'
                       f'IF(AND({cf}="Yes",{A["channel_block"]}=1),"Cheaper elsewhere: Amazon would match that price",'
                       f'IF({d}>={h},IF({cr}="Medium","1P wins on paper, but Amazon\'s own profit is thin",'
                       f'IF({cf}="Yes","1P wins, but watch price matching to other channels",'
                       f'IF({A["cash_cap"]}=1,"1P wins, but vendor payment terms strain cash","1P beats FBA by more than your hurdle"))),'
                       f'IF({d}>=0,"1P slightly better, but not by your hurdle","FBA keeps more per unit"))))))'
                       f'&IFERROR(IF({c("fba_m")}<0,". Note: FBA is also losing money here; fix pack size, fees or ads first",""),"")')
        return f

    order = sorted(range(len(rows)), key=lambda i: (VERDICT_ORDER[results[i]["verdict"]],
                                                     -(results[i].get("impact_annual") or 0)))
    num_fmt_in = {"pack": "#,##0", "units": "#,##0", "units_prior": "#,##0", "referral_pct": "0.0%",
                  "length": "0.0", "width": "0.0", "height": "0.0", "weight": "0.0"}
    for idx, i in enumerate(order):
        n = 3 + idx
        rec = rows[i]
        for j, k in enumerate(in_keys, start=1):
            cell = ws.cell(row=n, column=j, value=rec.get(k))
            cell.font = Font(name=FONT, size=10, color="0000FF")
            cell.number_format = num_fmt_in.get(k, "$#,##0.00" if k not in ("asin", "sku", "name", "notes") else "General")
            cell.border = BOX
        fs = formulas(n)
        for k, h, fmt in calc:
            cell = ws.cell(row=n, column=start + [c[0] for c in calc].index(k), value=fs[k])
            cell.font = Font(name=FONT, size=10, bold=(k == "verdict"))
            cell.border = BOX
            cell.number_format = {"money": "$#,##0.00", "pct": "0.0%", "num": "0", "x2": "0.00",
                                  "money0": "$#,##0;($#,##0);-", None: "General"}[fmt]
            if k == "reason":
                cell.alignment = Alignment(wrap_text=True, vertical="center")
    last = 2 + len(rows)
    vcol = C["verdict"]
    for v, color in VERDICT_FILL.items():
        ws.conditional_formatting.add(f"{vcol}3:{vcol}{max(last, 3)}",
                                      FormulaRule(formula=[f'{vcol}3="{v}"'], fill=PatternFill("solid", fgColor=color)))
    ws.auto_filter.ref = f"A2:{C['reason']}{max(last, 3)}"

    # ---------------- Summary
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Amazon 1P vs FBA: ASIN Screen"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = f"{brand}  ·  last 90 days of data  ·  run {dt.date.today():%b %d, %Y}"
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = "Directional screen, not a recommendation to sign. Read the caveats on the Notes tab."
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    heads = ["Verdict", "ASINs", "Share of ASINs", "Units, 90d", "Sales, 90d ($)", "Share of sales",
             "Profit change if moved to 1P, annualised ($)"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    rng = lambda k: f"ASIN_Results!${(C[k] if k in C else L[k])}$3:${(C[k] if k in C else L[k])}${max(last, 3)}"
    for i, v in enumerate(VERDICT_ORDER, start=6):
        sm.cell(row=i, column=1, value=v)
        sm.cell(row=i, column=2, value=f'=COUNTIF({rng("verdict")},A{i})')
        sm.cell(row=i, column=3, value=f"=IFERROR(B{i}/$B$10,0)")
        sm.cell(row=i, column=4, value=f'=SUMIF({rng("verdict")},A{i},{rng("units")})')
        sm.cell(row=i, column=5, value=f'=SUMIF({rng("verdict")},A{i},{rng("sales")})')
        sm.cell(row=i, column=6, value=f"=IFERROR(E{i}/$E$10,0)")
        if v in ("1P candidate", "Borderline"):
            sm.cell(row=i, column=7, value=f'=SUMIF({rng("verdict")},A{i},{rng("impact_annual")})')
        else:
            sm.cell(row=i, column=7, value="n/a")
        sm.cell(row=i, column=1).fill = PatternFill("solid", fgColor=VERDICT_FILL[v])
    sm.cell(row=10, column=1, value="Total")
    sm.cell(row=10, column=7, value="=SUM(G6:G7)")
    for col, L_ in zip(range(2, 7), "BCDEF"):
        sm.cell(row=10, column=col, value=f"=SUM({L_}6:{L_}9)")
    for rr in range(6, 11):
        for col in range(1, 8):
            cell = sm.cell(row=rr, column=col)
            cell.font = Font(name=FONT, size=10, bold=(rr == 10 or col == 1))
            cell.border = BOX
            cell.number_format = {2: "#,##0", 3: "0.0%", 4: "#,##0", 5: "$#,##0", 6: "0.0%",
                                  7: "$#,##0;($#,##0);-"}.get(col, "General")
    sm["A12"] = "How to read this"
    sm["A12"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    guide = [
        "1P candidate: on these terms 1P keeps more profit per unit than FBA by more than your hurdle, and no deal-breaker flags.",
        "Borderline: 1P is ahead but by less than your hurdle, or ahead with a warning (thin Amazon profit, price conflict, cash). Worth a closer look.",
        "Stay FBA: FBA keeps more per unit, or a deal-breaker applies (CRaP risk, low volume, protected channel pricing).",
        "'Max Amazon margin where 1P still matches FBA' is your negotiating line. If Amazon asks for more front margin than this, FBA wins.",
        "'Win-win price exists?' = No means there is no cost price that works for both you and Amazon. Those ASINs are FBA-only.",
        "The last column assumes the 1P terms on the Assumptions tab and is shown only for 1P candidates and Borderline ASINs. Annualised = 90 days x 4, so seasonality is not captured.",
    ]
    for i, t in enumerate(guide, start=13):
        c = sm.cell(row=i, column=1, value="•  " + t)
        c.font = Font(name=FONT, size=10)
    sm.column_dimensions["A"].width = 20
    for col in "BCDEF":
        sm.column_dimensions[col].width = 14
    sm.column_dimensions["G"].width = 22
    sm.row_dimensions[5].height = 44

    # ---------------- Seller_Profile
    sp = wb.create_sheet("Seller_Profile")
    sp.sheet_view.showGridLines = False
    for j, h in enumerate(["Question", "Your answer"], start=1):
        hdr(sp.cell(row=1, column=j, value=h))
    for i, (key, q, opts, d) in enumerate(PROFILE_QUESTIONS, start=2):
        ans = profile.get(key, d)
        sp.cell(row=i, column=1, value=q).font = Font(name=FONT, size=10)
        c = sp.cell(row=i, column=2, value=ans)
        c.font = Font(name=FONT, size=10, color="0000FF")
        if key == "cost_of_capital":
            c.number_format = "0.0%"
        if key in profile.get("_defaulted", []):
            sp.cell(row=i, column=3, value="(not answered; default used)").font = Font(name=FONT, size=9, italic=True, color="C00000")
    sp.column_dimensions["A"].width = 90
    sp.column_dimensions["B"].width = 24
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
CAVEATS = [
    "1P is invitation-only and every term is negotiated. Unless you entered Amazon's offered cost prices, the 1P side uses estimates.",
    "Amazon has been closing vendor accounts and moving brands to 3P through 2025-26, sometimes with little notice. A 1P plan carries the risk that Amazon exits you.",
    "In 1P Amazon sets the retail price and matches the lowest public price it finds. The screen flags price conflicts but cannot price the knock-on effect on your other channels.",
    "90 days may include Prime Day, Q4 or stockouts. Annualised figures are simply 90 days x 4.",
    "FBA fees change often (several changes in 2026). The screen uses what you actually paid in the period, not next year's fee card.",
    "Amazon's own fulfillment cost is not public. FBA fees (discounted 10%) are used as a proxy for the CRaP check.",
    "One ASIN generally cannot run cleanly in both 1P and 3P at once: Amazon retail usually takes the Buy Box. A split happens by ASIN, and Amazon may push for the whole catalog.",
    "Not included: one-time switching costs (EDI setup, relabelling), selling down existing FBA/AWD stock, Subscribe & Save and review effects, loss of detailed Brand Analytics, and tax.",
    "First-year chargebacks and purchase-order swings are often worse than steady state.",
    "This is a directional screen to decide where to look harder, not financial advice or a recommendation to sign a vendor agreement.",
]

ASSUMPTION_NOTES = [
    "FBA profit per unit = price - referral fee - FBA fulfillment fee - storage - inbound placement - AWD - other Amazon fees - freight into Amazon - advertising - returns - landed cost.",
    "1P profit per unit = cost price x (1 - allowances - chargebacks) - cost of waiting for payment - freight to Amazon - 1P advertising - your own warehousing - landed cost.",
    "Cost price = Amazon's offer where entered, otherwise price x (1 - expected front margin).",
    "Amazon's profit in 1P = price - cost price net of allowances - Amazon's fulfillment cost (FBA fees used as a proxy). Below the minimum, the item is flagged as high CRaP risk.",
    "Break-even cost price is the cost price at which 1P profit equals FBA profit. 'Max Amazon margin' = 1 - break-even cost / price.",
    "Volume lift only changes dollar totals. The verdict is decided per unit, so it never relies on hoped-for extra sales.",
]

NOTES_SECTIONS = [
    ("How the numbers are built", ASSUMPTION_NOTES),
    ("Caveats", CAVEATS),
    ("Is moving to 1P reversible?", [
        "Only partly. Signing up is quick, but coming back typically takes 6-12 months: Amazon sells through the stock it bought at its own prices, which can depress your price; you have to rebuild FBA inventory, ads and Buy Box history; and if Amazon ends the relationship, you don't choose the timing.",
        "Practical approach: start with a small set of ASINs that clear the hurdle with room to spare, keep the rest on FBA, and set review points at 90 and 180 days.",
    ]),
    ("Questions this screen cannot answer", [
        "What terms can you actually negotiate, and what is your walk-away cost price per ASIN?",
        "How do a full year of seasonality and Q4 purchase-order patterns change the picture?",
        "How much working capital would 1P tie up, and what does the transition cost to sell down FBA/AWD stock?",
        "How should prices across Amazon, your own site and distributors be set so 1P price matching doesn't hurt you?",
        "Are there FBA levers left (size tier, pack configuration, placement, ad efficiency) that close the gap without leaving 3P?",
        "Is the team ready for vendor operations, and what does a phased plan with go/no-go checkpoints look like?",
    ]),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, rows, results, a, profile, params, brand):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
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
            for row in t.rows:
                for i, w in enumerate(widths):
                    row.cells[i].width = Inches(w)
        return t

    def bullets(items):
        for t in items:
            doc.add_paragraph(t, style="List Bullet")

    pct = lambda v: f"{v:.1%}" if isinstance(v, (int, float)) else "-"
    money = lambda v: f"${v:,.0f}" if v >= 0 else f"-${-v:,.0f}"

    valid = [(rows[i], results[i]) for i in range(len(rows))]
    groups = {v: [x for x in valid if x[1]["verdict"] == v] for v in VERDICT_ORDER}
    tot_sales = sum(_num(r.get("sales")) for r, _ in valid) or 1.0
    gsales = lambda v: sum(_num(r.get("sales")) for r, _ in groups[v])

    title = doc.add_paragraph()
    run = title.add_run("Amazon 1P vs FBA: ASIN Screen")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  based on the last 90 days  ·  {dt.date.today():%B %d, %Y}")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1. Bottom line
    doc.add_heading("1. Bottom line", level=1)
    n = len(valid)
    c1, bl, sf, ins = (len(groups[v]) for v in VERDICT_ORDER)
    cand_imp = sum(x[1]["impact_annual"] for x in groups["1P candidate"])
    lines = [f"Of {n} ASINs screened, {c1} look like 1P candidates ({gsales('1P candidate') / tot_sales:.0%} of 90-day sales), "
             f"{bl} are borderline and {sf} should stay on FBA"
             + (f"; {ins} had incomplete data." if ins else ".")]
    if c1:
        wbe = sum(x[1]["be_front"] * _num(x[0].get("sales")) for x in groups["1P candidate"]) / max(gsales("1P candidate"), 1)
        lines.append(f"If the candidates moved to 1P on the assumed terms, profit would change by about {money(cand_imp)} a year. "
                     f"That only holds while Amazon's front margin stays at or below roughly {wbe:.0%} on these items "
                     f"(sales-weighted break-even). Above that, FBA wins.")
    else:
        lines.append("On these numbers, no ASIN clears your hurdle for 1P. FBA is the better home for the catalog as it stands, "
                     "and the more useful work is reducing FBA cost per unit.")
    noz = [x for x in valid if x[1].get("deal_zone") == "No"]
    if noz:
        lines.append(f"{len(noz)} ASIN(s) have no win-win cost price at all: any price that matches your FBA profit leaves Amazon below "
                     f"its minimum. Amazon is unlikely to keep those profitable in 1P.")
    for t in lines:
        doc.add_paragraph(t)

    # 2. Summary table
    doc.add_heading("2. Results by group", level=1)
    data = []
    for v in VERDICT_ORDER:
        g = groups[v]
        if not g:
            continue
        s = sum(_num(r.get("sales")) for r, _ in g)
        if v != "Insufficient data" and s:
            fm = sum(x["fba_m"] * _num(r.get("sales")) for r, x in g) / s
            om = sum(x["onep_m"] * _num(r.get("sales")) for r, x in g) / s
            data.append([v, len(g), money(s), f"{s / tot_sales:.0%}", pct(fm), pct(om)])
        else:
            data.append([v, len(g), money(s), f"{s / tot_sales:.0%}", "-", "-"])
    table(["Verdict", "ASINs", "Sales, 90d", "Share", "FBA margin", "Est. 1P margin"], data,
          [1.6, 0.8, 1.2, 0.9, 1.2, 1.4])
    note = doc.add_paragraph("Margins are profit per unit as a % of selling price, weighted by sales. Where a Stay FBA item shows a "
                             "higher 1P margin, it is usually because Amazon would lose money at that cost price (CRaP risk), "
                             "so the 1P figure is not achievable in practice.")
    note.runs[0].italic = True
    note.runs[0].font.size = Pt(9)

    # 3. Detail
    doc.add_heading("3. ASINs worth a closer look", level=1)
    look = groups["1P candidate"] + groups["Borderline"]
    if look:
        table(["ASIN / product", "FBA margin", "Est. 1P margin", "Gap (pts)", "Max Amazon margin", "CRaP risk", "Why"],
              [[f"{r['asin']}\n{(r.get('name') or '')[:34]}", pct(x["fba_m"]), pct(x["onep_m"]), f"{x['delta'] * 100:+.1f}",
                pct(x["be_front"]), x["crap"], x["reason"]] for r, x in look],
              [1.55, 0.7, 0.75, 0.65, 0.8, 0.65, 2.0])
    else:
        doc.add_paragraph("None on these assumptions.")
    doc.add_heading("Largest ASINs staying on FBA", level=2)
    top_sf = sorted(groups["Stay FBA"], key=lambda t: -_num(t[0].get("sales")))[:5]
    if top_sf:
        table(["ASIN / product", "Sales, 90d", "FBA margin", "Est. 1P margin", "Why"],
              [[f"{r['asin']}\n{(r.get('name') or '')[:34]}", money(_num(r.get("sales"))), pct(x["fba_m"]), pct(x["onep_m"]),
                x["reason"]] for r, x in top_sf],
              [1.6, 0.9, 0.8, 0.9, 2.9])
    else:
        doc.add_paragraph("None.")

    # 4. Profile
    doc.add_heading("4. How your answers shaped the screen", level=1)
    pmap = {k: (lbl, v, f, note) for k, lbl, v, f, note in params}
    items = [
        f"Hurdle: 1P had to beat FBA by at least {pmap['hurdle'][1]:.0%} of selling price. {pmap['hurdle'][3]}.",
        f"Chargebacks assumed at {pmap['chargeback_pct'][1]:.0%} of cost price. {pmap['chargeback_pct'][3]}",
        f"Money costs {pmap['coc'][1]:.0%} a year, applied to {a['payment_days']:.0f}-day payment terms. {pmap['coc'][3]}.",
        ("Price conflicts with other channels were treated as deal-breakers." if pmap["channel_block"][1] == 1
         else "Price conflicts with other channels were flagged as warnings, not deal-breakers."),
        ("Because vendor terms would strain cash, no ASIN was rated higher than Borderline." if pmap["cash_cap"][1] == 1
         else "Cash was not treated as a blocker."),
        f"Volume lift in 1P: {pmap['uplift'][1]:.0%}. It changes dollar totals only, never the verdict.",
    ]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    # 5. Assumptions
    doc.add_heading("5. Key assumptions", level=1)
    n_off = sum(1 for _, x in valid if x.get("cp_src") == "Offered")
    bullets([
        f"Amazon front margin {a['front_margin']:.0%} of retail price"
        + (f" (Amazon's offered cost price used for {n_off} ASIN(s))." if n_off else " (no offered cost prices entered)."),
        f"Allowances: co-op {a['coop_pct']:.0%}, damage {a['damage_pct']:.0%}, other {a['other_allow_pct']:.0%} of cost price.",
        f"1P advertising at {a['ad_ratio_1p']:.0%} of today's spend per unit; freight to Amazon at {a['freight_mult_1p']:.2f}x today's; "
        f"your own warehousing {a['whs_pct_1p']:.0%} of landed cost.",
        f"CRaP check: Amazon needs at least {a['amazon_min_profit']:.0%} profit on an item; its fulfillment cost is estimated at "
        f"{a['amazon_fc_mult']:.0%} of your FBA fees. Items under ${a['value_density_min']:.0f} per cubic foot get a warning.",
        f"ASINs selling fewer than {a['min_units_90']:.0f} units in 90 days stay on FBA.",
    ] + ASSUMPTION_NOTES[:2])

    # 6. Caveats
    doc.add_heading("6. Caveats", level=1)
    bullets(CAVEATS)

    # 7. Door
    doc.add_heading("7. Is this a two-way door?", level=1)
    for t in NOTES_SECTIONS[2][1]:
        doc.add_paragraph(t)

    # 8. Next
    doc.add_heading("8. Questions this screen cannot answer", level=1)
    bullets(NOTES_SECTIONS[3][1])

    doc.save(path)


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("out_dir")
    ap.add_argument("--profile", help="JSON file with profile answers (overrides the Seller_Profile tab)")
    ap.add_argument("--brand", default="Your brand")
    args = ap.parse_args()

    rows, assumptions, profile = read_input(args.input)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    defaulted = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    profile["_defaulted"] = defaulted
    params = derive_parameters(profile)
    p = {k: v for k, _, v, _, _ in params}

    if not rows:
        print(json.dumps({"error": "No ASIN rows found on ASIN_Data (rows with ASIN 'EXAMPLE' are skipped)."}))
        sys.exit(1)

    results = [compute(r, assumptions, p) for r in rows]
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "1P_vs_FBA_results.xlsx")
    memo = os.path.join(args.out_dir, "1P_vs_FBA_memo.docx")
    write_workbook(xlsx, rows, results, assumptions, profile, params, args.brand)
    write_memo(memo, rows, results, assumptions, profile, params, args.brand)

    summary = {"workbook": xlsx, "memo": memo, "asins": len(rows), "defaulted_answers": defaulted,
               "parameters": {k: round(v, 4) for k, v in p.items()}, "by_verdict": {}}
    for v in VERDICT_ORDER:
        g = [(r, x) for r, x in zip(rows, results) if x["verdict"] == v]
        summary["by_verdict"][v] = {
            "count": len(g),
            "sales_90d": round(sum(_num(r.get("sales")) for r, _ in g), 2),
            "annual_profit_change_if_1p": round(sum(x.get("impact_annual", 0) for _, x in g), 2),
            "asins": [{"asin": r["asin"], "name": r.get("name"), "fba_margin": round(x["fba_m"], 4) if "fba_m" in x else None,
                       "est_1p_margin": round(x["onep_m"], 4) if "onep_m" in x else None,
                       "max_amazon_margin": round(x["be_front"], 4) if "be_front" in x else None,
                       "crap_risk": x.get("crap"), "reason": x["reason"]} for r, x in g],
        }
    print(json.dumps(summary, indent=2))


if __name__ == "__main__":
    main()
