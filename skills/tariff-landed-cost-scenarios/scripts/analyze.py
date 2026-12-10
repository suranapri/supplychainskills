"""Tariff & Landed Cost Scenarios.

Reads the filled input template, applies the brand's profile answers and scenario rules, and writes:
  1. <out_dir>/Tariff_scenarios_results.xlsx  live, formula-driven workbook
  2. <out_dir>/Tariff_scenarios_memo.docx     short memo: bottom line, SKUs at risk, caveats, assumptions
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"] [--as-of YYYY-MM-DD]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"pass_through": "About half", "cover_months": 3, "margin_floor": 0.1,
     "rate_source": "Broker entry summaries (CBP Form 7501)"}

Duty rates are the brand's own inputs. This script does not look up, check or classify anything.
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

from schema import (CHANNEL_COLUMNS, CURRENT, PCT_FIELDS, PROFILE_QUESTIONS, SCENARIO_COLUMNS, SKU_COLUMNS,
                    TEMPLATE_ASSUMPTIONS, derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0.##", "date": "yyyy-mm-dd"}
STATUS_FILL = {"Loses money": "F8CBAD", "Below floor": "FFEB9C", "OK": "C6EFCE"}
NUMFMT = {"money0": "$#,##0;($#,##0)", "money2": "$#,##0.00;($#,##0.00)", "pct": "0.0%", "num0": "#,##0",
          None: "General"}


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
        float(str(v).strip().rstrip("%"))
        return str(v).strip() != ""
    except ValueError:
        return False


def _blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def money(v):
    return f"${v:,.0f}" if v >= 0 else f"-${-v:,.0f}"


def money2(v):
    return f"${v:,.2f}" if v >= 0 else f"-${-v:,.2f}"


def pct(v, d=1):
    return f"{v:.{d}%}" if isinstance(v, (int, float)) else "-"


def signed_pct(v, d=0):
    return (f"+{v:.{d}%}" if v >= 0 else f"{v:.{d}%}") if isinstance(v, (int, float)) else "-"


# --------------------------------------------------------------------------- reading
def _read_table(ws, columns, id_key, skip_prefix="EXAMPLE"):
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
        ident = str(rec.get(id_key) or "").strip()
        if not ident or ident.upper().startswith(skip_prefix):
            continue
        rec[id_key] = ident
        rows.append(rec)
    return rows, set(col_map.values())


def _pct_value(v, label, warnings):
    """Percent cells arrive as fractions (25% = 0.25). Catch '25' typed for 25%."""
    if _blank(v):
        return None
    if isinstance(v, str):
        s = v.strip()
        if s.endswith("%") and _isnum(s[:-1]):
            return float(s[:-1]) / 100.0
        if not _isnum(s):
            warnings.append(f"{label}: '{v}' is not a number, treated as blank.")
            return None
        v = float(s)
    v = float(v)
    if abs(v) >= 5:
        warnings.append(f"{label}: {v:g} looks like a whole-number percentage; read as {v / 100:.1%}. "
                        f"Enter percentages as % in the template.")
        return v / 100.0
    if abs(v) > 1:
        warnings.append(f"{label}: {v:.0%} is above 100%. Kept as entered; check it is right.")
    return v


def read_input(path):
    wb = load_workbook(path, data_only=True)
    norm = []
    skus, sku_cols = _read_table(wb["SKU_Costs"], SKU_COLUMNS, "sku")
    chans, ch_cols = _read_table(wb["Channel_Prices"], CHANNEL_COLUMNS, "sku")
    scen, sc_cols = (_read_table(wb["Scenarios"], SCENARIO_COLUMNS, "scenario")
                     if "Scenarios" in wb.sheetnames else ([], set()))
    for r in skus:
        r["origin"] = str(r.get("origin") or "").strip() or "(blank)"
        for k in ("base_duty", "extra_duty"):
            r[k] = _pct_value(r.get(k), f"{r['sku']} {k.replace('_', ' ')}", norm)
    for r in chans:
        r["channel"] = str(r.get("channel") or "").strip() or "(blank)"
        r["fee_pct"] = _pct_value(r.get("fee_pct"), f"{r['sku']} / {r['channel']} channel fee", norm)
    for r in scen:
        for k in ("extra_set", "extra_change", "base_set", "fob_change"):
            r[k] = _pct_value(r.get(k), f"Scenario '{r['scenario']}' {k.replace('_', ' ')}", norm)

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
    missing = [h for k, h, req, _ in SKU_COLUMNS if req and k not in sku_cols] + \
              [h for k, h, req, _ in CHANNEL_COLUMNS if req and k not in ch_cols]
    return skus, chans, scen, assumptions, profile, missing, norm


def data_checks(skus, chans, scen, missing, norm):
    w = list(norm)
    if missing:
        w.append("Required columns not found (check header names): " + ", ".join(missing))
    seen = set()
    for k in skus:
        if k["sku"] in seen:
            w.append(f"{k['sku']} appears twice on SKU_Costs; only the first row is used.")
        seen.add(k["sku"])
    bad = [k["sku"] for k in skus if not (_num(k.get("fob_cost")) > 0)]
    if bad:
        w.append(f"{len(bad)} SKU(s) have no factory / FOB cost and are left out: " + ", ".join(bad[:15]))
    if any(_blank(k.get("freight_per_unit")) for k in skus):
        n = sum(1 for k in skus if _blank(k.get("freight_per_unit")))
        w.append(f"{n} SKU(s) have no inbound freight; treated as $0, so landed cost is understated.")
    nb = [k["sku"] for k in skus if k.get("base_duty") is None]
    if nb:
        w.append(f"{len(nb)} SKU(s) have no general duty rate; treated as 0%. Check the entry summary: " + ", ".join(nb[:15]))
    if skus and all(k.get("extra_duty") is None for k in skus):
        w.append("No additional tariffs entered for any SKU. If your entries show extra tariffs, add them, "
                 "or today's landed cost is understated.")
    if any(k["origin"] == "(blank)" for k in skus):
        w.append("Some SKUs have no country of origin; scenarios by origin will skip them.")
    nh = sum(1 for k in skus if _blank(k.get("hts")))
    if nh:
        w.append(f"{nh} SKU(s) have no HTS code. That's fine for the maths (codes are reference only), "
                 "but you'll want them when you confirm rates with your broker.")
    for k in skus:
        for f, label in (("base_duty", "general duty"), ("extra_duty", "additional tariffs")):
            if k.get(f) is not None and k[f] < 0:
                w.append(f"{k['sku']}: {label} is negative; check it.")
    sku_set = {k["sku"] for k in skus if _num(k.get("fob_cost")) > 0}
    orphan = sorted({c["sku"] for c in chans} - {k["sku"] for k in skus})
    if orphan:
        w.append(f"{len(orphan)} SKU(s) on Channel_Prices have no SKU_Costs row and are left out: "
                 + ", ".join(orphan[:15]))
    nosale = sorted(sku_set - {c["sku"] for c in chans})
    if nosale:
        w.append(f"{len(nosale)} SKU(s) have costs but no Channel_Prices rows; landed cost is shown, "
                 "margin and dollar impact are not: " + ", ".join(nosale[:15]))
    seen, dups = set(), set()
    for c in chans:
        key = (c["sku"], c["channel"].lower())
        if key in seen:
            dups.add(f"{c['sku']} / {c['channel']}")
        seen.add(key)
    if dups:
        w.append("Duplicate SKU + channel rows (each kept as its own row): " + ", ".join(sorted(dups)[:10]))
    for c in chans:
        if not (_num(c.get("price")) > 0):
            w.append(f"{c['sku']} / {c['channel']}: no selling price; row left out.")
        if not (_num(c.get("units_12m")) > 0):
            w.append(f"{c['sku']} / {c['channel']}: no units, so it adds no dollar impact.")
        if c.get("fee_pct") is not None and c["fee_pct"] >= 0.6:
            w.append(f"{c['sku']} / {c['channel']}: channel fees of {c['fee_pct']:.0%} look high; check the entry.")
    for ch in sorted({c["channel"] for c in chans}):
        rows = [c for c in chans if c["channel"] == ch]
        if all(_num(r.get("fulfill_per_unit")) == 0 for r in rows):
            w.append(f"Fulfillment is blank for every {ch} row. {ch} margins will look better than they are.")
        if all(r.get("fee_pct") is None for r in rows) and ch.lower() != "wholesale":
            w.append(f"Channel fees are blank for every {ch} row. {ch} margins will look better than they are.")
    if not scen:
        w.append("No scenarios entered: the results show today's landed cost and margin only.")
    origins = {k["origin"].lower() for k in skus}
    for s in scen:
        o = str(s.get("origin") or "").strip()
        if o and o.lower() != "all" and o.lower() not in origins:
            w.append(f"Scenario '{s['scenario']}': origin '{o}' is not on SKU_Costs, so that row changes nothing.")
        for sk in _sku_list(s):
            if sk.lower() not in {x.lower() for x in sku_set}:
                w.append(f"Scenario '{s['scenario']}': SKU '{sk}' is not on SKU_Costs.")
        if s["scenario"].strip().lower() == CURRENT.lower():
            w.append(f"A scenario is named '{CURRENT}'; renamed to '{CURRENT} (scenario)' to keep it apart from today.")
    return w


def _sku_list(s):
    return [x.strip() for x in str(s.get("skus") or "").replace(";", ",").split(",") if x.strip()]


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def resolve(skus, scen):
    """Return (scenario_names, rows) where rows are per SKU per scenario with resolved inputs."""
    for s in scen:
        if s["scenario"].strip().lower() == CURRENT.lower():
            s["scenario"] = f"{CURRENT} (scenario)"
    names = []
    for s in scen:
        if s["scenario"] not in names:
            names.append(s["scenario"])
    seen, base_rows = set(), []
    for k in skus:
        if k["sku"] in seen or not (_num(k.get("fob_cost")) > 0):
            continue
        seen.add(k["sku"])
        base_rows.append(k)
    out, matched = [], {n: 0 for n in names}
    for k in base_rows:
        cur = {"sku": k["sku"], "scenario": CURRENT, "name": k.get("name") or "", "origin": k["origin"],
               "fob": _num(k.get("fob_cost")), "freight": _num(k.get("freight_per_unit")),
               "base": max(0.0, k.get("base_duty") or 0.0), "extra": max(0.0, k.get("extra_duty") or 0.0),
               "fees": _num(k.get("fees_per_unit")), "wh": _num(k.get("warehouse_per_unit")),
               "orig_origin": k["origin"], "changed": []}
        out.append(cur)
        for n in names:
            x = dict(cur, scenario=n, changed=[])
            for s in [s for s in scen if s["scenario"] == n]:
                o = str(s.get("origin") or "").strip()
                if o and o.lower() != "all" and o.lower() != k["origin"].lower():
                    continue
                lst = [v.lower() for v in _sku_list(s)]
                if lst and k["sku"].lower() not in lst:
                    continue
                matched[n] += 1
                if s.get("extra_set") is not None:
                    x["extra"] = s["extra_set"]
                if s.get("extra_change") is not None:
                    x["extra"] += s["extra_change"]
                if s.get("base_set") is not None:
                    x["base"] = s["base_set"]
                if not _blank(s.get("new_origin")):
                    x["origin"] = str(s["new_origin"]).strip()
                if s.get("fob_change") is not None:
                    x["fob"] *= (1 + s["fob_change"])
                if not _blank(s.get("freight_change")):
                    x["freight"] += _num(s["freight_change"])
                x["changed"].append(s)
            x["extra"], x["base"] = max(0.0, x["extra"]), max(0.0, x["base"])
            out.append(x)
    return names, out, matched


def compute(skus, chans, scen, p):
    names, lc, matched = resolve(skus, scen)
    all_names = [CURRENT] + names
    for r in lc:
        r["rate"] = r["base"] + r["extra"]
        r["duty"] = r["fob"] * r["rate"]
        r["landed"] = r["fob"] + r["freight"] + r["duty"] + r["fees"] + r["wh"]
    L = {(r["sku"], r["scenario"]): r for r in lc}
    for r in lc:
        cur = L[(r["sku"], CURRENT)]["landed"]
        r["cur_landed"] = cur
        r["chg"] = r["landed"] - cur
        r["chg_pct"] = r["chg"] / cur if cur > 0 else None
    cm = []
    valid = [c for c in chans if (c["sku"], CURRENT) in L and _num(c.get("price")) > 0]
    for c in valid:
        for n in all_names:
            price, units = _num(c.get("price")), _num(c.get("units_12m"))
            fee, ful, oth = c.get("fee_pct") or 0.0, _num(c.get("fulfill_per_unit")), _num(c.get("other_per_unit"))
            landed = L[(c["sku"], n)]["landed"]
            cur_landed = L[(c["sku"], CURRENT)]["landed"]
            unit = price - landed - price * fee - ful - oth
            m = unit / price
            cur_unit = price - cur_landed - price * fee - ful - oth
            cur_m = cur_unit / price
            pt_price = price + p["pass_through"] * max(0.0, landed - cur_landed)
            pt_unit = pt_price - landed - pt_price * fee - ful - oth
            cm.append({
                "sku": c["sku"], "channel": c["channel"], "scenario": n, "price": price, "units": units,
                "fee": fee, "ful": ful, "oth": oth, "revenue": price * units, "landed": landed,
                "unit": unit, "m": m, "contrib": unit * units, "cur_unit": cur_unit,
                "change": (unit - cur_unit) * units,
                "breakeven": (landed + ful + oth) / (1 - fee) if 1 - fee > 0 else None,
                "cur_m": cur_m,
                "hold_price": (landed + ful + oth) / (1 - fee - cur_m) if 1 - fee - cur_m > 0 else None,
                "pt_price": pt_price, "pt_unit": pt_unit, "pt_m": pt_unit / pt_price if pt_price > 0 else None,
                "pt_contrib": pt_unit * units,
                "status": "Loses money" if unit < 0 else ("Below floor" if m < p["margin_floor"] else "OK"),
            })
    # scenario summary
    summ = []
    base_c = sum(r["contrib"] for r in cm if r["scenario"] == CURRENT)
    rev = sum(r["revenue"] for r in cm if r["scenario"] == CURRENT)
    for n in all_names:
        rows = [r for r in cm if r["scenario"] == n]
        c = sum(r["contrib"] for r in rows)
        ptc = sum(r["pt_contrib"] for r in rows)
        summ.append({
            "scenario": n, "contribution": c, "change": c - base_c,
            "change_pct": (c - base_c) / base_c if base_c else 0.0,
            "first12": (c - base_c) * max(0.0, 12 - p["cover_months"]) / 12,
            "margin": c / rev if rev else None,
            "pt_contribution": ptc, "pt_change": ptc - base_c,
            "losing": sum(1 for r in rows if r["status"] == "Loses money"),
            "below": sum(1 for r in rows if r["status"] == "Below floor"),
            "jump": sum(1 for r in lc if r["scenario"] == n and r["chg_pct"] is not None
                        and r["chg_pct"] >= p["landed_jump"]),
            "matched": matched.get(n, None),
        })
    return names, lc, cm, summ, rev, base_c


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def write_workbook(path, skus, scen, names, lc, cm, summ, a, profile, params, brand, as_of):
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
    r = 4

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
        A[key] = f"Assumptions!$B${r}"

    arow(r, "as_of", "Data as of", as_of, "date", "Label only.")
    r += 1
    for key, label, val, fmt, note in params:
        arow(r, key, label, val, fmt, note)
        r += 1
    wa.cell(row=r + 1, column=1, value="Duty rates are your own inputs. This workbook does not look up, check or classify "
                                       "anything. Confirm HTS codes and rates with a licensed customs broker."
            ).font = Font(name=FONT, size=9, italic=True, color="C00000")
    wa.column_dimensions["A"].width = 58
    wa.column_dimensions["B"].width = 13
    wa.column_dimensions["C"].width = 95
    wa.column_dimensions["D"].width = 16

    # ---------------- Landed_Cost
    lw = wb.create_sheet("Landed_Cost")
    lw.freeze_panes = "C3"
    lin = [("sku", "SKU", None), ("scenario", "Scenario", None), ("name", "Product name", None),
           ("origin", "Country of origin", None), ("fob", "Factory / FOB cost ($)", "money2"),
           ("freight", "Inbound freight ($)", "money2"), ("base", "General duty rate", "pct"),
           ("extra", "Additional tariffs", "pct"), ("fees", "Brokerage & entry fees ($)", "money2"),
           ("wh", "Receiving & storage ($)", "money2")]
    lcalc = [("rate", "Total duty rate", "pct"), ("duty", "Duty per unit ($)", "money2"),
             ("landed", "Landed cost per unit ($)", "money2"), ("cur_landed", "Landed cost today ($)", "money2"),
             ("chg", "Change vs today ($)", "money2"), ("chg_pct", "Change vs today (%)", "pct"),
             ("flag", "Flag", None), ("key", "Key", None)]
    LL = {k: get_column_letter(i) for i, (k, *_r) in enumerate(lin + lcalc, start=1)}
    l_first, l_last = 3, 2 + max(len(lc), 1)
    lrng = lambda k: f"Landed_Cost!${LL[k]}${l_first}:${LL[k]}${l_last}"
    lw.cell(row=1, column=1, value="PER UNIT, RESOLVED FROM YOUR INPUTS AND SCENARIO RULES (blue: edit to test; "
                                   "changes to the Scenarios tab need a rerun)")
    lw.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(lin))
    hdr(lw.cell(row=1, column=1))
    lw.cell(row=1, column=len(lin) + 1, value="CALCULATED (live formulas)")
    lw.merge_cells(start_row=1, start_column=len(lin) + 1, end_row=1, end_column=len(lin) + len(lcalc))
    hdr(lw.cell(row=1, column=len(lin) + 1), CALC_HEADER_FILL)
    for i, (k, h, f) in enumerate(lin + lcalc, start=1):
        hdr(lw.cell(row=2, column=i, value=h), HEADER_FILL if i <= len(lin) else CALC_HEADER_FILL)
        lw.column_dimensions[get_column_letter(i)].width = {"name": 26, "scenario": 24, "flag": 26, "key": 10}.get(k, 13)
    lw.row_dimensions[2].height = 46
    for idx, x in enumerate(lc):
        n = 3 + idx
        for j, (k, h, f) in enumerate(lin, start=1):
            cell = lw.cell(row=n, column=j, value=x[k])
            cell.font = Font(name=FONT, size=10, color="0000FF" if k not in ("sku", "scenario", "name") else "000000",
                             bold=(k == "scenario" and x[k] == CURRENT))
            cell.border = BOX
            cell.number_format = NUMFMT[f]
        c = lambda k: f"{LL[k]}{n}"
        fs = {
            "rate": f"={c('base')}+{c('extra')}",
            "duty": f"={c('fob')}*{c('rate')}",
            "landed": f"={c('fob')}+{c('freight')}+{c('duty')}+{c('fees')}+{c('wh')}",
            "cur_landed": f'=IFERROR(INDEX({lrng("landed")},MATCH({c("sku")}&"|{CURRENT}",{lrng("key")},0)),"")',
            "chg": f'=IFERROR({c("landed")}-{c("cur_landed")},"")',
            "chg_pct": f'=IFERROR(IF({c("cur_landed")}>0,{c("chg")}/{c("cur_landed")},""),"")',
            "flag": (f'=IF(AND({c("scenario")}<>"{CURRENT}",ISNUMBER({c("chg_pct")})),IF({c("chg_pct")}>={A["landed_jump"]},'
                     f'"Landed cost up "&TEXT({c("chg_pct")},"0%"),""),"")'),
            "key": f'={c("sku")}&"|"&{c("scenario")}',
        }
        for i, (k, h, f) in enumerate(lcalc):
            cell = lw.cell(row=n, column=len(lin) + 1 + i, value=fs[k])
            cell.font = Font(name=FONT, size=10 if k != "key" else 8, color="000000" if k != "key" else "A6A6A6")
            cell.border = BOX
            cell.number_format = NUMFMT[f]
    lw.auto_filter.ref = f"A2:{LL['key']}{l_last}"

    # ---------------- Channel_Margins
    cw = wb.create_sheet("Channel_Margins")
    cw.freeze_panes = "D3"
    cin = [("sku", "SKU", None), ("channel", "Channel", None), ("scenario", "Scenario", None),
           ("price", "Net selling price ($)", "money2"), ("units", "Units, 12m", "num0"),
           ("fee", "Channel fees (% of price)", "pct"), ("ful", "Fulfillment per unit ($)", "money2"),
           ("oth", "Other variable cost per unit ($)", "money2")]
    ccalc = [("revenue", "Revenue, 12m ($)", "money0"), ("landed", "Landed cost per unit ($)", "money2"),
             ("fee_d", "Channel fees per unit ($)", "money2"), ("unit", "Contribution per unit ($)", "money2"),
             ("m", "Contribution margin", "pct"), ("contrib", "Contribution, 12m ($)", "money0"),
             ("cur_unit", "Contribution per unit today ($)", "money2"),
             ("change", "Change in contribution vs today, 12m ($)", "money0"),
             ("breakeven", "Break-even price ($)", "money2"), ("cur_m", "Margin today", "pct"),
             ("hold_price", "Price to keep today's margin ($)", "money2"),
             ("cur_landed", "Landed cost today ($)", "money2"),
             ("pt_price", "Price with your usual pass-through ($)", "money2"),
             ("pt_unit", "Contribution per unit with pass-through ($)", "money2"),
             ("pt_m", "Margin with pass-through", "pct"), ("pt_contrib", "Contribution with pass-through, 12m ($)", "money0"),
             ("status", "Status", None), ("key", "Key", None)]
    CL = {k: get_column_letter(i) for i, (k, *_r) in enumerate(cin + ccalc, start=1)}
    c_first, c_last = 3, 2 + max(len(cm), 1)
    crng = lambda k: f"Channel_Margins!${CL[k]}${c_first}:${CL[k]}${c_last}"
    cw.cell(row=1, column=1, value="YOUR CHANNEL INPUTS (blue: edit to test)")
    cw.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cin))
    hdr(cw.cell(row=1, column=1))
    cw.cell(row=1, column=len(cin) + 1, value="CALCULATED (live formulas: prices and units held constant unless stated)")
    cw.merge_cells(start_row=1, start_column=len(cin) + 1, end_row=1, end_column=len(cin) + len(ccalc))
    hdr(cw.cell(row=1, column=len(cin) + 1), CALC_HEADER_FILL)
    for i, (k, h, f) in enumerate(cin + ccalc, start=1):
        hdr(cw.cell(row=2, column=i, value=h), HEADER_FILL if i <= len(cin) else CALC_HEADER_FILL)
        cw.column_dimensions[get_column_letter(i)].width = {"scenario": 24, "status": 14, "key": 10}.get(k, 13)
    cw.row_dimensions[2].height = 58
    for idx, x in enumerate(cm):
        n = 3 + idx
        for j, (k, h, f) in enumerate(cin, start=1):
            cell = cw.cell(row=n, column=j, value=x[k])
            cell.font = Font(name=FONT, size=10, color="0000FF" if k not in ("sku", "channel", "scenario") else "000000",
                             bold=(k == "scenario" and x[k] == CURRENT))
            cell.border = BOX
            cell.number_format = NUMFMT[f]
        c = lambda k: f"{CL[k]}{n}"
        cur_key = f'{c("sku")}&"|"&{c("channel")}&"|{CURRENT}"'
        fs = {
            "revenue": f"={c('price')}*{c('units')}",
            "landed": f'=IFERROR(INDEX({lrng("landed")},MATCH({c("sku")}&"|"&{c("scenario")},{lrng("key")},0)),0)',
            "fee_d": f"={c('price')}*N({c('fee')})",
            "unit": f"={c('price')}-{c('landed')}-{c('fee_d')}-N({c('ful')})-N({c('oth')})",
            "m": f'=IF({c("price")}>0,{c("unit")}/{c("price")},"")',
            "contrib": f"={c('unit')}*{c('units')}",
            "cur_unit": f'=IFERROR(INDEX({crng("unit")},MATCH({cur_key},{crng("key")},0)),"")',
            "change": f'=IFERROR(({c("unit")}-{c("cur_unit")})*{c("units")},0)',
            "breakeven": f'=IF(1-N({c("fee")})>0,({c("landed")}+N({c("ful")})+N({c("oth")}))/(1-N({c("fee")})),"")',
            "cur_m": f'=IFERROR(INDEX({crng("m")},MATCH({cur_key},{crng("key")},0)),"")',
            "hold_price": (f'=IFERROR(IF(1-N({c("fee")})-{c("cur_m")}>0,({c("landed")}+N({c("ful")})+N({c("oth")}))'
                           f'/(1-N({c("fee")})-{c("cur_m")}),""),"")'),
            "cur_landed": f'=IFERROR(INDEX({lrng("landed")},MATCH({c("sku")}&"|{CURRENT}",{lrng("key")},0)),0)',
            "pt_price": f"={c('price')}+{A['pass_through']}*MAX(0,{c('landed')}-{c('cur_landed')})",
            "pt_unit": f"={c('pt_price')}-{c('landed')}-{c('pt_price')}*N({c('fee')})-N({c('ful')})-N({c('oth')})",
            "pt_m": f'=IF({c("pt_price")}>0,{c("pt_unit")}/{c("pt_price")},"")',
            "pt_contrib": f"={c('pt_unit')}*{c('units')}",
            "status": f'=IF({c("unit")}<0,"Loses money",IF({c("m")}<{A["margin_floor"]},"Below floor","OK"))',
            "key": f'={c("sku")}&"|"&{c("channel")}&"|"&{c("scenario")}',
        }
        for i, (k, h, f) in enumerate(ccalc):
            cell = cw.cell(row=n, column=len(cin) + 1 + i, value=fs[k])
            cell.font = Font(name=FONT, size=10 if k != "key" else 8, color="000000" if k != "key" else "A6A6A6",
                             bold=(k == "status"))
            cell.border = BOX
            cell.number_format = NUMFMT[f]
    sc = CL["status"]
    for v, color in STATUS_FILL.items():
        cw.conditional_formatting.add(f"{sc}3:{sc}{c_last}",
                                      FormulaRule(formula=[f'{sc}3="{v}"'], fill=PatternFill("solid", fgColor=color)))
    cw.conditional_formatting.add(f"{CL['change']}3:{CL['change']}{c_last}",
                                  FormulaRule(formula=[f"AND(ISNUMBER({CL['change']}3),{CL['change']}3<0)"],
                                              font=Font(color="C00000")))
    cw.auto_filter.ref = f"A2:{CL['key']}{c_last}"

    # ---------------- SKU_Impact
    si = wb.create_sheet("SKU_Impact", 0)
    si.freeze_panes = "C4"
    si["A1"] = "Per SKU: landed cost and 12-month contribution under each scenario (live formulas)"
    si["A1"].font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
    fixed = [("SKU", 13), ("Product name", 26), ("Country of origin", 12), ("Landed cost today ($)", 13),
             ("Contribution today, 12m ($)", 14)]
    for j, (h, w) in enumerate(fixed, start=1):
        hdr(si.cell(row=3, column=j, value=h))
        si.column_dimensions[get_column_letter(j)].width = w
    per = [("Landed cost ($)", "money2"), ("Landed cost change", "pct"), ("Contribution change, 12m ($)", "money0"),
           ("Channels below floor or losing", "num0")]
    col = len(fixed) + 1
    sc_cols = {}
    for nme in names:
        si.cell(row=2, column=col, value=nme)
        si.merge_cells(start_row=2, start_column=col, end_row=2, end_column=col + len(per) - 1)
        hdr(si.cell(row=2, column=col), CALC_HEADER_FILL)
        for j, (h, f) in enumerate(per):
            hdr(si.cell(row=3, column=col + j, value=h), CALC_HEADER_FILL)
            si.column_dimensions[get_column_letter(col + j)].width = 13
        sc_cols[nme] = col
        col += len(per)
    si.row_dimensions[3].height = 58
    cur_rows = [x for x in lc if x["scenario"] == CURRENT]
    worst = min(summ[1:], key=lambda s: s["change"])["scenario"] if len(summ) > 1 else None
    impact = {}
    for x in cm:
        if x["scenario"] == worst:
            impact[x["sku"]] = impact.get(x["sku"], 0.0) + x["change"]
    cur_rows.sort(key=lambda x: impact.get(x["sku"], 0.0))
    s_last = 3 + max(len(cur_rows), 1)
    for idx, x in enumerate(cur_rows):
        n = 4 + idx
        sku_ref = f"$A{n}"
        si.cell(row=n, column=1, value=x["sku"])
        si.cell(row=n, column=2, value=x["name"])
        si.cell(row=n, column=3, value=x["origin"])
        si.cell(row=n, column=4, value=f'=IFERROR(INDEX({lrng("landed")},MATCH({sku_ref}&"|{CURRENT}",{lrng("key")},0)),"")')
        si.cell(row=n, column=5, value=f'=SUMIFS({crng("contrib")},{crng("sku")},{sku_ref},{crng("scenario")},"{CURRENT}")')
        for nme, c0 in sc_cols.items():
            key = f'{sku_ref}&"|{nme}"'
            si.cell(row=n, column=c0, value=f'=IFERROR(INDEX({lrng("landed")},MATCH({key},{lrng("key")},0)),"")')
            si.cell(row=n, column=c0 + 1, value=f'=IFERROR(INDEX({lrng("chg_pct")},MATCH({key},{lrng("key")},0)),"")')
            si.cell(row=n, column=c0 + 2, value=f'=SUMIFS({crng("change")},{crng("sku")},{sku_ref},{crng("scenario")},"{nme}")')
            si.cell(row=n, column=c0 + 3, value=(f'=COUNTIFS({crng("sku")},{sku_ref},{crng("scenario")},"{nme}",'
                                                 f'{crng("status")},"<>OK")'))
        for j in range(1, col):
            cell = si.cell(row=n, column=j)
            cell.font = Font(name=FONT, size=10)
            cell.border = BOX
            if j == 4:
                cell.number_format = NUMFMT["money2"]
            elif j == 5:
                cell.number_format = NUMFMT["money0"]
            elif j > 5:
                cell.number_format = NUMFMT[per[(j - 6) % len(per)][1]]
    for nme, c0 in sc_cols.items():
        L2 = get_column_letter(c0 + 2)
        si.conditional_formatting.add(f"{L2}4:{L2}{s_last}",
                                      FormulaRule(formula=[f"AND(ISNUMBER({L2}4),{L2}4<0)"], font=Font(color="C00000")))
        L3 = get_column_letter(c0 + 3)
        si.conditional_formatting.add(f"{L3}4:{L3}{s_last}",
                                      FormulaRule(formula=[f"{L3}4>0"], fill=PatternFill("solid", fgColor="FFEB9C")))
    si.auto_filter.ref = f"A3:{get_column_letter(col - 1)}{s_last}"

    # ---------------- Summary
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Tariff & Landed Cost Scenarios"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = f"{brand}  ·  data as of {as_of:%b %d, %Y}  ·  prices and units held at today's levels"
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = ("Duty rates are your own inputs, not looked up or confirmed. Confirm HTS codes and rates with a licensed "
                "customs broker before acting. Not legal or customs advice.")
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    heads = ["Scenario", "Contribution, 12m ($)", "Change vs today ($)", "Change vs today (%)", "Contribution margin",
             "Hit in the first 12 months ($)", "Contribution with your usual pass-through ($)",
             "Change with pass-through ($)", "SKU-channels losing money", "SKU-channels below floor",
             "SKUs with landed cost up at least the flag %"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    allnames = [CURRENT] + names
    tot_rev = f"SUMIF({crng('scenario')},\"{CURRENT}\",{crng('revenue')})"
    for i, nme in enumerate(allnames, start=6):
        sm.cell(row=i, column=1, value=nme)
        sm.cell(row=i, column=2, value=f'=SUMIF({crng("scenario")},A{i},{crng("contrib")})')
        sm.cell(row=i, column=3, value=f"=B{i}-$B$6")
        sm.cell(row=i, column=4, value=f"=IFERROR(C{i}/$B$6,0)")
        sm.cell(row=i, column=5, value=f"=IFERROR(B{i}/{tot_rev},0)")
        sm.cell(row=i, column=6, value=f"=C{i}*MAX(0,12-{A['cover_months']})/12")
        sm.cell(row=i, column=7, value=f'=SUMIF({crng("scenario")},A{i},{crng("pt_contrib")})')
        sm.cell(row=i, column=8, value=f"=G{i}-$B$6")
        sm.cell(row=i, column=9, value=f'=COUNTIFS({crng("scenario")},A{i},{crng("status")},"Loses money")')
        sm.cell(row=i, column=10, value=f'=COUNTIFS({crng("scenario")},A{i},{crng("status")},"Below floor")')
        sm.cell(row=i, column=11, value=(f'=IF(A{i}="{CURRENT}",0,COUNTIFS({lrng("scenario")},A{i},'
                                         f'{lrng("chg_pct")},">="&{A["landed_jump"]}))'))
        for j in range(1, len(heads) + 1):
            cell = sm.cell(row=i, column=j)
            cell.font = Font(name=FONT, size=10, bold=(j == 1 or nme == CURRENT))
            cell.border = BOX
            cell.number_format = {4: "0.0%", 5: "0.0%", 9: "#,##0", 10: "#,##0", 11: "#,##0"}.get(
                j, "$#,##0;($#,##0)") if j > 1 else "General"
    last_s = 5 + len(allnames)
    sm.conditional_formatting.add(f"C6:C{last_s}", FormulaRule(formula=["C6<0"], font=Font(color="C00000")))
    sm.conditional_formatting.add(f"F6:F{last_s}", FormulaRule(formula=["F6<0"], font=Font(color="C00000")))
    sm.conditional_formatting.add(f"H6:H{last_s}", FormulaRule(formula=["H6<0"], font=Font(color="C00000")))
    sm.row_dimensions[5].height = 62
    g0 = last_s + 2
    sm.cell(row=g0, column=1, value="How to read this").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    guide = [
        "Landed cost = factory / FOB cost + inbound freight + duty (on the FOB cost) + brokerage & entry fees + receiving & storage.",
        "Contribution = net price - landed cost - channel fees - fulfillment - other variable costs, times 12 months of units.",
        "Change vs today assumes you keep today's prices and sell the same units. It is the full yearly effect once the new rate applies.",
        f"Hit in the first 12 months: stock you already hold or have on the water paid today's duty, so only "
        f"{max(0.0, 12 - pmap['cover_months']):g} of the first 12 months feel the new rate (your answer: "
        f"{pmap['cover_months']:g} months of stock).",
        f"With pass-through: price rises by {pmap['pass_through']:.0%} of any extra landed cost (your answer); prices are not cut "
        f"when costs fall. Units are held constant, so this is the best case for the price you raise.",
        f"Below floor = contribution margin under {pmap['margin_floor']:.0%} (your answer). Loses money = negative contribution per unit.",
        "SKU_Impact shows each SKU across scenarios, worst first. Channel_Margins has break-even prices and the price needed "
        "to keep today's margin. Landed_Cost shows the cost build per unit.",
        "Changing a blue value updates everything. Changing the scenario rules themselves (Scenarios tab of your input) needs a rerun.",
    ]
    for i, t in enumerate(guide, start=g0 + 1):
        sm.cell(row=i, column=1, value="•  " + t).font = Font(name=FONT, size=10)
    sm.column_dimensions["A"].width = 30
    for j in range(2, len(heads) + 1):
        sm.column_dimensions[get_column_letter(j)].width = 15

    # ---------------- Scenarios (reference)
    ss = wb.create_sheet("Scenarios")
    ss.sheet_view.showGridLines = False
    ss["A1"] = "Scenario rules as entered (applied top to bottom within each scenario; edit your input file and rerun to change)"
    ss["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    for j, (k, h, *_r) in enumerate(SCENARIO_COLUMNS, start=1):
        hdr(ss.cell(row=3, column=j, value=h))
        ss.column_dimensions[get_column_letter(j)].width = 26 if k in ("scenario", "skus") else 15
    for i, s in enumerate(scen, start=4):
        for j, (k, *_r) in enumerate(SCENARIO_COLUMNS, start=1):
            cell = ss.cell(row=i, column=j, value=s.get(k))
            cell.font = Font(name=FONT, size=10)
            cell.border = BOX
            if k in PCT_FIELDS:
                cell.number_format = "0.0%"
            elif k == "freight_change":
                cell.number_format = "$#,##0.00"
    matched = {s["scenario"]: s["matched"] for s in summ}
    r0 = 5 + len(scen)
    ss.cell(row=r0, column=1, value="SKUs changed by each scenario").font = Font(name=FONT, bold=True, size=10)
    for i, nme in enumerate(names, start=r0 + 1):
        n_sku = len({x["sku"] for x in lc if x["scenario"] == nme and x["changed"]})
        ss.cell(row=i, column=1, value=nme).font = Font(name=FONT, size=10)
        ss.cell(row=i, column=2, value=n_sku).font = Font(name=FONT, size=10)
    ss.row_dimensions[3].height = 46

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
        if key == "margin_floor":
            c.number_format = "0.0%"
        if key in profile.get("_defaulted", []):
            sp.cell(row=i, column=3, value="(not answered; default used)").font = Font(name=FONT, size=9, italic=True, color="C00000")
        sp.row_dimensions[i].height = 32
    sp.column_dimensions["A"].width = 90
    sp.column_dimensions["B"].width = 36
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
    "Landed cost per unit = factory / FOB cost + inbound freight + duty + brokerage & entry fees + receiving & storage.",
    "Duty per unit = factory / FOB cost x (general duty rate + additional tariffs). Rates are added, as stacked tariffs usually are; "
    "if your broker calculates a stack differently, enter the effective combined rate as the additional tariff.",
    "Contribution per unit = net selling price - landed cost - channel fees (% of price) - fulfillment - other variable costs.",
    "Scenarios start from today's inputs for each SKU and apply each matching rule top to bottom: set the additional tariff, "
    "add or subtract points, set the general rate, move origin, change factory cost and freight.",
    "Break-even price = (landed cost + fulfillment + other) / (1 - channel fee %). Price to keep today's margin divides by "
    "(1 - channel fee % - today's margin) instead.",
    "Dollar impact = change in contribution per unit x 12 months of units. The first-12-month figure scales it by the months "
    "not covered by stock already landed.",
]
CAVEATS = [
    "Duty rates are your inputs. This skill does not look up, confirm or classify anything. Confirm HTS codes, rates and any "
    "exclusions with a licensed customs broker before acting. This is not legal or customs advice.",
    "Prices and units are held at today's levels. A competitor facing the same tariff may raise prices too, or customers may buy less "
    "if you do; neither is modelled.",
    "Duty is charged on the factory / FOB cost. If your declared customs value differs (assists, royalties, a different Incoterm), "
    "put the declared value in the FOB column.",
    "Some fees scale with value (for example the merchandise processing fee); here fees per unit stay fixed across scenarios.",
    "Origin moves assume the new origin is accepted for customs. Rules of origin depend on where the product is substantially "
    "transformed, not where it ships from.",
    "Timing is simplified: the new rate is assumed to apply from the day the stock you hold today runs out.",
    "Cash effects are not shown: duty is paid at entry, months before the unit sells, so higher duty also ties up more cash.",
]
NOT_INCLUDED = [
    "Are the HTS codes and duty rates on our entries right, and do any exclusions or trade-agreement rates apply? "
    "(Classification rulings need a licensed customs broker; this skill uses your rates as given.)",
    "Can we recover any duty already paid, through duty drawback, refunds, a foreign-trade zone or first-sale valuation? "
    "(Not covered here.)",
    "What would each supplier accept: shared cost, a price cut, longer terms? (Supplier negotiation is not covered.)",
    "What would an alternate origin really cost all in: firm quotes, lead time, MOQs, quality risk and the extra stock we'd "
    "carry during the switch?",
    "How much can we raise prices on each channel without losing volume, and where should prices move first?",
    "Do any of these moves raise legal or compliance questions, such as rules of origin or transshipment? (This is not legal advice.)",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this skill does not include (questions a deeper analysis would answer)", NOT_INCLUDED),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, names, lc, cm, summ, a, profile, params, brand, as_of, rev, base_c):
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
    top_n = int(a.get("top_n", 10))
    name = {x["sku"]: x["name"] for x in lc if x["scenario"] == CURRENT}
    origin = {x["sku"]: x["origin"] for x in lc if x["scenario"] == CURRENT}
    L = {(x["sku"], x["scenario"]): x for x in lc}

    t = doc.add_paragraph()
    run = t.add_run("Tariff & Landed Cost Scenarios")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  data as of {as_of:%B %d, %Y}  ·  duty rates as entered by you, not confirmed")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    n_sku = len({x["sku"] for x in lc})
    lines = [f"Today, {n_sku} SKUs earn {money(base_c)} a year in contribution after landed cost and channel costs "
             f"({pct(base_c / rev if rev else 0)} of {money(rev)} revenue)."]
    scen_s = summ[1:]
    if scen_s:
        worst = min(scen_s, key=lambda s: s["change"])
        best = max(scen_s, key=lambda s: s["change"])
        if worst["change"] < 0:
            lines.append(
                f"The worst case tested, '{worst['scenario']}', costs {money(-worst['change'])} a year "
                f"({signed_pct(worst['change_pct'])} of contribution) at today's prices. Because about "
                f"{pm['cover_months']:g} months of stock already paid today's duty, roughly {money(-worst['first12'])} of "
                f"that lands in the next 12 months.")
            lines.append(
                f"Passing on {pm['pass_through']:.0%} of the cost rise, as you usually can, cuts the yearly hit to "
                f"{money(-worst['pt_change'])}, if units hold.")
            new_bad = [r for r in cm if r["scenario"] == worst["scenario"] and r["status"] != "OK"
                       and L.get((r["sku"], CURRENT)) and _status_today(cm, r) == "OK"]
            if new_bad:
                lines.append(f"In that case {len(new_bad)} SKU-channel(s) that are healthy today fall below your "
                             f"{pm['margin_floor']:.0%} margin floor or start losing money (section 4).")
        if best["change"] > 0:
            lines.append(f"The best case, '{best['scenario']}', adds {money(best['change'])} a year.")
    already = [r for r in cm if r["scenario"] == CURRENT and r["status"] != "OK"]
    if already:
        lines.append(f"{len(already)} SKU-channel(s) are already below the floor or losing money at today's rates "
                     f"(section 5): tariffs are not their only problem.")
    if not pm["rates_confirmed"]:
        lines.append("Your duty rates are estimates, not taken from entry summaries. Confirm them with a broker before "
                     "acting on these numbers.")
    for l in lines:
        doc.add_paragraph(l)

    # 2 Scenarios compared
    doc.add_heading("2. Scenarios compared", level=1)
    table(["Scenario", "Contribution, 12m", "Change", "First 12 months", "With pass-through", "Losing money",
           "Below floor"],
          [[s["scenario"], money(s["contribution"]), money(s["change"]) + f" ({signed_pct(s['change_pct'])})",
            money(s["first12"]), money(s["pt_change"]), s["losing"], s["below"]] for s in summ],
          [1.7, 1.0, 1.2, 0.9, 0.9, 0.6, 0.6])

    # 3 Hardest hit
    if scen_s:
        worst = min(scen_s, key=lambda s: s["change"])
        doc.add_heading(f"3. SKUs hit hardest in '{worst['scenario']}'", level=1)
        per_sku = {}
        for r in cm:
            if r["scenario"] == worst["scenario"]:
                per_sku[r["sku"]] = per_sku.get(r["sku"], 0.0) + r["change"]
        hit = sorted([k for k, v in per_sku.items() if v < 0], key=lambda k: per_sku[k])[:top_n]
        if hit:
            table(["SKU", "Origin", "Landed cost today", "Landed cost in scenario", "Change", "Contribution change, 12m"],
                  [[f"{k}\n{name[k][:30]}", origin[k], money2(L[(k, CURRENT)]["landed"]),
                    money2(L[(k, worst['scenario'])]["landed"]), signed_pct(L[(k, worst['scenario'])]["chg_pct"]),
                    money(per_sku[k])] for k in hit],
                  [1.8, 0.8, 1.0, 1.0, 0.7, 1.2])
        else:
            doc.add_paragraph("No SKU loses contribution in this scenario.")

    # 4 Newly at risk
    doc.add_heading("4. SKU-channels that turn unprofitable or fall below your floor", level=1)
    risk = [r for r in cm if r["scenario"] != CURRENT and r["status"] != "OK" and _status_today(cm, r) == "OK"]
    risk.sort(key=lambda r: (r["scenario"] != (min(scen_s, key=lambda s: s["change"])["scenario"] if scen_s else ""),
                             r["m"]))
    if risk:
        table(["SKU / channel", "Scenario", "Margin today", "Margin then", "Price today", "Break-even price",
               "Price to keep today's margin"],
              [[f"{r['sku']} / {r['channel']}", r["scenario"], pct(r["cur_m"]), pct(r["m"]), money2(r["price"]),
                money2(r["breakeven"]) if r["breakeven"] else "-",
                (money2(r["hold_price"]) + f" ({signed_pct(r['hold_price'] / r['price'] - 1)})") if r["hold_price"] else "-"]
               for r in risk[:top_n * 2]],
              [1.5, 1.4, 0.7, 0.7, 0.8, 0.8, 1.2])
        if len(risk) > top_n * 2:
            doc.add_paragraph(f"... and {len(risk) - top_n * 2} more on the Channel_Margins tab (filter Status).")
    else:
        doc.add_paragraph("None: every SKU-channel that is healthy today stays above your floor in every scenario tested.")

    # 5 Already below floor
    doc.add_heading("5. Already below your floor today", level=1)
    if already:
        already.sort(key=lambda r: r["m"])
        table(["SKU / channel", "Margin today", "Price", "Break-even price", "Status"],
              [[f"{r['sku']} / {r['channel']}", pct(r["m"]), money2(r["price"]),
                money2(r["breakeven"]) if r["breakeven"] else "-", r["status"]] for r in already[:top_n]],
              [2.2, 0.9, 0.9, 1.1, 1.1])
        doc.add_paragraph("These need attention whatever happens to tariffs: price, channel fees, fulfillment or the "
                          "product cost itself.")
    else:
        doc.add_paragraph("None.")

    # 6 Profile
    doc.add_heading("6. How your answers shaped this", level=1)
    items = [
        f"Pass-through '{profile.get('pass_through', 'About half')}': the 'with pass-through' figures raise price by "
        f"{pm['pass_through']:.0%} of the extra landed cost, holding units steady.",
        f"{pm['cover_months']:g} months of stock already landed: the first-12-month hit is "
        f"{max(0.0, 12 - pm['cover_months']) / 12:.0%} of the yearly figure.",
        f"Margin floor {pm['margin_floor']:.0%}: SKU-channels under it are flagged 'Below floor'.",
        f"Duty rates from: {profile.get('rate_source', 'not stated')}.",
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


def _status_today(cm, r):
    for x in cm:
        if x["sku"] == r["sku"] and x["channel"] == r["channel"] and x["scenario"] == CURRENT:
            return x["status"]
    return None


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("out_dir", nargs="?")
    ap.add_argument("--profile", help="JSON file with profile answers (overrides the Brand_Profile tab)")
    ap.add_argument("--brand", default="Your brand")
    ap.add_argument("--as-of", help="Date of the data, YYYY-MM-DD (default today)")
    ap.add_argument("--check-only", action="store_true")
    args = ap.parse_args()

    skus, chans, scen, assumptions, profile, missing, norm = read_input(args.input)
    warnings = data_checks(skus, chans, scen, missing, norm)
    if args.check_only:
        print(json.dumps({"skus": len(skus), "channel_rows": len(chans),
                          "channels": sorted({c["channel"] for c in chans}),
                          "origins": sorted({k["origin"] for k in skus}),
                          "scenarios": list(dict.fromkeys(s["scenario"] for s in scen)),
                          "warnings": warnings}, indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not any(_num(k.get("fob_cost")) > 0 for k in skus):
        print(json.dumps({"error": "No usable SKU rows on SKU_Costs (rows starting with EXAMPLE are skipped; "
                                   "factory / FOB cost is required)."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()

    names, lc, cm, summ, rev, base_c = compute(skus, chans, scen, p)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Tariff_scenarios_results.xlsx")
    memo = os.path.join(args.out_dir, "Tariff_scenarios_memo.docx")
    write_workbook(xlsx, skus, scen, names, lc, cm, summ, assumptions, profile, params, args.brand, as_of)
    write_memo(memo, names, lc, cm, summ, assumptions, profile, params, args.brand, as_of, rev, base_c)

    r2 = lambda v: round(v, 4) if isinstance(v, float) else v
    out = {"workbook": xlsx, "memo": memo, "skus": len({x["sku"] for x in lc}), "revenue_12m": round(rev, 2),
           "contribution_today": round(base_c, 2), "warnings": warnings, "defaulted_answers": profile["_defaulted"],
           "parameters": {k: r2(v) for k, v in p.items()}, "scenarios": []}
    for s in summ:
        rows = [r for r in cm if r["scenario"] == s["scenario"]]
        newly = [f"{r['sku']} / {r['channel']}: {r['status']} ({pct(r['cur_m'])} -> {pct(r['m'])}; "
                 f"break-even {money2(r['breakeven']) if r['breakeven'] else '-'})"
                 for r in rows if s["scenario"] != CURRENT and r["status"] != "OK" and _status_today(cm, r) == "OK"]
        out["scenarios"].append({
            "scenario": s["scenario"], "contribution": round(s["contribution"]), "change": round(s["change"]),
            "change_pct": r2(s["change_pct"]), "first_12_months": round(s["first12"]),
            "change_with_pass_through": round(s["pt_change"]), "losing_money": s["losing"], "below_floor": s["below"],
            "skus_landed_up_flag": s["jump"], "newly_at_risk": newly[:20],
        })
    print(json.dumps(out, indent=2, default=str))


if __name__ == "__main__":
    main()
