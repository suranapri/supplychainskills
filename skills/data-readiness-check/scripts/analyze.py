"""Data Readiness Check: is product data good enough to make supply chain decisions?

Reads the filled input template, applies the brand's profile answers, and writes:
  1. <out_dir>/Data_readiness_results.xlsx  live, formula-driven workbook
  2. <out_dir>/Data_readiness_memo.docx     short memo: readiness by decision, fix list, caveats
and prints a JSON summary to stdout.

Usage:
    python analyze.py INPUT.xlsx OUT_DIR [--profile profile.json] [--brand "Brand name"] [--as-of YYYY-MM-DD]
    python analyze.py INPUT.xlsx --check-only      # data checks only, prints JSON warnings

profile.json (optional) overrides answers on the Brand_Profile tab, e.g.
    {"urgent": "Amazon fees", "system": "Shopify", "imports": "Yes, most of them", ...}
"""
import argparse
import datetime as dt
import json
import os
import re
import sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from schema import (AREAS, FIELD_LABEL, FIELDS, ITEM_COLUMNS, PROFILE_QUESTIONS, SALES_COLUMNS,
                    TEMPLATE_ASSUMPTIONS, URGENT_TO_AREA, derive_parameters)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
WORK_HEADER_FILL = PatternFill("solid", fgColor="7F7F7F")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0.####", "date": "yyyy-mm-dd"}
STATUS_FILL = {"OK": "C6EFCE", "Missing": "F8CBAD", "Check": "FFEB9C", "n/a": "EDEDED"}
BAND_FILL = {"Ready": "C6EFCE", "Usable with caveats": "FFEB9C", "Not ready": "F8CBAD"}
DOMESTIC = {"US", "USA", "UNITED STATES", "UNITED STATES OF AMERICA"}
BAD_ORIGIN = {"NA", "N/A", "TBD", "TBC", "UNKNOWN"}
IDENTITY_ISSUES = ["Not in item master", "Duplicate record", "Shared barcode",
                   "Possible duplicate (SKU spelling)", "Possible duplicate (same name)", "No sales in 12 months"]
IDENTITY_OK = {"OK", "No sales in 12 months"}

# what to do, per field and status
FIX_TEXT = {
    ("cost", "Missing"): "Add unit cost (landed if known, otherwise supplier cost) from the latest PO or supplier invoice.",
    ("cost", "Check"): "Confirm cost is per sellable unit, not per case or set, and that list price is current.",
    ("price", "Missing"): "Add the current list price, so cost can be sanity-checked.",
    ("weight", "Missing"): "Weigh one packaged unit, or copy the weight your 3PL or Amazon measured.",
    ("weight", "Check"): "Check the unit of measure (kg vs lb, oz vs lb) and that this is a unit weight, not a carton.",
    ("dims", "Missing"): "Measure one packaged unit (L x W x H), or copy what your 3PL or Amazon measured.",
    ("dims", "Check"): "Check cm vs inches and unit vs carton dims; then compare with what Amazon or your 3PL measured.",
    ("lead", "Missing"): "Add supplier lead time from recent POs (PO date to received date), not a quote.",
    ("lead", "Check"): "Check for a typo or weeks entered as days.",
    ("origin", "Missing"): "Add country of origin from the commercial invoice or customs entry.",
    ("origin", "Check"): "Replace placeholders (TBD, N/A) with the actual country of origin.",
    ("hts", "Missing"): "Copy the HTS code from your last customs entry for this item, or ask your customs broker.",
    ("hts", "Check"): "Use the full 10-digit code from your customs entry; short or malformed codes can't be priced.",
    ("case_pack", "Missing"): "Add units per master carton from the supplier's packing list.",
    ("case_pack", "Check"): "Case pack should be a whole number of units.",
    ("moq", "Missing"): "Add the supplier's minimum order quantity from the price sheet or PO terms.",
}
IDENTITY_FIX = {
    "Not in item master": "Create the item record, or correct the channel SKU to match the existing record.",
    "Duplicate record": "Merge the duplicate item records into one, keeping the correct cost and attributes.",
    "Shared barcode": "Give each SKU its own barcode, or merge the records if they are the same product.",
    "Possible duplicate (SKU spelling)": "Check whether these are the same product; if so, merge and keep one spelling.",
    "Possible duplicate (same name)": "Check whether these are the same product; if not, make the names distinct.",
    "No sales in 12 months": "Mark as discontinued or archive, so it stops cluttering planning and reports.",
}


# --------------------------------------------------------------------------- helpers
def n(v):
    """Numeric value the way Excel's N() sees it: numbers count, text and blanks are 0."""
    if isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0


def s(v):
    return "" if v is None else str(v)


def upper_trim(v):
    return " ".join(s(v).split()).upper()


def sku_key(v):
    return upper_trim(v)


def sku_norm(v):
    return re.sub(r"[-_ ./]", "", sku_key(v))


def hts_digits(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return str(int(round(v)))
    return s(v).strip().replace(".", "").replace(" ", "")


def money(v):
    return f"${v:,.0f}" if v >= 0 else f"-${-v:,.0f}"


def pct(v, d=0):
    return f"{v:.{d}%}" if isinstance(v, (int, float)) else "-"


def num_as_text(v):
    if not isinstance(v, str):
        return False
    try:
        float(v.replace(",", "").strip())
        return v.strip() != ""
    except ValueError:
        return False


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
    items, item_cols = _read_table(wb["Item_Master"], ITEM_COLUMNS)
    sales, sales_cols = _read_table(wb["Sales"], SALES_COLUMNS)
    for r in sales:
        r["channel"] = str(r.get("channel") or "").strip() or "(blank)"

    assumptions = {k: d for k, _, d, _, _ in TEMPLATE_ASSUMPTIONS}
    if "Assumptions" in wb.sheetnames:
        for r in wb["Assumptions"].iter_rows(min_row=5, values_only=True):
            if len(r) >= 4 and r[3] in assumptions and isinstance(r[1], (int, float)):
                assumptions[r[3]] = float(r[1])

    profile = {}
    if "Brand_Profile" in wb.sheetnames:
        for r in wb["Brand_Profile"].iter_rows(min_row=5, values_only=True):
            if len(r) >= 5 and r[4] and r[2] not in (None, ""):
                profile[r[4]] = r[2]
    missing_cols = [h for k, h, req, _ in ITEM_COLUMNS if req and k not in item_cols] + \
                   [h for k, h, req, _ in SALES_COLUMNS if req and k not in sales_cols]
    absent = [h for k, h, req, _ in ITEM_COLUMNS if not req and k not in item_cols]
    return items, sales, assumptions, profile, missing_cols, absent


def data_checks(items, sales, missing_cols, absent):
    """Problems with the file itself (not with the data quality being measured)."""
    w = []
    if missing_cols:
        w.append("Required columns not found (check header names): " + ", ".join(missing_cols))
    if absent:
        w.append("Columns not in the file, so every SKU will show them as missing: " + ", ".join(absent)
                 + ". If you hold this data elsewhere, add the column before running.")
    if not items:
        w.append("No SKU rows found on Item_Master (rows starting with EXAMPLE are skipped).")
    if not sales:
        w.append("No rows found on Sales. Readiness is weighted by revenue, so every score will show n/a.")
    seen, dups = set(), set()
    for r in sales:
        k = (sku_key(r["sku"]), r["channel"].lower())
        if k in seen:
            dups.add(f"{r['sku']} / {r['channel']}")
        seen.add(k)
    if dups:
        w.append("Duplicate SKU + channel rows on Sales (they will be added together): " + ", ".join(sorted(dups)[:10]))
    for r in sales:
        if num_as_text(r.get("revenue_12m")) or num_as_text(r.get("units_12m")):
            w.append(f"{r['sku']} / {r['channel']}: units or revenue stored as text; they count as 0. Convert to numbers.")
        elif n(r.get("units_12m")) > 0 and n(r.get("revenue_12m")) <= 0:
            w.append(f"{r['sku']} / {r['channel']}: units but no revenue.")
    text_nums = Counter()
    for r in items:
        for k in ("price", "unit_cost", "weight", "length", "width", "height", "lead_time", "case_pack", "moq"):
            if num_as_text(r.get(k)):
                text_nums[k] += 1
    for k, c in text_nums.items():
        w.append(f"{c} Item_Master value(s) in '{dict((a, b) for a, b, *_ in ITEM_COLUMNS)[k]}' are numbers stored as text. "
                 "They count as missing until converted to numbers.")
    weights = sorted(n(r.get("weight")) for r in items if n(r.get("weight")) > 0)
    if len(weights) >= 5 and weights[len(weights) // 2] > 50:
        w.append(f"Typical unit weight is {weights[len(weights) // 2]:,.0f}. If your file is in grams or ounces "
                 "(Shopify exports grams), convert to lb or kg before running.")
    return w


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def field_statuses(r, a, p):
    o = upper_trim(r.get("origin"))
    cost, price, asp = n(r.get("unit_cost")), n(r.get("price")), r.get("asp") or 0.0
    st = {}
    if cost <= 0:
        st["cost"] = "Missing"
    elif price > 0 and cost >= price * a["cost_price_max"]:
        st["cost"] = "Check"
    elif price > 0 and cost < price * a["cost_price_min"]:
        st["cost"] = "Check"
    elif asp > 0 and cost >= asp:
        st["cost"] = "Check"
    else:
        st["cost"] = "OK"
    st["price"] = "Missing" if price <= 0 else "OK"
    wt = n(r.get("weight"))
    st["weight"] = "Missing" if wt <= 0 else ("Check" if wt * p["weight_factor"] > a["max_weight_lb"] else "OK")
    L, W, H = n(r.get("length")), n(r.get("width")), n(r.get("height"))
    df = p["dim_factor"]
    if min(L, W, H) <= 0:
        st["dims"] = "Missing"
    elif max(L, W, H) * df > a["max_dim_in"]:
        st["dims"] = "Check"
    elif wt > 0 and L * W * H * df ** 3 / a["dim_divisor"] > wt * p["weight_factor"] * a["dim_ratio_max"]:
        st["dims"] = "Check"
    else:
        st["dims"] = "OK"
    lt = n(r.get("lead_time"))
    st["lead"] = "Missing" if lt <= 0 else ("Check" if lt * p["lead_factor"] > a["max_lead_days"] else "OK")
    if p["imports"] == 0:
        st["origin"] = "n/a"
    elif o == "":
        st["origin"] = "Missing"
    elif len(o) < 2 or o in BAD_ORIGIN:
        st["origin"] = "Check"
    else:
        st["origin"] = "OK"
    hd = hts_digits(r.get("hts"))
    numeric = isinstance(r.get("hts"), (int, float)) and not isinstance(r.get("hts"), bool)
    if p["imports"] == 0 or o in DOMESTIC:
        st["hts"] = "n/a"
    elif hd == "":
        st["hts"] = "Missing"
    elif hd.isdigit() and (len(hd) in (6, 8, 10) or (numeric and len(hd) in (5, 7, 9))):
        st["hts"] = "OK"
    else:
        st["hts"] = "Check"
    cp = n(r.get("case_pack"))
    st["case_pack"] = "Missing" if cp <= 0 else ("Check" if cp != int(cp) else "OK")
    st["moq"] = "Missing" if n(r.get("moq")) <= 0 else "OK"
    return st


def compute(items, sales, a, p):
    # sales by SKU key
    rev, amz, units = defaultdict(float), defaultdict(float), defaultdict(float)
    first_spelling = {}
    for r in sales:
        k = sku_key(r["sku"])
        first_spelling.setdefault(k, r["sku"])
        rev[k] += n(r.get("revenue_12m"))
        units[k] += n(r.get("units_12m"))
        if "amazon" in r["channel"].lower():
            amz[k] += n(r.get("revenue_12m"))
    total_rev = sum(rev.values())
    total_amz = sum(amz.values())

    rows = []
    seen = Counter()
    for it in items:
        k = sku_key(it["sku"])
        seen[k] += 1
        x = dict(it)
        x.update(key=k, norm=sku_norm(it["sku"]), name_n=upper_trim(it.get("name")), in_master="Yes", match_note=None)
        first = seen[k] == 1
        x["rev"] = rev.get(k, 0.0) if first else 0.0
        x["amz_rev"] = amz.get(k, 0.0) if first else 0.0
        x["asp"] = rev[k] / units[k] if units.get(k, 0) > 0 else None
        rows.append(x)
    master_keys = {x["key"] for x in rows}
    master_by_norm = defaultdict(list)
    for x in rows:
        master_by_norm[x["norm"]].append(x["sku"])
    for k in rev:
        if k in master_keys:
            continue
        sku = first_spelling[k]
        cand = sorted({c for c in master_by_norm.get(sku_norm(sku), [])})
        x = {"sku": sku, "key": k, "norm": sku_norm(sku), "name_n": "", "in_master": "No",
             "match_note": ("Probably " + ", ".join(cand) + " (spelled differently)") if cand else None,
             "rev": rev[k], "amz_rev": amz.get(k, 0.0), "asp": rev[k] / units[k] if units[k] > 0 else None}
        rows.append(x)

    # identity
    key_count = Counter(x["key"] for x in rows if x["in_master"] == "Yes")
    sku_of = {}
    for x in rows:
        sku_of.setdefault(x["key"], x["sku"])
    upc_keys, norm_keys, name_keys = defaultdict(set), defaultdict(set), defaultdict(set)
    for x in rows:
        if x["in_master"] != "Yes":
            continue
        u = s(x.get("upc")).strip()
        if u:
            upc_keys[u].add(x["key"])
        norm_keys[x["norm"]].add(x["key"])
        if x["name_n"]:
            name_keys[x["name_n"]].add(x["key"])
    for x in rows:
        if x["in_master"] == "No":
            x["identity"] = "Not in item master"
        elif key_count[x["key"]] > 1:
            x["identity"] = "Duplicate record"
            x["match_note"] = f"Appears {key_count[x['key']]} times in the item master"
        elif s(x.get("upc")).strip() and len(upc_keys[s(x.get("upc")).strip()] - {x["key"]}) > 0:
            x["identity"] = "Shared barcode"
            x["match_note"] = "Same barcode as " + ", ".join(sorted(sku_of[k] for k in upc_keys[s(x.get("upc")).strip()] - {x["key"]}))
        elif len(norm_keys[x["norm"]] - {x["key"]}) > 0:
            x["identity"] = "Possible duplicate (SKU spelling)"
            x["match_note"] = "Similar to " + ", ".join(sorted(sku_of[k] for k in norm_keys[x["norm"]] - {x["key"]}))
        elif x["name_n"] and len(name_keys[x["name_n"]] - {x["key"]}) > 0:
            x["identity"] = "Possible duplicate (same name)"
            x["match_note"] = "Same name as " + ", ".join(sorted(sku_of[k] for k in name_keys[x["name_n"]] - {x["key"]}))
        elif x["rev"] <= 0 and upper_trim(x.get("status")) != "DISCONTINUED":
            x["identity"] = "No sales in 12 months"
        else:
            x["identity"] = "OK"
        x["st"] = field_statuses(x, a, p)
        ok = lambda f: x["st"][f] in ("OK", "n/a")
        x["flag"] = {
            "profit": ok("cost"),
            "amazon": ok("weight") and ok("dims"),
            "delivery": ok("weight") and ok("dims"),
            "tariff": ok("cost") and ok("origin") and ok("hts"),
            "reorder": ok("lead"),
            "identity": x["identity"] in IDENTITY_OK,
        }
        x["flag"]["all"] = all(x["flag"][k] for k in ("profit", "amazon", "delivery", "reorder", "identity")) and \
            (x["flag"]["tariff"] or p["imports"] == 0)
        x["gaps"] = sum(1 for v in x["st"].values() if v in ("Missing", "Check"))

    # readiness by area
    areas = []
    for key, decision, skill, req, sup, scope in AREAS + [("all", "Every decision above at once", "All of the above", [], [], "all")]:
        base = "amz_rev" if scope == "amazon" else "rev"
        scope_rev = sum(x[base] for x in rows)
        clean = sum(x[base] for x in rows if x["flag"][key])
        gaps = sum(1 for x in rows if x[base] > 0 and not x["flag"][key])
        score = clean / scope_rev if scope_rev > 0 else None
        if key == "tariff" and p["imports"] == 0:
            band = "n/a (no imports)"
        elif score is None:
            band = "n/a (no revenue in scope)"
        elif score >= p["ready_pct"]:
            band = "Ready"
        elif score >= a["usable_pct"]:
            band = "Usable with caveats"
        else:
            band = "Not ready"
        areas.append(dict(key=key, decision=decision, skill=skill, req=req, sup=sup, scope=scope,
                          scope_rev=scope_rev, clean=clean, score=score, band=band, gaps=gaps))

    # fix list by issue
    urgent_area = URGENT_TO_AREA.get(p["urgent"], "profit")
    applicable = [ar["key"] for ar in areas if ar["key"] not in ("all", "identity") and not ar["band"].startswith("n/a")]
    issues = []
    for f, label in FIELDS:
        blocks = [k for k, _, _, req, _, _ in AREAS if f in req and k in applicable]
        supports = [k for k, _, _, _, sup, _ in AREAS if f in sup and k in applicable]
        for status in ("Missing", "Check"):
            if (f, status) not in FIX_TEXT:
                continue
            xs = [x for x in rows if x["st"][f] == status and x["in_master"] == "Yes"]
            issues.append(dict(kind="field", field=f, status=status, issue=f"{label}: {status.lower()}",
                               blocks=blocks, supports=supports, rows=xs, fix=FIX_TEXT[(f, status)]))
    for status in IDENTITY_ISSUES:
        xs = [x for x in rows if x["identity"] == status]
        if status == "Not in item master":
            blocks = list(applicable) + ["identity"]
        elif status == "No sales in 12 months":
            blocks = []
        else:
            blocks = ["identity"]
        issues.append(dict(kind="identity", field="identity", status=status, issue=status, blocks=blocks,
                           supports=[], rows=xs, fix=IDENTITY_FIX[status]))
    for iss in issues:
        sel = [x for x in iss["rows"] if x["rev"] > 0]
        iss["selling"] = len(sel)
        iss["no_sales"] = len(iss["rows"]) - len(sel)
        iss["rev"] = sum(x["rev"] for x in sel)
        iss["share"] = iss["rev"] / total_rev if total_rev else 0.0
        weight = len(iss["blocks"]) if iss["blocks"] else (0.25 if iss["supports"] else 0.1)
        urgent = urgent_area in iss["blocks"] or urgent_area in iss["supports"]
        iss["urgent"] = urgent
        iss["weight"] = weight
        iss["score"] = iss["share"] * weight * (p["urgent_weight"] if urgent else 1)
    issues.sort(key=lambda i: (-i["score"], -len(i["rows"]), i["issue"]))

    # per-SKU fix lines (selling SKUs first, by revenue x decisions blocked)
    lines = []
    for x in rows:
        for f, label in FIELDS:
            if x["in_master"] != "Yes":
                break
            stt = x["st"][f]
            if stt in ("Missing", "Check") and (f, stt) in FIX_TEXT:
                iss = next(i for i in issues if i["kind"] == "field" and i["field"] == f and i["status"] == stt)
                lines.append(dict(x=x, issue=f"{label}: {stt.lower()}", value=_value_text(x, f), blocks=iss["blocks"],
                                  supports=iss["supports"], fix=FIX_TEXT[(f, stt)],
                                  score=x["rev"] * iss["weight"] * (p["urgent_weight"] if iss["urgent"] else 1)))
        if x["identity"] not in ("OK",):
            iss = next(i for i in issues if i["kind"] == "identity" and i["status"] == x["identity"])
            lines.append(dict(x=x, issue=x["identity"], value=x.get("match_note") or "", blocks=iss["blocks"],
                              supports=[], fix=IDENTITY_FIX[x["identity"]],
                              score=x["rev"] * iss["weight"] * (p["urgent_weight"] if iss["urgent"] else 1)))
    lines.sort(key=lambda l: (-l["score"], -l["x"]["rev"], l["x"]["sku"], l["issue"]))

    # lead time default
    leads = Counter(n(x.get("lead_time")) for x in rows if x["in_master"] == "Yes" and n(x.get("lead_time")) > 0)
    lead_warn = None
    if sum(leads.values()) >= 5:
        val, cnt = leads.most_common(1)[0]
        share = cnt / sum(leads.values())
        if share >= a["default_lead_share"]:
            lead_warn = dict(value=val, count=cnt, total=sum(leads.values()), share=share)
    return dict(rows=rows, areas=areas, issues=issues, lines=lines, total_rev=total_rev, total_amz=total_amz,
                lead_warn=lead_warn, urgent_area=urgent_area)


def _value_text(x, f):
    if f == "cost":
        return f"cost {s(x.get('unit_cost'))}, price {s(x.get('price'))}" + (f", avg sold at ${x['asp']:.2f}" if x.get("asp") else "")
    if f == "dims":
        return f"{s(x.get('length'))} x {s(x.get('width'))} x {s(x.get('height'))}, weight {s(x.get('weight'))}"
    m = {"price": "price", "weight": "weight", "lead": "lead_time", "origin": "origin", "hts": "hts",
         "case_pack": "case_pack", "moq": "moq"}
    return s(x.get(m[f]))


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def write_workbook(path, sales, res, a, profile, params, brand, as_of):
    wb = Workbook()
    rows = res["rows"]
    pmap = {k: v for k, _, v, _, _ in params}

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
        nn = wa.cell(row=r, column=3, value=note)
        nn.font = Font(name=FONT, size=9, color="595959")
        nn.alignment = Alignment(wrap_text=True, vertical="center")
        wa.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        wa.row_dimensions[r].height = 28
        ref[key] = f"Assumptions!$B${r}"

    r = 4
    wa.cell(row=r, column=1, value="A. Limits and thresholds (from the Assumptions tab of your input file)").font = Font(name=FONT, bold=True, size=10)
    r += 1
    arow(r, "as_of", "Data as of", as_of, "date", "Date of the item and sales exports.")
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
        arow(r, key, label, val, "pct" if fmt == "pct" else "num", note)
        r += 1
    wa.column_dimensions["A"].width = 64
    wa.column_dimensions["B"].width = 13
    wa.column_dimensions["C"].width = 90
    wa.column_dimensions["D"].width = 16
    A = ref

    # ---------------- Sales_Input
    si = wb.create_sheet("Sales_Input")
    si.freeze_panes = "A2"
    s_keys = [k for k, *_ in SALES_COLUMNS]
    for j, (k, h, *_r) in enumerate(SALES_COLUMNS, start=1):
        hdr(si.cell(row=1, column=j, value=h))
        si.column_dimensions[get_column_letter(j)].width = 18
    si.row_dimensions[1].height = 40
    for i, srow in enumerate(sales, start=2):
        for j, k in enumerate(s_keys, start=1):
            c = si.cell(row=i, column=j, value=srow.get(k))
            c.font = Font(name=FONT, size=10, color="0000FF")
            c.number_format = {"revenue_12m": "$#,##0", "units_12m": "#,##0"}.get(k, "General")
    s_last = max(2, 1 + len(sales))
    SR = lambda col: f"Sales_Input!${get_column_letter(s_keys.index(col) + 1)}$2:${get_column_letter(s_keys.index(col) + 1)}${s_last}"

    # ---------------- SKU_Check
    ws = wb.create_sheet("SKU_Check", 0)
    ws.freeze_panes = "C3"
    in_keys = ["sku", "name", "in_master", "match_note"] + [k for k, *_ in ITEM_COLUMNS if k not in ("sku", "name")]
    in_head = {k: h for k, h, *_ in ITEM_COLUMNS}
    in_head.update(in_master="In item master?", match_note="Possible match")
    L = {k: get_column_letter(i) for i, k in enumerate(in_keys, start=1)}
    work = [("key", "SKU key (trimmed, upper case)"), ("norm", "SKU without separators"), ("name_n", "Name key"),
            ("hts_d", "HTS digits"), ("rev", "Revenue, 12m ($)"), ("amz_rev", "Amazon revenue, 12m ($)"),
            ("asp", "Avg selling price ($)")]
    stat = [(f, FIELD_LABEL[f]) for f, _ in FIELDS] + [("identity", "SKU identity")]
    flags = [("profit", "Ready: profit & cash"), ("amazon", "Ready: Amazon fees"), ("delivery", "Ready: delivery cost"),
             ("tariff", "Ready: tariffs"), ("reorder", "Ready: reorders"), ("identity", "Ready: identity"),
             ("all", "Ready: every decision"), ("gaps", "Gaps (missing + check)")]
    calc = [("w_" + k, h, "work") for k, h in work] + [("s_" + k, h, "status") for k, h in stat] + \
           [("f_" + k, h, "flag") for k, h in flags]
    start = len(in_keys) + 1
    C = {k: get_column_letter(start + i) for i, (k, *_r) in enumerate(calc)}
    first, last = 3, 2 + max(len(rows), 1)
    rng = lambda col: f"SKU_Check!${col}${first}:${col}${last}"

    ws.cell(row=1, column=1, value="YOUR ITEM DATA (as exported; SKUs only in Sales are added at the bottom)")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_keys))
    hdr(ws.cell(row=1, column=1))
    groups = [("work", "WORKING (formulas)", WORK_HEADER_FILL), ("status", "STATUS PER FIELD (live formulas)", CALC_HEADER_FILL),
              ("flag", "READY FOR EACH DECISION? (1 = yes)", CALC_HEADER_FILL)]
    for g, title, fill in groups:
        cols = [i for i, c in enumerate(calc) if c[2] == g]
        c0, c1 = start + cols[0], start + cols[-1]
        ws.cell(row=1, column=c0, value=title)
        ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c1)
        hdr(ws.cell(row=1, column=c0), fill)
    for i, k in enumerate(in_keys, start=1):
        hdr(ws.cell(row=2, column=i, value=in_head[k]))
        ws.column_dimensions[get_column_letter(i)].width = {"name": 26, "match_note": 30, "supplier": 20}.get(k, 11)
    for i, (k, h, g) in enumerate(calc):
        hdr(ws.cell(row=2, column=start + i, value=h), {"work": WORK_HEADER_FILL}.get(g, CALC_HEADER_FILL))
        ws.column_dimensions[C[k]].width = 12 if g != "status" else 13
    ws.row_dimensions[2].height = 58
    for k, *_r in work:
        ws.column_dimensions[C["w_" + k]].outlineLevel = 1

    def formulas(nr):
        x = lambda k: f"{L[k]}{nr}"
        N = lambda k: f"N({L[k]}{nr})"
        c = lambda k: f"{C[k]}{nr}"
        f = {}
        f["w_key"] = f'=UPPER(TRIM({x("sku")}&""))'
        f["w_norm"] = (f'=SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({c("w_key")},"-",""),"_",""),'
                       f'" ",""),".",""),"/","")')
        f["w_name_n"] = f'=UPPER(TRIM({x("name")}&""))'
        f["w_hts_d"] = (f'=IF(ISNUMBER({x("hts")}),TEXT({x("hts")},"0"),'
                        f'SUBSTITUTE(SUBSTITUTE(TRIM({x("hts")}&""),".","")," ",""))')
        keyr = f"${C['w_key']}${first}:{C['w_key']}{nr}"
        f["w_rev"] = f'=IF(SUMPRODUCT(--({keyr}={c("w_key")}))>1,0,SUMIFS({SR("revenue_12m")},{SR("sku")},{x("sku")}))'
        f["w_amz_rev"] = (f'=IF(SUMPRODUCT(--({keyr}={c("w_key")}))>1,0,'
                          f'SUMIFS({SR("revenue_12m")},{SR("sku")},{x("sku")},{SR("channel")},"*amazon*"))')
        f["w_asp"] = f'=IFERROR(SUMIFS({SR("revenue_12m")},{SR("sku")},{x("sku")})/SUMIFS({SR("units_12m")},{SR("sku")},{x("sku")}),"")'
        O = f'UPPER(TRIM({x("origin")}&""))'
        IMP = A["imports"]
        f["s_cost"] = (f'=IF({N("unit_cost")}<=0,"Missing",IF(AND({N("price")}>0,{N("unit_cost")}>={N("price")}*{A["cost_price_max"]}),"Check",'
                       f'IF(AND({N("price")}>0,{N("unit_cost")}<{N("price")}*{A["cost_price_min"]}),"Check",'
                       f'IF(AND(N({c("w_asp")})>0,{N("unit_cost")}>=N({c("w_asp")})),"Check","OK"))))')
        f["s_price"] = f'=IF({N("price")}<=0,"Missing","OK")'
        f["s_weight"] = f'=IF({N("weight")}<=0,"Missing",IF({N("weight")}*{A["weight_factor"]}>{A["max_weight_lb"]},"Check","OK"))'
        dims = f'{N("length")},{N("width")},{N("height")}'
        vol = f'{N("length")}*{N("width")}*{N("height")}*{A["dim_factor"]}^3/{A["dim_divisor"]}'
        f["s_dims"] = (f'=IF(MIN({dims})<=0,"Missing",IF(MAX({dims})*{A["dim_factor"]}>{A["max_dim_in"]},"Check",'
                       f'IF(AND({N("weight")}>0,{vol}>{N("weight")}*{A["weight_factor"]}*{A["dim_ratio_max"]}),"Check","OK")))')
        f["s_lead"] = f'=IF({N("lead_time")}<=0,"Missing",IF({N("lead_time")}*{A["lead_factor"]}>{A["max_lead_days"]},"Check","OK"))'
        f["s_origin"] = (f'=IF({IMP}=0,"n/a",IF({O}="","Missing",IF(OR(LEN({O})<2,{O}="NA",{O}="N/A",{O}="TBD",'
                         f'{O}="TBC",{O}="UNKNOWN"),"Check","OK")))')
        HD = c("w_hts_d")
        clean = f'LEN({HD})=LEN(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER({HD}),"E",""),"-",""),"+",""),",",""))'
        f["s_hts"] = (f'=IF(OR({IMP}=0,{O}="US",{O}="USA",{O}="UNITED STATES",{O}="UNITED STATES OF AMERICA"),"n/a",'
                      f'IF({HD}="","Missing",IF(AND(ISNUMBER(--{HD}),{clean},OR(LEN({HD})=6,LEN({HD})=8,LEN({HD})=10,'
                      f'AND(ISNUMBER({x("hts")}),OR(LEN({HD})=5,LEN({HD})=7,LEN({HD})=9)))),"OK","Check")))')
        f["s_case_pack"] = f'=IF({N("case_pack")}<=0,"Missing",IF({N("case_pack")}<>INT({N("case_pack")}),"Check","OK"))'
        f["s_moq"] = f'=IF({N("moq")}<=0,"Missing","OK")'
        KR, NR, NM, UR, IM = rng(C["w_key"]), rng(C["w_norm"]), rng(C["w_name_n"]), rng(L["upc"]), rng(L["in_master"])
        K, U = c("w_key"), f'TRIM({x("upc")}&"")'
        f["s_identity"] = (
            f'=IF({x("in_master")}="No","Not in item master",'
            f'IF(SUMPRODUCT(({KR}={K})*({IM}="Yes"))>1,"Duplicate record",'
            f'IF(AND({U}<>"",SUMPRODUCT((TRIM({UR}&"")={U})*({KR}<>{K})*({IM}="Yes"))>0),"Shared barcode",'
            f'IF(SUMPRODUCT(({NR}={c("w_norm")})*({KR}<>{K})*({IM}="Yes"))>0,"Possible duplicate (SKU spelling)",'
            f'IF(AND({c("w_name_n")}<>"",SUMPRODUCT(({NM}={c("w_name_n")})*({KR}<>{K})*({IM}="Yes"))>0),"Possible duplicate (same name)",'
            f'IF(AND({c("w_rev")}<=0,UPPER(TRIM({x("status")}&""))<>"DISCONTINUED"),"No sales in 12 months","OK"))))))')
        ok = lambda k: f'OR({c("s_" + k)}="OK",{c("s_" + k)}="n/a")'
        f["f_profit"] = f'=IF({ok("cost")},1,0)'
        f["f_amazon"] = f'=IF(AND({ok("weight")},{ok("dims")}),1,0)'
        f["f_delivery"] = f'=IF(AND({ok("weight")},{ok("dims")}),1,0)'
        f["f_tariff"] = f'=IF(AND({ok("cost")},{ok("origin")},{ok("hts")}),1,0)'
        f["f_reorder"] = f'=IF({ok("lead")},1,0)'
        f["f_identity"] = f'=IF(OR({c("s_identity")}="OK",{c("s_identity")}="No sales in 12 months"),1,0)'
        f["f_all"] = (f'=IF(AND({c("f_profit")}=1,{c("f_amazon")}=1,{c("f_reorder")}=1,{c("f_identity")}=1,'
                      f'OR({c("f_tariff")}=1,{IMP}=0)),1,0)')
        srng = f'{c("s_cost")}:{c("s_moq")}'
        f["f_gaps"] = f'=COUNTIF({srng},"Missing")+COUNTIF({srng},"Check")'
        return f

    fmt_map = {"w_rev": "$#,##0", "w_amz_rev": "$#,##0", "w_asp": "$#,##0.00"}
    for idx, x in enumerate(rows):
        nr = first + idx
        for j, k in enumerate(in_keys, start=1):
            cell = ws.cell(row=nr, column=j, value=x.get(k))
            cell.font = Font(name=FONT, size=10, color="0000FF")
            cell.border = BOX
            cell.number_format = {"price": "$#,##0.00", "unit_cost": "$#,##0.00", "upc": "@", "hts": "@"}.get(k, "General")
            if k in ("upc", "hts") and isinstance(x.get(k), (int, float)) and not isinstance(x.get(k), bool):
                cell.number_format = "0"
        fs = formulas(nr)
        for ci, (k, h, g) in enumerate(calc):
            cell = ws.cell(row=nr, column=start + ci, value=fs[k])
            cell.font = Font(name=FONT, size=10, color="7F7F7F" if g == "work" else "000000")
            cell.border = BOX
            cell.number_format = fmt_map.get(k, "General")
    s0, s1 = C["s_cost"], C["s_identity"]
    for stt, color in STATUS_FILL.items():
        ws.conditional_formatting.add(f"{s0}{first}:{s1}{last}",
                                      FormulaRule(formula=[f'{s0}{first}="{stt}"'], fill=PatternFill("solid", fgColor=color)))
    ws.conditional_formatting.add(f"{C['s_identity']}{first}:{C['s_identity']}{last}",
                                  FormulaRule(formula=[f'AND({C["s_identity"]}{first}<>"OK",{C["s_identity"]}{first}<>"No sales in 12 months")'],
                                              fill=PatternFill("solid", fgColor="F8CBAD")))
    ws.auto_filter.ref = f"A2:{C['f_gaps']}{last}"

    # ---------------- Fix_List (by issue, live counts)
    fl = wb.create_sheet("Fix_List", 0)
    fl.freeze_panes = "B3"
    fl["A1"] = ("Fix list by issue. Counts and revenue are live; priority = share of revenue x decisions blocked "
                "(x urgent multiplier if it blocks your most urgent decision)")
    fl["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    heads = ["Priority", "Issue", "Selling SKUs affected", "Revenue affected, 12m ($)", "Share of revenue",
             "SKUs with no sales also affected", "Blocks these decisions", "Decisions blocked (count)",
             "Blocks your most urgent decision?", "Priority score", "What to do", "Where to fix it"]
    for j, h in enumerate(heads, start=1):
        hdr(fl.cell(row=2, column=j, value=h))
    fl.row_dimensions[2].height = 46
    area_name = {k: d for k, d, *_r in AREAS}
    short = {"profit": "Profit & cash", "amazon": "Amazon fees", "delivery": "Delivery cost", "tariff": "Tariffs",
             "reorder": "Reorders", "identity": "Identity"}
    where = WHERE_TEXT.get(profile.get("system", ""), "Fix in your item master, then re-export.")
    issues = [i for i in res["issues"] if i["rows"]]
    fl_first, fl_last = 3, 2 + max(len(issues), 1)
    tot_rev = f"SUM({rng(C['w_rev'])})"
    for idx, iss in enumerate(issues):
        nr = fl_first + idx
        col = C["s_identity"] if iss["kind"] == "identity" else C["s_" + iss["field"]]
        crit = iss["status"]
        im = f',{rng(L["in_master"])},"Yes"' if iss["kind"] == "field" else ""
        blocks = ", ".join(short[b] for b in iss["blocks"]) or (
            "None (supports " + ", ".join(short[b] for b in iss["supports"]) + ")" if iss["supports"] else "None")
        weight = len(iss["blocks"]) if iss["blocks"] else (0.25 if iss["supports"] else 0.1)
        vals = [
            f'=IF(E{nr}=0,"",RANK(J{nr},$J${fl_first}:$J${fl_last}))',
            iss["issue"],
            f'=COUNTIFS({rng(col)},"{crit}",{rng(C["w_rev"])},">0"{im})',
            f'=SUMIFS({rng(C["w_rev"])},{rng(col)},"{crit}"{im})',
            f"=IFERROR(D{nr}/{tot_rev},0)",
            f'=COUNTIFS({rng(col)},"{crit}",{rng(C["w_rev"])},"<=0"{im})',
            blocks,
            weight,
            "Yes" if iss["urgent"] else "No",
            f'=E{nr}*H{nr}*IF(I{nr}="Yes",{A["urgent_weight"]},1)',
            iss["fix"],
            where,
        ]
        for j, v in enumerate(vals, start=1):
            c = fl.cell(row=nr, column=j, value=v)
            c.font = Font(name=FONT, size=10, bold=(j == 2))
            c.border = BOX
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.number_format = {3: "#,##0", 4: "$#,##0", 5: "0.0%", 6: "#,##0", 10: "0.000"}.get(j, "General")
    for j, wdt in enumerate([8, 30, 10, 14, 10, 12, 26, 10, 11, 10, 48, 34], start=1):
        fl.column_dimensions[get_column_letter(j)].width = wdt

    # ---------------- SKU_Fixes (as run)
    sf = wb.create_sheet("SKU_Fixes", 1)
    sf.freeze_panes = "B3"
    sf["A1"] = "Every gap, one row per SKU and issue, ranked (as run; does not update). Fix from the top."
    sf["A1"].font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    sh = ["#", "SKU", "Product name", "Revenue, 12m ($)", "Issue", "What's there now", "Blocks", "What to do"]
    for j, h in enumerate(sh, start=1):
        hdr(sf.cell(row=2, column=j, value=h))
    for i, l in enumerate(res["lines"], start=1):
        x = l["x"]
        blocks = ", ".join(short[b] for b in l["blocks"]) or (
            "Supports " + ", ".join(short[b] for b in l["supports"]) if l["supports"] else "None")
        vals = [i, x["sku"], x.get("name") or "", x["rev"], l["issue"], l["value"], blocks, l["fix"]]
        for j, v in enumerate(vals, start=1):
            c = sf.cell(row=2 + i, column=j, value=v)
            c.font = Font(name=FONT, size=9)
            c.border = BOX
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if j == 4:
                c.number_format = "$#,##0"
    for j, wdt in enumerate([5, 16, 26, 12, 28, 28, 26, 50], start=1):
        sf.column_dimensions[get_column_letter(j)].width = wdt
    sf.auto_filter.ref = f"A2:H{2 + max(len(res['lines']), 1)}"

    # ---------------- Summary (readiness, live)
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Data Readiness Check"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    sm["A2"] = f"{brand}  ·  item data and last 12 months of sales as of {as_of:%b %d, %Y}"
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = ("Checks whether values are present and plausible, not whether they are correct. Read the caveats on the Notes tab.")
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    heads = ["Decision", "Skill that answers it", "Needs", "Revenue in scope ($)", "Revenue with clean data ($)",
             "Readiness", "Status", "Selling SKUs with gaps"]
    for j, h in enumerate(heads, start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    sm.row_dimensions[5].height = 40
    all_areas = AREAS + [("all", "Every decision above at once", "All of the above", [], [], "all")]
    for i, (key, decision, skill, req, sup, scope) in enumerate(all_areas, start=6):
        base = rng(C["w_amz_rev"]) if scope == "amazon" else rng(C["w_rev"])
        flagr = rng(C["f_" + key])
        needs = ", ".join(FIELD_LABEL[f] for f in req) if req else (
            "Every SKU on one clean record" if key == "identity" else "All of the above")
        if sup:
            needs += " (also uses " + ", ".join(FIELD_LABEL[f] for f in sup) + ")"
        if scope == "amazon":
            needs += "; judged on Amazon revenue"
        na = f'IF({A["imports"]}=0,"n/a (no imports)",' if key == "tariff" else "IF(FALSE,\"\","
        vals = [decision, skill, needs, f"=SUM({base})", f"=SUMPRODUCT({base},{flagr})",
                f'=IF(D{i}>0,E{i}/D{i},"")',
                f'={na}IF(D{i}<=0,"n/a (no revenue in scope)",IF(F{i}>={A["ready_pct"]},"Ready",'
                f'IF(F{i}>={A["usable_pct"]},"Usable with caveats","Not ready"))))',
                f'=COUNTIFS({base},">0",{flagr},0)']
        for j, v in enumerate(vals, start=1):
            c = sm.cell(row=i, column=j, value=v)
            c.font = Font(name=FONT, size=10, bold=(j == 1 or key == "all"))
            c.border = BOX
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.number_format = {4: "$#,##0", 5: "$#,##0", 6: "0%", 8: "#,##0"}.get(j, "General")
        sm.row_dimensions[i].height = 42
    end = 5 + len(all_areas)
    for band, color in BAND_FILL.items():
        sm.conditional_formatting.add(f"G6:G{end}", FormulaRule(formula=[f'G6="{band}"'], fill=PatternFill("solid", fgColor=color)))
    g0 = end + 2
    sm.cell(row=g0, column=1, value="How to read this").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    guide = [
        "Readiness = share of revenue whose SKUs have every value the decision needs, present and plausible. Revenue-weighted, so a gap on a bestseller counts more than one on a slow SKU.",
        f"Ready: at least {pmap['ready_pct']:.0%} of revenue clean (your strictness answer). Usable with caveats: at least {a['usable_pct']:.0%}. Below that: Not ready.",
        "Missing = blank or zero. Check = present but implausible (cost above price, cm entered as inches, a 4-digit HTS code, a placeholder like TBD).",
        "SKUs that sell but have no item record count as missing everything, so they pull every score down.",
        "Fix_List ranks issues by revenue affected x decisions blocked. SKU_Fixes lists every gap, SKU by SKU, in the order to fix them.",
    ]
    for i, t in enumerate(guide, start=g0 + 1):
        sm.cell(row=i, column=1, value="•  " + t).font = Font(name=FONT, size=10)
    w0 = g0 + len(guide) + 2
    warns = []
    if res["lead_warn"]:
        lw = res["lead_warn"]
        warns.append(f"{lw['count']} of {lw['total']} SKUs with a lead time ({lw['share']:.0%}) show exactly {lw['value']:g} "
                     f"{'weeks' if pmap['lead_factor'] == 7 else 'days'}. That looks like a system default, not what suppliers deliver. "
                     "Lead times count as present here, so the reorder score may be better than reality.")
    if warns:
        sm.cell(row=w0, column=1, value="Also worth knowing").font = Font(name=FONT, bold=True, size=11, color="C00000")
        for i, t in enumerate(warns, start=w0 + 1):
            sm.cell(row=i, column=1, value="•  " + t).font = Font(name=FONT, size=10)
    for col, wdt in zip("ABCDEFGH", [44, 30, 34, 14, 14, 11, 20, 12]):
        sm.column_dimensions[col].width = wdt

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

    order = ["Summary", "Fix_List", "SKU_Fixes", "SKU_Check", "Sales_Input", "Assumptions", "Brand_Profile", "Notes"]
    wb._sheets = [wb[nm] for nm in order]
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# --------------------------------------------------------------------------- shared text
WHERE_TEXT = {
    "ERP (NetSuite, Acumatica, etc.)": "Fix on the ERP item record, then let it sync to Shopify, Amazon and the 3PL.",
    "Shopify": "Fix in Shopify (product variant fields), then update the ERP or 3PL copy if you keep one.",
    "Inventory app or 3PL portal": "Fix in the inventory app or 3PL item file, then sync to the sales channels.",
    "A spreadsheet": "Fix in the master spreadsheet, then copy to the systems that use it.",
    "Several places, none is the master": "Decide which system is the master first, fix there, then copy out. Otherwise fixes drift apart again.",
}
HOW_BUILT = [
    "Each SKU's values are checked field by field: Missing (blank or zero) or Check (present but implausible against the limits on the Assumptions tab).",
    "Each decision needs certain fields (Summary, 'Needs' column). A SKU is ready for that decision when every needed field is present and plausible.",
    "Readiness = revenue of ready SKUs / revenue in scope, last 12 months. The Amazon check is judged on Amazon revenue only.",
    "SKUs that sell but are not in the item master count as missing every field. Duplicate item records count their revenue once.",
    "SKU matching ignores upper/lower case and spaces at the ends. Possible duplicates compare SKUs with separators (- _ . / space) removed, shared barcodes and identical names.",
    "HTS codes are checked for 6, 8 or 10 digits and are not needed for US-made products. Classification itself is not checked.",
]
CAVEATS = [
    "Present is not the same as right. A lead time of 30 days or a weight of 1 lb passes if it is plausible, even if it is wrong. Spot-check your top sellers against recent POs and what Amazon or your 3PL measured.",
    "The limits on the Assumptions tab are starting points. A 160 lb dog crate or a very light, bulky bed can be real; a Check means look, not wrong.",
    "Only one item file is checked. If Shopify, the ERP and the 3PL each hold their own copy, they may disagree, and this check sees only the one you gave it.",
    "Readiness is weighted by the last 12 months of revenue. New SKUs with little history barely move the score even if their data is empty.",
    "Supplier payment terms, inventory by location and channel fees are not in an item master, so they are not checked here; the skills that need them ask for them directly.",
]
NOT_INCLUDED = [
    "Cleaning the data: this check finds and ranks the gaps; it does not fill them or correct values.",
    "System integration: keeping Shopify, Amazon, the ERP and the 3PL in sync.",
    "ERP or tool selection.",
    "SOP and decision-ownership review: who maintains which field, and who signs off which decision.",
    "Checking values against reality (measured dims, actual supplier lead times, classification of HTS codes).",
]
OPEN_QUESTIONS = [
    "Who will fix these gaps, and what process keeps them fixed when a new SKU or supplier is added?",
    "Which system should be the single source of truth for product data, and how should Shopify, Amazon, the ERP and the 3PL stay in sync with it?",
    "Is your current ERP or inventory tool the right one for where the business is heading?",
    "Who owns each supply chain decision (what to buy, when, from whom, through which channel), and is it written down?",
    "Are the values that look complete actually correct: do recorded lead times match what suppliers deliver, and do dims match what carriers and Amazon bill?",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this skill does not include", NOT_INCLUDED),
    ("Questions a deeper review would answer", OPEN_QUESTIONS),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, res, a, profile, params, brand, as_of):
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

    def table(headers, data, widths=None, fills=None):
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
        for ri, row in enumerate(data):
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                run = cells[i].paragraphs[0].add_run(str(v))
                run.font.size = Pt(9)
            if fills and fills[ri]:
                col, color = fills[ri]
                shade(cells[col], color)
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
    short = {"profit": "Profit & cash", "amazon": "Amazon fees", "delivery": "Delivery cost", "tariff": "Tariffs",
             "reorder": "Reorders", "identity": "Identity"}
    areas = {ar["key"]: ar for ar in res["areas"]}
    rows = res["rows"]
    tr = res["total_rev"] or 1.0

    t = doc.add_paragraph()
    run = t.add_run("Data Readiness Check")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    r_ = sub.add_run(f"{brand}  ·  item data and last 12 months of sales as of {as_of:%B %d, %Y}")
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    master = [x for x in rows if x["in_master"] == "Yes"]
    selling = [x for x in rows if x["rev"] > 0]
    by_band = defaultdict(list)
    for k in ("profit", "amazon", "delivery", "tariff", "reorder", "identity"):
        by_band[areas[k]["band"]].append(short[k])
    lines = [f"{len(master)} item records and {len(selling)} selling SKUs checked, covering {money(res['total_rev'])} of revenue "
             f"over 12 months."]
    if areas["all"]["score"] is not None:
        lines.append(f"{areas['all']['score']:.0%} of revenue sits on SKUs with clean data for every decision. "
                     + ("Ready: " + ", ".join(by_band["Ready"]) + ". " if by_band["Ready"] else "No decision is fully ready. ")
                     + ("Usable with caveats: " + ", ".join(by_band["Usable with caveats"]) + ". " if by_band["Usable with caveats"] else "")
                     + ("Not ready: " + ", ".join(by_band["Not ready"]) + "." if by_band["Not ready"] else ""))
    top = [i for i in res["issues"] if i["share"] > 0][:3]
    if top:
        lines.append("Fix first: " + "; ".join(f"{i['issue']} ({i['selling']} selling SKU(s), {i['share']:.0%} of revenue)"
                                                for i in top) + ".")
    urgent = res["urgent_area"]
    ua = areas[urgent]
    if ua["score"] is not None and not ua["band"].startswith("n/a"):
        lines.append(f"Your most urgent decision ({short[urgent]}) is {ua['band'].lower()}: "
                     f"{ua['score']:.0%} of {'Amazon ' if ua['scope'] == 'amazon' else ''}revenue has the data it needs.")
    for l in lines:
        doc.add_paragraph(l)

    # 2 Readiness
    doc.add_heading("2. Readiness by decision", level=1)
    data, fills = [], []
    for ar in res["areas"]:
        needs = ", ".join(FIELD_LABEL[f] for f in ar["req"]) or ("one clean record per SKU" if ar["key"] == "identity" else "all of these")
        data.append([ar["decision"], ar["skill"], needs, pct(ar["score"]) if ar["score"] is not None else "n/a",
                     ar["band"], ar["gaps"]])
        fills.append((4, BAND_FILL[ar["band"]]) if ar["band"] in BAND_FILL else None)
    table(["Decision", "Skill", "Needs", "Readiness", "Status", "Selling SKUs with gaps"], data,
          [1.9, 1.4, 1.2, 0.7, 0.9, 0.7], fills)
    doc.add_paragraph(f"Readiness = share of revenue on SKUs where every value the decision needs is present and plausible. "
                      f"Ready at {pmap['ready_pct']:.0%} or more, usable with caveats from {a['usable_pct']:.0%}.")

    # 3 Fix first
    doc.add_heading("3. Fix these first", level=1)
    top = [i for i in res["issues"] if i["share"] > 0 or (i["rows"] and i["blocks"])][:8]
    if top:
        table(["#", "Issue", "Selling SKUs", "Revenue", "Blocks", "What to do"],
              [[k, i["issue"], i["selling"], f"{money(i['rev'])} ({i['share']:.0%})",
                ", ".join(short[b] for b in i["blocks"]) or ("supports " + ", ".join(short[b] for b in i["supports"]) if i["supports"] else "none"),
                i["fix"]] for k, i in enumerate(top, start=1)],
              [0.3, 1.5, 0.6, 1.0, 1.3, 2.4])
    doc.add_paragraph(WHERE_TEXT.get(profile.get("system", ""), "Fix in your item master, then re-export.")
                      + " SKU_Fixes in the workbook lists every gap, SKU by SKU, in fix order.")

    # 4 SKUs that don't line up
    doc.add_heading("4. SKUs that don't line up", level=1)
    idr = [x for x in rows if x["identity"] not in ("OK", "No sales in 12 months")]
    if idr:
        table(["SKU", "Issue", "Revenue, 12m", "Note"],
              [[x["sku"], x["identity"], money(x["rev"]), x.get("match_note") or ""]
               for x in sorted(idr, key=lambda x: (-x["rev"], x["sku"]))], [1.5, 2.0, 1.0, 2.5])
    else:
        doc.add_paragraph("Every selling SKU matches exactly one item record.")
    nos = [x for x in rows if x["identity"] == "No sales in 12 months"]
    if nos:
        doc.add_paragraph(f"{len(nos)} active item record(s) had no sales in 12 months: "
                          + ", ".join(x["sku"] for x in nos) + ". Archive or mark discontinued if they are no longer sold.")

    # 5 Values that look wrong
    doc.add_heading("5. Values that look wrong", level=1)
    chk = [l for l in res["lines"] if l["issue"].endswith(": check")]
    if chk:
        table(["SKU", "Revenue", "Field", "What's there now", "What to check"],
              [[l["x"]["sku"], money(l["x"]["rev"]), l["issue"].replace(": check", ""), l["value"], l["fix"]] for l in chk[:12]],
              [1.2, 0.8, 1.1, 1.6, 2.3])
    else:
        doc.add_paragraph("Nothing implausible against the limits used.")
    if res["lead_warn"]:
        lw = res["lead_warn"]
        doc.add_paragraph(f"{lw['count']} of {lw['total']} SKUs with a lead time ({lw['share']:.0%}) show exactly {lw['value']:g} "
                          f"{'weeks' if pmap['lead_factor'] == 7 else 'days'}. That looks like a system default rather than what "
                          "suppliers deliver. Those count as present here, so the reorder score is likely better than reality: "
                          "check them against recent PO-to-receipt dates.")

    # 6 Profile
    doc.add_heading("6. How your answers shaped the check", level=1)
    items = [
        f"Most urgent decision: '{profile.get('urgent', 'SKU profit and cash')}'. Fixes that unblock it are weighted "
        f"x{pmap['urgent_weight']:g} in the ranking.",
        f"Strictness '{profile.get('strictness', 'Standard (95% of revenue)')}': a decision is Ready at {pmap['ready_pct']:.0%} of revenue clean.",
        ("Imports: origin and HTS codes are checked for imported products (not needed for US-made)."
         if pmap["imports"] else "No imports: origin, HTS and the tariff check are not applicable."),
        f"Units: lead time in {'weeks' if pmap['lead_factor'] == 7 else 'days'}; weights and dims in "
        f"{'kg and cm' if pmap['weight_factor'] != 1 else 'lb and inches'}.",
        f"System of record: '{profile.get('system', 'Shopify')}'. " + WHERE_TEXT.get(profile.get("system", ""), ""),
    ]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    doc.add_heading("7. How the numbers are built", level=1)
    bullets(HOW_BUILT)
    doc.add_heading("8. Caveats", level=1)
    bullets(CAVEATS)
    doc.add_heading("9. What this skill does not include", level=1)
    doc.add_paragraph("This check finds and ranks gaps. It leaves these questions open; a deeper review would answer them:")
    bullets(OPEN_QUESTIONS)
    doc.save(path)


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("out_dir", nargs="?")
    ap.add_argument("--profile", help="JSON file with profile answers (overrides the Brand_Profile tab)")
    ap.add_argument("--brand", default="Your brand")
    ap.add_argument("--as-of", help="Date of the data exports, YYYY-MM-DD (default today)")
    ap.add_argument("--check-only", action="store_true")
    args = ap.parse_args()

    items, sales, assumptions, profile, missing_cols, absent = read_input(args.input)
    warnings = data_checks(items, sales, missing_cols, absent)
    if args.check_only:
        print(json.dumps({"item_rows": len(items), "sales_rows": len(sales),
                          "channels": sorted({r["channel"] for r in sales}), "warnings": warnings}, indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only")
    if not items:
        print(json.dumps({"error": "No SKU rows found on Item_Master (rows starting with EXAMPLE are skipped)."}))
        sys.exit(1)
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}
    p["urgent"] = profile.get("urgent", "SKU profit and cash")
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()

    res = compute(items, sales, assumptions, p)
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Data_readiness_results.xlsx")
    memo = os.path.join(args.out_dir, "Data_readiness_memo.docx")
    write_workbook(xlsx, sales, res, assumptions, profile, params, args.brand, as_of)
    write_memo(memo, res, assumptions, profile, params, args.brand, as_of)

    r4 = lambda v: round(v, 4) if isinstance(v, float) else v
    summary = {
        "workbook": xlsx, "memo": memo, "item_records": sum(1 for x in res["rows"] if x["in_master"] == "Yes"),
        "selling_skus": sum(1 for x in res["rows"] if x["rev"] > 0), "total_revenue_12m": round(res["total_rev"], 2),
        "warnings": warnings, "defaulted_answers": profile["_defaulted"],
        "parameters": {k: r4(v) for k, v in p.items()},
        "readiness": [{"decision": ar["key"], "skill": ar["skill"], "score": r4(ar["score"]), "status": ar["band"],
                       "selling_skus_with_gaps": ar["gaps"]} for ar in res["areas"]],
        "lead_time_default": res["lead_warn"],
        "top_fixes": [{"issue": i["issue"], "selling_skus": i["selling"], "revenue": round(i["rev"]),
                       "share": r4(i["share"]), "blocks": i["blocks"], "score": r4(i["score"]),
                       "skus": [x["sku"] for x in i["rows"] if x["rev"] > 0][:10]}
                      for i in res["issues"] if i["rows"]][:10],
        "identity_issues": [{"sku": x["sku"], "issue": x["identity"], "revenue": round(x["rev"]), "note": x.get("match_note")}
                            for x in res["rows"] if x["identity"] not in ("OK",)],
    }
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
