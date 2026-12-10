"""Return Reasons Decoder: why customers send things back, and which causes are fixable.

Three steps:
  1. Data check:
       python analyze.py INPUT.xlsx --check-only
  2. Export the reasons Claude must read and classify (one row per distinct code + comment):
       python analyze.py INPUT.xlsx --export-reasons reasons_to_classify.csv [--previous old_classified.csv]
     Claude fills the 'theme' column with one code from the taxonomy (see references/methodology.md).
  3. Build the results:
       python analyze.py INPUT.xlsx OUT_DIR --classified reasons_classified.csv [--profile profile.json] [--brand "Brand"]
     Writes OUT_DIR/Return_reasons_results.xlsx (live formulas) and OUT_DIR/Return_reasons_memo.docx,
     and prints a JSON summary.

The script never guesses a theme from a comment. Comments are placed only by the classification file, so the
same file gives the same result every time. Lines with no comment use the reason-code map in schema.py.
"""
import argparse
import collections
import csv
import datetime as dt
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from schema import (CODE_MAP, PRODUCT_COLUMNS, PRODUCT_EXPERIENCE, PROFILE_QUESTIONS, RETURN_COLUMNS, SALES_COLUMNS,
                    TEMPLATE_ASSUMPTIONS, THEME, THEME_CODES, THEMES, UNCLASSIFIED, derive_parameters, has_text, norm,
                    reason_key, suggest_theme)

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
CALC_HEADER_FILL = PatternFill("solid", fgColor="3E6E4E")
THIN = Side(style="thin", color="D9D9D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0.00", "num": "#,##0", "x": "0.0\"x\"", "date": "yyyy-mm-dd"}
ALL_THEMES = THEME_CODES + [UNCLASSIFIED]
FIX_FILL = {"Fixable": "C6EFCE", "Partly": "FFEB9C", "Not controllable": "EDEDED", "Not classified": "F8CBAD"}
SRC_COMMENT, SRC_CODE, SRC_CODE_CLASSIFIED, SRC_CODE_FALLBACK, SRC_NONE, SRC_UNCLASSIFIED = (
    "Comment", "Code", "Code, classified", "Code (comment not yet classified)", "No reason given", "Unclassified")
CODE_SOURCES = (SRC_CODE, SRC_CODE_CLASSIFIED, SRC_CODE_FALLBACK)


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
        for f in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%Y-%m-%dT%H:%M:%S%z", "%Y-%m-%dT%H:%M:%S"):
            try:
                return dt.datetime.strptime(v.strip()[:25], f).date()
            except ValueError:
                pass
    return None


def money(v):
    return f"${v:,.0f}" if v >= 0 else f"-${-v:,.0f}"


def pct(v, d=1):
    return f"{v:.{d}%}" if isinstance(v, (int, float)) else "-"


def label(code):
    return THEME[code][1] if code in THEME else "Not yet classified"


def fixability(code):
    return THEME[code][3] if code in THEME else "Not classified"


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
    for i, r in enumerate(ws.iter_rows(min_row=2), start=2):
        rec = {}
        for c in r:
            if c.column in col_map:
                rec[col_map[c.column]] = c.value
        sku = str(rec.get("sku") or "").strip()
        if not sku or sku.upper().startswith(skip_prefix):
            continue
        rec["sku"] = sku
        rec["_row"] = i
        rows.append(rec)
    return rows, set(col_map.values())


def read_input(path):
    wb = load_workbook(path, data_only=True)
    returns, r_cols = _read_table(wb["Returns"], RETURN_COLUMNS)
    sales, s_cols = _read_table(wb["Sales"], SALES_COLUMNS) if "Sales" in wb.sheetnames else ([], set())
    products, _ = _read_table(wb["Products"], PRODUCT_COLUMNS) if "Products" in wb.sheetnames else ([], set())
    for r in returns + sales:
        r["channel"] = str(r.get("channel") or "").strip() or "(blank)"
    for r in returns:
        if not r.get("return_id"):
            r["return_id"] = f"row {r['_row']}"
        r["units"] = _num(r.get("units")) if _isnum(r.get("units")) else None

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
    missing = [h for k, h, req, _ in RETURN_COLUMNS if req and k not in r_cols]
    if sales:
        missing += [f"Sales: {h}" for k, h, req, _ in SALES_COLUMNS if req and k not in s_cols]
    return returns, sales, products, assumptions, profile, missing


def needs_classification(line):
    """A line goes to Claude if it has a comment, or a reason code the code map doesn't know."""
    if has_text(line.get("reason_text")):
        return True
    code = norm(line.get("reason_code"))
    return bool(code) and code not in CODE_MAP


def data_checks(returns, sales, products, a, missing):
    w = []
    if missing:
        w.append("Required columns not found (check header names): " + ", ".join(missing))
    if not returns:
        w.append("No return lines found on the Returns tab (rows whose SKU starts with EXAMPLE are skipped).")
        return w
    bad_units = [r["return_id"] for r in returns if not r["units"] or r["units"] <= 0]
    if bad_units:
        w.append(f"{len(bad_units)} line(s) have blank or zero units and are counted as 0: " + ", ".join(map(str, bad_units[:10])))
    noreason = [r for r in returns if not has_text(r.get("reason_text")) and not norm(r.get("reason_code"))]
    if noreason:
        w.append(f"{len(noreason)} line(s) have neither a reason code nor a comment. They go to 'No reason or too vague'.")
    dates = [d for d in (_date(r.get("return_date")) for r in returns) if d]
    if dates:
        span = (max(dates) - min(dates)).days
        w.append(f"Returns run from {min(dates):%Y-%m-%d} to {max(dates):%Y-%m-%d} ({span} days). "
                 "Units sold on the Sales tab must cover the same dates.")
    if not sales:
        w.append("No Sales tab rows: the results will show themes and costs, but no return rates.")
    else:
        pairs = {(s["sku"], s["channel"]) for s in sales}
        orphan = collections.Counter((r["sku"], r["channel"]) for r in returns if (r["sku"], r["channel"]) not in pairs)
        if orphan:
            u = sum(_num(r["units"]) for r in returns if (r["sku"], r["channel"]) in orphan)
            w.append(f"{len(orphan)} SKU/channel pair(s) have returns but no Sales row ({u:,.0f} units). They count in themes "
                     "and costs but not in return rates: " + ", ".join(f"{s} / {c}" for s, c in list(orphan)[:10]))
        ch_r = {r["channel"] for r in returns}
        ch_s = {s["channel"] for s in sales}
        for ch in sorted(ch_r - ch_s):
            close = [c for c in ch_s if norm(c) == norm(ch) or norm(c)[:4] == norm(ch)[:4]]
            if close:
                w.append(f"Channel '{ch}' on Returns looks like '{close[0]}' on Sales. Spell them the same.")
        seen, dups = set(), set()
        for s in sales:
            k = (s["sku"], s["channel"].lower())
            if k in seen:
                dups.add(f"{s['sku']} / {s['channel']}")
            seen.add(k)
        if dups:
            w.append("Duplicate SKU + channel rows on Sales (they will be added together): " + ", ".join(sorted(dups)[:10]))
        sold = collections.defaultdict(float)
        for s in sales:
            sold[(s["sku"], s["channel"])] += _num(s.get("units_sold"))
        ret = collections.defaultdict(float)
        for r in returns:
            ret[(r["sku"], r["channel"])] += _num(r["units"])
        over = [f"{k[0]} / {k[1]}" for k, v in ret.items() if k in sold and v > sold[k]]
        if over:
            w.append("More units returned than sold for: " + ", ".join(over[:10]) + ". Check the periods match.")
    no_refund = [r for r in returns if not _isnum(r.get("refund"))]
    if no_refund:
        rev_pairs = {(s["sku"], s["channel"]) for s in sales if _num(s.get("revenue")) > 0}
        rev_skus = {s["sku"] for s in sales if _num(s.get("revenue")) > 0}
        est = [r for r in no_refund if (r["sku"], r["channel"]) in rev_pairs or r["sku"] in rev_skus]
        zero = len(no_refund) - len(est)
        w.append(f"{len(no_refund)} line(s) have no refund value. {len(est)} are estimated at the average selling price from "
                 f"the Sales tab" + (f"; {zero} have no revenue to estimate from and count as $0." if zero else "."))
    if a["handling_cost"] == 0:
        w.append("Cost to process a return is $0 on the Assumptions tab, so the cost of returns counts lost product value only.")
    if products:
        names = {p["sku"] for p in products}
        miss = sorted({r["sku"] for r in returns} - names)
        if miss:
            w.append(f"{len(miss)} SKU(s) on Returns are not on Products (names will be blank): " + ", ".join(miss[:10]))
    n_cls = len({reason_key(r.get("reason_code"), r.get("reason_text")) for r in returns if needs_classification(r)})
    n_txt = sum(1 for r in returns if has_text(r.get("reason_text")))
    w.append(f"{n_txt} of {len(returns)} line(s) have a customer comment. {n_cls} distinct code + comment pair(s) need reading "
             "and classifying before the run.")
    return w


# --------------------------------------------------------------------------- classification file
CSV_FIELDS = ["reason_key", "reason_code", "customer_comment", "lines", "units", "top_skus", "channels",
              "suggested_theme", "theme", "note"]


def export_reasons(returns, path, previous=None):
    prev = read_classified(previous)[0] if previous and os.path.exists(previous) else {}
    groups = collections.OrderedDict()
    for r in returns:
        if not needs_classification(r):
            continue
        k = reason_key(r.get("reason_code"), r.get("reason_text"))
        g = groups.setdefault(k, {"reason_key": k, "reason_code": r.get("reason_code") or "",
                                  "customer_comment": (str(r.get("reason_text")).strip() if has_text(r.get("reason_text")) else ""),
                                  "lines": 0, "units": 0.0, "skus": collections.Counter(), "channels": set()})
        g["lines"] += 1
        g["units"] += _num(r["units"])
        g["skus"][r["sku"]] += 1
        g["channels"].add(r["channel"])
    rows = sorted(groups.values(), key=lambda g: (-g["units"], g["customer_comment"]))
    with open(path, "w", newline="", encoding="utf-8") as fh:
        wr = csv.DictWriter(fh, fieldnames=CSV_FIELDS)
        wr.writeheader()
        for g in rows:
            p = prev.get(g["reason_key"], ("", ""))
            wr.writerow({"reason_key": g["reason_key"], "reason_code": g["reason_code"], "customer_comment": g["customer_comment"],
                         "lines": g["lines"], "units": f"{g['units']:g}",
                         "top_skus": "; ".join(s for s, _ in g["skus"].most_common(3)),
                         "channels": "; ".join(sorted(g["channels"])),
                         "suggested_theme": suggest_theme(g["reason_code"], g["customer_comment"]),
                         "theme": p[0], "note": p[1]})
    done = sum(1 for g in rows if g["reason_key"] in prev and prev[g["reason_key"]][0])
    return {"file": path, "rows_to_classify": len(rows), "already_classified_from_previous": done,
            "lines_covered": sum(g["lines"] for g in rows), "themes": THEME_CODES}


def read_classified(path):
    out, bad = {}, []
    if not path:
        return out, bad
    with open(path, newline="", encoding="utf-8-sig") as fh:
        for r in csv.DictReader(fh):
            k = (r.get("reason_key") or "").strip()
            t = (r.get("theme") or "").strip().upper()
            if not k:
                continue
            if t and t not in THEME_CODES:
                bad.append(f"{t} ({(r.get('customer_comment') or r.get('reason_code') or '')[:40]})")
                t = ""
            out[k] = (t, (r.get("note") or "").strip())
    return out, bad


def assign_themes(returns, classified):
    """Set theme and source on every line. Order: classified comment > code map > no reason / unclassified."""
    for r in returns:
        k = reason_key(r.get("reason_code"), r.get("reason_text"))
        cls = classified.get(k, ("", ""))[0]
        code_theme = CODE_MAP.get(norm(r.get("reason_code")))
        if has_text(r.get("reason_text")):
            if cls:
                r["theme"], r["source"] = cls, SRC_COMMENT
            elif code_theme:
                r["theme"], r["source"] = code_theme, SRC_CODE_FALLBACK
            else:
                r["theme"], r["source"] = UNCLASSIFIED, SRC_UNCLASSIFIED
        elif norm(r.get("reason_code")):
            if code_theme:
                r["theme"], r["source"] = code_theme, SRC_CODE
            elif cls:
                r["theme"], r["source"] = cls, SRC_CODE_CLASSIFIED
            else:
                r["theme"], r["source"] = UNCLASSIFIED, SRC_UNCLASSIFIED
        else:
            r["theme"], r["source"] = "NO_REASON", SRC_NONE


# --------------------------------------------------------------------------- model (python mirror of the formulas)
def compute(returns, sales, products, a, p):
    s_units = collections.defaultdict(float)
    s_rev = collections.defaultdict(float)
    for s in sales:
        s_units[(s["sku"], s["channel"])] += _num(s.get("units_sold"))
        s_rev[(s["sku"], s["channel"])] += _num(s.get("revenue"))
    sku_units = collections.defaultdict(float)
    sku_rev = collections.defaultdict(float)
    for (sk, ch), u in s_units.items():
        sku_units[sk] += u
        sku_rev[sk] += s_rev[(sk, ch)]
    pairs = set(s_units)

    for r in returns:
        u = _num(r["units"])
        if _isnum(r.get("refund")):
            r["refund_used"], r["estimated"] = float(r["refund"]), False
        else:
            key = (r["sku"], r["channel"])
            if s_units.get(key, 0) > 0:
                asp = s_rev[key] / s_units[key]
            elif sku_units.get(r["sku"], 0) > 0:
                asp = sku_rev[r["sku"]] / sku_units[r["sku"]]
            else:
                asp = 0.0
            r["refund_used"], r["estimated"] = u * asp, True
        r["cost"] = a["handling_cost"] + r["refund_used"] * p["loss_share"]
        r["code_based"] = 1 if r["source"] in CODE_SOURCES else 0
        r["in_sales"] = 1 if (r["sku"], r["channel"]) in pairs else 0
        fx = fixability(r["theme"])
        r["counts_for_fix"] = 1 if (fx in ("Fixable", "Partly") and (p["code_trust"] == 1 or r["code_based"] == 0)
                                    and (p["rank_basis"] != 3 or r["theme"] in PRODUCT_EXPERIENCE)) else 0

    tot_units = sum(_num(r["units"]) for r in returns)
    tot_lines = len(returns)
    matched = sum(_num(r["units"]) for r in returns if r["in_sales"])
    sold_total = sum(s_units.values())
    brand_rate = matched / sold_total if sold_total else None

    # themes
    themes = []
    for code in ALL_THEMES:
        xs = [r for r in returns if r["theme"] == code]
        if code == UNCLASSIFIED and not xs:
            continue
        u = sum(_num(r["units"]) for r in xs)
        texts = collections.Counter(str(r["reason_text"]).strip() for r in xs if has_text(r.get("reason_text")))
        top_sku = collections.Counter()
        for r in xs:
            top_sku[r["sku"]] += _num(r["units"])
        themes.append({"code": code, "label": label(code), "owner": THEME[code][2] if code in THEME else "",
                       "fixability": fixability(code), "lines": len(xs), "units": u,
                       "share_units": u / tot_units if tot_units else 0,
                       "refund": sum(r["refund_used"] for r in xs), "cost": sum(r["cost"] for r in xs),
                       "from_comment": (sum(1 for r in xs if r["source"] == SRC_COMMENT) / len(xs)) if xs else 0,
                       "top_sku": top_sku.most_common(1)[0][0] if top_sku else "",
                       "verbatims": texts.most_common(int(a["verbatims"]))})
    tot_cost = sum(t["cost"] for t in themes)
    for t in themes:
        t["share_cost"] = t["cost"] / tot_cost if tot_cost else 0

    # SKUs
    pname = {x["sku"]: x for x in products}
    sku_list = sorted({r["sku"] for r in returns} | set(sku_units))
    skus = []
    for sk in sku_list:
        xs = [r for r in returns if r["sku"] == sk]
        sold = sku_units.get(sk, 0.0)
        ret_m = sum(_num(r["units"]) for r in xs if r["in_sales"])
        ret_all = sum(_num(r["units"]) for r in xs)
        rate = ret_m / sold if sold > 0 else None
        ratio = rate / brand_rate if (rate is not None and brand_rate) else None
        if sold <= 0:
            flag = "No sales data"
        elif sold < p["min_units"]:
            flag = "Too few sales to judge"
        elif ratio is not None and ratio >= a["high_multiple"]:
            flag = "High vs your range"
        else:
            flag = ""
        by = {c: sum(_num(r["units"]) for r in xs if r["theme"] == c) for c in ALL_THEMES}
        top = max(ALL_THEMES, key=lambda c: (by[c], -ALL_THEMES.index(c))) if ret_all > 0 else None
        skus.append({"sku": sk, "name": (pname.get(sk) or {}).get("name") or "", "category": (pname.get(sk) or {}).get("category") or "",
                     "sold": sold, "returned": ret_m, "returned_all": ret_all, "rate": rate, "ratio": ratio, "flag": flag,
                     "refund": sum(r["refund_used"] for r in xs), "cost": sum(r["cost"] for r in xs), "by": by,
                     "top": label(top) if top else "", "top_share": (by[top] / ret_all) if top else None})

    # channels
    chans = sorted({r["channel"] for r in returns} | {c for _, c in s_units})
    channels = []
    for ch in chans:
        xs = [r for r in returns if r["channel"] == ch]
        sold = sum(u for (sk, c), u in s_units.items() if c == ch)
        ret_m = sum(_num(r["units"]) for r in xs if r["in_sales"])
        by = {c: sum(_num(r["units"]) for r in xs if r["theme"] == c) for c in ALL_THEMES}
        channels.append({"channel": ch, "sold": sold, "returned": ret_m, "rate": ret_m / sold if sold else None,
                         "returned_all": sum(_num(r["units"]) for r in xs), "refund": sum(r["refund_used"] for r in xs),
                         "cost": sum(r["cost"] for r in xs), "by": by})

    # fixable causes: SKU x theme
    grp = collections.defaultdict(list)
    for r in returns:
        if r["counts_for_fix"]:
            grp[(r["sku"], r["theme"])].append(r)
    sku_by = {x["sku"]: x for x in skus}
    fixes = []
    for (sk, th), xs in grp.items():
        u = sum(_num(r["units"]) for r in xs)
        sold = sku_by[sk]["sold"]
        texts = collections.Counter(str(r["reason_text"]).strip() for r in xs if has_text(r.get("reason_text")))
        fixes.append({"sku": sk, "name": sku_by[sk]["name"], "theme": th, "label": label(th), "owner": THEME[th][2],
                      "fixability": THEME[th][3], "lines": len(xs), "units": u,
                      "refund": sum(r["refund_used"] for r in xs), "cost": sum(r["cost"] for r in xs),
                      "share_of_sku": u / sku_by[sk]["returned_all"] if sku_by[sk]["returned_all"] else 0,
                      "theme_rate": (sum(_num(r["units"]) for r in xs if r["in_sales"]) / sold) if sold > 0 else None,
                      "verbatims": [t for t, _ in texts.most_common(2)], "fix": THEME[th][5]})
    key = (lambda f: (-f["cost"], -f["units"])) if p["rank_basis"] == 1 else (lambda f: (-f["units"], -f["cost"]))
    fixes.sort(key=key)
    fixes = fixes[: int(a["top_n"])]

    totals = {"lines": tot_lines, "units": tot_units, "refund": sum(r["refund_used"] for r in returns),
              "cost": tot_cost, "sold": sold_total, "matched": matched, "brand_rate": brand_rate,
              "fixable_units": sum(_num(r["units"]) for r in returns if fixability(r["theme"]) in ("Fixable", "Partly")),
              "comment_lines": sum(1 for r in returns if r["source"] == SRC_COMMENT),
              "code_lines": sum(1 for r in returns if r["source"] in CODE_SOURCES),
              "unclassified": sum(1 for r in returns if r["theme"] == UNCLASSIFIED),
              "fallback": sum(1 for r in returns if r["source"] == SRC_CODE_FALLBACK),
              "estimated": sum(1 for r in returns if r["estimated"])}
    dates = [d for d in (_date(r.get("return_date")) for r in returns) if d]
    totals["period"] = (min(dates), max(dates)) if dates else None
    return totals, themes, skus, channels, fixes


# --------------------------------------------------------------------------- workbook
def hdr(cell, fill=HEADER_FILL):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _cell(ws, r, c, v, fmt=None, bold=False, color=None, wrap=False):
    x = ws.cell(row=r, column=c, value=v)
    x.font = Font(name=FONT, size=10, bold=bold, color=color)
    x.border = BOX
    if fmt:
        x.number_format = fmt
    if wrap:
        x.alignment = Alignment(wrap_text=True, vertical="top")
    return x


def write_workbook(path, returns, sales, products, a, profile, params, brand, totals, themes, skus, channels, fixes):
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

    def arow(r, key, lab, val, fmt, note):
        wa.cell(row=r, column=1, value=lab).font = Font(name=FONT, size=10)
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

    r = 4
    wa.cell(row=r, column=1, value="A. From the Assumptions tab of your input file").font = Font(name=FONT, bold=True, size=10)
    r += 1
    for key, lab, default, fmt, why in TEMPLATE_ASSUMPTIONS:
        changed = abs(float(a[key]) - float(default)) > 1e-9
        arow(r, key, lab, a[key], fmt, ("Changed by you. " if changed else "Default. ") + why)
        r += 1
    r += 1
    wa.cell(row=r, column=1, value="B. Set from your Brand_Profile answers").font = Font(name=FONT, bold=True, size=10)
    r += 1
    for key, lab, val, fmt, note in params:
        arow(r, key, lab, val, fmt, note)
        r += 1
    wa.column_dimensions["A"].width = 66
    wa.column_dimensions["B"].width = 13
    wa.column_dimensions["C"].width = 80
    wa.column_dimensions["D"].width = 14

    # ---------------- Taxonomy
    tx = wb.create_sheet("Taxonomy")
    tx.freeze_panes = "B2"
    for j, h in enumerate(["Theme code", "Theme", "Who owns the fix (edit)", "Fixability (edit)", "What goes here",
                           "First fix to try"], start=1):
        hdr(tx.cell(row=1, column=j, value=h))
    tax_rows = [t for t in THEMES] + [(UNCLASSIFIED, "Not yet classified", "", "Not classified",
                                        "Comment or code not classified yet: rerun the export and classify it.", "")]
    for i, t in enumerate(tax_rows, start=2):
        for j, v in enumerate(t, start=1):
            c = _cell(tx, i, j, v, wrap=(j >= 5), color="0000FF" if j in (3, 4) else None)
        tx.row_dimensions[i].height = 44
    TL = len(tax_rows) + 1
    for col, w in zip("ABCDEF", (20, 30, 30, 16, 60, 60)):
        tx.column_dimensions[col].width = w
    TAX = lambda col: f"Taxonomy!${col}$2:${col}${TL}"

    # ---------------- Sales (copy, used by formulas)
    sv = wb.create_sheet("Sales")
    sv.freeze_panes = "A2"
    for j, h in enumerate(["SKU", "Channel", "Units sold", "Net revenue ($)", "Avg selling price ($)"], start=1):
        hdr(sv.cell(row=1, column=j, value=h), CALC_HEADER_FILL if j == 5 else HEADER_FILL)
    for i, s in enumerate(sales, start=2):
        _cell(sv, i, 1, s["sku"], color="0000FF")
        _cell(sv, i, 2, s["channel"], color="0000FF")
        _cell(sv, i, 3, _num(s.get("units_sold")), "#,##0", color="0000FF")
        _cell(sv, i, 4, s.get("revenue") if _isnum(s.get("revenue")) else None, "$#,##0", color="0000FF")
        _cell(sv, i, 5, f'=IFERROR(D{i}/C{i},"")', "$#,##0.00")
    SLAST = max(len(sales) + 1, 2)
    for col, w in zip("ABCDE", (16, 14, 12, 14, 14)):
        sv.column_dimensions[col].width = w
    SR = lambda col: f"Sales!${col}$2:${col}${SLAST}"

    # ---------------- Returns_Classified
    rc = wb.create_sheet("Returns_Classified")
    rc.freeze_panes = "E3"
    in_keys = [k for k, *_ in RETURN_COLUMNS]
    L = {k: get_column_letter(i) for i, k in enumerate(in_keys, start=1)}
    calc = [("theme", "Theme code (edit to reclassify)"), ("source", "Placed by"), ("label", "Theme"),
            ("owner", "Who owns the fix"), ("fixability", "Fixability"), ("refund_used", "Refund used ($)"),
            ("estimated", "Refund estimated?"), ("cost", "Est. cost of this return ($)"),
            ("code_based", "From reason code only? (1=yes)"), ("in_sales", "Has a Sales row? (1=yes)"),
            ("counts_for_fix", "Counts toward fixable causes? (1=yes)")]
    start = len(in_keys) + 1
    C = {k: get_column_letter(start + i) for i, (k, _h) in enumerate(calc)}
    rc.cell(row=1, column=1, value="YOUR RETURN LINES")
    rc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_keys))
    hdr(rc.cell(row=1, column=1))
    rc.cell(row=1, column=start, value="CLASSIFIED AND CALCULATED (theme codes are editable; everything else is a live formula)")
    rc.merge_cells(start_row=1, start_column=start, end_row=1, end_column=start + len(calc) - 1)
    hdr(rc.cell(row=1, column=start), CALC_HEADER_FILL)
    for i, (k, h, *_r) in enumerate(RETURN_COLUMNS, start=1):
        hdr(rc.cell(row=2, column=i, value=h))
        rc.column_dimensions[get_column_letter(i)].width = {"reason_text": 46, "reason_code": 22, "condition": 16}.get(k, 12)
    for i, (k, h) in enumerate(calc):
        hdr(rc.cell(row=2, column=start + i, value=h), CALC_HEADER_FILL)
        rc.column_dimensions[C[k]].width = {"label": 26, "owner": 26, "source": 18, "theme": 20}.get(k, 12)
    rc.row_dimensions[2].height = 48
    n_ret = len(returns)
    RLAST = 2 + max(n_ret, 1)
    RR = lambda col: f"Returns_Classified!${col}$3:${col}${RLAST}"
    pe = ",".join(f'{C["theme"]}{{n}}="{c}"' for c in PRODUCT_EXPERIENCE)
    for idx, x in enumerate(returns):
        n = 3 + idx
        for j, k in enumerate(in_keys, start=1):
            v = x.get(k)
            if k == "return_date":
                v = _date(v) or v
            if k == "refund" and not _isnum(v):
                v = None
            c = _cell(rc, n, j, v, color="0000FF", wrap=(k == "reason_text"))
            c.number_format = {"refund": "$#,##0.00", "units": "#,##0", "return_date": "yyyy-mm-dd"}.get(k, "General")
        t = f"{C['theme']}{n}"
        f = {
            "theme": x["theme"],
            "source": x["source"],
            "label": f'=IFERROR(VLOOKUP({t},Taxonomy!$A$2:$B${TL},2,0),"Not yet classified")',
            "owner": f'=IFERROR(VLOOKUP({t},Taxonomy!$A$2:$C${TL},3,0),"")',
            "fixability": f'=IFERROR(VLOOKUP({t},Taxonomy!$A$2:$D${TL},4,0),"Not classified")',
            "refund_used": (f'=IF(ISNUMBER({L["refund"]}{n}),{L["refund"]}{n},N({L["units"]}{n})*'
                            f'IFERROR(SUMIFS({SR("D")},{SR("A")},{L["sku"]}{n},{SR("B")},{L["channel"]}{n})/'
                            f'SUMIFS({SR("C")},{SR("A")},{L["sku"]}{n},{SR("B")},{L["channel"]}{n}),'
                            f'IFERROR(SUMIFS({SR("D")},{SR("A")},{L["sku"]}{n})/SUMIFS({SR("C")},{SR("A")},{L["sku"]}{n}),0)))'),
            "estimated": f'=IF(ISNUMBER({L["refund"]}{n}),"No","Yes")',
            "cost": f'={A["handling_cost"]}+{C["refund_used"]}{n}*{A["loss_share"]}',
            "code_based": (f'=IF(OR({C["source"]}{n}="{SRC_CODE}",{C["source"]}{n}="{SRC_CODE_CLASSIFIED}",'
                           f'{C["source"]}{n}="{SRC_CODE_FALLBACK}"),1,0)'),
            "in_sales": f'=IF(COUNTIFS({SR("A")},{L["sku"]}{n},{SR("B")},{L["channel"]}{n})>0,1,0)',
            "counts_for_fix": (f'=IF(AND(OR({C["fixability"]}{n}="Fixable",{C["fixability"]}{n}="Partly"),'
                               f'OR({A["code_trust"]}=1,{C["code_based"]}{n}=0),'
                               f'OR({A["rank_basis"]}<>3,{pe.format(n=n)})),1,0)'),
        }
        for i, (k, h) in enumerate(calc):
            c = _cell(rc, n, start + i, f[k], color="0000FF" if k == "theme" else None)
            c.number_format = {"refund_used": "$#,##0.00", "cost": "$#,##0.00"}.get(k, "General")
    dv = DataValidation(type="list", formula1=f"=Taxonomy!$A$2:$A${TL}", allow_blank=False)
    rc.add_data_validation(dv)
    dv.add(f"{C['theme']}3:{C['theme']}{RLAST}")
    for fx, color in FIX_FILL.items():
        rc.conditional_formatting.add(f"{C['fixability']}3:{C['fixability']}{RLAST}",
                                      FormulaRule(formula=[f'{C["fixability"]}3="{fx}"'], fill=PatternFill("solid", fgColor=color)))
    rc.auto_filter.ref = f"A2:{C['counts_for_fix']}{RLAST}"
    U, TH, SKU, CH = RR(L["units"]), RR(C["theme"]), RR(L["sku"]), RR(L["channel"])
    INS, REF, COST, SRC, FIXC = RR(C["in_sales"]), RR(C["refund_used"]), RR(C["cost"]), RR(C["source"]), RR(C["fixability"])

    # ---------------- Summary (created now so other tabs can reference brand rate)
    sm = wb.create_sheet("Summary", 0)
    sm.sheet_view.showGridLines = False
    sm["A1"] = "Return Reasons Decoder"
    sm["A1"].font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
    per = totals["period"]
    sm["A2"] = f"{brand}  ·  " + (f"returns from {per[0]:%b %d, %Y} to {per[1]:%b %d, %Y}" if per else "returns period not given")
    sm["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    sm["A3"] = ("Themes come from reading each customer comment. Comments are placed into fixed themes by Claude and saved in a "
                "classification file you can check. Read the caveats on the Notes tab.")
    sm["A3"].font = Font(name=FONT, size=9, color="C00000")
    kpis = [
        ("Return lines", f"=COUNTA({SKU})", "#,##0"),
        ("Units returned", f"=SUM({U})", "#,##0"),
        ("Refunds ($)", f"=SUM({REF})", "$#,##0"),
        ("Estimated cost of returns ($)", f"=SUM({COST})", "$#,##0"),
        ("Units sold, same period", f"=SUM({SR('C')})", "#,##0"),
        ("Overall return rate (units returned / sold, SKUs with sales rows)",
         f'=IFERROR(SUMIFS({U},{INS},1)/SUM({SR("C")}),"")', "0.0%"),
        ("Share of returned units with a fixable or partly fixable cause",
         f'=IFERROR((SUMIFS({U},{FIXC},"Fixable")+SUMIFS({U},{FIXC},"Partly"))/SUM({U}),0)', "0.0%"),
        ("Share of lines placed from the customer's own comment", f'=IFERROR(COUNTIF({SRC},"{SRC_COMMENT}")/COUNTA({SKU}),0)', "0.0%"),
        ("Lines not yet classified", f'=COUNTIF({TH},"{UNCLASSIFIED}")', "#,##0"),
    ]
    for j, h in enumerate(["Measure", "Value"], start=1):
        hdr(sm.cell(row=5, column=j, value=h))
    for i, (lab, f, fmt) in enumerate(kpis, start=6):
        _cell(sm, i, 1, lab, bold=True)
        _cell(sm, i, 2, f, fmt)
    BRAND_RATE = "Summary!$B$11"

    # ---------------- Themes
    th = wb.create_sheet("Themes", 1)
    th.freeze_panes = "C2"
    th_heads = ["Theme code", "Theme", "Who owns the fix", "Fixability", "Return lines", "Units returned", "Share of units",
                "Refunds ($)", "Est. cost ($)", "Share of cost", "Placed from comments", "SKU with most units (as run)"]
    nv = int(a["verbatims"])
    th_heads += [f"What customers say #{i} (as run)" for i in range(1, nv + 1)]
    for j, h in enumerate(th_heads, start=1):
        hdr(th.cell(row=1, column=j, value=h), CALC_HEADER_FILL if 5 <= j <= 11 else HEADER_FILL)
    th.row_dimensions[1].height = 44
    T0 = 2
    for i, t in enumerate(themes, start=T0):
        code = t["code"]
        _cell(th, i, 1, code)
        _cell(th, i, 2, f'=IFERROR(VLOOKUP(A{i},Taxonomy!$A$2:$B${TL},2,0),"")', bold=True)
        _cell(th, i, 3, f'=IFERROR(VLOOKUP(A{i},Taxonomy!$A$2:$C${TL},3,0),"")')
        _cell(th, i, 4, f'=IFERROR(VLOOKUP(A{i},Taxonomy!$A$2:$D${TL},4,0),"")')
        _cell(th, i, 5, f"=COUNTIF({TH},A{i})", "#,##0")
        _cell(th, i, 6, f"=SUMIF({TH},A{i},{U})", "#,##0")
        _cell(th, i, 7, f"=IFERROR(F{i}/SUM({U}),0)", "0.0%")
        _cell(th, i, 8, f"=SUMIF({TH},A{i},{REF})", "$#,##0")
        _cell(th, i, 9, f"=SUMIF({TH},A{i},{COST})", "$#,##0")
        _cell(th, i, 10, f"=IFERROR(I{i}/SUM({COST}),0)", "0.0%")
        _cell(th, i, 11, f'=IFERROR(COUNTIFS({TH},A{i},{SRC},"{SRC_COMMENT}")/E{i},0)', "0%")
        _cell(th, i, 12, t["top_sku"])
        for k in range(nv):
            v = t["verbatims"][k] if k < len(t["verbatims"]) else None
            _cell(th, i, 13 + k, f'"{v[0]}" ({v[1]})' if v else "", wrap=True)
        th.row_dimensions[i].height = 42
    TLAST = T0 + len(themes) - 1
    tot = TLAST + 1
    _cell(th, tot, 1, "Total", bold=True)
    for col in (5, 6, 7, 8, 9, 10):
        Lc = get_column_letter(col)
        _cell(th, tot, col, f"=SUM({Lc}{T0}:{Lc}{TLAST})", {5: "#,##0", 6: "#,##0", 7: "0.0%", 8: "$#,##0", 9: "$#,##0", 10: "0.0%"}[col],
              bold=True)
    for fx, color in FIX_FILL.items():
        th.conditional_formatting.add(f"D{T0}:D{TLAST}", FormulaRule(formula=[f'D{T0}="{fx}"'], fill=PatternFill("solid", fgColor=color)))
    for col, w in zip("ABCDEFGHIJKL", (20, 28, 26, 14, 10, 10, 10, 12, 12, 10, 11, 14)):
        th.column_dimensions[col].width = w
    for k in range(nv):
        th.column_dimensions[get_column_letter(13 + k)].width = 40
    ch_ = BarChart()
    ch_.type = "bar"
    ch_.title = "Units returned by theme"
    ch_.height, ch_.width = 8, 16
    ch_.add_data(Reference(th, min_col=6, min_row=1, max_row=TLAST), titles_from_data=True)
    ch_.set_categories(Reference(th, min_col=1, min_row=T0, max_row=TLAST))
    ch_.legend = None
    th.add_chart(ch_, f"B{tot + 3}")

    # ---------------- SKU_View
    sk = wb.create_sheet("SKU_View", 2)
    sk.freeze_panes = "B3"
    base = ["SKU", "Product", "Category", "Units sold", "Units returned (with sales row)", "Units returned (all)",
            "Return rate", "x your overall rate", "Flag", "Refunds ($)", "Est. cost ($)", "Top theme", "Top theme share"]
    theme_cols = ALL_THEMES
    sk.cell(row=1, column=1, value="RETURN RATE BY SKU (compared with your own range, not an industry figure)")
    sk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(base))
    hdr(sk.cell(row=1, column=1), CALC_HEADER_FILL)
    sk.cell(row=1, column=len(base) + 1, value="UNITS RETURNED BY THEME")
    sk.merge_cells(start_row=1, start_column=len(base) + 1, end_row=1, end_column=len(base) + len(theme_cols))
    hdr(sk.cell(row=1, column=len(base) + 1), CALC_HEADER_FILL)
    for j, h in enumerate(base, start=1):
        hdr(sk.cell(row=2, column=j, value=h))
    for j, c in enumerate(theme_cols, start=len(base) + 1):
        hdr(sk.cell(row=2, column=j, value=label(c)))
    sk.row_dimensions[2].height = 48
    t0c = get_column_letter(len(base) + 1)
    t1c = get_column_letter(len(base) + len(theme_cols))
    order = sorted(range(len(skus)), key=lambda i: (-(skus[i]["ratio"] or 0) if skus[i]["flag"] == "High vs your range" else 1,
                                                    -skus[i]["cost"]))
    for idx, i in enumerate(order):
        x = skus[i]
        n = 3 + idx
        _cell(sk, n, 1, x["sku"], bold=True)
        _cell(sk, n, 2, x["name"])
        _cell(sk, n, 3, x["category"])
        _cell(sk, n, 4, f'=SUMIFS({SR("C")},{SR("A")},A{n})', "#,##0")
        _cell(sk, n, 5, f"=SUMIFS({U},{SKU},A{n},{INS},1)", "#,##0")
        _cell(sk, n, 6, f"=SUMIFS({U},{SKU},A{n})", "#,##0")
        _cell(sk, n, 7, f'=IF(D{n}>0,E{n}/D{n},"")', "0.0%")
        _cell(sk, n, 8, f'=IFERROR(G{n}/{BRAND_RATE},"")', "0.0\"x\"")
        _cell(sk, n, 9, f'=IF(D{n}<=0,"No sales data",IF(D{n}<{A["min_units"]},"Too few sales to judge",'
                        f'IF(N(H{n})>={A["high_multiple"]},"High vs your range","")))')
        _cell(sk, n, 10, f"=SUMIFS({REF},{SKU},A{n})", "$#,##0")
        _cell(sk, n, 11, f"=SUMIFS({COST},{SKU},A{n})", "$#,##0")
        _cell(sk, n, 12, f'=IF(F{n}>0,INDEX(${t0c}$2:${t1c}$2,MATCH(MAX({t0c}{n}:{t1c}{n}),{t0c}{n}:{t1c}{n},0)),"")')
        _cell(sk, n, 13, f'=IF(F{n}>0,MAX({t0c}{n}:{t1c}{n})/F{n},"")', "0%")
        for j, c in enumerate(theme_cols, start=len(base) + 1):
            _cell(sk, n, j, f'=SUMIFS({U},{SKU},$A{n},{TH},"{c}")', "#,##0")
    KLAST = 2 + max(len(skus), 1)
    sk.conditional_formatting.add(f"I3:I{KLAST}", FormulaRule(formula=['I3="High vs your range"'],
                                                              fill=PatternFill("solid", fgColor="F8CBAD")))
    for col, w in zip("ABCDEFGHIJKLM", (14, 26, 13, 10, 12, 10, 10, 10, 20, 11, 11, 24, 10)):
        sk.column_dimensions[col].width = w
    for j in range(len(base) + 1, len(base) + len(theme_cols) + 1):
        sk.column_dimensions[get_column_letter(j)].width = 11
    sk.auto_filter.ref = f"A2:{t1c}{KLAST}"

    # ---------------- Channel_View
    cv = wb.create_sheet("Channel_View", 3)
    cb = ["Channel", "Units sold", "Units returned (with sales row)", "Return rate", "Units returned (all)", "Refunds ($)",
          "Est. cost ($)"]
    for j, h in enumerate(cb, start=1):
        hdr(cv.cell(row=1, column=j, value=h))
    for j, c in enumerate(theme_cols, start=len(cb) + 1):
        hdr(cv.cell(row=1, column=j, value=label(c)), CALC_HEADER_FILL)
    cv.row_dimensions[1].height = 48
    for i, x in enumerate(channels, start=2):
        _cell(cv, i, 1, x["channel"], bold=True)
        _cell(cv, i, 2, f'=SUMIFS({SR("C")},{SR("B")},A{i})', "#,##0")
        _cell(cv, i, 3, f"=SUMIFS({U},{CH},A{i},{INS},1)", "#,##0")
        _cell(cv, i, 4, f'=IF(B{i}>0,C{i}/B{i},"")', "0.0%")
        _cell(cv, i, 5, f"=SUMIFS({U},{CH},A{i})", "#,##0")
        _cell(cv, i, 6, f"=SUMIFS({REF},{CH},A{i})", "$#,##0")
        _cell(cv, i, 7, f"=SUMIFS({COST},{CH},A{i})", "$#,##0")
        for j, c in enumerate(theme_cols, start=len(cb) + 1):
            _cell(cv, i, j, f'=SUMIFS({U},{CH},$A{i},{TH},"{c}")', "#,##0")
    for col, w in zip("ABCDEFG", (14, 11, 13, 10, 11, 12, 12)):
        cv.column_dimensions[col].width = w
    for j in range(len(cb) + 1, len(cb) + len(theme_cols) + 1):
        cv.column_dimensions[get_column_letter(j)].width = 11

    # ---------------- Fix_List (as run)
    fl = wb.create_sheet("Fix_List", 1)
    basis_txt = {1: "estimated cost of returns", 2: "units returned", 3: "units returned (product-experience themes only)"}[
        int(pmap["rank_basis"])]
    fl["A1"] = f"Top fixable causes: SKU x theme, ranked by {basis_txt}"
    fl["A1"].font = Font(name=FONT, bold=True, size=13, color="1F3A5F")
    fl["A2"] = ("As run: this list does not update if you reclassify lines. Rerun the skill to refresh it. "
                + ("Lines placed only from a reason code (no comment) are left out, per your answer."
                   if pmap["code_trust"] == 0 else "Lines placed from a reason code alone are included."))
    fl["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")
    fh = ["#", "SKU", "Product", "Theme", "Who owns the fix", "Units returned", "Share of this SKU's returns",
          "Return rate for this cause", "Refunds ($)", "Est. cost ($)", "What customers say", "First fix to try"]
    for j, h in enumerate(fh, start=1):
        hdr(fl.cell(row=4, column=j, value=h))
    fl.row_dimensions[4].height = 44
    for i, f in enumerate(fixes, start=5):
        vals = [i - 4, f["sku"], f["name"], f["label"], f["owner"], f["units"], f["share_of_sku"], f["theme_rate"],
                f["refund"], f["cost"], "\n".join(f'"{v}"' for v in f["verbatims"]) or "(reason code only, no comment)", f["fix"]]
        fmts = [None, None, None, None, None, "#,##0", "0%", "0.0%", "$#,##0", "$#,##0", None, None]
        for j, (v, fm) in enumerate(zip(vals, fmts), start=1):
            _cell(fl, i, j, v, fm, bold=(j == 2), wrap=(j >= 11 or j in (3, 4, 5)))
        fl.row_dimensions[i].height = 48
    if not fixes:
        fl.cell(row=5, column=1, value="No fixable causes on these settings.").font = Font(name=FONT, size=10)
    for col, w in zip("ABCDEFGHIJKL", (4, 13, 22, 20, 22, 9, 10, 10, 10, 10, 44, 48)):
        fl.column_dimensions[col].width = w

    # Summary: theme table + guide
    s0 = 17
    sm.cell(row=s0 - 1, column=1, value="Returns by theme (live, from the Themes tab)").font = Font(name=FONT, bold=True, size=11,
                                                                                                color="1F3A5F")
    for j, h in enumerate(["Theme", "Fixability", "Units returned", "Share of units", "Est. cost ($)", "Share of cost"], start=1):
        hdr(sm.cell(row=s0, column=j, value=h))
    for k, i in enumerate(range(T0, TLAST + 1), start=s0 + 1):
        for j, (col, fm) in enumerate((("B", None), ("D", None), ("F", "#,##0"), ("G", "0.0%"), ("I", "$#,##0"), ("J", "0.0%")),
                                      start=1):
            _cell(sm, k, j, f"=Themes!{col}{i}", fm, bold=(j == 1))
    g0 = s0 + len(themes) + 3
    sm.cell(row=g0, column=1, value="How to read this").font = Font(name=FONT, bold=True, size=11, color="1F3A5F")
    guide = [
        "Every return line sits in one of 9 fixed themes. A line with a customer comment is placed by what the comment says; "
        "a line with only a reason code uses that code.",
        "Fixable = you can act on the cause (listing, size guidance, product, packaging, picking). Partly = some control "
        "(delivery promise, price). Not controllable = customer's own change of mind or no reason given.",
        "Estimated cost of a return = your processing cost per return + the refund x the share of value you lose (Assumptions tab).",
        "Return rates compare each SKU with your own overall rate. 'High vs your range' means at least the multiple set on the "
        "Assumptions tab, with enough units sold to judge.",
        "Fix_List: the SKU x theme pairs worth acting on first, with what customers actually said and who owns the fix.",
        "To reclassify a line, change its theme code on Returns_Classified. Every total updates; Fix_List and the quotes do not.",
    ]
    for i, t in enumerate(guide, start=g0 + 1):
        sm.cell(row=i, column=1, value="•  " + t).font = Font(name=FONT, size=10)
    sm.column_dimensions["A"].width = 62
    for col in "BCDEF":
        sm.column_dimensions[col].width = 15

    # ---------------- Brand_Profile
    sp = wb.create_sheet("Brand_Profile")
    sp.sheet_view.showGridLines = False
    for j, h in enumerate(["Question", "Your answer"], start=1):
        hdr(sp.cell(row=1, column=j, value=h))
    for i, (key, q, opts, d) in enumerate(PROFILE_QUESTIONS, start=2):
        sp.cell(row=i, column=1, value=q).font = Font(name=FONT, size=10)
        sp.cell(row=i, column=1).alignment = Alignment(wrap_text=True)
        sp.cell(row=i, column=2, value=profile.get(key, d)).font = Font(name=FONT, size=10, color="0000FF")
        if key in profile.get("_defaulted", []):
            sp.cell(row=i, column=3, value="(not answered; default used)").font = Font(name=FONT, size=9, italic=True, color="C00000")
    sp.column_dimensions["A"].width = 90
    sp.column_dimensions["B"].width = 44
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
    "Each return line gets one theme. A line with a customer comment is placed by reading the comment (saved in the classification "
    "file); a line with only a reason code uses the code map; a line with neither is 'No reason or too vague'.",
    "Units and refunds are added up by theme, SKU and channel. Missing refund values are estimated as units x average selling price "
    "for that SKU and channel from the Sales tab.",
    "Estimated cost of a return = cost to process one return + refund x share of value lost. Both inputs are yours (Assumptions tab "
    "and profile); neither is an industry figure.",
    "Return rate = units returned / units sold in the same period, counting only SKU and channel pairs that have a Sales row.",
    "'High vs your range' = return rate at least the set multiple of your overall rate, for SKUs with enough units sold.",
    "Fixable causes = SKU x theme pairs in a Fixable or Partly fixable theme, ranked by the basis your goal sets.",
]
CAVEATS = [
    "Customers often pick the reason code that gets them free return shipping (e.g. 'defective'). The comment is trusted over the "
    "code wherever there is one, and the Summary shows how much of the picture rests on comments.",
    "A comment can name more than one cause. Each line is placed in its main cause only, so smaller causes are undercounted.",
    "Lines with no comment and a generic code ('unwanted', 'other') sit in Changed mind or No reason. Some of them are really "
    "size or quality problems the customer didn't bother to explain.",
    "Return rates need the returns and sales to cover the same dates. Returns lag sales by weeks, so a short or recent period "
    "understates rates for fast-growing SKUs.",
    "Wholesale returns are usually batch returns from retailers and don't say much about end customers. Read them separately.",
    "Estimated refunds use average selling price, which ignores discounts on the specific order.",
    "This is a read of what customers say, not proof of the root cause. Confirm a quality theme with the supplier and a picking "
    "theme with the warehouse before acting on it.",
]
WHAT_NOT_INCLUDED = [
    "Which of these returns are abuse or fraud (wardrobing, empty boxes, switched items, serial returners), and what do they cost? "
    "This skill takes every return at face value.",
    "What should happen to each returned unit: restock, refurbish, liquidate or destroy, and how much value does each route "
    "recover? This skill estimates the value lost with one flat share.",
    "Would a different returns policy (window, fees, exchange-first, keep-it refunds) cut returns without hurting conversion? "
    "Policy design is not covered.",
    "What are search terms, reviews, product questions and cart abandonment saying about demand before customers buy, and how "
    "should returns, search and cart data feed the plan? This skill reads only what customers say after buying.",
]
NOTES_SECTIONS = [
    ("How the numbers are built", HOW_BUILT),
    ("Caveats", CAVEATS),
    ("What this skill does not include", WHAT_NOT_INCLUDED),
]


# --------------------------------------------------------------------------- memo
def write_memo(path, a, profile, params, brand, totals, themes, skus, channels, fixes):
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
            for i, w in enumerate(widths):
                t.columns[i].width = Inches(w)
            for row in t.rows:
                for i, w in enumerate(widths):
                    row.cells[i].width = Inches(w)
        doc.add_paragraph()

    def bullets(items):
        for t in items:
            doc.add_paragraph(t, style="List Bullet")

    pmap = {k: v for k, _, v, _, _ in params}
    T = totals
    t = doc.add_paragraph()
    run = t.add_run("Return Reasons Decoder")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    sub = doc.add_paragraph()
    per = T["period"]
    r_ = sub.add_run(f"{brand}  ·  " + (f"returns from {per[0]:%B %d, %Y} to {per[1]:%B %d, %Y}" if per else "returns"))
    r_.italic = True
    r_.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    # 1 Bottom line
    doc.add_heading("1. Bottom line", level=1)
    ranked = sorted([x for x in themes if x["units"] > 0], key=lambda x: -x["cost"])
    lines = [f"{T['lines']:,} return lines, {T['units']:,.0f} units and {money(T['refund'])} refunded, an estimated "
             f"{money(T['cost'])} cost of returns"
             + (f" against {T['sold']:,.0f} units sold: an overall return rate of {T['brand_rate']:.1%}." if T["brand_rate"] else ".")]
    if ranked:
        top3 = ranked[:3]
        lines.append("By cost, the biggest themes are " + ", ".join(f"{x['label'].lower()} ({x['share_cost']:.0%})" for x in top3)
                     + f". {T['fixable_units'] / T['units']:.0%} of returned units have a cause you can fix fully or partly.")
    if fixes:
        f3 = fixes[:3]
        lines.append("The three fixes worth doing first: " + "; ".join(
            f"{f['label'].lower()} on {f['sku']} ({f['name']}), {f['units']:,.0f} units, {money(f['cost'])}, owner: {f['owner'].lower()}"
            for f in f3) + ".")
    high = [x for x in skus if x["flag"] == "High vs your range"]
    if high:
        lines.append(f"{len(high)} SKU(s) return at {a['high_multiple']:.1f}x or more your overall rate: "
                     + ", ".join(f"{x['sku']} ({x['rate']:.0%}, mostly {x['top'].lower()})" for x in
                                 sorted(high, key=lambda x: -x["ratio"])) + ".")
    lines.append(f"{T['comment_lines'] / T['lines']:.0%} of lines were placed from the customer's own comment; the others were "
                 "placed from the reason code alone or had no reason.")
    for l in lines:
        doc.add_paragraph(l)

    # 2 Themes
    doc.add_heading("2. Returns by theme", level=1)
    table(["Theme", "Fixability", "Units", "Share", "Est. cost", "Share of cost", "Who owns the fix"],
          [[x["label"], x["fixability"], f"{x['units']:,.0f}", pct(x["share_units"], 0), money(x["cost"]), pct(x["share_cost"], 0),
            x["owner"]] for x in sorted(themes, key=lambda x: -x["cost"]) if x["lines"]],
          [1.6, 0.9, 0.6, 0.6, 0.8, 0.8, 1.8])

    # 3 Fixes
    basis = {1: "estimated cost", 2: "units returned", 3: "units returned, product-experience themes only"}[int(pmap["rank_basis"])]
    doc.add_heading(f"3. Fixable causes, ranked by {basis}", level=1)
    if fixes:
        table(["SKU", "Cause", "Units", "Est. cost", "What customers say", "First fix to try"],
              [[f"{f['sku']}\n{f['name'][:28]}", f"{f['label']}\n({f['owner']})", f"{f['units']:,.0f}", money(f["cost"]),
                " / ".join(f'"{v}"' for v in f["verbatims"]) or "(code only)", f["fix"]] for f in fixes],
              [1.2, 1.3, 0.5, 0.7, 1.9, 1.9])
    else:
        doc.add_paragraph("No fixable causes on these settings.")

    # 4 SKUs
    doc.add_heading("4. SKUs that return more than the rest of your range", level=1)
    if T["brand_rate"]:
        if high:
            table(["SKU", "Units sold", "Return rate", "x your rate", "Top theme", "Share of its returns"],
                  [[f"{x['sku']}\n{x['name'][:30]}", f"{x['sold']:,.0f}", pct(x["rate"]), f"{x['ratio']:.1f}x", x["top"],
                    pct(x["top_share"], 0)] for x in sorted(high, key=lambda x: -x["ratio"])],
                  [1.8, 0.8, 0.8, 0.8, 1.7, 0.9])
        else:
            doc.add_paragraph(f"No SKU returns at {a['high_multiple']:.1f}x or more your overall rate of {T['brand_rate']:.1%}.")
        few = [x["sku"] for x in skus if x["flag"] == "Too few sales to judge"]
        if few:
            doc.add_paragraph("Too few units sold to judge: " + ", ".join(few) + ".")
        nos = [x["sku"] for x in skus if x["flag"] == "No sales data"]
        if nos:
            doc.add_paragraph("Returns but no sales row (counted in themes, not in rates): " + ", ".join(nos) + ".")
    else:
        doc.add_paragraph("No sales were provided, so there are no return rates. Add units sold for the same period and rerun.")

    # 5 Channels
    doc.add_heading("5. By channel", level=1)
    table(["Channel", "Units sold", "Units returned", "Return rate", "Est. cost", "Top theme"],
          [[c["channel"], f"{c['sold']:,.0f}", f"{c['returned_all']:,.0f}", pct(c["rate"]), money(c["cost"]),
            label(max(ALL_THEMES, key=lambda k: c["by"][k])) if c["returned_all"] else "-"] for c in channels],
          [1.2, 0.9, 1.0, 0.9, 0.9, 2.0])

    # 6 Profile
    doc.add_heading("6. How your answers shaped this", level=1)
    items = [f"Goal '{profile.get('goal', 'Cut the cost of returns')}': fixable causes are ranked by {basis}.",
             f"You lose about {pmap['loss_share']:.0%} of a returned item's value, plus {money(a['handling_cost'])} to process "
             "each return. That sets the estimated cost.",
             ("Lines with only a reason code are left out of the fixable causes, because you don't trust the codes customers pick; "
              "they still count in theme totals." if pmap["code_trust"] == 0 else
              "Lines with only a reason code count toward fixable causes."),
             f"A SKU's return rate is judged once it has sold {pmap['min_units']:,.0f} units."]
    if profile.get("_defaulted"):
        items.append("Not answered, defaults used: " + ", ".join(profile["_defaulted"]) + ".")
    bullets(items)

    doc.add_heading("7. How the numbers are built", level=1)
    bullets(HOW_BUILT)
    doc.add_heading("8. Caveats", level=1)
    bullets(CAVEATS[:5])
    doc.add_heading("9. What this skill does not include", level=1)
    doc.add_paragraph("Questions a deeper analysis would answer:")
    bullets(WHAT_NOT_INCLUDED)
    doc.save(path)


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("out_dir", nargs="?")
    ap.add_argument("--classified", help="CSV of reasons with the 'theme' column filled (from --export-reasons)")
    ap.add_argument("--export-reasons", help="Write the reasons Claude must classify to this CSV and stop")
    ap.add_argument("--previous", help="Earlier classified CSV: its themes are carried into the new export")
    ap.add_argument("--profile", help="JSON file with profile answers (overrides the Brand_Profile tab)")
    ap.add_argument("--brand", default="Your brand")
    ap.add_argument("--check-only", action="store_true")
    args = ap.parse_args()

    returns, sales, products, assumptions, profile, missing = read_input(args.input)
    warnings = data_checks(returns, sales, products, assumptions, missing)
    if args.check_only:
        print(json.dumps({"return_lines": len(returns), "sales_rows": len(sales),
                          "channels": sorted({r["channel"] for r in returns}), "warnings": warnings}, indent=2))
        return
    if args.export_reasons:
        print(json.dumps(export_reasons(returns, args.export_reasons, args.previous), indent=2))
        return
    if not args.out_dir:
        ap.error("out_dir is required unless --check-only or --export-reasons")
    if not returns:
        print(json.dumps({"error": "No return lines found on the Returns tab."}))
        sys.exit(1)
    classified, bad = read_classified(args.classified) if args.classified else ({}, [])
    if bad:
        warnings.append("Theme codes not in the taxonomy were ignored: " + ", ".join(bad[:10]))
    if args.profile:
        with open(args.profile) as fh:
            profile.update(json.load(fh))
    profile["_defaulted"] = [k for k, _, _, _ in PROFILE_QUESTIONS if k not in profile]
    params = derive_parameters(profile, assumptions)
    p = {k: v for k, _, v, _, _ in params}

    assign_themes(returns, classified)
    totals, themes, skus, channels, fixes = compute(returns, sales, products, assumptions, p)
    if totals["unclassified"]:
        warnings.append(f"{totals['unclassified']} line(s) are not yet classified. Rerun --export-reasons with --previous and "
                        "classify the blank rows.")
    if totals["fallback"]:
        warnings.append(f"{totals['fallback']} line(s) have a comment that wasn't classified, so their reason code was used instead.")
    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "Return_reasons_results.xlsx")
    memo = os.path.join(args.out_dir, "Return_reasons_memo.docx")
    write_workbook(xlsx, returns, sales, products, assumptions, profile, params, args.brand, totals, themes, skus, channels, fixes)
    write_memo(memo, assumptions, profile, params, args.brand, totals, themes, skus, channels, fixes)

    r2 = lambda v: round(v, 4) if isinstance(v, float) else v
    summary = {
        "workbook": xlsx, "memo": memo, "warnings": warnings, "defaulted_answers": profile["_defaulted"],
        "parameters": {k: r2(v) for k, v in p.items()},
        "totals": {k: (r2(v) if not isinstance(v, tuple) else [str(d) for d in v]) for k, v in totals.items()},
        "themes": [{"theme": t["code"], "units": t["units"], "share_units": r2(t["share_units"]), "cost": round(t["cost"]),
                    "share_cost": r2(t["share_cost"]), "from_comment": r2(t["from_comment"])} for t in themes],
        "high_return_skus": [{"sku": x["sku"], "rate": r2(x["rate"]), "x_overall": r2(x["ratio"]), "top_theme": x["top"]}
                             for x in skus if x["flag"] == "High vs your range"],
        "fixable_causes": [{"sku": f["sku"], "theme": f["theme"], "units": f["units"], "cost": round(f["cost"]),
                            "owner": f["owner"], "verbatims": f["verbatims"]} for f in fixes],
        "channels": [{"channel": c["channel"], "rate": r2(c["rate"]), "units_returned": c["returned_all"]} for c in channels],
    }
    print(json.dumps(summary, indent=2, default=str))


if __name__ == "__main__":
    main()
