"""Build the input template for the Cover & Reorder Check.

Usage:
    python make_template.py OUTPUT.xlsx            # blank template with example rows
    python make_template.py OUTPUT.xlsx --sample   # filled with illustrative sample data
"""
import datetime as dt
import os
import random
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from schema import (INV_COLUMNS, LOCATION_TYPES, PO_COLUMNS, PROFILE_QUESTIONS, SALES_COLUMNS, SKU_COLUMNS,
                    TEMPLATE_ASSUMPTIONS, WEEKS)

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0"}
DATE_KEYS = {"order_date", "receipt_date", "expected_date", "inbound_eta"}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional pet supplies brand selling on Amazon (FBA, with
# AWD as reserve storage) and on its own site + wholesale from two 3PL warehouses.
# All SKUs, suppliers and figures are made up.
# ---------------------------------------------------------------------------
# sku: (name, supplier, unit cost, system LT weeks, MOQ,
#       received PO lead times in weeks (actual), open POs [(units, weeks ago ordered, destination, expected in weeks or None)],
#       {location: (weekly demand, noise cv, shape, on hand in weeks of cover, inbound units, oos days)})
# shape: 'flat' | 'surge' (last 4 weeks ~+60%) | 'drop' | 'new' (first 6 weeks blank)
SAMPLE = {
    "RP-KIB-BAG": ("Freeze-dried kibble topper, 2 lb", "Harbor Foods Co.", 9.40, 10, 2000,
                   [10, 11, 9, 12, 10, 11], [(6000, 9, "3PL-East", 3)],
                   {"FBA-US": (420, 0.15, "flat", 1.5, 0, 0), "AWD-US": (0, 0, "feed", 0.0, 0, 0),
                    "3PL-East": (160, 0.18, "flat", 22, 0, 0), "3PL-West": (90, 0.2, "flat", 9, 0, 0)}),
    "RP-LEASH6": ("Reflective leash, 6 ft", "Linyi Pet Goods", 3.10, 12, 1000,
                  [12, 13, 11, 12, 12], [(3000, 6, "3PL-East", 6)],
                  {"FBA-US": (140, 0.2, "flat", 8, 600, 0), "3PL-East": (60, 0.25, "flat", 14, 0, 0)}),
    "RP-HARN-M": ("No-pull harness, medium", "Linyi Pet Goods", 6.80, 8, 500,
                  [13, 15, 14, 16, 14], [],
                  {"FBA-US": (110, 0.2, "flat", 9, 0, 0), "AWD-US": (0, 0, "feed", 0.0, 0, 0),
                   "3PL-East": (45, 0.25, "flat", 11, 0, 0)}),
    "RP-BOWL-SS": ("Stainless bowl set", "Ningbo Steelware", 4.20, 10, 1500,
                   [10, 10, 11, 9], [(2000, 4, "3PL-East", 7)],
                   {"FBA-US": (35, 0.3, "drop", 40, 0, 0), "3PL-East": (25, 0.3, "drop", 70, 0, 0)}),
    "RP-TOY-ROPE": ("Rope tug toy, 3-knot", "Linyi Pet Goods", 1.90, 12, 2000,
                    [12, 12, 13, 11], [(4000, 3, "3PL-East", 9)],
                    {"FBA-US": (200, 0.15, "surge", 7, 0, 0), "3PL-East": (70, 0.2, "surge", 12, 0, 0)}),
    "RP-BED-L": ("Orthopedic bed, large", "Dongguan Home Textiles", 21.50, 14, 300,
                 [14, 16, 15, 17], [],
                 {"FBA-US": (28, 0.3, "flat", 5, 0, 0), "3PL-East": (12, 0.35, "flat", 16, 0, 0),
                  "3PL-West": (0, 0, "none", 0, 0, 0)}),
    "RP-TREAT-SM": ("Salmon training treats, small", "Harbor Foods Co.", 3.60, 8, 3000,
                    [8, 9, 8, 8, 9, 8], [(5000, 5, "AWD-US", 4)],
                    {"FBA-US": (300, 0.15, "flat", 2.5, 0, 18), "AWD-US": (0, 0, "feed", 0.0, 0, 0),
                     "3PL-East": (80, 0.2, "flat", 10, 0, 0)}),
    "RP-BRUSH": ("Deshedding brush", "Ningbo Steelware", 2.70, 9, 1000,
                 [11, 13], [],
                 {"FBA-US": (75, 0.25, "flat", 12, 0, 0), "3PL-East": (30, 0.3, "flat", 15, 0, 0)}),
    "RP-COLLAR": ("Breakaway cat collar, 2 pk", "Linyi Pet Goods", 1.40, None, 2000,
                  [], [],
                  {"FBA-US": (60, 0.3, "flat", 18, 0, 0), "3PL-East": (25, 0.3, "flat", 20, 0, 0)}),
    "RP-CRATE": ("Collapsible travel crate", "Dongguan Home Textiles", 18.00, 14, 200,
                 [15], [(600, 2, "3PL-East", 12)],
                 {"FBA-US": (40, 0.3, "new", 6, 0, 0), "3PL-East": (15, 0.35, "new", 8, 0, 0)}),
    "RP-SHAMP": ("Oatmeal dog shampoo, 16 oz", "Cascade Botanicals", 2.95, 6, 1200,
                 [6, 7, 6, 6, 7], [(2400, 3, "AWD-US", 3)],
                 {"FBA-US": (150, 0.15, "flat", 4, 0, 0), "AWD-US": (0, 0, "feed", 0.0, 0, 0),
                  "3PL-East": (50, 0.2, "flat", 9, 0, 0), "3PL-West": (30, 0.25, "flat", 10, 0, 0)}),
    "RP-POOP-BAG": ("Compostable waste bags, 240 ct", "Cascade Botanicals", 3.30, 6, 2000,
                    [6, 9, 5, 10, 7, 8], [(3000, 9, "3PL-East", -1)],
                    {"FBA-US": (260, 0.2, "flat", 7, 0, 0), "3PL-East": (110, 0.25, "flat", 6, 0, 0),
                     "3PL-West": (60, 0.25, "flat", 5, 0, 0)}),
}
# AWD reserve stock (units) and which FBA location it feeds
AWD_STOCK = {"RP-KIB-BAG": 1200, "RP-HARN-M": 300, "RP-TREAT-SM": 0, "RP-SHAMP": 900}
LOC_TYPE = {"FBA-US": "FBA", "AWD-US": "AWD", "3PL-East": "3PL", "3PL-West": "3PL"}
SAMPLE_PROFILE = {"service_level": "95%", "review_weeks": 4, "max_cover": 26, "default_lt": 10,
                  "transfer_weeks": 2, "cost_of_capital": 0.10}


def sample_rows(as_of):
    """Return (sku_rows, inv_rows, sales_rows, po_rows) of dicts for the illustrative sample."""
    rnd = random.Random(42)
    skus, inv, sales, pos = [], [], [], []
    n = 0
    for sku, (name, sup, cost, sys_lt, moq, lts, open_pos, locs) in SAMPLE.items():
        skus.append({"sku": sku, "name": name, "supplier": sup, "unit_cost": cost, "system_lt": sys_lt, "moq": moq,
                     "notes": {"RP-CRATE": "Launched 6 weeks ago", "RP-BED-L": "3PL-West stock left from a cancelled wholesale order",
                               "RP-BRUSH": "Moved to a new supplier last quarter"}.get(sku)})
        # received POs, oldest first, roughly every 7 weeks
        for i, lt in enumerate(lts):
            ago = 7 * (len(lts) - i) + lt + 2
            od = as_of - dt.timedelta(weeks=ago)
            n += 1
            dest = "AWD-US" if sku in AWD_STOCK and i % 2 else "3PL-East"
            pos.append({"po": f"PO-{1000 + n}", "sku": sku, "supplier": sup, "order_date": od,
                        "receipt_date": od + dt.timedelta(days=int(lt * 7 + rnd.randint(-2, 2))),
                        "qty": moq * 2, "qty_received": None, "destination": dest, "expected_date": None})
        for units, ago, dest, eta in open_pos:
            od = as_of - dt.timedelta(weeks=ago)
            n += 1
            pos.append({"po": f"PO-{1000 + n}", "sku": sku, "supplier": sup, "order_date": od, "receipt_date": None,
                        "qty": units, "qty_received": None, "destination": dest,
                        "expected_date": as_of + dt.timedelta(weeks=eta) if eta is not None else None})
        for loc, (d, cv, shape, cover_wk, inbound, oos) in locs.items():
            row = {"sku": sku, "location": loc, "loc_type": LOC_TYPE[loc], "feeds": None, "on_hand": 0,
                   "inbound": inbound or None,
                   "inbound_eta": as_of + dt.timedelta(weeks=1) if inbound else None}
            if shape == "feed":
                row["feeds"] = "FBA-US"
                row["on_hand"] = AWD_STOCK.get(sku, 0)
                inv.append(row)
                continue
            if shape == "none":
                row["on_hand"] = 420
                inv.append(row)
                sales.append({"sku": sku, "location": loc, **{f"w{i}": 0 for i in range(1, WEEKS + 1)}})
                continue
            wk = {}
            for i in range(1, WEEKS + 1):
                if shape == "new" and i <= 6:
                    wk[f"w{i}"] = None
                    continue
                mult = 1.0
                if shape == "surge" and i > WEEKS - 4:
                    mult = 1.6
                if shape == "drop":
                    mult = 1.3 - 0.05 * i
                if oos and i in (11, 12):
                    mult *= 0.35  # stockout suppressed the last two weeks
                wk[f"w{i}"] = max(0, round(d * mult * (1 + rnd.gauss(0, cv))))
            sales.append({"sku": sku, "location": loc, **wk, "oos_days": oos or None})
            row["on_hand"] = round(d * cover_wk)
            inv.append(row)
    return skus, inv, sales, pos


def style_header(cell):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _data_sheet(wb, title, columns, rows, example_rows, money_keys, int_keys, n_blank):
    ws = wb.create_sheet(title)
    ws.freeze_panes = "C2"
    for j, (key, header, req, helptext) in enumerate(columns, start=1):
        c = ws.cell(row=1, column=j, value=header + (" *" if req else ""))
        style_header(c)
        c.comment = Comment(helptext, "Template")
        ws.column_dimensions[get_column_letter(j)].width = (
            32 if key in ("name", "notes") else (9 if key.startswith("w") and key[1:].isdigit() else 15))
    ws.row_dimensions[1].height = 58

    def write_row(r, values, example=False):
        for j, (key, *_rest) in enumerate(columns, start=1):
            c = ws.cell(row=r, column=j, value=values.get(key))
            c.font = Font(name=FONT, size=10, color="808080" if example else "0000FF", italic=example)
            c.fill = GREY if example else YELLOW
            c.border = BOX
            if key in money_keys:
                c.number_format = "$#,##0.00"
            elif key in int_keys:
                c.number_format = "#,##0"
            elif key in DATE_KEYS:
                c.number_format = "yyyy-mm-dd"

    if rows:
        for i, vals in enumerate(rows, start=2):
            write_row(i, vals)
        last = 1 + len(rows)
    else:
        for i, vals in enumerate(example_rows, start=2):
            write_row(i, vals, example=True)
        start = 2 + len(example_rows)
        for r in range(start, start + n_blank):
            write_row(r, {})
        last = start + n_blank - 1
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{last}"
    return ws


def build(path, sample=False, as_of=None):
    as_of = as_of or dt.date.today()
    wb = Workbook()

    # ------------------------------------------------------------------ Read_Me
    ws = wb.active
    ws.title = "Read_Me"
    ws.sheet_view.showGridLines = False
    lines = [
        ("Cover & Reorder Check. Input template", "title"),
        ("Which SKUs will run out or pile up at each location, given how long your suppliers really take.", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 6 questions (or let Claude ask you). They set safety stock, the order cycle and what counts as overstock.", None),
        ("2.  SKU_Master: one row per SKU: cost, the lead time your system uses today, MOQ.", None),
        ("3.  Inventory_by_Location: one row per SKU per location: units on hand today and units already on the way to that location.", None),
        ("4.  Sales_by_Location: one row per SKU per selling location: units shipped in each of the last 12 weeks.", None),
        ("5.  Purchase_Orders: every PO line from the last 12-18 months, received and still open.", None),
        ("6.  Assumptions: review the defaults; change any you know better.", None),
        ("7.  Give this file to Claude with the Cover & Reorder Check skill. You get a scored workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (SKU starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it.", None),
        ("", None),
        ("Where to find the data", "h"),
        ("Amazon FBA stock: Seller Central inventory reports (FBA Inventory or Restock Inventory): Available units by SKU; inbound shipments from the shipping queue.", None),
        ("Amazon AWD stock: the AWD inventory view in Seller Central. Enter the FBA location it feeds in 'Feeds location'.", None),
        ("Amazon weekly sales: Business Reports (Sales and Traffic by Child Item) run week by week, or the Amazon Fulfilled Shipments report summed by week.", None),
        ("Own site and wholesale: Shopify sales by product variant SKU by week; wholesale shipments from your ERP or order system. Put them against the 3PL or warehouse they ship from.", None),
        ("3PL stock: your 3PL portal (ShipBob, Extensiv, ShipHero, Deliverr and others): on hand by warehouse and units shipped by week.", None),
        ("Purchase orders: your ERP or inventory app (NetSuite, QuickBooks, Cin7, Linnworks, a PO tracker sheet): order date, receipt date, units, destination.", None),
        ("", None),
        ("Good to know", "h"),
        ("Inbound vs open POs: units already shipped and on the way go on Inventory_by_Location (Inbound). POs the supplier hasn't shipped go on Purchase_Orders. Don't enter the same units twice.", None),
        ("AWD and other reserve stock doesn't sell from where it sits. Give it a row with 'Feeds location' filled in and no Sales row.", None),
        ("Days out of stock: if a SKU ran out at a location, enter the days. The screen corrects demand for weeks it couldn't sell.", None),
        ("Your data stays in your own Claude workspace. Nothing is sent anywhere else.", None),
    ]
    for i, (txt, kind) in enumerate(lines, start=1):
        c = ws.cell(row=i, column=1, value=txt)
        c.font = {"title": Font(name=FONT, bold=True, size=16, color="1F3A5F"),
                  "sub": Font(name=FONT, italic=True, size=11, color="595959"),
                  "h": Font(name=FONT, bold=True, size=12, color="1F3A5F")}.get(kind, Font(name=FONT, size=10))
    ws.column_dimensions["A"].width = 150

    # ------------------------------------------------------------ Brand_Profile
    ws = wb.create_sheet("Brand_Profile")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "How you run inventory: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set how much safety stock you hold, how much one order should cover, and when stock counts as too much."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["#", "Question", "Your answer", "Options", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    for i, (key, q, opts, default) in enumerate(PROFILE_QUESTIONS, start=1):
        r = 4 + i
        ws.cell(row=r, column=1, value=i).font = Font(name=FONT, size=10)
        ws.cell(row=r, column=2, value=q).font = Font(name=FONT, size=10)
        ans = ws.cell(row=r, column=3)
        ans.fill, ans.border = YELLOW, BOX
        ans.font = Font(name=FONT, size=10, color="0000FF")
        if opts:
            ws.cell(row=r, column=4, value=" / ".join(opts)).font = Font(name=FONT, size=9, color="595959")
            dv = DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(ans)
        elif key == "cost_of_capital":
            ws.cell(row=r, column=4, value="Enter a % e.g. 10%").font = Font(name=FONT, size=9, color="595959")
            ans.number_format = "0.0%"
        else:
            ws.cell(row=r, column=4, value="Enter a number of weeks").font = Font(name=FONT, size=9, color="595959")
        if sample:
            ans.value = SAMPLE_PROFILE[key]
        ws.cell(row=r, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 34
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 84
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 40
    ws.column_dimensions["E"].width = 16

    # ------------------------------------------------------------- data sheets
    if sample:
        k_rows, i_rows, s_rows, p_rows = sample_rows(as_of)
    else:
        k_rows = i_rows = s_rows = p_rows = []
    ex_sku = [{"sku": "EXAMPLE-01", "name": "Example product", "supplier": "Example supplier", "unit_cost": 9.40,
               "system_lt": 10, "moq": 2000, "notes": "Example rows are ignored: overwrite or delete"}]
    ex_inv = [
        {"sku": "EXAMPLE-01", "location": "FBA-US", "loc_type": "FBA", "on_hand": 630, "inbound": 500},
        {"sku": "EXAMPLE-01", "location": "AWD-US", "loc_type": "AWD", "feeds": "FBA-US", "on_hand": 1200},
        {"sku": "EXAMPLE-01", "location": "3PL-East", "loc_type": "3PL", "on_hand": 3500},
    ]
    ex_sales = [
        {"sku": "EXAMPLE-01", "location": "FBA-US", **{f"w{i}": 400 + 5 * i for i in range(1, WEEKS + 1)}, "oos_days": 3},
        {"sku": "EXAMPLE-01", "location": "3PL-East", **{f"w{i}": 160 for i in range(1, WEEKS + 1)}},
    ]
    ex_po = [{"po": "EXAMPLE-PO1", "sku": "EXAMPLE-01", "supplier": "Example supplier", "order_date": as_of - dt.timedelta(weeks=20),
              "receipt_date": as_of - dt.timedelta(weeks=9), "qty": 4000, "destination": "3PL-East"},
             {"po": "EXAMPLE-PO2", "sku": "EXAMPLE-01", "supplier": "Example supplier", "order_date": as_of - dt.timedelta(weeks=5),
              "qty": 4000, "destination": "3PL-East", "expected_date": as_of + dt.timedelta(weeks=5)}]
    wk_keys = {f"w{i}" for i in range(1, WEEKS + 1)} | {"oos_days"}
    _data_sheet(wb, "SKU_Master", SKU_COLUMNS, k_rows, ex_sku, {"unit_cost"}, {"moq"}, 300)
    _data_sheet(wb, "Inventory_by_Location", INV_COLUMNS, i_rows, ex_inv, set(), {"on_hand", "inbound"}, 600)
    ws = wb["Inventory_by_Location"]
    dv = DataValidation(type="list", formula1='"' + ",".join(LOCATION_TYPES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    tcol = get_column_letter([c[0] for c in INV_COLUMNS].index("loc_type") + 1)
    dv.add(f"{tcol}2:{tcol}{ws.max_row}")
    _data_sheet(wb, "Sales_by_Location", SALES_COLUMNS, s_rows, ex_sales, set(), wk_keys, 600)
    _data_sheet(wb, "Purchase_Orders", PO_COLUMNS, p_rows, ex_po, set(), {"qty", "qty_received"}, 1000)

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Screen assumptions"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "Defaults are starting points. Change any value you know better (yellow cells)."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Why", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    for i, (key, label, default, fmt, why) in enumerate(TEMPLATE_ASSUMPTIONS, start=5):
        ws.cell(row=i, column=1, value=label).font = Font(name=FONT, size=10)
        ws.cell(row=i, column=1).alignment = Alignment(wrap_text=True, vertical="center")
        v = ws.cell(row=i, column=2, value=default)
        v.font = Font(name=FONT, size=10, color="0000FF")
        v.fill, v.border, v.number_format = YELLOW, BOX, FMT[fmt]
        w = ws.cell(row=i, column=3, value=why)
        w.font = Font(name=FONT, size=9, color="595959")
        w.alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(row=i, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        ws.row_dimensions[i].height = 30
    ws.column_dimensions["A"].width = 62
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 80
    ws.column_dimensions["D"].width = 18

    wb.save(path)
    return path


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "cover_reorder_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
