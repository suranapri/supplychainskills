"""Build the input template for the 'Cash locked in inventory' screen.

Usage:
    python make_template.py OUTPUT.xlsx            # blank template with example rows
    python make_template.py OUTPUT.xlsx --sample   # filled with illustrative sample data
"""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from schema import (LOC_COLUMNS, PROFILE_QUESTIONS, SKU_COLUMNS, TEMPLATE_ASSUMPTIONS)

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0", "x": "0.0\"x\""}

SKU_MONEY = {"unit_cost", "net_price"}
SKU_INT = {"units_90d", "units_12m", "on_order", "lead_time_weeks"}
LOC_INT = {"on_hand", "age_0_90", "age_91_180", "age_181_365", "age_365_plus"}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional home-textiles and tableware brand selling on its
# own Shopify store, Amazon (FBA + AWD) and wholesale, with stock at one 3PL.
# All SKUs, suppliers and figures are made up.
# ---------------------------------------------------------------------------
LOCS = ("3PL Reno", "Amazon FBA", "Amazon AWD")
# sku, name, category, supplier, landed cost, net price, units 90d, units 12m,
# units by location (3PL, FBA, AWD), aged split (0-90, 91-180, 181-365, 365+), on order, months since launch, protect, notes
SAMPLE_SKUS = [
    ("HL-TWL-WHT", "Bath towel set, white", "Bath", "Eastport Textiles", 12.00, 38.00, 4500, 17000, (1500, 1300, 400), (.85, .15, 0, 0), 2400, None, "", None),
    ("HL-TWL-GRY", "Bath towel set, grey", "Bath", "Eastport Textiles", 12.00, 38.00, 2700, 10500, (900, 1100, 600), (.70, .25, .05, 0), 1800, None, "", None),
    ("HL-TWL-SAGE", "Bath towel set, sage", "Bath", "Eastport Textiles", 12.50, 38.00, 900, 4800, (1600, 700, 300), (.30, .30, .35, .05), 0, None, "", None),
    ("HL-HAND-4", "Hand towels, 4 pk", "Bath", "Eastport Textiles", 6.00, 22.00, 3600, 13000, (1200, 900, 0), (.90, .10, 0, 0), 1500, None, "", None),
    ("HL-SHWR", "Waffle shower curtain", "Bath", "Eastport Textiles", 13.00, 42.00, 720, 4300, (1300, 800, 0), (.30, .30, .35, .05), 0, None, "", None),
    ("HL-BATHMAT", "Cotton bath mat", "Bath", "Indigo Loom", 8.00, 29.00, 1530, 6100, (700, 900, 500), (.75, .20, .05, 0), 0, None, "", None),
    ("HL-ROBE", "Waffle robe", "Bath", "Eastport Textiles", 22.00, 79.00, 300, 300, (1200, 600, 0), (1, 0, 0, 0), 0, 2, "", "Launched this autumn"),
    ("HL-MUG-4", "Stoneware mugs, set of 4", "Kitchen", "Lotus Bay Ceramics", 9.00, 32.00, 1800, 7000, (1300, 700, 0), (.80, .20, 0, 0), 1600, None, "", None),
    ("HL-BOWL-4", "Stoneware bowls, set of 4", "Kitchen", "Lotus Bay Ceramics", 11.00, 36.00, 900, 4200, (1400, 500, 0), (.40, .30, .30, 0), 0, None, "", None),
    ("HL-APRN-NVY", "Canvas apron, navy", "Kitchen", "Indigo Loom", 7.00, 24.00, 450, 2600, (1100, 700, 0), (.25, .25, .40, .10), 0, None, "", None),
    ("HL-TEA-TWL", "Printed tea towels, 2 pk", "Kitchen", "Cascade Print Co", 3.20, 15.00, 2700, 9800, (600, 500, 0), (.95, .05, 0, 0), 0, None, "", None),
    ("HL-RUN-LIN", "Linen table runner", "Dining", "Indigo Loom", 11.00, 34.00, 270, 1900, (1700, 700, 0), (.15, .20, .45, .20), 0, None, "", None),
    ("HL-NAP-TERR", "Terracotta napkins, set of 6", "Dining", "Indigo Loom", 5.50, 19.00, 0, 300, (1400, 0, 0), (0, 0, .30, .70), 0, None, "", "Colour dropped from the site in spring"),
    ("HL-COAST", "Cork coasters, 6 pk", "Dining", "Northfield Goods", 2.50, 12.00, 90, 900, (1500, 500, 0), (.10, .20, .40, .30), 0, None, "", None),
    ("HL-PLACEMAT", "Woven placemats, 4 pk", "Dining", "Northfield Goods", 6.00, 24.00, 990, 4100, (900, 400, 0), (.60, .30, .10, 0), 0, None, "", None),
    ("HL-THROW-HOL", "Holiday plaid throw", "Living", "Eastport Textiles", 18.00, 59.00, 150, 5200, (2600, 0, 400), (.20, .10, .70, 0), 0, None, "Y", "Seasonal: holding for Q4"),
    ("HL-THROW-OAT", "Knit throw, oat", "Living", "Eastport Textiles", 16.00, 54.00, 1350, 5600, (900, 700, 500), (.80, .20, 0, 0), 1200, None, "", None),
    ("HL-PILL-LIN", "Linen pillow cover", "Living", "Indigo Loom", 6.50, 26.00, 2250, 8400, (800, 1000, 600), (.85, .15, 0, 0), 0, None, "", None),
    ("HL-PILL-VEL", "Velvet pillow cover, rust", "Living", "Indigo Loom", 7.50, 28.00, 360, 3100, (1500, 900, 0), (.20, .20, .50, .10), 0, None, "", None),
    ("HL-TOTE", "Market tote", "Accessories", "Cascade Print Co", 4.00, 18.00, 1800, 6500, (900, 500, 0), (.90, .10, 0, 0), 0, None, "", None),
    ("HL-SHEET-Q", "Percale sheet set, queen", "Bedding", "Eastport Textiles", 24.00, 89.00, 1620, 6800, (700, 900, 800), (.70, .25, .05, 0), 2000, None, "", None),
    ("HL-DUVET-Q", "Linen duvet cover, queen", "Bedding", "Indigo Loom", 42.00, 149.00, 120, 1500, (600, 350, 0), (.20, .30, .40, .10), 0, None, "", None),
]
SUPPLIER_LEAD = {"Eastport Textiles": 14, "Indigo Loom": 16, "Lotus Bay Ceramics": 12, "Cascade Print Co": 4}
SAMPLE_PROFILE = {"goal": "Balance cash and margin", "cost_of_capital": 0.10, "lead_time": 12,
                  "markdown_depth": "30%", "liquidation_pct": 0.20,
                  "protect_status": "Yes, marked in the Protect column"}


def sample_rows(as_of):
    skus, locs = [], []
    for (sku, name, cat, sup, cost, price, u90, u12, by_loc, aged, oo, age_m, protect, notes) in SAMPLE_SKUS:
        skus.append({
            "sku": sku, "name": name, "category": cat, "supplier": sup, "lead_time_weeks": SUPPLIER_LEAD.get(sup), "unit_cost": cost, "net_price": price,
            "units_90d": u90, "units_12m": u12, "on_order": oo or None,
            "launch_date": (as_of - dt.timedelta(days=int(age_m * 30.4))) if age_m else None,
            "protect": protect or None, "notes": notes,
        })
        for loc, units in zip(LOCS, by_loc):
            if units <= 0:
                continue
            b = [round(units * s) for s in aged]
            b[0] += units - sum(b)
            locs.append({"sku": sku, "location": loc, "on_hand": units, "age_0_90": b[0], "age_91_180": b[1],
                         "age_181_365": b[2], "age_365_plus": b[3]})
    return skus, locs


def style_header(cell):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _data_sheet(wb, title, columns, rows, example_rows, money_keys, int_keys, n_blank, key_col="sku"):
    ws = wb.create_sheet(title)
    ws.freeze_panes = "B2"
    for j, (key, header, req, helptext) in enumerate(columns, start=1):
        c = ws.cell(row=1, column=j, value=header + (" *" if req else ""))
        style_header(c)
        c.comment = Comment(helptext, "Template")
        ws.column_dimensions[get_column_letter(j)].width = 32 if key in ("name", "notes", "supplier") else 16
    ws.row_dimensions[1].height = 64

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
            elif key == "launch_date":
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


def build(path, sample=False):
    as_of = dt.date.today()
    wb = Workbook()

    # ------------------------------------------------------------------ Read_Me
    ws = wb.active
    ws.title = "Read_Me"
    ws.sheet_view.showGridLines = False
    lines = [
        ("Cash locked in inventory. Input template", "title"),
        ("How much cash is sitting in stock that isn't selling, and what to do with it.", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 6 questions (or let Claude ask you). They set what stock costs to hold and how hard to push clearance.", None),
        ("2.  SKU_Master: one row per SKU: cost, net selling price, last 90 days of units, supplier lead time, units on order (optional).", None),
        ("3.  Inventory_by_Location: one row per SKU per location, with your aging buckets if you have them.", None),
        ("4.  Assumptions: review the thresholds. Defaults are starting points; change any you know better.", None),
        ("5.  Give this file to Claude with the 'Cash locked in inventory' skill. You get a workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (SKU starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it.", None),
        ("", None),
        ("Where to find the data", "h"),
        ("Units and net price, last 90 days: Shopify Analytics > Reports > Sales by product variant SKU; Amazon Business Reports > "
         "Detail Page Sales and Traffic by Child Item; wholesale orders from your ERP or invoicing (NetSuite, QuickBooks, Cin7, Faire). "
         "Add channels together per SKU.", None),
        ("On hand and aging by location: 3PL portal inventory and aging report (ShipBob, Extensiv, ShipHero, Deliverr); "
         "Amazon Seller Central > Inventory > Inventory Age (FBA) and the AWD inventory report; ERP inventory valuation (NetSuite: "
         "Inventory Aging / Inventory Valuation by location).", None),
        ("Landed cost: your ERP item cost or costing sheet (product + inbound freight + duty).", None),
        ("Open POs: ERP purchase order report, or your PO tracker. Optional: leave Units on order blank if you don't track them.", None),
        ("Supplier lead time: weeks from placing a PO to stock on hand, from recent POs (PO date to received date), not a quote.", None),
        ("Supplier payment terms and deposits are not needed here: they are covered by the Supplier Terms & Cash Cycle skill.", None),
        ("", None),
        ("Good to know", "h"),
        ("No aging report? Leave the age columns blank: the screen falls back to days of inventory at the current sales rate.", None),
        ("Net price should be an average across channels after discounts, so a wholesale-heavy SKU shows a lower price.", None),
        ("Your data stays in your own Claude workspace. Nothing is sent anywhere else.", None),
    ]
    for i, (txt, kind) in enumerate(lines, start=1):
        c = ws.cell(row=i, column=1, value=txt)
        c.font = {"title": Font(name=FONT, bold=True, size=16, color="1F3A5F"),
                  "sub": Font(name=FONT, italic=True, size=11, color="595959"),
                  "h": Font(name=FONT, bold=True, size=12, color="1F3A5F")}.get(kind, Font(name=FONT, size=10))
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 140

    # ------------------------------------------------------------ Brand_Profile
    ws = wb.create_sheet("Brand_Profile")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "How you think about your stock: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set what stock costs to hold, how long you're willing to wait for it to sell, and what clearing it is worth."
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
            formula = '"' + ",".join(o.replace(",", "") for o in opts) + '"'
            if len(formula) <= 255 and all("," not in o for o in opts):
                dv = DataValidation(type="list", formula1=formula, allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(ans)
        elif key in ("cost_of_capital", "liquidation_pct"):
            ws.cell(row=r, column=4, value="Enter a % e.g. 10%").font = Font(name=FONT, size=9, color="595959")
            ans.number_format = "0.0%"
        else:
            ws.cell(row=r, column=4, value="Enter a number").font = Font(name=FONT, size=9, color="595959")
        if sample:
            ans.value = SAMPLE_PROFILE[key]
        ws.cell(row=r, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 3, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 44
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 72
    ws.column_dimensions["C"].width = 40
    ws.column_dimensions["D"].width = 60
    ws.column_dimensions["E"].width = 16

    # ------------------------------------------------------------- data sheets
    if sample:
        k_rows, l_rows = sample_rows(as_of)
    else:
        k_rows, l_rows = [], []
    ex_sku = [{"sku": "EXAMPLE-01", "name": "Bath towel set, white", "category": "Bath", "supplier": "EXAMPLE Textiles", "lead_time_weeks": 14,
               "unit_cost": 12.00, "net_price": 38.00, "units_90d": 4500, "units_12m": 17000, "on_order": 2400,
               "notes": "Example rows are ignored: overwrite or delete"}]
    ex_loc = [{"sku": "EXAMPLE-01", "location": "3PL Reno", "on_hand": 1500, "age_0_90": 1275, "age_91_180": 225,
               "age_181_365": 0, "age_365_plus": 0},
              {"sku": "EXAMPLE-01", "location": "Amazon FBA", "on_hand": 1300, "age_0_90": 1105, "age_91_180": 195,
               "age_181_365": 0, "age_365_plus": 0}]
    _data_sheet(wb, "SKU_Master", SKU_COLUMNS, k_rows, ex_sku, SKU_MONEY, SKU_INT, 300)
    ws = wb["SKU_Master"]
    dv = DataValidation(type="list", formula1='"Y"', allow_blank=True)
    ws.add_data_validation(dv)
    pcol = get_column_letter([c[0] for c in SKU_COLUMNS].index("protect") + 1)
    dv.add(f"{pcol}2:{pcol}{ws.max_row}")
    _data_sheet(wb, "Inventory_by_Location", LOC_COLUMNS, l_rows, ex_loc, set(), LOC_INT, 600)

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Thresholds and cost assumptions"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "Defaults are starting points, not industry benchmarks. Change any value you know better (yellow cells)."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Why / how to set it", "Key"], start=1):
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
        ws.row_dimensions[i].height = 34
    ws.column_dimensions["A"].width = 62
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 80
    ws.column_dimensions["D"].width = 16

    wb.save(path)
    return path


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "cash_locked_in_inventory_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
