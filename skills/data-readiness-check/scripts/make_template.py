"""Build the input template for the Data Readiness Check.

Usage:
    python make_template.py OUTPUT.xlsx            # blank template with example rows
    python make_template.py OUTPUT.xlsx --sample   # filled with illustrative sample data
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from schema import ITEM_COLUMNS, PROFILE_QUESTIONS, SALES_COLUMNS, TEMPLATE_ASSUMPTIONS

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0"}

ITEM_MONEY = {"price", "unit_cost"}
ITEM_NUM = {"weight", "length", "width", "height", "lead_time", "case_pack", "moq"}
SALES_MONEY = {"revenue_12m"}
SALES_INT = {"units_12m"}

# ---------------------------------------------------------------------------
# Illustrative sample: "Fern & Fetch", a fictional pet accessories brand selling on
# its own Shopify store, Amazon and wholesale to independent pet stores. All SKUs,
# barcodes, suppliers and figures are made up. Gaps are planted on purpose.
# ---------------------------------------------------------------------------
# sku, name, status, upc, price, cost, weight(lb), L, W, H (in), lead (days), origin, hts, case, moq, supplier,
# (Shopify, Amazon, Wholesale) units
SAMPLE_ITEMS = [
    ("FF-LSH-6-BLK", "Rope leash 6ft, black", "Active", "850001000011", 24.99, 6.10, 0.6, 9, 6, 2, 30, "China", "4201.00.3000", 24, 500, "Qingdao Pet Goods", (4000, 9000, 2500)),
    ("FF-LSH6BLK", "Rope leash 6ft black", "Active", None, 24.99, None, None, None, None, None, 30, "China", None, None, None, "Qingdao Pet Goods", None),
    ("FF-LSH-6-RED", "Rope leash 6ft, red", "Active", "850001000028", 24.99, 6.10, 0.6, 9, 6, 2, 30, "China", "4201.00.3000", 24, 500, "Qingdao Pet Goods", (2500, 6000, 1500)),
    ("FF-COL-M-OLV", "Waxed canvas collar M, olive", "Active", "850001000035", 19.99, 4.20, 0.25, 7, 4, 1, 30, "Vietnam", "4201.00.3000", 50, 600, "Saigon Leather Works", (3000, 7000, 2000)),
    ("FF-COL-L-OLV", "Waxed canvas collar L, olive", "Active", "850001000042", 21.99, 4.60, 0.3, 8, 4, 1, 30, "Vietnam", "4201.00.3000", 50, 600, "Saigon Leather Works", (2200, 5000, 1500)),
    ("FF-COL-S-OLV", "Waxed canvas collar S, olive", "Active", "850001000059", 18.99, 3.90, 0.2, 7, 4, 1, 30, "Vietnam", "4201.00.3000", 50, 600, "Saigon Leather Works", None),
    ("FF-HRN-S", "Padded harness S", "Discontinued", "850001000066", 32.99, 9.20, 0.5, 11, 8, 3, 30, "China", "4201.00.3000", 20, 300, "Qingdao Pet Goods", None),
    ("FF-HRN-M", "Padded harness M", "Active", "850001000073", 34.99, 9.80, 0, None, None, None, 30, "China", "4201.00.3000", 20, 300, "Qingdao Pet Goods", (2500, 8000, 1200)),
    ("FF-HRN-L", "Padded harness L", "Active", "850001000080", 36.99, 10.40, 0.7, 12, 9, 3, 45, "China", "4201", 20, 300, "Qingdao Pet Goods", (1800, 6000, 900)),
    ("FF-BED-M-GRY", "Orthopedic bed M, grey", "Active", "850001000097", 89.99, 31.00, 7.5, 30, 24, 8, 60, "China", "6307.90.9891", 2, 100, "Ningbo Home Textile", (900, 1600, 400)),
    ("FF-BED-L-GRY", "Orthopedic bed L, grey", "Active", "850001000103", 119.99, 42.00, 11, 91, 76, 20, 60, "China", "6307.90.9891", 2, 100, "Ningbo Home Textile", (600, 1100, 300)),
    ("FF-BWL-SS-M", "Stainless bowl M", "Active", "850001000110", 14.99, 2.40, 0.8, 7, 7, 3, 30, "India", "7323.93.0080", 48, 1000, "Moradabad Steelcraft", (5000, 0, 4000)),
    ("FF-BWL-SS-L", "Stainless bowl L", "Active", "850001000127", 17.99, 2.90, 1.0, 8, 8, 3, 30, "India", "7323.93.0080", 48, 1000, "Moradabad Steelcraft", (3500, 9000, 3000)),
    ("FF-FDR-SLOW", "Slow feeder bowl", "Active", "850001000134", 19.99, 3.10, 0.9, 9, 9, 3, 30, "China", "3924.90.5650", 40, 800, "Shenzhen Molded Goods", (2800, 11000, 1500)),
    ("FF-MAT-SIL", "Silicone feeding mat", "Active", "850001000141", 16.99, 48.00, 0.5, 12, 9, 1, 30, "China", "3924.90.5650", 24, 1000, "Shenzhen Molded Goods", (2000, 6500, 1200)),
    ("FF-TOY-ROPE-M", "Cotton rope toy M", "Active", "850001000158", 12.99, None, 0.4, 10, 4, 3, 30, "India", "5609.00.4000", 60, 1200, "Jaipur Fibre Co", (6000, 18000, 5000)),
    ("FF-TOY-BALL3", "Rubber balls, 3 pk", "Active", "850001000165", 11.99, 2.10, 0.5, 8, 3, 3, 30, "China", "9506.69.6080", 72, 1500, "Shenzhen Molded Goods", (4000, 15000, 3500)),
    ("FF-TOY-PLSH", "Plush squeaky fox", "Active", "850001000172", 14.99, 2.80, 0.3, 11, 7, 4, None, "China", None, 48, 1000, "Yangzhou Plush Toys", (3000, 9000, 2000)),
    ("FF-TRT-PCH", "Training treat pouch", "Active", "850001000189", 18.99, 4.50, 0.2, 7, 5, 2, 30, "TBD", None, 2.5, 500, "Yangzhou Plush Toys", (1500, 3000, 800)),
    ("FF-SHMP-16", "Oatmeal dog shampoo, 16 oz", "Active", "850001000196", 15.99, 3.20, 1.2, 8, 3, 3, 21, "USA", None, 12, 600, "Cascade Botanicals", (3500, 8000, 3000)),
    ("FF-BALM-2", "Paw balm, 2 oz", "Active", "850001000202", 12.99, 2.50, 0.3, 3, 3, 2, 21, "USA", None, 24, 600, "Cascade Botanicals", (2500, 7000, 2500)),
    ("FF-BAG-200", "Waste bags, 200 ct", "Active", "850001000219", 13.99, 2.60, 1.1, 6, 4, 4, 900, "China", "3923.21.0095", 36, 2000, "Shenzhen Molded Goods", (5000, 20000, 6000)),
    ("FF-BAG-DSP", "Waste bag dispenser", "Active", "850001000226", 9.99, 1.40, 0.15, 5, 3, 2, 30, "China", "3926.90.9985", 100, None, "Shenzhen Molded Goods", (3000, 8000, 2500)),
    ("FF-CRT-PAD", "Crate pad L", "Active", "850001000233", 49.99, 16.00, 3.2, 36, 24, 3, 60, "China", "6307.90.9891", 6, 200, "Ningbo Home Textile", (700, 1500, 500)),
    ("FF-CAR-SEAT", "Car seat cover", "Active", "850001000240", 59.99, 18.50, 2.8, 15, 12, 5, 45, "China", "6307.90.9891", 10, 300, "Ningbo Home Textile", (900, 3200, 300)),
    ("FF-JKT-M", "Rain jacket M", "Active", "850001000257", 39.99, 9.00, 0.5, None, None, None, 45, "Vietnam", "6307.90.9891", 40, 500, "Saigon Leather Works", (1200, 2500, 600)),
    ("FF-JKT-L", "Rain jacket L", "Active", "850001000257", 41.99, 9.50, 0.6, 14, 10, 2, 45, "Vietnam", "6307.90.9891", 40, 500, "Saigon Leather Works", (900, 1800, 400)),
    ("FF-GIFT-PUP", "Puppy starter kit", "Active", "850001000264", 64.99, 21.00, 2.5, 14, 10, 6, 30, "China", None, 8, 200, "Qingdao Pet Goods", (1500, 900, 200)),
    ("FF-BWL-SS-L", "Stainless bowl L", "Active", "850001000127", 17.99, 3.10, 1.0, 8, 8, 3, 30, "India", "7323.93.0080", 48, 1000, "Moradabad Steelcraft", None),
]
# Sales rows recorded under SKUs that differ from the item master
SAMPLE_EXTRA_SALES = [
    ("FF-BWL-SSM", "Amazon", 14000, 14.99),        # Amazon listing uses a different spelling of FF-BWL-SS-M
    ("FF-TOY-ROPE-XL", "Shopify", 900, 16.99),     # new size live on Shopify, never set up in the item master
    ("FF-TOY-ROPE-XL", "Amazon", 2000, 16.99),
]
PRICE_FACTOR = {"Shopify": 0.92, "Amazon": 0.97, "Wholesale": 0.50}
SAMPLE_PROFILE = {"urgent": "Amazon fees", "system": "Several places, none is the master",
                  "imports": "Yes, most of them", "strictness": "Standard (95% of revenue)",
                  "lead_unit": "Days", "dim_unit": "lb and inches"}

KEYS = ["sku", "name", "status", "upc", "price", "unit_cost", "weight", "length", "width", "height",
        "lead_time", "origin", "hts", "case_pack", "moq", "supplier"]


def sample_rows():
    items, sales = [], []
    for row in SAMPLE_ITEMS:
        rec = dict(zip(KEYS, row[:16]))
        items.append(rec)
        units = row[16]
        if units:
            for ch, u in zip(("Shopify", "Amazon", "Wholesale"), units):
                if u > 0:
                    sales.append({"sku": rec["sku"], "channel": ch, "units_12m": u,
                                  "revenue_12m": round(u * rec["price"] * PRICE_FACTOR[ch], 2)})
    for sku, ch, u, price in SAMPLE_EXTRA_SALES:
        sales.append({"sku": sku, "channel": ch, "units_12m": u, "revenue_12m": round(u * price * PRICE_FACTOR[ch], 2)})
    return items, sales


def style_header(cell):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _data_sheet(wb, title, columns, rows, example_rows, money_keys, num_keys, n_blank, text_keys=()):
    ws = wb.create_sheet(title)
    ws.freeze_panes = "B2"
    for j, (key, header, req, helptext) in enumerate(columns, start=1):
        c = ws.cell(row=1, column=j, value=header + (" *" if req else ""))
        style_header(c)
        c.comment = Comment(helptext, "Template")
        ws.column_dimensions[get_column_letter(j)].width = 30 if key in ("name", "supplier") else 14
    ws.row_dimensions[1].height = 52

    def write_row(r, values, example=False):
        for j, (key, *_rest) in enumerate(columns, start=1):
            c = ws.cell(row=r, column=j, value=values.get(key))
            c.font = Font(name=FONT, size=10, color="808080" if example else "0000FF", italic=example)
            c.fill = GREY if example else YELLOW
            c.border = BOX
            if key in money_keys:
                c.number_format = "$#,##0.00"
            elif key in num_keys:
                c.number_format = "#,##0.##"
            elif key in text_keys:
                c.number_format = "@"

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
    wb = Workbook()

    # ------------------------------------------------------------------ Read_Me
    ws = wb.active
    ws.title = "Read_Me"
    ws.sheet_view.showGridLines = False
    lines = [
        ("Data Readiness Check. Input template", "title"),
        ("Is your product data good enough to make supply chain decisions, and what's missing?", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 6 questions (or let Claude ask you). They set units, what counts as ready, and which fixes come first.", None),
        ("2.  Item_Master: one row per SKU from wherever your product data lives. Leave cells blank where you don't have the value: blanks are what this check is looking for.", None),
        ("3.  Sales: one row per SKU per channel, last 12 months. Paste exports from each channel underneath each other.", None),
        ("4.  Assumptions: review the plausibility limits. Defaults are typical; change any you know better.", None),
        ("5.  Give this file to Claude with the 'Data Readiness Check' skill. You get a scored workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (SKU starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it.", None),
        ("", None),
        ("Where to find the item data", "h"),
        ("Shopify: Products > Export (CSV for Excel). Columns: Variant SKU, Variant Barcode, Variant Price, Cost per item, Variant Grams (grams: divide by 453.6 for lb), HS Code, Country/Region of Origin.", None),
        ("Amazon: Seller Central > Inventory > Inventory Reports > All Listings Report (SKU, price). Fulfillment > Fee Preview report has the dimensions and weight Amazon measured.", None),
        ("ERP (NetSuite, Acumatica, Cin7, etc.): item record or saved item search: purchase price, item weight, purchase lead time, country of manufacture, HTS / Schedule B code, vendor.", None),
        ("3PL or inventory app (ShipBob, Extensiv, ShipHero, Linnworks): item or product file. 3PLs often hold dims and weights measured at receiving.", None),
        ("Case pack, MOQ and lead time often live in supplier price sheets or PO emails. If they're nowhere in a system, leave them blank: that is the finding.", None),
        ("", None),
        ("Where to find the sales data", "h"),
        ("Shopify: Analytics > Reports > Sales by product variant SKU, last 12 months.", None),
        ("Amazon: Reports > Business Reports > Detail Page Sales and Traffic by Child Item, last 12 months (use the SKU column).", None),
        ("Wholesale / retail: your ERP or invoicing system (QuickBooks, NetSuite, Faire). One row per SKU.", None),
        ("", None),
        ("Good to know", "h"),
        ("If you have several item files (Shopify, ERP, 3PL), use the one you treat as the official record, or the one the business actually runs on. Mismatches between them are worth a separate look.", None),
        ("SKUs must be spelled the same in both tabs. Where they aren't, the check flags the likely match rather than guessing.", None),
        ("Your data stays in your own Claude workspace. Nothing is sent anywhere else.", None),
    ]
    for i, (txt, kind) in enumerate(lines, start=1):
        c = ws.cell(row=i, column=1, value=txt)
        c.font = {"title": Font(name=FONT, bold=True, size=16, color="1F3A5F"),
                  "sub": Font(name=FONT, italic=True, size=11, color="595959"),
                  "h": Font(name=FONT, bold=True, size=12, color="1F3A5F")}.get(kind, Font(name=FONT, size=10))
    ws.column_dimensions["A"].width = 150
    if sample:
        ws.cell(row=len(lines) + 2, column=1,
                value="Sample file: 'Fern & Fetch' is a fictional pet accessories brand. Every SKU, barcode, supplier and figure is made up, and gaps are planted on purpose.").font = Font(name=FONT, italic=True, size=10, color="C00000")

    # ------------------------------------------------------------ Brand_Profile
    ws = wb.create_sheet("Brand_Profile")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "About your data: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set the units your file uses, how clean is clean enough, and which fixes go to the top of the list."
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
        ws.cell(row=r, column=4, value=" / ".join(opts)).font = Font(name=FONT, size=9, color="595959")
        dv = DataValidation(type="list", formula1='"' + ",".join(o.replace(",", "") for o in opts) + '"', allow_blank=True)
        if all("," not in o for o in opts):
            ws.add_data_validation(dv)
            dv.add(ans)
        if sample:
            ans.value = SAMPLE_PROFILE[key]
        ws.cell(row=r, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 32
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 70
    ws.column_dimensions["E"].width = 12

    # ------------------------------------------------------------- data sheets
    i_rows, s_rows = sample_rows() if sample else ([], [])
    ex_item = [{"sku": "EXAMPLE-01", "name": "Rope leash 6ft, black", "status": "Active", "upc": "850000000000",
                "price": 24.99, "unit_cost": 6.10, "weight": 0.6, "length": 9, "width": 6, "height": 2, "lead_time": 45,
                "origin": "China", "hts": "4201.00.3000", "case_pack": 24, "moq": 500, "supplier": "Example supplier"}]
    ex_sales = [{"sku": "EXAMPLE-01", "channel": "Amazon", "units_12m": 9000, "revenue_12m": 218163}]
    _data_sheet(wb, "Item_Master", ITEM_COLUMNS, i_rows, ex_item, ITEM_MONEY, ITEM_NUM, 400, text_keys={"upc", "hts"})
    _data_sheet(wb, "Sales", SALES_COLUMNS, s_rows, ex_sales, SALES_MONEY, SALES_INT, 600)
    ws = wb["Item_Master"]
    dv = DataValidation(type="list", formula1='"Active,Discontinued"', allow_blank=True)
    ws.add_data_validation(dv)
    scol = get_column_letter([c[0] for c in ITEM_COLUMNS].index("status") + 1)
    dv.add(f"{scol}2:{scol}{ws.max_row}")

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Plausibility limits and readiness thresholds"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "Defaults are typical starting points for a multi-channel brand. Change any value you know better (yellow cells)."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Why / typical range", "Key"], start=1):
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
    ws.column_dimensions["D"].width = 16

    wb.save(path)
    return path


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "data_readiness_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
