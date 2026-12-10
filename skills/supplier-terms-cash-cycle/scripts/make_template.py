"""Build the input template for the 'Supplier terms and cash cycle' screen.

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

from schema import PO_COLUMNS, PROFILE_QUESTIONS, SKU_COLUMNS, SUPPLIER_COLUMNS, TEMPLATE_ASSUMPTIONS

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0%", "money": "$#,##0", "num": "#,##0"}

MONEY2 = {"unit_cost"}
MONEY0 = {"po_value"}
INTS = {"units_90d", "on_hand", "on_order", "balance_days", "lead_time_weeks", "proposed_balance_days"}
PCTS = {"deposit_pct", "proposed_deposit_pct"}
DATES = {"po_date", "received_date"}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional kitchenware brand selling on its own site, Amazon and
# wholesale, buying from five suppliers in four countries. All names and figures are made up.
# ---------------------------------------------------------------------------
SAMPLE_SUPPLIERS = [
    {"supplier": "Kowloon Cookware", "deposit_pct": 0.50, "balance_days": -35, "lead_time_weeks": 14,
     "proposed_deposit_pct": 0.30, "notes": "Balance due at shipment; about 5 weeks on the water. Asking for 30% deposit"},
    {"supplier": "Danang Woodworks", "deposit_pct": 0.30, "balance_days": -30, "lead_time_weeks": 12,
     "notes": "Balance due at shipment"},
    {"supplier": "Jaipur Textile House", "deposit_pct": 1.00, "balance_days": None, "lead_time_weeks": 16,
     "notes": "Paid in full with the order since the first PO"},
    {"supplier": "Monterrey Metal", "deposit_pct": 0.0, "balance_days": 30, "lead_time_weeks": 6,
     "notes": "Net 30 after receipt"},
    {"supplier": "Lakeside Paper Co", "deposit_pct": 0.0, "balance_days": 60, "lead_time_weeks": 3,
     "notes": "Domestic printer, net 60"},
]
# sku, name, supplier, landed cost, units 90d, on hand, on order, notes
SAMPLE_SKUS = [
    ("SKC-SKIL-10", "Cast iron skillet, 10 in", "Kowloon Cookware", 14.00, 3600, 4200, 6000, None),
    ("SKC-SKIL-12", "Cast iron skillet, 12 in", "Kowloon Cookware", 18.00, 2100, 2600, 3000, None),
    ("SKC-DUTCH-5", "Enamel Dutch oven, 5 qt", "Kowloon Cookware", 32.00, 1200, 1800, 1500, None),
    ("SKC-WOK", "Carbon steel wok", "Kowloon Cookware", 16.00, 450, 2400, 0, "Over-ordered for a promotion that was cancelled"),
    ("SKC-SAUCE-2", "Saucepan, 2 qt", "Kowloon Cookware", 11.00, 1500, 1500, 2000, None),
    ("SKC-BOARD-L", "Acacia cutting board, large", "Danang Woodworks", 9.00, 2700, 2600, 3000, None),
    ("SKC-BOARD-S", "Acacia cutting board, small", "Danang Woodworks", 6.00, 1800, 1500, 2000, None),
    ("SKC-UTEN-5", "Wooden utensil set, 5 pc", "Danang Woodworks", 7.00, 2400, 2200, 2500, None),
    ("SKC-SALAD-BWL", "Acacia salad bowl", "Danang Woodworks", 15.00, 300, 1400, 0, None),
    ("SKC-APRON", "Chef apron, canvas", "Jaipur Textile House", 6.00, 1500, 2400, 2000, None),
    ("SKC-TOWEL-3", "Kitchen towels, 3 pk", "Jaipur Textile House", 4.00, 3000, 3600, 4000, None),
    ("SKC-MITT-2", "Oven mitts, pair", "Jaipur Textile House", 3.50, 1200, 1500, 1500, None),
    ("SKC-RACK", "Cooling rack", "Monterrey Metal", 5.00, 1800, 1100, 1200, None),
    ("SKC-SHEET-2", "Baking sheets, 2 pk", "Monterrey Metal", 8.00, 2100, 1300, 1500, None),
    ("SKC-RECIPE", "Recipe card set", "Lakeside Paper Co", 2.00, 900, 700, 1000, None),
    ("SKC-GIFTBOX", "Gift box", "Lakeside Paper Co", 1.50, 2400, 1800, 2000, None),
    ("SKC-JAR-6", "Glass storage jars, 6 pk", "Coastline Glass", 7.00, 1500, 1600, 1500, "New supplier this year"),
    ("SKC-CARAFE", "Glass carafe", "Coastline Glass", 9.00, 600, 900, 0, None),
]
# supplier, [(days before as-of the PO was placed, lead time in days or None if still open, value)]
SAMPLE_POS = [
    ("Kowloon Cookware", [(420, 119, 96000), (330, 126, 88000), (250, 122, 102000), (180, 124, 94000),
                          (75, None, 128000), (20, None, 54000)]),
    ("Danang Woodworks", [(400, 86, 52000), (300, 88, 48000), (210, 84, 51000), (120, 90, 55000), (40, None, 54000)]),
    ("Jaipur Textile House", [(260, 115, 31000), (140, 118, 33000), (50, None, 34000)]),
    ("Monterrey Metal", [(200, 44, 18000), (130, 46, 19000), (60, 45, 20000), (15, None, 18000)]),
]
SAMPLE_PROFILE = {"cost_of_capital": 0.11, "lead_time": 12,
                  "default_terms": "30% deposit at order, balance when goods ship (about 35 days before arrival)",
                  "dso_days": 14, "cycle_limit": 150, "ask_type": "Either"}


def sample_rows(as_of):
    sups = [dict(s) for s in SAMPLE_SUPPLIERS]
    skus = [{"sku": s, "name": n, "supplier": sup, "unit_cost": c, "units_90d": u, "on_hand": oh, "on_order": oo or None,
             "notes": note} for (s, n, sup, c, u, oh, oo, note) in SAMPLE_SKUS]
    pos = []
    for sup, rows in SAMPLE_POS:
        for i, (ago, lt, val) in enumerate(rows, start=1):
            d0 = as_of - dt.timedelta(days=ago)
            pos.append({"po": f"PO-{sup[:3].upper()}-{i:03d}", "supplier": sup, "po_date": d0,
                        "received_date": (d0 + dt.timedelta(days=lt)) if lt else None, "po_value": val})
    return sups, skus, pos


def style_header(cell):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _data_sheet(wb, title, columns, rows, example_rows, n_blank):
    ws = wb.create_sheet(title)
    ws.freeze_panes = "B2"
    for j, (key, header, req, helptext) in enumerate(columns, start=1):
        c = ws.cell(row=1, column=j, value=header + (" *" if req else ""))
        style_header(c)
        c.comment = Comment(helptext, "Template")
        ws.column_dimensions[get_column_letter(j)].width = 30 if key in ("name", "notes", "supplier") else 16
    ws.row_dimensions[1].height = 72

    def write_row(r, values, example=False):
        for j, (key, *_rest) in enumerate(columns, start=1):
            c = ws.cell(row=r, column=j, value=values.get(key))
            c.font = Font(name=FONT, size=10, color="808080" if example else "0000FF", italic=example)
            c.fill = GREY if example else YELLOW
            c.border = BOX
            if key in MONEY2:
                c.number_format = "$#,##0.00"
            elif key in MONEY0:
                c.number_format = "$#,##0"
            elif key in INTS:
                c.number_format = "#,##0"
            elif key in PCTS:
                c.number_format = "0%"
            elif key in DATES:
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
        ("Supplier terms and cash cycle. Input template", "title"),
        ("Do your supplier payment terms tie up cash before the stock sells, and which change to your terms would free the most?", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 6 questions (or let Claude ask you).", None),
        ("2.  Supplier_Terms: one row per supplier: deposit, when the balance is paid, lead time, and any terms you want to propose.", None),
        ("3.  SKU_Master: one row per SKU: supplier, landed cost, last 90 days of units, units on hand and on open POs.", None),
        ("4.  PO_History (optional but recommended): one row per PO with the date placed and the date received. "
         "It measures real lead times, which decide how long deposits are out.", None),
        ("5.  Assumptions: the standard asks tested for every supplier and a few thresholds. Change any you know better.", None),
        ("6.  Give this file to Claude with the 'Supplier terms and cash cycle' skill. You get a workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (first column starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it.", None),
        ("", None),
        ("Where to find the data", "h"),
        ("Supplier terms: your supplier agreements, or the payment terms on recent POs and supplier invoices. In NetSuite: the vendor "
         "record's Terms field and the PO's terms; in QuickBooks: the vendor's Terms; deposits often show as vendor prepayments.", None),
        ("PO dates and received dates: ERP purchase order report (NetSuite: Purchase Order register with Item Receipt dates; "
         "QuickBooks: Open/All Purchase Orders and Bills), or your PO tracker. Use the date stock became sellable, not the port date.", None),
        ("Units sold, last 90 days: Shopify Analytics > Reports > Sales by product variant SKU; Amazon Seller Central > Reports > "
         "Business Reports > Detail Page Sales and Traffic by Child Item; wholesale orders from your ERP. Add channels together per SKU.", None),
        ("Units on hand: 3PL portal inventory report, Amazon FBA and AWD inventory reports, and your own warehouse. Add them together per SKU.", None),
        ("Landed cost: your ERP item cost or costing sheet (product + inbound freight + duty).", None),
        ("", None),
        ("Good to know", "h"),
        ("Balance timing is counted from the day goods arrive: negative means you pay before they arrive (e.g. at shipment), "
         "positive means after (e.g. net 30).", None),
        ("This screen looks at payment terms only. Stock you hold too much of is flagged and left for the Cash Locked in Inventory screen.", None),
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
    ws["A1"] = "How you pay suppliers and fund stock: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set your default terms, what money costs you, and which supplier asks are ranked."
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
            formula = '"' + ",".join(opts) + '"'
            if len(formula) <= 255 and all("," not in o for o in opts):
                dv = DataValidation(type="list", formula1=formula, allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(ans)
        elif key == "cost_of_capital":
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
        s_rows, k_rows, p_rows = sample_rows(as_of)
    else:
        s_rows, k_rows, p_rows = [], [], []
    ex_sup = [{"supplier": "EXAMPLE Cookware", "deposit_pct": 0.30, "balance_days": -35, "lead_time_weeks": 14,
               "notes": "30% at PO, balance at shipment, 5 weeks on the water"}]
    ex_sku = [{"sku": "EXAMPLE-01", "name": "Cast iron skillet", "supplier": "EXAMPLE Cookware", "unit_cost": 14.00,
               "units_90d": 3600, "on_hand": 4200, "on_order": 6000, "notes": "Example rows are ignored: overwrite or delete"}]
    ex_po = [{"po": "EXAMPLE-PO-1", "supplier": "EXAMPLE Cookware", "po_date": as_of - dt.timedelta(days=200),
              "received_date": as_of - dt.timedelta(days=80), "po_value": 90000}]
    _data_sheet(wb, "Supplier_Terms", SUPPLIER_COLUMNS, s_rows, ex_sup, 40)
    _data_sheet(wb, "SKU_Master", SKU_COLUMNS, k_rows, ex_sku, 300)
    _data_sheet(wb, "PO_History", PO_COLUMNS, p_rows, ex_po, 300)

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Standard asks and thresholds"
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
    out = sys.argv[1] if len(sys.argv) > 1 else "supplier_terms_cash_cycle_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
