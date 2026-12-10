"""Build the input template for the Amazon Fee Leak Check.

Usage:
    python make_template.py OUTPUT.xlsx            # blank template with example rows
    python make_template.py OUTPUT.xlsx --sample   # filled with illustrative sample data
"""
import os
import sys
import zlib

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from schema import (INV_COLUMNS, PROFILE_QUESTIONS, RATES_AS_OF, SHIP_COLUMNS, TEMPLATE_ASSUMPTIONS)

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "money2": "$#,##0.00", "num": "#,##0", "num2": "#,##0.00"}

INV_MONEY = {"ais_est", "fee_charged", "correct_fee", "lil_fee_90d"}
INV_INT = {"available", "inbound", "aged_181_270", "aged_271_365", "aged_366_455", "aged_456_plus",
           "units_t30", "units_t90"}
INV_DEC = {"amz_long", "amz_med", "amz_short", "amz_weight", "your_long", "your_med", "your_short", "your_weight"}
SHIP_MONEY = {"fee_chosen", "ship_chosen", "fee_alt", "ship_alt", "prep_alt"}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional camping and outdoor brand selling through FBA.
# All SKUs and figures are made up.
# ---------------------------------------------------------------------------
# sku, name, available, inbound, aged (181-270, 271-365, 366-455, 456+), t30, t90,
# Amazon dims (L, M, S, lb), your dims (L, M, S, lb), fee charged, fee at your dims, LIL fee 90d, apparel
SAMPLE = [
    ("TW-MUG12", "Enamel camp mug, 12 oz", 1500, 0, (0, 0, 0, 0), 900, 2650,
     (5.2, 4.1, 3.9, 0.60), (5.2, 4.1, 3.9, 0.60), 3.86, None, None, None),
    ("TW-LANT", "LED camp lantern", 4200, 1200, (900, 300, 0, 0), 600, 1900,
     (7.5, 4.5, 4.5, 1.30), (7.5, 4.5, 4.5, 1.30), 4.75, None, None, None),
    ("TW-TENT2", "2-person backpacking tent", 800, 0, (0, 0, 0, 0), 260, 760,
     (22.0, 7.5, 7.0, 6.40), (18.0, 7.0, 6.5, 5.60), 13.20, 9.85, None, None),
    ("TW-STOVE", "Backpacking stove", 60, 0, (0, 0, 0, 0), 300, 850,
     (4.5, 4.0, 3.0, 0.70), (4.5, 4.0, 3.0, 0.70), 4.10, None, None, None),
    ("TW-SOCK", "Merino hiking socks", 2600, 0, (400, 0, 0, 0), 350, 1050,
     (8.0, 4.0, 1.0, 0.25), (8.0, 4.0, 1.0, 0.25), 3.70, None, None, "Y"),
    ("TW-CHAIR", "Folding camp chair", 900, 0, (200, 150, 100, 0), 90, 300,
     (21.0, 6.0, 6.0, 2.90), (21.0, 6.0, 6.0, 2.90), 9.40, None, None, None),
    ("TW-HAMK", "Travel hammock (old print)", 3000, 0, (0, 0, 600, 900), 0, 20,
     (9.0, 6.0, 4.0, 1.60), (9.0, 6.0, 4.0, 1.60), 5.20, None, None, None),
    ("TW-BOT32", "Insulated bottle, 32 oz", 300, 0, (0, 0, 0, 0), 450, 1300,
     (10.0, 4.0, 4.0, 1.00), (10.0, 4.0, 4.0, 1.00), 4.90, None, 410.00, None),
    ("TW-AIDKIT", "Trail first-aid kit", 1100, 300, (0, 0, 0, 0), 520, 1500,
     (7.0, 5.0, 2.5, 0.80), (7.0, 5.0, 2.5, 0.80), 4.35, None, None, None),
    ("TW-HEADL", "Rechargeable headlamp", 1200, 0, (0, 0, 0, 0), 400, 1150,
     (4.0, 3.0, 2.0, 0.40), (4.0, 3.0, 2.0, 0.40), 3.95, None, None, None),
    ("TW-COOL20", "20 qt hard cooler", 400, 0, (0, 0, 0, 0), 120, 330,
     (20.0, 14.0, 14.0, 9.00), (20.0, 14.0, 14.0, 9.00), 11.60, None, None, None),
    ("TW-TOWEL", "Microfiber trek towel", 900, 0, (0, 0, 0, 0), 500, 1450,
     (8.0, 5.0, 1.2, 0.40), (8.0, 5.0, 0.7, 0.40), 3.80, 3.31, None, None),
    ("TW-CARAB", "Mini carabiners, 4 pk", 150, 0, (0, 0, 0, 0), 260, 760,
     (6.0, 4.0, 0.7, 0.30), (6.0, 4.0, 0.7, 0.30), 3.22, None, None, None),
    ("TW-PAD", "Inflatable sleeping pad", 1100, 0, (300, 0, 0, 0), 160, 500,
     (16.0, 5.0, 5.0, 1.40), (16.0, 5.0, 5.0, 1.40), 5.95, None, None, None),
    ("TW-TARP", "Ultralight tarp, 8x10", 520, 0, (0, 0, 0, 0), 280, 820,
     (10.0, 6.0, 3.0, 1.10), (10.0, 6.0, 3.0, 1.10), 5.10, None, None, None),
    ("TW-SPORK", "Titanium spork, 2 pk", 700, 0, (0, 0, 0, 0), 410, 1180,
     (8.5, 2.5, 0.6, 0.10), (8.5, 2.5, 0.6, 0.10), 3.06, None, None, None),
]
SAMPLE_SHIPMENTS = [
    ("FBA-SP-0712", "2026-08-12", 2400, "Minimal split", 980, 1450, "Amazon-optimized split", 0, 1780, 0),
    ("FBA-SP-0745", "2026-09-03", 1800, "Amazon-optimized split", 0, 1620, None, None, None, None),
    ("FBA-SP-0781", "2026-09-24", 3100, "Minimal split", 1320, 2100, "Amazon-optimized split", 0, 2600, 300),
    ("FBA-SP-0802", "2026-10-15", 900, "Minimal split", 410, 900, "Amazon-optimized split", 0, 1450, 0),
]


def sample_rows():
    inv = []
    for (sku, name, av, inb, aged, t30, t90, amz, yours, fee, cfee, lil, app) in SAMPLE:
        inv.append({
            "sku": sku, "asin": "B0SAMPLE" + format(zlib.crc32(sku.encode()) % 100, "02d"), "name": name,
            "available": av, "inbound": inb or None,
            "aged_181_270": aged[0] or None, "aged_271_365": aged[1] or None,
            "aged_366_455": aged[2] or None, "aged_456_plus": aged[3] or None, "ais_est": None,
            "units_t30": t30, "units_t90": t90,
            "amz_long": amz[0], "amz_med": amz[1], "amz_short": amz[2], "amz_weight": amz[3],
            "your_long": yours[0], "your_med": yours[1], "your_short": yours[2], "your_weight": yours[3],
            "fee_charged": fee, "correct_fee": cfee, "lil_fee_90d": lil, "apparel": app,
            "notes": "Print discontinued; no ads since spring" if sku == "TW-HAMK" else None,
        })
    ships = [dict(zip([c[0] for c in SHIP_COLUMNS], s)) for s in SAMPLE_SHIPMENTS]
    return inv, ships


def style_header(cell):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _data_sheet(wb, title, columns, rows, example_rows, money_keys, int_keys, dec_keys, n_blank):
    ws = wb.create_sheet(title)
    ws.freeze_panes = "B2"
    for j, (key, header, req, helptext) in enumerate(columns, start=1):
        c = ws.cell(row=1, column=j, value=header + (" *" if req else ""))
        style_header(c)
        c.comment = Comment(helptext, "Template")
        ws.column_dimensions[get_column_letter(j)].width = 30 if key in ("name", "notes") else 14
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
            elif key in dec_keys:
                c.number_format = "0.00"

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
        ("Amazon Fee Leak Check. Input template", "title"),
        ("Which Amazon FBA fees are you paying that you could avoid, by SKU, in $ per year, with the fix for each.", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 5 questions (or let Claude ask you). They set how much stock counts as excess.", None),
        ("2.  FBA_Inventory: one row per SKU stocked at FBA. Paste from the two Seller Central reports below.", None),
        ("3.  Inbound_Shipments (optional): your last few shipment plans from Send to Amazon, with the placement options you were offered.", None),
        ("4.  Assumptions: Amazon's fee rates, dated. Check them against Seller Central if you are running this after a rate change.", None),
        ("5.  Give this file to Claude with the 'Amazon Fee Leak Check' skill. You get a workbook with every leak by SKU and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (SKU starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for exactly which report column goes in it.", None),
        ("", None),
        ("Where to find the data (Seller Central, US)", "h"),
        ("FBA Inventory report (Reports > Fulfillment > Inventory > FBA Inventory): available, inbound, inventory age bands, "
         "units shipped last 30 and 90 days, estimated aged inventory surcharge.", None),
        ("Fee Preview report (Reports > Fulfillment > Payments > Fee Preview): Amazon's measured dimensions and weight, "
         "size tier and expected fulfillment fee per unit.", None),
        ("Low-inventory-level fees actually charged: Payments > Transaction view or Date Range report, filtered to that fee type.", None),
        ("Your own dimensions: item master in your ERP or inventory app (NetSuite, Cin7, Linnworks), packaging spec, or measure a unit as shipped.", None),
        ("Placement options: Send to Amazon, step 2 'Confirm shipping' shows each placement option with its fee and shipping estimate.", None),
        ("Menu names change from time to time. If a path above has moved, search Seller Central for the report name.", None),
        ("", None),
        ("Good to know", "h"),
        (f"Fee rates on the Assumptions tab: {RATES_AS_OF}. From 1 Feb 2027 Amazon folds the aged surcharge into an "
         "age-based storage fee and changes the low-inventory rule; update the rates when the 2027 card is published.", None),
        ("Blank optional cells count as zero. Without your own dimensions the size-tier check is skipped for that SKU.", None),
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
    ws["A1"] = "How you run Amazon: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set how many days of stock at FBA count as excess and how readily aged stock is flagged for removal."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["#", "Question", "Your answer", "Options", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    sample_answers = {"goal": "Margin", "lead_time": 30, "source": "Own warehouse or 3PL",
                      "removal_stance": "Balanced", "new_seller": "No"}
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
        else:
            ws.cell(row=r, column=4, value="Enter a number of days e.g. 30").font = Font(name=FONT, size=9, color="595959")
        if sample:
            ans.value = sample_answers[key]
        ws.cell(row=r, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 34
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 60
    ws.column_dimensions["E"].width = 14

    # ------------------------------------------------------------- data sheets
    inv_rows, ship_rows = sample_rows() if sample else ([], [])
    ex_inv = [{"sku": "EXAMPLE-01", "asin": "B0EXAMPLE1", "name": "LED camp lantern", "available": 4200, "inbound": 1200,
               "aged_181_270": 900, "aged_271_365": 300, "units_t30": 600, "units_t90": 1900,
               "amz_long": 7.5, "amz_med": 4.5, "amz_short": 4.5, "amz_weight": 1.3,
               "your_long": 7.5, "your_med": 4.5, "your_short": 4.5, "your_weight": 1.3, "fee_charged": 4.75,
               "notes": "Example rows are ignored: overwrite or delete"}]
    ex_ship = [{"shipment": "EXAMPLE-SHIP", "ship_date": "2026-09-01", "units": 2000, "option_chosen": "Minimal split",
                "fee_chosen": 800, "ship_chosen": 1300, "option_alt": "Amazon-optimized split", "fee_alt": 0,
                "ship_alt": 1700, "prep_alt": 150}]
    _data_sheet(wb, "FBA_Inventory", INV_COLUMNS, inv_rows, ex_inv, INV_MONEY, INV_INT, INV_DEC, 300)
    ws = wb["FBA_Inventory"]
    dv = DataValidation(type="list", formula1='"Y"', allow_blank=True)
    ws.add_data_validation(dv)
    acol = get_column_letter([c[0] for c in INV_COLUMNS].index("apparel") + 1)
    dv.add(f"{acol}2:{acol}{ws.max_row}")
    _data_sheet(wb, "Inbound_Shipments", SHIP_COLUMNS, ship_rows, ex_ship, SHIP_MONEY, {"units"}, set(), 40)
    ws = wb["Inbound_Shipments"]
    opts = "Minimal split,Partial split,Amazon-optimized split"
    for key in ("option_chosen", "option_alt"):
        dv = DataValidation(type="list", formula1=f'"{opts}"', allow_blank=True)
        ws.add_data_validation(dv)
        col = get_column_letter([c[0] for c in SHIP_COLUMNS].index(key) + 1)
        dv.add(f"{col}2:{col}{ws.max_row}")

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Amazon fee rates and check settings"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = (f"Rates: {RATES_AS_OF}. Change any value that has moved since (yellow cells). "
                "Amazon publishes the full rate card in Seller Central Help.")
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Why / source", "Key"], start=1):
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
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 90
    ws.column_dimensions["D"].width = 16

    wb.save(path)
    return path


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "amazon_fee_leak_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
