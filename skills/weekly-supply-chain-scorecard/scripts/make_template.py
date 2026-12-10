"""Build the input template for the Weekly Supply Chain Scorecard.

Usage:
    python make_template.py OUTPUT.xlsx            # blank template with example rows
    python make_template.py OUTPUT.xlsx --sample   # filled with illustrative sample data (6 weeks)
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

from schema import (DEFINITION_SETTINGS, INVENTORY_COLUMNS, KPIS, PO_COLUMNS, PROFILE_QUESTIONS,
                    SALES_COLUMNS, SHIP_COLUMNS)

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0"}
DATE_KEYS = {"date", "order_date", "ship_by", "ship_date", "due_date", "current_eta", "received_date"}
MONEY_KEYS = {"revenue", "unit_cost", "fulfill_cost"}
INT_KEYS = {"units", "on_hand"}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional bedding and bath brand selling on its own
# Shopify store, Amazon (FBA) and wholesale, with two 3PL warehouses.
# All SKUs, suppliers and figures are made up.
# ---------------------------------------------------------------------------
# sku, name, price, landed cost, base weekly units, channel split (Shopify, Amazon, Wholesale), starting weeks of cover
SAMPLE_SKUS = [
    ("FW-SHT-Q-WHT", "Queen sheet set, white", 129, 38.0, 260, (0.55, 0.35, 0.10), None),
    ("FW-SHT-K-WHT", "King sheet set, white", 149, 44.0, 150, (0.55, 0.35, 0.10), 10),
    ("FW-SHT-Q-SAGE", "Queen sheet set, sage", 129, 38.0, 90, (0.60, 0.30, 0.10), 12),
    ("FW-SHT-Q-OAT", "Queen sheet set, oat", 129, 38.0, 110, (0.60, 0.30, 0.10), 9),
    ("FW-DUV-Q-WHT", "Duvet cover queen, white", 119, 34.0, 120, (0.55, 0.35, 0.10), 14),
    ("FW-DUV-K-SAGE", "Duvet cover king, sage", 139, 41.0, 12, (0.60, 0.40, 0.00), 220),
    ("FW-PIL-STD", "Pillowcases standard, 2 pk", 39, 9.0, 300, (0.45, 0.45, 0.10), 9),
    ("FW-PIL-KNG", "Pillowcases king, 2 pk", 45, 10.5, 140, (0.45, 0.45, 0.10), 16),
    ("FW-THR-OAT", "Throw blanket, oat", 89, 24.0, 70, (0.55, 0.35, 0.10), 18),
    ("FW-THR-CHR", "Throw blanket, charcoal", 89, 24.0, 45, (0.55, 0.35, 0.10), 30),
    ("FW-TWL-BTH4", "Bath towel set, 4 pk", 79, 19.0, 160, (0.50, 0.40, 0.10), 11),
    ("FW-TWL-HND", "Hand towels, 2 pk", 29, 6.0, 200, (0.50, 0.40, 0.10), 13),
    ("FW-MAT-BTH", "Bath mat", 49, 12.0, 60, (0.50, 0.40, 0.10), 15),
    ("FW-QLT-Q", "Quilt, queen", 199, 62.0, 35, (0.65, 0.25, 0.10), 16),
    ("FW-QLT-K", "Quilt, king", 229, 70.0, 20, (0.65, 0.25, 0.10), 20),
    ("FW-SWATCH", "Fabric swatch kit", 12, 2.5, 40, (1.00, 0.00, 0.00), 25),
]
QUEEN_WHITE_START = 1450          # sells out in the last week of the sample
CHANNEL_PRICE = {"Shopify": 0.92, "Amazon": 0.97, "Wholesale": 0.50}
LOC_SPLIT = (("3PL-NJ", 0.40), ("3PL-NV", 0.25), ("FBA", 0.35))
# po, supplier, sku, units, due (week index, day offset), received (week index, day offset) or None, eta (week index, day offset)
SAMPLE_POS = [
    ("PO-2052", "Kestrel Home", "FW-QLT-K", 200, (0, -1), (0, 0), None),
    ("PO-2041", "Lumen Textiles", "FW-TWL-BTH4", 1200, (1, -3), (1, -3), None),
    ("PO-2042", "Lumen Textiles", "FW-TWL-HND", 1500, (1, -1), (1, 0), None),
    ("PO-2051", "Lumen Textiles", "FW-MAT-BTH", 400, (2, -2), (2, -3), None),
    ("PO-2043", "Arden Mills", "FW-SHT-K-WHT", 1600, (3, -2), (3, -2), None),
    ("PO-2044", "Arden Mills", "FW-SHT-Q-OAT", 1000, (4, -6), (4, -2), None),
    ("PO-2045", "Arden Mills", "FW-DUV-Q-WHT", 800, (4, -3), (4, -3), None),
    ("PO-2046", "Arden Mills", "FW-SHT-Q-WHT", 3000, (5, -5), None, (5, 9)),
    ("PO-2047", "Lumen Textiles", "FW-PIL-KNG", 900, (5, -2), (5, -1), None),
    ("PO-2048", "Kestrel Home", "FW-THR-OAT", 500, (5, -4), (5, -4), None),
    ("PO-2049", "Kestrel Home", "FW-QLT-Q", 300, (5, 21), None, (5, 21)),
    ("PO-2050", "Arden Mills", "FW-SHT-Q-SAGE", 600, (5, 28), None, (5, 28)),
]
SAMPLE_WEEKS = 6


def last_week_end(today, week_end="Sunday"):
    """Most recent completed week-end date strictly before today."""
    target = 6 if week_end == "Sunday" else 5          # python weekday: Monday = 0
    d = today - dt.timedelta(days=1)
    while d.weekday() != target:
        d -= dt.timedelta(days=1)
    return d


def sample_data(today=None):
    """Return dict of row lists for the illustrative sample."""
    rnd = random.Random(7)
    today = today or dt.date.today()
    W = [last_week_end(today) - dt.timedelta(days=7 * (SAMPLE_WEEKS - 1 - i)) for i in range(SAMPLE_WEEKS)]
    at = lambda wo: W[wo[0]] + dt.timedelta(days=wo[1])
    cost = {s[0]: s[3] for s in SAMPLE_SKUS}

    receipts = {}
    po_rows = []
    for po, sup, sku, units, due, rec, eta in SAMPLE_POS:
        rd = at(rec) if rec else None
        if rd:
            receipts[(sku, rec[0])] = receipts.get((sku, rec[0]), 0) + units
        po_rows.append({"po": po, "supplier": sup, "sku": sku, "units": units, "unit_cost": cost[sku],
                        "due_date": at(due), "current_eta": at(eta) if eta else None, "received_date": rd})

    sales, inv, ships = [], [], []
    oid = 100000
    for sku, name, price, c, base, split, cover in SAMPLE_SKUS:
        on_hand = QUEEN_WHITE_START if cover is None else round(base * cover)
        for w, we in enumerate(W):
            demand = base * (1 + rnd.uniform(-0.08, 0.08)) * (1.06 if w == SAMPLE_WEEKS - 1 else 1.0)
            avail = on_hand + receipts.get((sku, w), 0)
            sold = int(min(round(demand), avail))
            on_hand = avail - sold
            left = sold
            for i, (ch, sh) in enumerate(zip(("Shopify", "Amazon", "Wholesale"), split)):
                u = left if i == 2 else int(round(sold * sh))
                u = min(u, left)
                left -= u
                if u <= 0:
                    continue
                sales.append({"date": we, "sku": sku, "channel": ch, "units": u,
                              "revenue": round(u * price * CHANNEL_PRICE[ch], 2)})
            rem = on_hand
            for i, (loc, f) in enumerate(LOC_SPLIT):
                q = rem if i == len(LOC_SPLIT) - 1 else int(round(on_hand * f))
                q = min(q, rem)
                rem -= q
                inv.append({"date": we, "sku": sku, "location": loc, "on_hand": q, "unit_cost": c})

    # shipments: Shopify and wholesale orders from the two 3PLs (Amazon orders ship from FBA, not in this export)
    for w, we in enumerate(W):
        shop_units = sum(s["units"] for s in sales if s["date"] == we and s["channel"] == "Shopify")
        whs_units = sum(s["units"] for s in sales if s["date"] == we and s["channel"] == "Wholesale")
        last = w == SAMPLE_WEEKS - 1
        for _ in range(int(shop_units / 1.5)):
            oid += 1
            od = we - dt.timedelta(days=6 - rnd.randint(0, 3))
            loc = "3PL-NJ" if rnd.random() < 0.6 else "3PL-NV"
            if last and loc == "3PL-NV":
                lag = 3 if rnd.random() < 0.45 else 1
            else:
                r = rnd.random()
                lag = 1 if r < 0.92 else (2 if r < 0.98 else 3)
            cpo = round(rnd.uniform(7.2, 8.4) * (1.13 if last else 1.0), 2)
            ships.append({"order_id": f"S{oid}", "channel": "Shopify", "location": loc, "order_date": od,
                          "ship_by": None, "ship_date": od + dt.timedelta(days=lag), "fulfill_cost": cpo})
        for _ in range(max(1, int(whs_units / 40))):
            oid += 1
            od = we - dt.timedelta(days=6 - rnd.randint(0, 2))
            lag = rnd.choice((2, 3, 4))
            ships.append({"order_id": f"W{oid}", "channel": "Wholesale", "location": "3PL-NJ", "order_date": od,
                          "ship_by": od + dt.timedelta(days=5), "ship_date": od + dt.timedelta(days=lag),
                          "fulfill_cost": round(rnd.uniform(38, 52) * (1.13 if last else 1.0), 2)})
    return {"Sales": sales, "Inventory": inv, "Shipments": ships, "PO_Lines": po_rows}, W


def style_header(cell):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _data_sheet(wb, title, columns, rows, example_rows, n_blank):
    ws = wb.create_sheet(title)
    ws.freeze_panes = "A2"
    for j, (key, header, req, helptext) in enumerate(columns, start=1):
        c = ws.cell(row=1, column=j, value=header + (" *" if req else ""))
        style_header(c)
        c.comment = Comment(helptext, "Template")
        ws.column_dimensions[get_column_letter(j)].width = 18
    ws.row_dimensions[1].height = 46

    def write_row(r, values, example=False):
        for j, (key, *_rest) in enumerate(columns, start=1):
            c = ws.cell(row=r, column=j, value=values.get(key))
            c.font = Font(name=FONT, size=10, color="808080" if example else "0000FF", italic=example)
            c.fill = GREY if example else YELLOW
            c.border = BOX
            if key in DATE_KEYS:
                c.number_format = "yyyy-mm-dd"
            elif key in MONEY_KEYS:
                c.number_format = "$#,##0.00"
            elif key in INT_KEYS:
                c.number_format = "#,##0"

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
        ("Weekly Supply Chain Scorecard. Input template", "title"),
        ("One page every week: what happened, how it compares with last week and the last 4 weeks, and what needs a decision.", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 4 questions (or let Claude ask you).", None),
        ("2.  Definitions: read every KPI definition and setting, change any that don't match how you run the business, and add targets "
         "if you have them. Do this once, then leave them fixed so weeks compare like for like.", None),
        ("3.  Paste this week's exports onto Sales, Inventory, Shipments and PO_Lines. Keep at least the last 5 weeks on each tab "
         "(this week + 4 for the average); 8 weeks is better.", None),
        ("4.  Give this file to Claude with the Weekly Supply Chain Scorecard skill. You get a one-page scorecard workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (first column starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it.", None),
        ("", None),
        ("Where to find the data", "h"),
        ("Sales: Shopify Analytics > Reports > Sales by product variant SKU, grouped by week. Amazon Seller Central: Business Reports > "
         "Sales and Traffic by Child Item (one date range per week), or Vendor Central Sales Diagnostic. Wholesale: invoices by SKU from "
         "NetSuite, QuickBooks, Faire or Cin7. Paste channels underneath each other.", None),
        ("Inventory: a weekly on-hand snapshot by SKU and location from your 3PL portal (ShipBob, Extensiv, ShipHero, Red Stag), "
         "Seller Central (Inventory > Manage FBA Inventory, AWD), or NetSuite / Cin7 inventory by location. Landed cost from your ERP "
         "or costing sheet.", None),
        ("Shipments: order-level shipped report from your 3PL portal or Shopify (Orders export with fulfillment date). Fulfillment cost "
         "per order from 3PL invoice detail. Amazon FBA orders are shipped by Amazon and can be left out.", None),
        ("PO_Lines: open POs plus POs received in the last 8 weeks, from NetSuite, Cin7, inFlow or your PO tracker. Keep the original "
         "due date untouched when dates slip.", None),
        ("", None),
        ("Good to know", "h"),
        ("Dates can be any date inside the week; the scorecard rolls them to the week-end day you choose.", None),
        ("Blank fulfillment cost = unknown, not zero. Cost per order only uses orders that have a cost.", None),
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
    ws["A1"] = "How you run the week: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set how weeks are cut, when stock counts as low or excessive, and what goes first on the decision list."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["#", "Question", "Your answer", "Options", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    sample_answers = {"week_end": "Sunday", "lead_time": 10, "priority": "Availability (don't run out)",
                      "definitions_confirmed": "Yes, confirmed"}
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
            ws.cell(row=r, column=4, value="Enter a number of weeks e.g. 10").font = Font(name=FONT, size=9, color="595959")
        if sample:
            ans.value = sample_answers[key]
        ws.cell(row=r, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 32
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 60
    ws.column_dimensions["E"].width = 22

    # -------------------------------------------------------------- Definitions
    ws = wb.create_sheet("Definitions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "KPI definitions and settings: confirm once, then keep fixed week to week"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = ("If a definition changes, earlier weeks are no longer comparable. Change a yellow cell only on purpose, and note the "
                "date you changed it.")
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Setting", "Value", "What it means", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    r = 5
    for key, label, default, fmt, meaning in DEFINITION_SETTINGS:
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT, size=10)
        ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="center")
        v = ws.cell(row=r, column=2, value=default)
        v.font, v.fill, v.border, v.number_format = Font(name=FONT, size=10, color="0000FF"), YELLOW, BOX, FMT[fmt]
        m = ws.cell(row=r, column=3, value=meaning)
        m.font = Font(name=FONT, size=9, color="595959")
        m.alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(row=r, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        ws.row_dimensions[r].height = 30
        r += 1
    r += 1
    kpi_head = r
    for j, h in enumerate(["KPI", "Definition", "Target (optional)", "Better when", "Key"], start=1):
        style_header(ws.cell(row=kpi_head, column=j, value=h))
    dv = DataValidation(type="list", formula1='"higher,lower,neutral"', allow_blank=False)
    ws.add_data_validation(dv)
    for i, (key, name, definition, fmt, better, kind) in enumerate(KPIS, start=kpi_head + 1):
        ws.cell(row=i, column=1, value=name).font = Font(name=FONT, size=10, bold=True)
        d = ws.cell(row=i, column=2, value=definition)
        d.font = Font(name=FONT, size=9)
        d.alignment = Alignment(wrap_text=True, vertical="center")
        t = ws.cell(row=i, column=3)
        t.font, t.fill, t.border = Font(name=FONT, size=10, color="0000FF"), YELLOW, BOX
        t.number_format = {"pct": "0.0%", "money": "$#,##0", "money2": "$#,##0.00", "num": "#,##0", "num1": "0.0"}[fmt]
        b = ws.cell(row=i, column=4, value=better)
        b.font, b.fill, b.border = Font(name=FONT, size=10, color="0000FF"), YELLOW, BOX
        dv.add(b)
        ws.cell(row=i, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        ws.row_dimensions[i].height = 40
    ws.cell(row=kpi_head + len(KPIS) + 2, column=1,
            value="Targets are yours to set. Leave blank and the scorecard compares each week with your own 4-week average instead."
            ).font = Font(name=FONT, size=9, italic=True, color="595959")
    ws.column_dimensions["A"].width = 58
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 60
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 22

    # ------------------------------------------------------------- data sheets
    data = sample_data()[0] if sample else {}
    d0 = dt.date(2026, 1, 4)
    examples = {
        "Sales": [{"date": d0, "sku": "EXAMPLE-01", "channel": "Shopify", "units": 140, "revenue": 16614.0}],
        "Inventory": [{"date": d0, "sku": "EXAMPLE-01", "location": "3PL-NJ", "on_hand": 900, "unit_cost": 38.0}],
        "Shipments": [{"order_id": "EXAMPLE-1001", "channel": "Shopify", "location": "3PL-NJ", "order_date": d0,
                       "ship_by": None, "ship_date": d0 + dt.timedelta(days=1), "fulfill_cost": 7.85}],
        "PO_Lines": [{"po": "EXAMPLE-PO1", "supplier": "Supplier name", "sku": "EXAMPLE-01", "units": 1000, "unit_cost": 38.0,
                      "due_date": d0, "current_eta": d0 + dt.timedelta(days=7), "received_date": None}],
    }
    for title, cols, nblank in (("Sales", SALES_COLUMNS, 600), ("Inventory", INVENTORY_COLUMNS, 600),
                                ("Shipments", SHIP_COLUMNS, 1000), ("PO_Lines", PO_COLUMNS, 200)):
        _data_sheet(wb, title, cols, data.get(title, []), examples[title], nblank)

    wb.save(path)
    return path


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "weekly_scorecard_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
