"""Build the input template for the 'What should I sell?' SKU screen.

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

from schema import PROFILE_QUESTIONS, SALES_COLUMNS, SKU_COLUMNS, TEMPLATE_ASSUMPTIONS

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0"}

SALES_MONEY = {"revenue_12m", "fees_12m", "fulfill_12m", "ads_12m", "returns_12m"}
SALES_INT = {"units_12m", "units_3m", "units_3m_ly"}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional cast-iron cookware brand selling on its own
# Shopify store, Amazon (FBA) and wholesale to independent kitchen stores.
# All SKUs and figures are made up.
# ---------------------------------------------------------------------------
# sku, name, category, retail price, landed cost, shopify fulfil/unit, FBA fee/unit,
# annual units (Shopify, Amazon, Wholesale), trend, weeks of cover on hand, aged share,
# on order (weeks of cover), protect, months since launch (None = established),
# ad rate overrides {channel: % of revenue}
SAMPLE_SKUS = [
    ("NK-SKL10", "10in cast iron skillet", "Skillets", 44.99, 11.50, 7.5, 8.2, (9000, 14000, 6000), 0.18, 9, 0.02, 0, "", None, {}),
    ("NK-SKL12", "12in cast iron skillet", "Skillets", 59.99, 16.00, 9.0, 10.5, (5000, 7000, 3000), 0.06, 18, 0.05, 0, "", None, {}),
    ("NK-DUT55", "5.5qt enameled dutch oven", "Dutch ovens", 89.99, 31.00, 12.0, 14.8, (3200, 2600, 1800), -0.04, 22, 0.08, 0, "", None, {}),
    ("NK-SCR2", "Pan scrapers, 2 pk", "Accessories", 9.99, 1.60, 4.5, 3.8, (6000, 22000, 4000), 0.12, 18, 0.03, 0, "", None, {}),
    ("NK-OIL8", "Seasoning oil, 8 oz", "Care", 14.99, 2.90, 6.0, 4.1, (7000, 12000, 5000), 0.25, 12, 0.00, 6, "", None, {}),
    ("NK-GRID", "Reversible griddle", "Griddles", 69.99, 27.00, 18.0, 19.5, (1200, 2400, 400), -0.10, 30, 0.15, 0, "", None, {}),
    ("NK-SKL8", "8in cast iron skillet", "Skillets", 24.99, 8.20, 6.5, 6.0, (2500, 6000, 2000), -0.28, 34, 0.30, 0, "", None, {}),
    ("NK-WOK14", "14in carbon steel wok", "Specialty", 49.99, 21.00, 11.0, 12.4, (800, 1500, 0), -0.35, 60, 0.45, 0, "", None, {}),
    ("NK-LID10", "10in glass lid", "Accessories", 19.99, 5.50, 5.5, 5.1, (1800, 2600, 900), 0.02, 16, 0.05, 0, "", None, {}),
    ("NK-HDL", "Silicone handle holder", "Accessories", 7.99, 0.90, 4.2, 3.3, (3000, 9000, 2500), 0.05, 15, 0.04, 0, "", None, {}),
    ("NK-GIFT", "Starter gift set (skillet, scraper, oil)", "Gift sets", 59.99, 26.00, 14.0, 15.5, (1500, 900, 300), 0.15, 14, 0.05, 0, "Y", None,
     {"Shopify": 0.35, "Amazon": 0.20}),
    ("NK-MITT", "Oven mitts, pair", "Textiles", 16.99, 3.40, 5.0, 4.4, (1500, 3800, 1200), -0.08, 18, 0.06, 0, "", None, {}),
    ("NK-TRIV", "Cast iron trivet", "Accessories", 21.99, 6.80, 7.2, 6.9, (400, 700, 300), -0.15, 12, 0.10, 0, "", None, {}),
    ("NK-SCRUB", "Chain mail scrubber", "Care", 14.99, 2.20, 4.6, 4.0, (4000, 16000, 3000), 0.30, 8, 0.00, 3, "", None, {}),
    ("NK-GRLP", "Square grill pan", "Specialty", 39.99, 15.50, 10.5, 11.9, (600, 1100, 200), -0.22, 40, 0.35, 0, "", None, {}),
    ("NK-PIZ14", "14in pizza pan", "Specialty", 34.99, 12.00, 12.0, 13.5, (700, 3500, 300), 0.02, 16, 0.05, 0, "", None,
     {"Amazon": 0.18}),
    ("NK-DUT35", "3.5qt enameled dutch oven", "Dutch ovens", 74.99, 24.00, 11.0, 13.2, (900, 600, 0), None, 16, 0.00, 0, "", 4, {}),
    ("NK-SAUCE", "2qt enameled saucepan", "Dutch ovens", 54.99, 15.00, 9.0, 10.0, (1600, 1300, 500), None, 14, 0.00, 0, "", 9, {}),
    ("NK-LOAF", "Bread loaf pan", "Bakeware", 29.99, 9.50, 8.0, 7.9, (1400, 2100, 1100), 0.04, 16, 0.05, 0, "", None, {}),
    ("NK-CORN", "Cornbread wedge pan", "Bakeware", 27.99, 9.80, 8.0, 8.4, (150, 350, 0), -0.05, 20, 0.10, 0, "", None, {}),
    ("NK-SAGE10", "10in skillet, Sage (discontinued colour)", "Skillets", 44.99, 12.50, 7.5, 8.2, (120, 80, 0), -0.92, 999, 0.90, 0, "", None, {}),
    ("NK-APRN", "Canvas apron", "Textiles", 24.99, 7.50, 5.5, 5.2, (600, 900, 400), 0.00, 24, 0.10, 0, "", None, {}),
    ("NK-COVR", "Handle covers, 2 pk", "Accessories", 12.99, 1.80, 4.3, 3.6, (2200, 7000, 1500), 0.08, 16, 0.03, 0, "", None, {}),
]
SAMPLE_UNALLOC_ADS = 60000

CHANNEL_ECON = {
    # price factor vs retail, fee %, default ad %, returns %
    "Shopify": (0.92, 0.03, 0.12, 0.03),
    "Amazon": (0.97, 0.15, 0.10, 0.04),
    "Wholesale": (0.50, 0.08, 0.00, 0.02),
}


def sample_rows(as_of):
    """Return (sales_rows, sku_rows) of dicts for the illustrative sample."""
    sales, skus = [], []
    for (sku, name, cat, price, cost, f_s, f_a, units, trend, wk, aged, oo_wk, protect, age_m, ads_over) in SAMPLE_SKUS:
        total_3m = 0
        for ch, u in zip(("Shopify", "Amazon", "Wholesale"), units):
            if u <= 0:
                continue
            pf, fee, ad, ret = CHANNEL_ECON[ch]
            ad = ads_over.get(ch, ad)
            rev = round(u * price * pf, 2)
            ful = {"Shopify": f_s, "Amazon": f_a, "Wholesale": 1.0}[ch]
            if age_m is not None and age_m < 6:
                u3, u3ly = round(u * 0.55), None
            elif age_m is not None:
                u3, u3ly = round(u * 0.40), None
            elif trend <= -0.9:
                u3, u3ly = round(u * 0.02), round(u * 0.02 / (1 + trend))
            else:
                u3 = round(u / 4 * (1 + trend / 2))
                u3ly = round(u3 / (1 + trend))
            total_3m += u3
            sales.append({
                "sku": sku, "channel": ch, "units_12m": u, "revenue_12m": rev, "units_3m": u3, "units_3m_ly": u3ly,
                "fees_12m": round(rev * fee, 2), "fulfill_12m": round(u * ful, 2),
                "ads_12m": round(rev * ad, 2) if ad else None, "returns_12m": round(rev * ret, 2),
            })
        weekly = total_3m / 13.0
        on_hand = 900 if wk == 999 else round(weekly * wk)
        skus.append({
            "sku": sku, "name": name, "category": cat, "unit_cost": cost, "on_hand": on_hand,
            "aged_units": round(on_hand * aged), "on_order": round(weekly * oo_wk) if oo_wk else None,
            "launch_date": (as_of - dt.timedelta(days=int(age_m * 30.4))) if age_m else None,
            "protect": protect or None,
            "notes": "Bundle of three hero SKUs; drives first orders" if protect else
                     ("Colour discontinued in spring" if sku == "NK-SAGE10" else None),
        })
    return sales, skus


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
        ws.column_dimensions[get_column_letter(j)].width = 32 if key in ("name", "notes") else 16
    ws.row_dimensions[1].height = 52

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
        ("What should I sell? SKU screen. Input template", "title"),
        ("Which SKUs to push, keep, fix or cut, judged on profit after every cost, including the inventory they tie up.", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 6 questions (or let Claude ask you). They set how strict the screen is.", None),
        ("2.  Sales_by_Channel: one row per SKU per channel, last 12 months. Paste exports from each channel underneath each other.", None),
        ("3.  SKU_Inventory: one row per SKU, today's stock position and landed cost.", None),
        ("4.  Assumptions: review the thresholds. Defaults are typical; change any you know better.", None),
        ("5.  Give this file to Claude with the 'What should I sell' skill. You get a scored workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (SKU starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it.", None),
        ("", None),
        ("Where to find the data", "h"),
        ("Shopify: Analytics > Reports > Sales by product variant SKU (12 months and 3 months). Payment fees: Finances > Payouts.", None),
        ("Amazon: Business Reports > Detail Page Sales and Traffic by Child Item; fees from Payments > Date Range report; ads from Advertised Product report.", None),
        ("Wholesale / retail: your ERP or invoicing system (QuickBooks, NetSuite, Faire, Cin7). Rep commission goes in Channel fees.", None),
        ("Fulfillment: 3PL invoices by SKU or order, shipping labels minus shipping charged, FBA fees. If only available as a total, split by units.", None),
        ("Inventory: on hand, aging and open POs from your 3PL portal, ERP or inventory app (Cin7, Linnworks, Extensiv, ShipBob).", None),
        ("", None),
        ("Good to know", "h"),
        ("Blank optional cells count as zero. A blank Fees, Fulfillment or Returns column makes that SKU look better than it is.", None),
        ("Can't split ad spend by SKU? Put the total on the Assumptions tab. It is spread across SKUs by revenue share.", None),
        ("Your data stays in your own Claude workspace. Nothing is sent anywhere else.", None),
    ]
    for i, (txt, kind) in enumerate(lines, start=1):
        c = ws.cell(row=i, column=1, value=txt)
        c.font = {"title": Font(name=FONT, bold=True, size=16, color="1F3A5F"),
                  "sub": Font(name=FONT, italic=True, size=11, color="595959"),
                  "h": Font(name=FONT, bold=True, size=12, color="1F3A5F")}.get(kind, Font(name=FONT, size=10))
    ws.column_dimensions["A"].width = 140

    # ------------------------------------------------------------ Brand_Profile
    ws = wb.create_sheet("Brand_Profile")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "How you think about your range: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set what counts as worth pushing, how much inventory and SKU overhead cost, and how readily SKUs are cut."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["#", "Question", "Your answer", "Options", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    sample_answers = {"goal": "Profit", "cost_of_capital": 0.10, "sku_overhead": "Medium (~$1,500)",
                      "lead_time": 10, "cut_stance": "Balanced", "protect_status": "Yes, marked in the Protect column"}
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
    ws.column_dimensions["D"].width = 52
    ws.column_dimensions["E"].width = 14

    # ------------------------------------------------------------- data sheets
    if sample:
        s_rows, k_rows = sample_rows(as_of)
    else:
        s_rows, k_rows = [], []
    ex_sales = [
        {"sku": "EXAMPLE-01", "channel": "Shopify", "units_12m": 9000, "revenue_12m": 372517, "units_3m": 2453,
         "units_3m_ly": 2079, "fees_12m": 11176, "fulfill_12m": 67500, "ads_12m": 44702, "returns_12m": 11176},
        {"sku": "EXAMPLE-01", "channel": "Amazon", "units_12m": 14000, "revenue_12m": 610964, "units_3m": 3815,
         "units_3m_ly": 3233, "fees_12m": 91645, "fulfill_12m": 114800, "ads_12m": 61096, "returns_12m": 24439},
    ]
    ex_sku = [{"sku": "EXAMPLE-01", "name": "10in cast iron skillet", "category": "Skillets", "unit_cost": 11.50,
               "on_hand": 6000, "aged_units": 120, "on_order": 2400, "launch_date": None, "protect": None,
               "notes": "Example rows are ignored: overwrite or delete"}]
    _data_sheet(wb, "Sales_by_Channel", SALES_COLUMNS, s_rows, ex_sales, SALES_MONEY, SALES_INT, 400)
    _data_sheet(wb, "SKU_Inventory", SKU_COLUMNS, k_rows, ex_sku, {"unit_cost"}, {"on_hand", "aged_units", "on_order"}, 200)
    ws = wb["SKU_Inventory"]
    dv = DataValidation(type="list", formula1='"Y"', allow_blank=True)
    ws.add_data_validation(dv)
    pcol = get_column_letter([c[0] for c in SKU_COLUMNS].index("protect") + 1)
    dv.add(f"{pcol}2:{pcol}{ws.max_row}")

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Screen thresholds and cost assumptions"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "Defaults are typical starting points for a $1M-$25M multi-channel brand. Change any value you know better (yellow cells)."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Why / typical range", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    for i, (key, label, default, fmt, why) in enumerate(TEMPLATE_ASSUMPTIONS, start=5):
        ws.cell(row=i, column=1, value=label).font = Font(name=FONT, size=10)
        ws.cell(row=i, column=1).alignment = Alignment(wrap_text=True, vertical="center")
        val = SAMPLE_UNALLOC_ADS if (sample and key == "unalloc_ads") else default
        v = ws.cell(row=i, column=2, value=val)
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
    out = sys.argv[1] if len(sys.argv) > 1 else "what_should_i_sell_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
