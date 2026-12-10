"""Build the input template for the Return Reasons Decoder.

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

from schema import PRODUCT_COLUMNS, PROFILE_QUESTIONS, RETURN_COLUMNS, SALES_COLUMNS, TEMPLATE_ASSUMPTIONS

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0.00", "num": "#,##0", "x": "0.0\"x\""}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional outdoor apparel and gear brand selling on its
# own Shopify store, Amazon (FBA) and wholesale to independent outdoor shops.
# All SKUs, comments and figures are made up.
# ---------------------------------------------------------------------------
# sku, name, category, text group, retail price, units sold (Shopify, Amazon, Wholesale),
# base return rate, theme weights
SAMPLE_SKUS = [
    ("TR-LEG-BLK", "Trail leggings, black", "Apparel", "apparel", 64, (3200, 4100, 600), 0.13,
     {"SIZE_FIT": .60, "NOT_AS_DESCRIBED": .05, "QUALITY_DEFECT": .10, "CHANGED_MIND": .15, "NO_REASON": .05, "WRONG_OR_MISSING": .05}),
    ("TR-LEG-NVY", "Trail leggings, navy", "Apparel", "navy", 64, (1800, 2600, 300), 0.16,
     {"SIZE_FIT": .45, "NOT_AS_DESCRIBED": .25, "QUALITY_DEFECT": .08, "CHANGED_MIND": .12, "NO_REASON": .05, "WRONG_OR_MISSING": .05}),
    ("TR-JKT-RN", "Rain shell jacket", "Apparel", "jacket", 129, (900, 1300, 250), 0.11,
     {"SIZE_FIT": .35, "QUALITY_DEFECT": .25, "NOT_AS_DESCRIBED": .15, "CHANGED_MIND": .15, "LATE_DELIVERY": .05, "NO_REASON": .05}),
    ("TR-FLC-HD", "Fleece hoodie", "Apparel", "apparel", 79, (1500, 1700, 200), 0.20,
     {"SIZE_FIT": .65, "QUALITY_DEFECT": .10, "CHANGED_MIND": .15, "NO_REASON": .05, "WRONG_OR_MISSING": .05}),
    ("TR-TEE-TCH", "Tech tee", "Apparel", "apparel", 34, (2600, 3800, 500), 0.09,
     {"SIZE_FIT": .50, "QUALITY_DEFECT": .15, "CHANGED_MIND": .20, "NO_REASON": .10, "BETTER_PRICE": .05}),
    ("TR-SCK-3P", "Merino socks, 3 pack", "Accessories", "socks", 24, (4000, 7000, 1500), 0.03,
     {"WRONG_OR_MISSING": .35, "SIZE_FIT": .25, "QUALITY_DEFECT": .20, "CHANGED_MIND": .20}),
    ("TR-HAT-SUN", "Wide-brim sun hat", "Accessories", "hat", 32, (1100, 2200, 400), 0.08,
     {"SIZE_FIT": .50, "NOT_AS_DESCRIBED": .10, "CHANGED_MIND": .30, "NO_REASON": .10}),
    ("TR-GLV-TCH", "Touchscreen gloves", "Accessories", "gloves", 29, (1200, 3400, 300), 0.15,
     {"QUALITY_DEFECT": .60, "SIZE_FIT": .20, "CHANGED_MIND": .10, "NO_REASON": .10}),
    ("TR-BTL-750", "Insulated bottle, 750 ml", "Gear", "bottle", 36, (2400, 6800, 900), 0.06,
     {"DAMAGED_IN_TRANSIT": .45, "QUALITY_DEFECT": .25, "CHANGED_MIND": .15, "BETTER_PRICE": .10, "NO_REASON": .05}),
    ("TR-BTL-LID", "Replacement bottle lid", "Gear", "lid", 14, (900, 3000, 0), 0.12,
     {"NOT_AS_DESCRIBED": .65, "QUALITY_DEFECT": .10, "CHANGED_MIND": .15, "NO_REASON": .10}),
    ("TR-PCK-20", "Daypack, 20 L", "Gear", "pack", 89, (800, 1500, 300), 0.07,
     {"NOT_AS_DESCRIBED": .40, "QUALITY_DEFECT": .20, "CHANGED_MIND": .25, "LATE_DELIVERY": .05, "NO_REASON": .10}),
    ("TR-BND-SET", "Resistance band set", "Fitness", "bands", 39, (700, 4200, 0), 0.09,
     {"WRONG_OR_MISSING": .50, "QUALITY_DEFECT": .25, "CHANGED_MIND": .15, "NO_REASON": .10}),
    ("TR-MAT-YGA", "Travel yoga mat", "Fitness", "mat", 59, (1000, 2300, 400), 0.06,
     {"DAMAGED_IN_TRANSIT": .35, "QUALITY_DEFECT": .30, "CHANGED_MIND": .20, "NO_REASON": .15}),
    ("TR-CAP-LOG", "Logo cap", "Accessories", "cap", 26, (1300, 1100, 800), 0.04,
     {"CHANGED_MIND": .50, "SIZE_FIT": .20, "NOT_AS_DESCRIBED": .10, "NO_REASON": .20}),
    ("TR-VST-RUN", "Running hydration vest", "Gear", "vest", 74, (600, 900, 0), 0.07,
     {"LATE_DELIVERY": .30, "SIZE_FIT": .35, "CHANGED_MIND": .25, "NO_REASON": .10}),
]
SAMPLE_SCALE = 0.3  # scales the volumes above down to keep the demo file small
CHANNEL_FACTOR = {"Shopify": (0.92, 1.00, 0.75), "Amazon": (0.97, 1.25, 0.55), "Wholesale": (0.50, 0.15, 0.90)}
# channel: (price factor, return-rate factor, share of lines with a comment)

COMMON = {
    "CHANGED_MIND": ["Changed my mind", "Didn't like the style on me", "No longer needed", "Bought as a gift, they already had one",
                     "Ordered by mistake", "Just not for me"],
    "NO_REASON": ["Not happy with it", "meh", "Returning", "see notes"],
    "LATE_DELIVERY": ["Arrived after my trip", "Needed it for a gift, came too late", "Took 12 days to arrive"],
    "BETTER_PRICE": ["Found it cheaper elsewhere", "Price dropped a week after I bought it"],
}
TEXTS = {
    "apparel": {
        "SIZE_FIT": ["Runs small. Ordered my usual M and it's too tight", "Too big in the waist", "Size chart says M but it fits like an S",
                     "Too long in the leg, I'm 5'4\"", "Sleeves too short", "Ordered two sizes to see which fit, sending back the larger",
                     "Need one size up", "Too tight across the shoulders", "Fits much bigger than other brands I own"],
        "NOT_AS_DESCRIBED": ["Fabric is thinner than described", "Not the colour shown online"],
        "QUALITY_DEFECT": ["Seam ripped on the first hike", "Stitching came apart at the inner thigh", "Pilled after the first wash",
                           "Colour faded after one wash"],
        "WRONG_OR_MISSING": ["Received size L instead of M", "Wrong size in the bag, label said M"],
    },
    "navy": {
        "NOT_AS_DESCRIBED": ["Navy looks almost black, not like the photos", "Colour is much darker than the picture",
                             "Not the blue shown online"],
        "WRONG_OR_MISSING": ["Got black instead of navy"],
    },
    "jacket": {
        "SIZE_FIT": ["Too tight over a fleece", "Sleeves too short", "Runs small, size up"],
        "QUALITY_DEFECT": ["Zipper broke after two uses", "Zipper pull snapped off", "Seam tape peeling after one trip"],
        "NOT_AS_DESCRIBED": ["Listing says waterproof but it soaked through in light rain",
                             "No pit zips although the description mentions them"],
    },
    "socks": {
        "WRONG_OR_MISSING": ["Received size S instead of L", "Pack had only 2 pairs, should be 3", "Got the wrong colour"],
        "SIZE_FIT": ["Too small, size chart was off"],
        "QUALITY_DEFECT": ["Hole in the heel after a week", "Heel wore through after a few wears"],
    },
    "hat": {
        "SIZE_FIT": ["Too small for my head", "Hat is too big, blows off in the wind", "Adjustable strap doesn't go small enough"],
        "NOT_AS_DESCRIBED": ["Brim is much smaller than pictured"],
    },
    "gloves": {
        "QUALITY_DEFECT": ["Touchscreen fingertips don't work on my phone", "Touchscreen stopped working after a week",
                           "Thumb seam split"],
        "SIZE_FIT": ["Fingers too long", "Too tight, couldn't get them on"],
    },
    "bottle": {
        "DAMAGED_IN_TRANSIT": ["Arrived dented", "Bottle dented on arrival, box was crushed",
                               "Paint scratched out of the box, packaging torn"],
        "QUALITY_DEFECT": ["Leaks from the lid", "Doesn't keep drinks cold for long", "Lid seal leaks in my bag"],
    },
    "lid": {
        "NOT_AS_DESCRIBED": ["Doesn't fit my bottle even though the listing says universal", "Not compatible with the 1L bottle",
                             "Thought it came with two lids"],
        "QUALITY_DEFECT": ["Cracked after a week"],
    },
    "pack": {
        "NOT_AS_DESCRIBED": ["Smaller than pictured", "Much smaller than it looks in the photos, laptop doesn't fit",
                             "Only one side pocket, photos show two"],
        "QUALITY_DEFECT": ["Strap buckle snapped", "Zipper split on the main compartment"],
    },
    "bands": {
        "WRONG_OR_MISSING": ["Only 4 bands in the set, should be 5", "Missing the door anchor", "Handles missing from the box"],
        "QUALITY_DEFECT": ["Band snapped on the second use", "Band tore near the clip"],
    },
    "mat": {
        "DAMAGED_IN_TRANSIT": ["Box was crushed and the mat is creased", "Arrived with a tear in the corner, packaging ripped"],
        "QUALITY_DEFECT": ["Strong chemical smell that won't go away", "Mat is peeling after a week"],
    },
    "cap": {
        "SIZE_FIT": ["Too small even on the loosest setting"],
        "NOT_AS_DESCRIBED": ["Logo is printed, not embroidered like the photo"],
    },
    "vest": {
        "LATE_DELIVERY": ["Arrived after my race", "Took two weeks, missed the event"],
        "SIZE_FIT": ["Too tight around the chest", "Runs large, bottles bounce"],
    },
}
WHOLESALE_TEXT = {
    "DAMAGED_IN_TRANSIT": ("RA - Damaged", "Two cartons arrived crushed"),
    "QUALITY_DEFECT": ("RA - Defective", "Store customers brought these back with broken zippers or seams"),
    "WRONG_OR_MISSING": ("RA - Shipping error", "Shipment had wrong sizes vs the PO"),
    "SIZE_FIT": ("RA - Defective", "Customers say these run small"),
    "NOT_AS_DESCRIBED": ("RA - Other", "Colour doesn't match the line sheet"),
}
AMZ_CODE = {"SIZE_FIT": ["APPAREL_TOO_SMALL", "APPAREL_TOO_LARGE"], "NOT_AS_DESCRIBED": ["NOT_AS_DESCRIBED"],
            "QUALITY_DEFECT": ["DEFECTIVE", "QUALITY_UNACCEPTABLE"], "DAMAGED_IN_TRANSIT": ["DAMAGED_BY_CARRIER"],
            "WRONG_OR_MISSING": ["DIFFERENT_PRODUCT", "MISSING_PARTS"], "LATE_DELIVERY": ["MISSED_ESTIMATED_DELIVERY"],
            "BETTER_PRICE": ["FOUND_BETTER_PRICE"], "CHANGED_MIND": ["UNWANTED_ITEM"], "NO_REASON": ["NO_REASON_GIVEN"]}
SHOP_CODE = {"SIZE_FIT": ["SIZE_TOO_SMALL", "SIZE_TOO_LARGE"], "NOT_AS_DESCRIBED": ["NOT_AS_DESCRIBED"],
             "QUALITY_DEFECT": ["DEFECTIVE"], "DAMAGED_IN_TRANSIT": ["OTHER"], "WRONG_OR_MISSING": ["WRONG_ITEM"],
             "LATE_DELIVERY": ["OTHER"], "BETTER_PRICE": ["OTHER"], "CHANGED_MIND": ["UNWANTED", "STYLE"], "NO_REASON": ["UNKNOWN"]}
AMZ_DISPOSITION = {"QUALITY_DEFECT": "DEFECTIVE", "DAMAGED_IN_TRANSIT": "CARRIER_DAMAGED", "WRONG_OR_MISSING": "SELLABLE"}


def sample_rows(as_of):
    """Return (return_rows, sales_rows, product_rows) for the illustrative sample."""
    rng = random.Random(7)
    start = as_of - dt.timedelta(days=364)
    returns, sales, products = [], [], []
    rid = 100000
    for sku, name, cat, group, price, units, rate, weights in SAMPLE_SKUS:
        products.append({"sku": sku, "name": name, "category": cat})
        themes, w = list(weights), list(weights.values())
        for ch, sold in zip(("Shopify", "Amazon", "Wholesale"), units):
            sold = round(sold * SAMPLE_SCALE)
            if sold <= 0:
                continue
            pf, rf, text_share = CHANNEL_FACTOR[ch]
            sales.append({"sku": sku, "channel": ch, "units_sold": sold, "revenue": round(sold * price * pf, 2)})
            returned = round(sold * rate * rf)
            per_line = 6 if ch == "Wholesale" else 1
            n_lines = max(0, round(returned / per_line))
            for _ in range(n_lines):
                theme = rng.choices(themes, w)[0]
                rid += 1
                date = start + dt.timedelta(days=rng.randrange(365))
                line = {"return_id": f"R{rid}", "return_date": date, "order_id": f"{ch[:2].upper()}-{rng.randrange(10**6, 10**7)}",
                        "sku": sku, "channel": ch, "units": per_line}
                if ch == "Wholesale":
                    if theme not in WHOLESALE_TEXT:
                        theme = "DAMAGED_IN_TRANSIT"
                    code, text = WHOLESALE_TEXT[theme]
                    line.update(reason_code=code, reason_text=text, refund=round(per_line * price * pf, 2))
                else:
                    pool = TEXTS.get(group, {}).get(theme) or TEXTS["apparel"].get(theme) or COMMON.get(theme, [])
                    if theme in COMMON and theme not in TEXTS.get(group, {}):
                        pool = COMMON[theme]
                    text = rng.choice(pool) if (pool and rng.random() < text_share) else None
                    if ch == "Amazon":
                        code = rng.choice(AMZ_CODE[theme])
                        if text and theme in ("SIZE_FIT", "CHANGED_MIND", "BETTER_PRICE", "LATE_DELIVERY") and rng.random() < 0.3:
                            code = "DEFECTIVE"  # picked to get free return shipping; the comment tells the real story
                        line.update(reason_code=code, reason_text=text, refund=None,
                                    condition=AMZ_DISPOSITION.get(theme, "SELLABLE" if rng.random() < 0.7 else "CUSTOMER_DAMAGED"))
                    else:
                        code = rng.choice(SHOP_CODE[theme])
                        if sku == "TR-LEG-NVY" and theme == "NOT_AS_DESCRIBED":
                            code = "COLOR"
                        refund = round(per_line * price * pf, 2) if rng.random() > 0.05 else None
                        line.update(reason_code=code, reason_text=text, refund=refund)
                returns.append(line)
    # a few lines that need attention: a retired SKU with no sales row, and unmapped Amazon codes
    for i in range(3):
        rid += 1
        returns.append({"return_id": f"R{rid}", "return_date": start + dt.timedelta(days=20 + i), "order_id": None,
                        "sku": "TR-JKT-OLD", "channel": "Shopify", "units": 1, "refund": 98.0,
                        "reason_code": "DEFECTIVE", "reason_text": "Old jacket, waterproofing gone after a year"})
    for i in range(2):
        rid += 1
        returns.append({"return_id": f"R{rid}", "return_date": start + dt.timedelta(days=200 + i), "order_id": None,
                        "sku": "TR-GLV-TCH", "channel": "Amazon", "units": 1, "refund": None,
                        "reason_code": "SWITCHEROO", "reason_text": None, "condition": "CUSTOMER_DAMAGED"})
    returns.sort(key=lambda r: r["return_date"])
    return returns, sales, products


def style_header(cell):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def _data_sheet(wb, title, columns, rows, example_rows, money_keys, int_keys, n_blank, widths=None):
    ws = wb.create_sheet(title)
    ws.freeze_panes = "A2"
    widths = widths or {}
    for j, (key, header, req, helptext) in enumerate(columns, start=1):
        c = ws.cell(row=1, column=j, value=header + (" *" if req else ""))
        style_header(c)
        c.comment = Comment(helptext, "Template")
        ws.column_dimensions[get_column_letter(j)].width = widths.get(key, 16)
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
            elif key.endswith("date"):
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
        ("Return Reasons Decoder. Input template", "title"),
        ("Why customers send things back, grouped into themes, ranked by cost, with the fixable causes and who owns each fix.", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 4 questions (or let Claude ask you). They decide how fixes are ranked.", None),
        ("2.  Returns: one row per returned SKU per return. Paste exports from each channel underneath each other.", None),
        ("3.  Sales (optional, recommended): units sold per SKU per channel for the SAME period. Without it there are no return rates.", None),
        ("4.  Products (optional): SKU names and categories, so the results are easier to read.", None),
        ("5.  Assumptions: add your cost to process a return if you know it.", None),
        ("6.  Give this file to Claude with the Return Reasons Decoder skill. Claude reads every customer comment, places it in one of",
         None),
        ("    9 fixed themes, saves those choices to a classification file you can check, then builds the workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (SKU starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it. Every return line needs a reason code, a comment, or both.", None),
        ("", None),
        ("Where to find the data (menu names change; ask Claude if you can't find a report)", "h"),
        ("Amazon (FBA): the FBA customer returns report. Use return-date, order-id, sku, quantity, reason (Reason code), "
         "customer-comments (Customer comment) and detailed-disposition (Condition).", None),
        ("Amazon refunds: the FBA returns report has no refund amount. Leave Refund blank and add Amazon revenue on the Sales tab, "
         "or pull refund lines from your payments/transaction report.", None),
        ("Shopify: the returns on each order carry a return reason and the customer's note. Export orders with returns, or use your "
         "returns app.", None),
        ("Returns apps (Loop, AfterShip Returns, Happy Returns, Narvar, ReturnGO): their returns export has the reason, the "
         "customer note and the refund amount per line.", None),
        ("Wholesale: return authorisations and credit memos from your ERP or invoicing system (NetSuite, QuickBooks, Cin7).", None),
        ("Sales: Shopify sales by product variant SKU, Amazon business reports by child item, ERP for wholesale. Same dates as the returns.",
         None),
        ("", None),
        ("Good to know", "h"),
        ("Match the periods: returns from January to December need units sold from January to December, or return rates are off.", None),
        ("Channel names must be spelled the same on the Returns and Sales tabs ('Amazon', not 'Amazon US' on one and 'amazon' on the other).",
         None),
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
    ws["A1"] = "How you think about returns: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers decide how the fixable causes are ranked, how much a return costs you, and which reasons are trusted."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["#", "Question", "Your answer", "Options", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    sample_answers = {"goal": "Cut the cost of returns", "loss_share": "Medium (~50%)",
                      "code_trust": "Not much (customers pick whatever gets them free return shipping)", "min_units": 50}
    for i, (key, q, opts, default) in enumerate(PROFILE_QUESTIONS, start=1):
        r = 4 + i
        ws.cell(row=r, column=1, value=i).font = Font(name=FONT, size=10)
        ws.cell(row=r, column=2, value=q).font = Font(name=FONT, size=10)
        ans = ws.cell(row=r, column=3)
        ans.fill, ans.border = YELLOW, BOX
        ans.font = Font(name=FONT, size=10, color="0000FF")
        if opts:
            ws.cell(row=r, column=4, value=" / ".join(opts)).font = Font(name=FONT, size=9, color="595959")
            dv = DataValidation(type="list", formula1='"' + ",".join(o.replace(",", "") for o in opts) + '"', allow_blank=True)
            if all("," not in o for o in opts):
                ws.add_data_validation(dv)
                dv.add(ans)
        else:
            ws.cell(row=r, column=4, value="Enter a number of units e.g. 50").font = Font(name=FONT, size=9, color="595959")
        if sample:
            ans.value = sample_answers[key]
        ws.cell(row=r, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 34
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 40
    ws.column_dimensions["D"].width = 60
    ws.column_dimensions["E"].width = 14

    # ------------------------------------------------------------- data sheets
    if sample:
        r_rows, s_rows, p_rows = sample_rows(as_of)
    else:
        r_rows, s_rows, p_rows = [], [], []
    ex_ret = [
        {"return_id": "EXAMPLE-1", "return_date": as_of, "order_id": "1001", "sku": "EXAMPLE-01", "channel": "Shopify", "units": 1,
         "refund": 58.88, "reason_code": "SIZE_TOO_SMALL", "reason_text": "Runs small, ordered my usual M"},
        {"return_id": "EXAMPLE-2", "return_date": as_of, "order_id": "113-1234567", "sku": "EXAMPLE-01", "channel": "Amazon",
         "units": 1, "refund": None, "reason_code": "DEFECTIVE", "reason_text": "Seam ripped on first wear", "condition": "DEFECTIVE"},
    ]
    ex_sales = [{"sku": "EXAMPLE-01", "channel": "Shopify", "units_sold": 3200, "revenue": 188416.0}]
    ex_prod = [{"sku": "EXAMPLE-01", "name": "Trail leggings, black", "category": "Apparel"}]
    _data_sheet(wb, "Returns", RETURN_COLUMNS, r_rows, ex_ret, {"refund"}, {"units"}, 2000,
                {"reason_text": 48, "reason_code": 22, "condition": 18, "order_id": 18})
    _data_sheet(wb, "Sales", SALES_COLUMNS, s_rows, ex_sales, {"revenue"}, {"units_sold"}, 400)
    _data_sheet(wb, "Products", PRODUCT_COLUMNS, p_rows, ex_prod, set(), set(), 300, {"name": 34})

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Assumptions"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "Change any value you know better (yellow cells)."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Why", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    sample_vals = {"handling_cost": 9.0}
    for i, (key, label, default, fmt, why) in enumerate(TEMPLATE_ASSUMPTIONS, start=5):
        ws.cell(row=i, column=1, value=label).font = Font(name=FONT, size=10)
        ws.cell(row=i, column=1).alignment = Alignment(wrap_text=True, vertical="center")
        val = sample_vals.get(key, default) if sample else default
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
    out = sys.argv[1] if len(sys.argv) > 1 else "return_reasons_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
