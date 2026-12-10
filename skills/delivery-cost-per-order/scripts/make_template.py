"""Build the input template for Delivery Cost per Order.

Usage:
    python make_template.py OUTPUT.xlsx            # blank template with example rows
    python make_template.py OUTPUT.xlsx --sample   # filled with illustrative sample data
"""
import datetime as dt
import math
import os
import random
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from schema import (PROFILE_QUESTIONS, SERVICE_MAP_DEFAULTS, SHIP_COLUMNS, TEMPLATE_ASSUMPTIONS, TIER_HELP,
                    TIERS)

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0"}

SHIP_MONEY = {"cost"}
SHIP_DEC = {"actual_wt", "billed_wt", "length", "width", "height"}
SHIP_DATE = {"ship_date", "delivery_date"}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional home-fragrance brand ("Juniper Lane Candle Co.")
# shipping DTC orders from a 3PL in Reno, NV and its own warehouse in Columbus, OH,
# over one quarter. All orders, rates and transit times are made up.
# ---------------------------------------------------------------------------
# region, ZIP3 prefixes, zone from Reno, zone from Columbus, share of orders, home node
REGIONS = [
    ("NorCal", ["940", "945", "950", "956", "958"], 2, 8, 0.08, "Reno 3PL"),
    ("SoCal", ["900", "902", "917", "921", "926"], 4, 8, 0.12, "Reno 3PL"),
    ("Pacific NW", ["970", "972", "980", "981", "992"], 4, 8, 0.06, "Reno 3PL"),
    ("Mountain", ["800", "802", "841", "850", "871"], 4, 7, 0.06, "Reno 3PL"),
    ("Texas", ["750", "752", "770", "782", "787"], 6, 6, 0.09, None),
    ("Midwest", ["430", "432", "441", "462", "481", "606"], 7, 3, 0.18, "Columbus warehouse"),
    ("Northeast", ["021", "100", "112", "191", "070"], 8, 5, 0.24, "Columbus warehouse"),
    ("Southeast", ["303", "282", "372", "322", "331"], 8, 5, 0.17, "Columbus warehouse"),
]
# sku, actual lb, box, box dims (L, W, H), share of single-item orders
PRODUCTS = [
    ("JL-CND-8", 0.85, "Mailer 9x6x4", (9, 6, 4), 0.26),
    ("JL-MELT-6", 0.55, "Mailer 9x6x4", (9, 6, 4), 0.12),
    ("JL-CND-16", 1.80, "BX-S 10x8x4", (10, 8, 4), 0.20),
    ("JL-DIFF", 1.60, "BX-S 10x8x4", (10, 8, 4), 0.12),
    ("JL-CND-3PK", 3.20, "BX-M 14x10x6", (14, 10, 6), 0.18),
    ("JL-GIFT-LG", 6.50, "BX-L 18x14x10", (18, 14, 10), 0.09),
    ("JL-BUNDLE-XL", 9.40, "BX-XL 24x18x12", (24, 18, 12), 0.03),
]
# illustrative rate model: base, per extra billed lb, per zone above 2, residential surcharge
RATES = {
    ("UPS", "UPS Ground"): (8.90, 0.62, 0.95, 4.60),
    ("FedEx", "FedEx Home Delivery"): (8.70, 0.60, 0.92, 4.60),
    ("USPS", "USPS Ground Advantage"): (5.10, 1.10, 0.38, 0.0),
    ("UPS", "UPS 2nd Day Air"): (17.80, 1.70, 2.20, 5.20),
    ("FedEx", "FedEx 2Day"): (17.20, 1.60, 2.10, 5.20),
    ("UPS", "UPS Next Day Air Saver"): (31.50, 2.80, 3.60, 5.20),
}
FUEL = 1.14


def _dim(l, w, h, carrier):
    vol = l * w * h
    if carrier == "USPS":
        return math.ceil(vol / 166) if vol > 1728 else 0
    return math.ceil(vol / 139)


def _bdays_add(d, n):
    while n > 0:
        d += dt.timedelta(days=1)
        if d.weekday() < 5:
            n -= 1
    return d


def _ground_days(zone, rnd):
    r = rnd.random()
    table = {2: [(1.0, 1)], 3: [(0.75, 2), (1.0, 1)], 4: [(0.65, 2), (0.95, 3), (1.0, 4)],
             5: [(0.25, 2), (0.85, 3), (1.0, 4)], 6: [(0.45, 3), (0.9, 4), (1.0, 5)],
             7: [(0.5, 4), (0.9, 5), (1.0, 6)], 8: [(0.15, 4), (0.85, 5), (1.0, 6)]}[zone]
    for cut, d in table:
        if r <= cut:
            days = d
            break
    if rnd.random() < 0.04:
        days += 1
    return days


def sample_rows(as_of):
    rnd = random.Random(42)
    rows = []
    start = as_of - dt.timedelta(days=97)
    end = as_of - dt.timedelta(days=7)
    ship_days = [start + dt.timedelta(days=i) for i in range((end - start).days + 1)
                 if (start + dt.timedelta(days=i)).weekday() < 5]
    n_orders = 1850
    weights_r = [r[4] for r in REGIONS]
    weights_p = [p[4] for p in PRODUCTS]
    for i in range(n_orders):
        oid = f"JL{100481 + i}"
        reg = rnd.choices(REGIONS, weights_r)[0]
        name, zips, z_rno, z_cmh, _, home = reg
        if home is None:
            home = rnd.choice(["Reno 3PL", "Columbus warehouse"])
        origin = home
        if rnd.random() < 0.12:  # stock split: shipped from the far node
            origin = "Columbus warehouse" if home == "Reno 3PL" else "Reno 3PL"
        zone = z_rno if origin == "Reno 3PL" else z_cmh
        zip5 = rnd.choice(zips) + f"{rnd.randint(1, 99):02d}"
        ship = rnd.choice(ship_days)
        channel = "Shopify" if rnd.random() < 0.88 else "Amazon MCF"
        n_pkg = 2 if rnd.random() < 0.07 else 1
        # service choice
        cust = None
        r = rnd.random()
        if r < 0.05:
            svc_key, cust = ("UPS", "UPS 2nd Day Air"), "Y"
        elif r < 0.065:
            svc_key, cust = ("UPS", "UPS Next Day Air Saver"), "Y"
        elif origin == "Columbus warehouse" and name in ("Northeast", "Southeast", "Midwest") and r < 0.24:
            svc_key = ("FedEx", "FedEx 2Day")  # warehouse habit: upgrade east-coast orders "to be safe"
        else:
            svc_key = None
        for k in range(n_pkg):
            prod = rnd.choices(PRODUCTS, weights_p)[0]
            sku, wt, box, (l, w, h), _ = prod
            actual = round(wt * rnd.uniform(0.94, 1.08), 2)
            if svc_key is None:
                if actual < 1.0:
                    key = ("USPS", "USPS Ground Advantage")
                else:
                    key = ("UPS", "UPS Ground") if rnd.random() < 0.72 else ("FedEx", "FedEx Home Delivery")
            else:
                key = svc_key
            carrier, service = key
            base, perlb, perzone, resi = RATES[key]
            billed = max(math.ceil(actual), _dim(l, w, h, carrier))
            cost = (base + perlb * (billed - 1) + perzone * (zone - 2)) * FUEL + resi
            cost = round(cost * rnd.uniform(0.97, 1.03), 2)
            if service in ("UPS Ground", "FedEx Home Delivery", "USPS Ground Advantage"):
                days = _ground_days(zone, rnd)
            elif "2" in service:
                days = 2 if rnd.random() < 0.93 else 3
            else:
                days = 1 if rnd.random() < 0.96 else 2
            deliv = _bdays_add(ship, days)
            if rnd.random() < 0.03 or deliv > as_of:
                deliv = None  # tracking gap
            rows.append({
                "order_id": oid, "ship_date": ship, "delivery_date": deliv, "origin": origin, "carrier": carrier,
                "service": service, "dest_zip": zip5, "zone": f"Zone {zone}" if carrier != "USPS" else zone,
                "channel": channel, "sku": sku, "box": box, "units": 3 if sku == "JL-CND-3PK" else 1,
                "actual_wt": actual, "billed_wt": billed, "length": l, "width": w, "height": h,
                "cost": cost, "cust_expedited": cust,
            })
    rows.sort(key=lambda x: (x["ship_date"], x["order_id"]))
    return rows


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
        ws.column_dimensions[get_column_letter(j)].width = {"service": 24, "origin": 20, "box": 18,
                                                            "cust_expedited": 16}.get(key, 13)
    ws.row_dimensions[1].height = 52

    def write_row(r, values, example=False):
        for j, (key, *_rest) in enumerate(columns, start=1):
            c = ws.cell(row=r, column=j, value=values.get(key))
            c.font = Font(name=FONT, size=10, color="808080" if example else "0000FF", italic=example)
            c.fill = GREY if example else YELLOW
            c.border = BOX
            if key in SHIP_MONEY:
                c.number_format = "$#,##0.00"
            elif key in SHIP_DEC:
                c.number_format = "0.0#"
            elif key in SHIP_DATE:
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
    dv = DataValidation(type="list", formula1='"Y"', allow_blank=True)
    ws.add_data_validation(dv)
    pcol = get_column_letter([c[0] for c in columns].index("cust_expedited") + 1)
    dv.add(f"{pcol}2:{pcol}{last}")
    return ws


def build(path, sample=False):
    as_of = dt.date.today()
    wb = Workbook()

    # ------------------------------------------------------------------ Read_Me
    ws = wb.active
    ws.title = "Read_Me"
    ws.sheet_view.showGridLines = False
    lines = [
        ("Delivery Cost per Order. Input template", "title"),
        ("What each order costs to deliver, and where you overpay: dim weight and premium services ground could have handled.", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 4 questions (or let Claude ask you). They set your delivery promise, how strict the premium-service check is, and your dim divisor.", None),
        ("2.  Shipments: one row per package for at least 4 weeks (a full quarter is better). Paste exports from each carrier or 3PL underneath each other.", None),
        ("3.  Service_Map: check that every service name in your export has a speed tier. Common names are filled in; add yours.", None),
        ("4.  Assumptions: check the dim divisors and the rules of thumb for the premium check. Change any value you know better.", None),
        ("5.  Give this file to Claude with the 'Delivery cost per order' skill. You get a workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (Order ID starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it.", None),
        ("", None),
        ("Where to find the data", "h"),
        ("UPS: UPS Billing Center > invoice detail download (CSV). Has ship date, service, zone, actual and billed weight, dimensions and net charges per tracking number. "
         "Delivery dates (optional): a tracking or Quantum View export.", None),
        ("FedEx: FedEx Billing Online > download invoice data (CSV). Has zone, actual and rated weight, dimensions and net charges. Delivery dates (optional): FedEx reporting shipment detail.", None),
        ("USPS, and labels bought through a shipping app: ShipStation, Shippo, Easyship, Pirate Ship or Stamps.com shipment / label history export "
         "(order number, ship date, service, weight, dimensions, label cost, ship-to ZIP; zone and delivery status in most).", None),
        ("Shopify Shipping: label charges are on your Shopify bill and can be matched to the orders export by order number. Zone and dimensions are often missing, so a carrier "
         "invoice or shipping-app export is better.", None),
        ("3PL (ShipBob, ShipMonk, Extensiv, Red Stag, Flexport and others): shipments or orders export with carrier, service, tracking, weight, dimensions, ship and delivered "
         "dates and the shipping charge. Use what the 3PL bills you, even if it includes a markup: that is your real cost.", None),
        ("Amazon MCF: the Multi-Channel Fulfillment order report has ship and delivery dates; the fee per order is in the Payments / transaction report.", None),
        ("Zone missing? UPS and FedEx publish zone charts by ship-from ZIP: look up each destination ZIP3.", None),
        ("", None),
        ("Good to know", "h"),
        ("Delivery dates are optional. They are used only to test whether ground meets your promise on each lane; without them the rule of thumb on the Assumptions tab decides.", None),
        ("Without dimensions or billed weight, dim-weight leaks can't be found.", None),
        ("Your data stays in your own Claude workspace. Nothing is sent anywhere else.", None),
    ]
    for i, (txt, kind) in enumerate(lines, start=1):
        c = ws.cell(row=i, column=1, value=txt)
        c.font = {"title": Font(name=FONT, bold=True, size=16, color="1F3A5F"),
                  "sub": Font(name=FONT, italic=True, size=11, color="595959"),
                  "h": Font(name=FONT, bold=True, size=12, color="1F3A5F")}.get(kind, Font(name=FONT, size=10))
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 150

    # ------------------------------------------------------------ Brand_Profile
    ws = wb.create_sheet("Brand_Profile")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "How you think about delivery: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set the promise premium services are judged against, how strict that check is, and the dim divisor."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["#", "Question", "Your answer", "Options", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    sample_answers = {"promise": "3 business days", "priority": "Usually (80% of ground packages on time)",
                      "cust_choice": "Yes, and the export marks those orders", "divisor": 139}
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
            ws.cell(row=r, column=4, value="A number, e.g. 139 or 166. Blank if unsure").font = Font(name=FONT, size=9, color="595959")
        if sample:
            ans.value = sample_answers[key]
        ws.cell(row=r, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 32
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 36
    ws.column_dimensions["D"].width = 60
    ws.column_dimensions["E"].width = 14

    # ------------------------------------------------------------- Shipments
    rows = sample_rows(as_of) if sample else []
    ex = [
        {"order_id": "EXAMPLE-1001", "ship_date": as_of - dt.timedelta(days=10), "delivery_date": as_of - dt.timedelta(days=7),
         "origin": "Reno 3PL", "carrier": "UPS", "service": "UPS Ground", "dest_zip": "94110", "zone": "Zone 2",
         "channel": "Shopify", "sku": "SKU-123", "box": "BX-M 14x10x6", "units": 1, "actual_wt": 3.2, "billed_wt": 7,
         "length": 14, "width": 10, "height": 6, "cost": 15.42, "cust_expedited": None},
        {"order_id": "EXAMPLE-1002", "ship_date": as_of - dt.timedelta(days=10), "delivery_date": as_of - dt.timedelta(days=8),
         "origin": "Reno 3PL", "carrier": "UPS", "service": "UPS 2nd Day Air", "dest_zip": "10001", "zone": "Zone 8",
         "channel": "Shopify", "sku": "SKU-456", "box": "BX-S 10x8x4", "units": 1, "actual_wt": 1.6, "billed_wt": 3,
         "length": 10, "width": 8, "height": 4, "cost": 41.10, "cust_expedited": "Y"},
    ]
    _data_sheet(wb, "Shipments", SHIP_COLUMNS, rows, ex, 500)

    # ------------------------------------------------------------- Service_Map
    ws = wb.create_sheet("Service_Map")
    ws["A1"] = "Service name (exactly as in your export)"
    ws["B1"] = "Speed tier"
    style_header(ws["A1"])
    style_header(ws["B1"])
    ws["D1"] = "Tiers"
    style_header(ws["D1"])
    ws["E1"] = "What goes in it"
    style_header(ws["E1"])
    dv = DataValidation(type="list", formula1='"' + ",".join(TIERS) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    for i, (name, tier) in enumerate(SERVICE_MAP_DEFAULTS, start=2):
        a = ws.cell(row=i, column=1, value=name)
        b = ws.cell(row=i, column=2, value=tier)
        for c in (a, b):
            c.font = Font(name=FONT, size=10, color="0000FF")
            c.fill, c.border = YELLOW, BOX
        dv.add(b)
    for r in range(2 + len(SERVICE_MAP_DEFAULTS), 2 + len(SERVICE_MAP_DEFAULTS) + 30):
        for col in (1, 2):
            c = ws.cell(row=r, column=col)
            c.fill, c.border = YELLOW, BOX
            c.font = Font(name=FONT, size=10, color="0000FF")
        dv.add(ws.cell(row=r, column=2))
    for i, t in enumerate(TIERS, start=2):
        ws.cell(row=i, column=4, value=t).font = Font(name=FONT, size=10, bold=True)
        ws.cell(row=i, column=5, value=TIER_HELP[t]).font = Font(name=FONT, size=9, color="595959")
    ws.cell(row=len(TIERS) + 3, column=4,
            value="Services not listed are classified by keyword (e.g. '2nd Day' = 2-Day). Anything unrecognised is 'Other' and flagged.").font = \
        Font(name=FONT, size=9, italic=True, color="595959")
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 3
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 90

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Dim divisors and rules of thumb"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "Defaults are starting points. Change any value you know better (yellow cells)."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Why / where it comes from", "Key"], start=1):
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
        ws.row_dimensions[i].height = 40
    ws.column_dimensions["A"].width = 62
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 90
    ws.column_dimensions["D"].width = 18

    wb.save(path)
    return path


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "delivery_cost_per_order_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
