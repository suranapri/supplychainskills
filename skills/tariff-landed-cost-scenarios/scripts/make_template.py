"""Build the input template for the Tariff & Landed Cost Scenarios skill.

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

from schema import (CHANNEL_COLUMNS, PCT_FIELDS, PROFILE_QUESTIONS, SCENARIO_COLUMNS, SKU_COLUMNS,
                    TEMPLATE_ASSUMPTIONS)

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0", "num": "#,##0"}
MONEY_KEYS = {"fob_cost", "freight_per_unit", "fees_per_unit", "warehouse_per_unit", "price",
              "fulfill_per_unit", "other_per_unit", "freight_change"}
INT_KEYS = {"units_12m"}

# ---------------------------------------------------------------------------
# Illustrative sample: a fictional camping and outdoor-kitchen brand selling on
# its own Shopify store, Amazon (FBA) and wholesale to outdoor retailers.
# All SKUs, costs and DUTY RATES ARE MADE UP for the demo. They are not current
# tariff rates for any product or country.
# ---------------------------------------------------------------------------
# sku, name, category, origin, fob, freight/unit, general duty, additional tariffs,
# warehouse/unit, retail price, units (Shopify, Amazon, Wholesale), fulfil/unit (Shopify, Amazon)
SAMPLE_SKUS = [
    ("LK-STOVE", "Two-burner camp stove", "Camp kitchen", "China", 28.00, 3.20, 0.02, 0.30, 1.40, 119.99, (2500, 4000, 1500), (14.0, 13.5)),
    ("LK-PERC", "Enamel percolator", "Camp kitchen", "China", 9.50, 1.10, 0.034, 0.30, 0.70, 39.99, (3000, 6000, 2500), (7.0, 6.8)),
    ("LK-MUG4", "Enamel mugs, 4-pack", "Camp kitchen", "China", 6.20, 0.90, 0.03, 0.30, 0.60, 29.99, (4000, 9000, 3000), (6.5, 6.0)),
    ("LK-COOL", "45qt hard cooler", "Coolers", "China", 62.00, 11.00, 0.034, 0.30, 3.20, 229.00, (600, 900, 300), (28.0, 31.0)),
    ("LK-SKLT", "Cast iron camp skillet", "Camp kitchen", "China", 9.80, 2.20, 0.0, 0.30, 0.90, 44.99, (2000, 4000, 1800), (8.5, 9.0)),
    ("LK-GRID", "Cast iron griddle", "Camp kitchen", "China", 14.00, 3.10, 0.0, 0.30, 1.10, 64.99, (900, 2000, 700), (11.0, 12.2)),
    ("LK-LANT", "Rechargeable lantern", "Lighting", "China", 8.80, 0.80, 0.0, 0.30, 0.50, 34.99, (3500, 11000, 2500), (6.5, 5.9)),
    ("LK-KNIF", "Folding camp knife", "Tools", "China", 7.40, 0.50, 0.05, 0.30, 0.40, 39.99, (1800, 4500, 1000), (6.0, 5.5)),
    ("LK-CHR", "Folding camp chair", "Furniture", "Vietnam", 14.50, 2.60, 0.0, 0.15, 1.30, 59.99, (2500, 5000, 2000), (11.0, 10.2)),
    ("LK-TBL", "Roll-top camp table", "Furniture", "Vietnam", 24.00, 4.20, 0.0, 0.15, 1.80, 89.99, (900, 1600, 500), (16.0, 15.5)),
    ("LK-HAMK", "Hammock with straps", "Sleep", "Vietnam", 11.00, 1.20, 0.066, 0.15, 0.60, 49.99, (2000, 7000, 1200), (7.5, 6.9)),
    ("LK-BLKT", "Wool camp blanket", "Sleep", "India", 18.00, 1.80, 0.066, 0.15, 0.90, 79.99, (1500, 2500, 800), (9.0, 8.6)),
    ("LK-TOWL", "Quick-dry towel", "Sleep", "India", 5.50, 0.60, 0.09, 0.15, 0.40, 24.99, (2500, 8000, 2000), (6.0, 5.4)),
    ("LK-BOTL", "Steel water bottle", "Hydration", "Mexico", 6.90, 0.70, 0.0, 0.0, 0.50, 29.99, (3500, 9000, 3000), (6.0, 5.4)),
    ("LK-LANY", "Paracord lanyard", "Tools", "USA", 2.10, 0.20, 0.0, 0.0, 0.20, 9.99, (2500, 6000, 1500), (4.5, 3.8)),
]
# price factor vs retail, fee %, other variable cost (ads + returns) as % of price
CHANNEL_ECON = {
    "Shopify": (0.92, 0.03, 0.15),
    "Amazon": (0.97, 0.15, 0.12),
    "Wholesale": (0.50, 0.05, 0.02),
}
SAMPLE_SCENARIOS = [
    {"scenario": "China +20 pts", "origin": "China", "extra_change": 0.20},
    {"scenario": "Vietnam and India +10 pts", "origin": "Vietnam", "extra_change": 0.10},
    {"scenario": "Vietnam and India +10 pts", "origin": "India", "extra_change": 0.10},
    {"scenario": "Move cast iron to Vietnam", "origin": "China", "skus": "LK-SKLT, LK-GRID", "extra_set": 0.15,
     "new_origin": "Vietnam", "fob_change": 0.10, "freight_change": 0.25},
    {"scenario": "Additional tariffs removed", "origin": "All", "extra_set": 0.0},
]
SAMPLE_ANSWERS = {"pass_through": "About half", "cover_months": 3, "margin_floor": 0.10,
                  "rate_source": "Broker entry summaries (CBP Form 7501)"}


def sample_rows():
    """Return (sku_rows, channel_rows, scenario_rows) of dicts for the illustrative sample."""
    skus, chans = [], []
    for (sku, name, cat, origin, fob, frt, base, extra, wh, retail, units, ful) in SAMPLE_SKUS:
        skus.append({"sku": sku, "name": name, "category": cat, "origin": origin, "hts": None,
                     "fob_cost": fob, "freight_per_unit": frt, "base_duty": base, "extra_duty": extra or None,
                     "fees_per_unit": round(fob * 0.012 + 0.05, 2), "warehouse_per_unit": wh,
                     "notes": "Illustrative rates, not real tariff rates" if sku == "LK-STOVE" else None})
        for ch, u in zip(("Shopify", "Amazon", "Wholesale"), units):
            pf, fee, other = CHANNEL_ECON[ch]
            price = round(retail * pf, 2)
            f = {"Shopify": ful[0], "Amazon": ful[1], "Wholesale": round(0.6 + frt * 0.4, 2)}[ch]
            chans.append({"sku": sku, "channel": ch, "price": price, "units_12m": u, "fee_pct": fee,
                          "fulfill_per_unit": f, "other_per_unit": round(price * other, 2)})
    return skus, chans, [dict(s) for s in SAMPLE_SCENARIOS]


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
        ws.column_dimensions[get_column_letter(j)].width = 30 if key in ("name", "notes", "skus", "scenario") else 15
    ws.row_dimensions[1].height = 52

    def write_row(r, values, example=False):
        for j, (key, *_rest) in enumerate(columns, start=1):
            c = ws.cell(row=r, column=j, value=values.get(key))
            c.font = Font(name=FONT, size=10, color="808080" if example else "0000FF", italic=example)
            c.fill = GREY if example else YELLOW
            c.border = BOX
            if key in MONEY_KEYS:
                c.number_format = "$#,##0.00"
            elif key in INT_KEYS:
                c.number_format = "#,##0"
            elif key in PCT_FIELDS:
                c.number_format = "0.0%"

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
        ("Tariff & Landed Cost Scenarios. Input template", "title"),
        ("What each tariff scenario does to landed cost and margin, per SKU and per channel.", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Brand_Profile: answer the 4 questions (or let Claude ask you).", None),
        ("2.  SKU_Costs: one row per SKU. Factory cost, freight, duty rates and fees to get one unit to your warehouse.", None),
        ("3.  Channel_Prices: one row per SKU per channel. Net price, units, channel fees and fulfillment per unit.", None),
        ("4.  Scenarios: describe the tariff cases you want to test. Several rows with the same name are applied together.", None),
        ("5.  Give this file to Claude with the 'Tariff & Landed Cost Scenarios' skill. You get a live workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey rows = examples, ignored (SKU or scenario name starts with EXAMPLE).   Columns marked * are required.", None),
        ("Hover over any column header for what goes in it. Enter percentages as percentages (25%), not 25.", None),
        ("", None),
        ("Where to find the data", "h"),
        ("Factory / FOB cost: supplier invoices or POs; in NetSuite or another ERP, the item's purchase price or last PO cost.", None),
        ("Inbound freight: freight forwarder invoices (ocean or air, insurance, drayage) divided by units on the shipment; or your ERP landed cost report.", None),
        ("Country of origin, HTS code, duty rates and fees: your customs broker's entry summaries (CBP Form 7501) and broker invoices.", None),
        ("   Enter the general duty rate and the additional tariffs separately. If an entry shows several additional tariffs, add them together.", None),
        ("Receiving & storage: 3PL or warehouse invoices, divided by units received or sold.", None),
        ("Shopify: Analytics > Reports > Sales by product variant SKU for units and net sales; payment fees from Finances > Payouts.", None),
        ("Amazon: Business Reports > Detail Page Sales and Traffic by Child Item; referral and FBA fees from the Fee Preview report.", None),
        ("Wholesale: your ERP or invoicing system (NetSuite, QuickBooks, Faire, Cin7). Rep commission goes in Channel fees.", None),
        ("", None),
        ("Good to know", "h"),
        ("This skill does not look up or confirm tariff rates or HTS codes. Use the rates on your own entries, and confirm any change with a licensed customs broker.", None),
        ("Duty is charged on the factory / FOB cost here. If your broker declares a different customs value, use that value in the FOB column.", None),
        ("Blank optional cells count as zero. A blank fulfillment or fee column makes margins look better than they are.", None),
        ("Your data stays in your own Claude workspace. Nothing is sent anywhere else. This is not legal or customs advice.", None),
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
    ws["A1"] = "How you run your business: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set how much of a cost rise you can pass on, when a new rate actually hits, and what margin is too thin."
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
        elif key == "margin_floor":
            ws.cell(row=r, column=4, value="Enter a % e.g. 10%").font = Font(name=FONT, size=9, color="595959")
            ans.number_format = "0.0%"
        else:
            ws.cell(row=r, column=4, value="Enter a number of months e.g. 3").font = Font(name=FONT, size=9, color="595959")
        if sample:
            ans.value = SAMPLE_ANSWERS[key]
        ws.cell(row=r, column=5, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 44
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 60
    ws.column_dimensions["E"].width = 14

    # ------------------------------------------------------------- data sheets
    k_rows, c_rows, s_rows = sample_rows() if sample else ([], [], [])
    ex_sku = [{"sku": "EXAMPLE-01", "name": "Two-burner camp stove", "category": "Camp kitchen", "origin": "China",
               "hts": "from your broker", "fob_cost": 28.00, "freight_per_unit": 3.20, "base_duty": 0.02,
               "extra_duty": 0.30, "fees_per_unit": 0.39, "warehouse_per_unit": 1.40,
               "notes": "Example rows are ignored: overwrite or delete"}]
    ex_ch = [{"sku": "EXAMPLE-01", "channel": "Shopify", "price": 110.39, "units_12m": 2500, "fee_pct": 0.03,
              "fulfill_per_unit": 14.00, "other_per_unit": 16.56},
             {"sku": "EXAMPLE-01", "channel": "Amazon", "price": 116.39, "units_12m": 4000, "fee_pct": 0.15,
              "fulfill_per_unit": 13.50, "other_per_unit": 13.97}]
    ex_sc = [{"scenario": "EXAMPLE China +20 pts", "origin": "China", "extra_change": 0.20},
             {"scenario": "EXAMPLE Move skillets to Vietnam", "origin": "China", "skus": "SKU-1, SKU-2",
              "extra_set": 0.15, "new_origin": "Vietnam", "fob_change": 0.10, "freight_change": 0.25}]
    _data_sheet(wb, "SKU_Costs", SKU_COLUMNS, k_rows, ex_sku, 200)
    _data_sheet(wb, "Channel_Prices", CHANNEL_COLUMNS, c_rows, ex_ch, 400)
    _data_sheet(wb, "Scenarios", SCENARIO_COLUMNS, s_rows, ex_sc, 30)

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Assumptions"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "Defaults are starting points. Change any value you know better (yellow cells)."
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
    out = sys.argv[1] if len(sys.argv) > 1 else "tariff_landed_cost_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
