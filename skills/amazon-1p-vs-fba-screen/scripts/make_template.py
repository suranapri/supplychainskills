"""Build the input template for the Amazon 1P vs FBA ASIN screen.

Usage:
    python make_template.py OUTPUT.xlsx            # blank template with one example row
    python make_template.py OUTPUT.xlsx --sample   # filled with illustrative sample data
"""
import sys
import os

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from schema import ASIN_COLUMNS, PROFILE_QUESTIONS, TEMPLATE_ASSUMPTIONS

FONT = "Arial"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
GREY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT = {"pct": "0.0%", "money": "$#,##0.00", "num": "#,##0", "x": "0.00\"x\""}

MONEY_KEYS = {"cogs", "fba_fee", "storage_90", "placement_90", "awd_90", "freight_90", "ads_90",
              "returns_90", "other_90", "other_channel_price", "offered_cost", "sales"}

# Illustrative sample data: compostable tableware style catalog. Fictional ASINs and figures.
SAMPLE_ROWS = [
    # asin, sku, name, pack, L, W, H, lb, units, prior, sales, cogs, ref, fba, stor, place, awd, frt, ads, ret, oth, other_ch, offered
    ("B0SAMPLE01", "PL10-125", "10in plates, 125 ct", 125, 13, 11, 10, 9.0, 2400, 2250, 71976, 8.50, None, 7.80, 2400, 1440, 1200, 1920, 7200, 720, 720, 31.99, None),
    ("B0SAMPLE02", "PL10-500", "10in plates, 500 ct (case)", 500, 22, 13, 12, 33.0, 900, 820, 71991, 30.00, None, 24.50, 2700, 1350, 900, 2250, 5400, 450, 360, 74.99, None),
    ("B0SAMPLE03", "BW12-50", "12oz bowls, 50 ct", 50, 14, 7, 7, 2.2, 3100, 2900, 40269, 3.20, None, 6.20, 1550, 1240, 930, 930, 6200, 465, 620, 12.99, None),
    ("B0SAMPLE04", "BW32-150", "32oz bowls, 150 ct", 150, 20, 12, 12, 12.0, 1500, 1350, 52485, 11.00, None, 12.90, 3750, 1500, 1350, 1800, 6750, 375, 450, 32.99, None),
    ("B0SAMPLE05", "CS3-300", "3-comp clamshells, 300 ct", 300, 24, 16, 14, 26.0, 650, 700, 51994, 26.00, None, 21.80, 3250, 1300, 975, 1950, 4550, 520, 325, 64.99, None),
    ("B0SAMPLE06", "CT-1000", "Cutlery kit, 1000 ct", 1000, 16, 12, 10, 18.0, 1200, 1100, 47988, 13.50, None, 10.40, 1440, 960, 720, 1200, 4200, 240, 360, 34.99, None),
    ("B0SAMPLE07", "PL7-200", "7in plates, 200 ct", 200, 9, 9, 12, 7.5, 2600, 2300, 54574, 6.10, None, 7.10, 1820, 1300, 1040, 1560, 5200, 520, 520, 18.99, None),
    ("B0SAMPLE08", "TR-100", "Food trays, 100 ct", 100, 16, 11, 9, 4.0, 420, 460, 8396, 4.80, None, 7.40, 630, 420, 294, 378, 1260, 126, 84, None, None),
    ("B0SAMPLE09", "CP16-500", "16oz cups + lids, 500 ct", 500, 20, 16, 16, 19.0, 800, 760, 55992, 24.00, None, 18.60, 3200, 1280, 960, 1600, 3600, 320, 400, 69.99, None),
    ("B0SAMPLE10", "PL9-50", "9in plates, 50 ct", 50, 10, 10, 6, 3.1, 4200, 4000, 46158, 2.90, None, 5.40, 1680, 1260, 1050, 1260, 6300, 420, 630, 11.49, None),
    ("B0SAMPLE11", "BW8-1000", "8oz bowls, 1000 ct (case)", 1000, 22, 15, 15, 22.0, 380, 300, 33436, 32.00, None, 23.90, 2280, 760, 570, 1140, 2660, 190, 190, 87.99, 52.00),
    ("B0SAMPLE12", "PT-MIX", "Party pack (plates+bowls+cutlery)", 240, 18, 12, 10, 10.5, 1800, 1500, 53982, 10.20, None, 9.60, 2340, 1260, 1080, 1620, 7920, 540, 900, 29.99, None),
]


def style_header(cell):
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX


def build(path, sample=False):
    wb = Workbook()

    # ------------------------------------------------------------------ Read_Me
    ws = wb.active
    ws.title = "Read_Me"
    ws.sheet_view.showGridLines = False
    lines = [
        ("Amazon 1P vs FBA: ASIN Screen. Input template", "title"),
        ("Which of your ASINs might do better sold to Amazon wholesale (1P / Vendor Central), and which should stay on FBA?", "sub"),
        ("", None),
        ("How to use this file", "h"),
        ("1.  Seller_Profile: answer the 10 questions (or let Claude ask you). They set how cautious the screen is.", None),
        ("2.  ASIN_Data: one row per child ASIN, using the LAST 90 DAYS. Overwrite or delete the grey EXAMPLE row.", None),
        ("3.  Assumptions: review the expected 1P terms. Defaults are typical; change any you know better.", None),
        ("4.  Give this file to Claude with the '1P vs FBA screen' skill. You get a scored workbook and a short memo.", None),
        ("", None),
        ("Legend", "h"),
        ("Yellow cells = you fill in.   Grey row = example, will be ignored.   Columns marked * are required.", None),
        ("", None),
        ("Where to find the data in Seller Central", "h"),
        ("Units & sales: Reports > Business Reports > Detail Page Sales and Traffic by Child Item (set the date range to 90 days).", None),
        ("Dimensions & FBA fee: Reports > Fulfillment > Fee Preview report.", None),
        ("Storage: Reports > Fulfillment > Monthly Storage Fees + Long-term/Aged Inventory Fees (sum the 3 months).", None),
        ("Inbound placement, AWD, other fees: Reports > Payments > Transaction View or Date Range report, filtered to the ASIN/SKU.", None),
        ("Advertising: Campaign Manager > Advertised Product report, 90 days, grouped by ASIN.", None),
        ("Returns: Reports > Fulfillment > Customer Returns, plus refund lines from the Payments report.", None),
        ("Landed cost: your own ERP or spreadsheet. Include product, inbound freight and duty to your US warehouse.", None),
        ("", None),
        ("Good to know", "h"),
        ("Blank optional cells count as zero. If a fee is genuinely not split by ASIN, allocate it by units or by cubic feet and note it.", None),
        ("The more accurate the fee and advertising columns, the more you can trust the result. These drive most verdicts.", None),
        ("Your data stays in your own Claude workspace. Nothing is sent anywhere else.", None),
    ]
    for i, (txt, kind) in enumerate(lines, start=1):
        c = ws.cell(row=i, column=1, value=txt)
        if kind == "title":
            c.font = Font(name=FONT, bold=True, size=16, color="1F3A5F")
        elif kind == "sub":
            c.font = Font(name=FONT, italic=True, size=11, color="595959")
        elif kind == "h":
            c.font = Font(name=FONT, bold=True, size=12, color="1F3A5F")
        else:
            c.font = Font(name=FONT, size=10)
    ws.column_dimensions["A"].width = 130

    # ------------------------------------------------------------ Seller_Profile
    ws = wb.create_sheet("Seller_Profile")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "How you think about Amazon: answer in the yellow column"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "These answers set how much better 1P must be, how cash and operations are costed, and which risks are deal-breakers."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["#", "Question", "Your answer", "Options", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    for i, (key, q, opts, default) in enumerate(PROFILE_QUESTIONS, start=1):
        r = 4 + i
        ws.cell(row=r, column=1, value=i).font = Font(name=FONT, size=10)
        ws.cell(row=r, column=2, value=q).font = Font(name=FONT, size=10)
        ans = ws.cell(row=r, column=3)
        ans.fill = YELLOW
        ans.font = Font(name=FONT, size=10, color="0000FF")
        ans.border = BOX
        if opts:
            ws.cell(row=r, column=4, value=" / ".join(opts)).font = Font(name=FONT, size=9, color="595959")
            dv = DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(ans)
        else:
            ws.cell(row=r, column=4, value="Enter a % e.g. 10%").font = Font(name=FONT, size=9, color="595959")
            ans.number_format = "0.0%"
        if sample:
            ans.value = {"goal": "Profit per unit", "price_control": "Important", "channel_protect": "Somewhat",
                         "cash_terms": "Comfortably", "ops_ready": "Partly", "invite": "Yes, no terms yet",
                         "hurdle_choice": "3-5 points", "po_comfort": "Somewhat", "cost_of_capital": 0.10,
                         "uplift": "Small (~5%)"}[key]
        k = ws.cell(row=r, column=5, value=key)
        k.font = Font(name=FONT, size=8, color="A6A6A6")
        for col in (1, 2, 4):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 30
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 48
    ws.column_dimensions["E"].width = 14

    # ---------------------------------------------------------------- ASIN_Data
    ws = wb.create_sheet("ASIN_Data")
    ws.freeze_panes = "D2"
    for j, (key, header, req, helptext) in enumerate(ASIN_COLUMNS, start=1):
        c = ws.cell(row=1, column=j, value=header + (" *" if req else ""))
        style_header(c)
        c.comment = Comment(helptext, "Template")
        ws.column_dimensions[get_column_letter(j)].width = 16 if key not in ("name", "notes") else 30
    ws.row_dimensions[1].height = 48

    def write_row(r, values, example=False):
        for j, (key, *_rest) in enumerate(ASIN_COLUMNS, start=1):
            v = values.get(key)
            c = ws.cell(row=r, column=j, value=v)
            c.font = Font(name=FONT, size=10, color="0000FF" if not example else "808080", italic=example)
            c.fill = GREY if example else YELLOW
            c.border = BOX
            if key in MONEY_KEYS:
                c.number_format = "$#,##0.00"
            elif key == "referral_pct":
                c.number_format = "0.0%"
            elif key in ("units", "units_prior", "pack"):
                c.number_format = "#,##0"

    keys = [c[0] for c in ASIN_COLUMNS]
    if sample:
        for i, row in enumerate(SAMPLE_ROWS, start=2):
            vals = dict(zip(keys[:-1], row))
            vals["notes"] = "Illustrative sample data"
            write_row(i, vals)
        last = 1 + len(SAMPLE_ROWS)
    else:
        example = dict(zip(keys[:-1], SAMPLE_ROWS[0]))
        example["asin"] = "EXAMPLE"
        example["notes"] = "Example row: overwrite or delete. Rows with ASIN 'EXAMPLE' are ignored."
        write_row(2, example, example=True)
        for r in range(3, 202):
            write_row(r, {})
        last = 201
    ws.auto_filter.ref = f"A1:{get_column_letter(len(ASIN_COLUMNS))}{last}"

    # -------------------------------------------------------------- Assumptions
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Expected 1P terms and screen thresholds"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3A5F")
    ws["A2"] = "Defaults are typical starting points, not Amazon's offer. Change any value you know better (yellow cells)."
    ws["A2"].font = Font(name=FONT, italic=True, size=10, color="595959")
    for j, h in enumerate(["Assumption", "Value", "Why / typical range", "Key"], start=1):
        style_header(ws.cell(row=4, column=j, value=h))
    for i, (key, label, default, fmt, why) in enumerate(TEMPLATE_ASSUMPTIONS, start=5):
        ws.cell(row=i, column=1, value=label).font = Font(name=FONT, size=10)
        v = ws.cell(row=i, column=2, value=default)
        v.font = Font(name=FONT, size=10, color="0000FF")
        v.fill = YELLOW
        v.border = BOX
        v.number_format = FMT[fmt]
        w = ws.cell(row=i, column=3, value=why)
        w.font = Font(name=FONT, size=9, color="595959")
        w.alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(row=i, column=4, value=key).font = Font(name=FONT, size=8, color="A6A6A6")
        ws.row_dimensions[i].height = 28
    ws.column_dimensions["A"].width = 60
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 80
    ws.column_dimensions["D"].width = 18

    wb.save(path)
    return path


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "1p_vs_fba_input_template.xlsx"
    build(out, sample="--sample" in sys.argv)
    print(out)
