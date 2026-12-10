---
name: amazon-1p-vs-fba-screen
description: Screens an Amazon seller's ASINs to show which might do better sold wholesale to Amazon (1P / Vendor Central) and which should stay on FBA (3P), using 90 days of data from an Excel template. Use when someone asks "should we go 1P or stay FBA", "which ASINs should move to Vendor Central", "is Amazon's vendor offer worth it", or shares the 1P vs FBA input template.
---

# Amazon 1P vs FBA: ASIN Screen

Gives an Amazon seller a per-ASIN, numbers-first view of whether 1P (selling to Amazon at a cost price) beats FBA (selling to customers and paying Amazon's fees). Each ASIN is rated **1P candidate**, **Borderline**, **Stay FBA** or **Insufficient data**, with a plain-English reason, plus the negotiating line: the most front margin Amazon could take before FBA wins again.

This is a directional screen, not a recommendation to sign. Say so whenever you present results.

## Files in this skill

- `assets/1p_vs_fba_input_template.xlsx`: blank input template (Read_Me, Seller_Profile, ASIN_Data, Assumptions)
- `assets/sample_input_illustrative.xlsx`: filled with made-up data. Use it for a demo run if the user wants to see the output first.
- `scripts/analyze.py`: runs the screen, writes the results workbook and memo, and prints a JSON summary
- `scripts/schema.py`: columns, default assumptions, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, verdict rules, glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/1p_vs_fba_input_template.xlsx` (copy it to the outputs folder) and point them to the Read_Me tab, which lists where each column comes from in Seller Central. Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own export in another layout, map its columns onto the template's ASIN_Data columns yourself, show them the mapping, and confirm before running.

### 2. Understand how the seller thinks (always do this before running)
Read the Seller_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available (up to 4 questions per call), otherwise ask in plain text. Briefly explain why: the answers decide how cautious the screen is. The questions and options are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. What matters most from Amazon over the next 12 months? (profit per unit / volume growth / cash flow / less operational work)
2. How important is controlling your retail price on Amazon? (critical / important / flexible)
3. Do other channels need their prices protected? (yes / somewhat / no)
4. Can you fund 60-90 day payment terms on larger POs? (comfortably / with strain / no)
5. Is the team ready for vendor operations: EDI, ASNs, routing, chargebacks? (ready / partly / not yet)
6. Has Amazon offered a Vendor invite or cost prices? (with cost prices / no terms yet / no)
7. How much better must 1P be before giving up control? (0-2 / 3-5 / 6+ margin points)
8. How comfortable are you with Amazon deciding order quantities? (comfortable / somewhat / uncomfortable)
9. What does money cost you per year (%)?
10. What volume lift do you expect from "Ships from and sold by Amazon"? (none / ~5% / ~15%)

Also ask for the brand name to put on the outputs. If the answer to Q6 is "Yes, with cost prices", ask them to enter those in the `1P cost price offered by Amazon` column. Real offers beat estimates.

Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"goal": "Profit per unit", "price_control": "Important", "cost_of_capital": 0.1, ...}`. Use the exact option text.

### 3. Sanity-check the data before running
Load ASIN_Data with pandas and check for, then tell the user about, any of these:
- Missing required columns (marked *). Those ASINs will come back "Insufficient data".
- Advertising, storage or AWD columns entirely blank. That makes FBA look better than it is.
- Average selling price (sales / units) that looks implausible, or an FBA fee above the price.
- Landed cost above the selling price.

Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
`openpyxl` and `python-docx` are required (`pip install` if an import fails). If LibreOffice is available, optionally run a recalc so cached values are stored. The workbook is set to recalculate on open in Excel either way.

Outputs in OUT_DIR:
- `1P_vs_FBA_results.xlsx`: Summary, ASIN_Results (inputs + live formulas), Assumptions (editable; everything updates), Seller_Profile, Notes
- `1P_vs_FBA_memo.docx`: 2-3 page memo: bottom line, results by group, ASINs worth a closer look, how their answers shaped it, assumptions, caveats, reversibility, open questions

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: counts per verdict, share of sales, and the sales-weighted "max Amazon margin" for the candidates.
- A short table of 1P candidates and Borderline ASINs: FBA margin, estimated 1P margin, gap, max Amazon margin, reason.
- The 3-4 caveats that matter most for *this* result, not all of them. For example, if no cost prices were offered, say the 1P side is an estimate. If several ASINs lose money on FBA too, say fixing FBA economics comes first.
- A one-line reminder that moving to 1P is only partly reversible.
- The open questions from the memo's last section, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with different assumptions (e.g. front margin 30% vs 40%), and explain they can also change the blue cells on the Assumptions tab themselves.

## Style
- Plain language. Explain jargon the first time: front margin, co-op, CRaP ("Can't Realize a Profit": items Amazon loses money selling), chargebacks.
- Never call a result a recommendation to sign. Use "screens as", "looks like a candidate", "worth a closer look".
- Don't invent Amazon terms. If the user asks what Amazon will offer, say it is negotiated and the template defaults are typical starting points only.
- Keep their data in their workspace. Don't send it anywhere.
