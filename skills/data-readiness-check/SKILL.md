---
name: data-readiness-check
description: Checks whether a multi-channel e-commerce brand's product data is good enough to make supply chain decisions. Scores readiness per decision (SKU profit, Amazon fees, delivery cost, tariffs, reorders, SKU identity), weighted by revenue, from an item master export plus 12 months of sales by channel, and returns a ranked fix list. Use when someone asks "is our data good enough", "data readiness", "what's missing from our item master", "clean up product data", "are we ready for AI / analytics", "missing dims or weights", "duplicate SKUs", or shares the Data Readiness input template.
---

# Data Readiness Check

Answers one question for a brand (typically under $100M, selling on its own site, marketplaces and wholesale): **is our product data good enough to make these decisions, and what's missing?**

It checks every SKU's cost, price, weight, dimensions, lead time, country of origin, HTS code, case pack and MOQ for values that are **Missing** (blank or zero) or need a **Check** (present but implausible: cost above price, cm entered as inches, a 4-digit HTS code, "TBD"). It also finds SKUs that sell but have no item record, duplicate records, shared barcodes and near-duplicate SKU spellings. Then it scores each decision by the share of revenue whose SKUs carry every value that decision needs, and ranks the fixes by revenue affected x decisions blocked.

The point it makes: data gaps are rarely spread evenly. A handful of fixes on bestsellers usually unblocks most of the revenue, and the readiness score per decision shows which analysis can run today and which would rest on guesses.

This is a completeness and plausibility check, not proof the values are right. Say so whenever you present results.

## Files in this skill

- `assets/data_readiness_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, Item_Master, Sales, Assumptions)
- `assets/sample_input_illustrative.xlsx`: "Fern & Fetch", a fictional pet accessories brand with 29 item records across Shopify, Amazon and wholesale, with gaps planted on purpose. Use it for a demo run.
- `scripts/analyze.py`: runs the check, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the file checks alone.
- `scripts/schema.py`: columns, decision areas, default limits, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: every status rule, the readiness formula, the fix ranking, glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/data_readiness_input_template.xlsx` and point them to the Read_Me tab, which lists where each column comes from (Shopify product export, Amazon All Listings and Fee Preview reports, ERP item record such as NetSuite, 3PL item file). Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead (a Shopify product CSV, a NetSuite item search, a 3PL item file, channel sales reports), map the columns onto Item_Master (one row per SKU) and Sales (one row per SKU per channel) yourself. Show them the mapping and confirm before running. **Leave blanks blank**: blanks are what the check measures. Don't fill gaps from another file unless the user asks.
- Shopify exports weight in grams ("Variant Grams"). Convert to lb or kg and say so.
- If the brand keeps product data in several systems, ask which one the business actually runs on and use that. Mention that comparing the copies is a separate exercise.

### 2. Understand the brand's setup (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set the units the file uses, how clean is clean enough, and which fixes go first. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. Which decision matters most in the next 6 months? (SKU profit and cash / Amazon fees / Delivery cost / Tariffs and landed cost / Reorders and stockouts)
2. Where does product data officially live? (ERP / Shopify / Inventory app or 3PL portal / A spreadsheet / Several places, none is the master)
3. Do you import any products into the US? (Yes, most / Some / No, everything is made in the US)
4. How clean before a decision is 'Ready'? (Strict 98% / Standard 95% / Lenient 90% of revenue)
5. Lead time in days or weeks?
6. Weights and dims in lb and inches, or kg and cm?

Also ask for the brand name for the outputs. Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"urgent": "Amazon fees", "system": "Shopify", "imports": "Yes, most of them", "strictness": "Standard (95% of revenue)", "lead_unit": "Days", "dim_unit": "lb and inches"}`. Use the exact option text.

### 3. Check the file before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning it prints (required columns missing, whole columns absent, numbers stored as text, weights that look like grams or ounces, duplicate SKU + channel sales rows, units with no revenue). These are problems with the file, not the data-quality findings, so fix or confirm them first. Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
Add `--as-of YYYY-MM-DD` if the exports are not from today. `openpyxl` and `python-docx` are required (`pip install` if an import fails). The workbook recalculates on open in Excel; recalculate with LibreOffice if you need cached values.

Outputs in OUT_DIR:
- `Data_readiness_results.xlsx`: Summary (readiness per decision, live), Fix_List (issues ranked, live counts), SKU_Fixes (every gap SKU by SKU, in fix order), SKU_Check (inputs + status per field as live formulas), Sales_Input, Assumptions (editable; everything updates), Brand_Profile, Notes
- `Data_readiness_memo.docx`: about 3 pages: bottom line, readiness by decision, fix-first list, SKUs that don't line up, values that look wrong, how their answers shaped it, how numbers are built, caveats, what this skill does not include

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: readiness for their most urgent decision, which decisions are Ready / Usable with caveats / Not ready, and the share of revenue with clean data for every decision.
- **Fix first**: the top 3-5 issues from Fix_List with SKUs, revenue and what each unblocks. Make it concrete ("measure 2 SKUs, FF-HRN-M and FF-JKT-M, and the Amazon fee check covers 90% of Amazon revenue").
- SKUs that sell but aren't in the item master, and any likely spelling match. These usually explain more than any single blank field.
- The lead-time default warning if it fired: most SKUs sharing one lead time is usually a system default, so the reorder score is better than reality.
- The 2-3 caveats that matter most for *this* result, then the open questions from the memo's last section, framed as what a deeper review would answer. Don't oversell.

Offer to rerun after they fix the top items, or with different strictness. Explain they can change the blue cells on the Assumptions tab themselves.

## What this skill does not include

- **Cleaning the data.** It finds and ranks gaps; it does not fill them or correct values.
- **System integration.** Keeping Shopify, Amazon, the ERP and the 3PL in sync with one another.
- **ERP or tool selection.**
- **SOP and decision-ownership review.** Who maintains which field, and who signs off which decision.
- **Checking values against reality.** A plausible lead time or weight passes even if it's wrong; HTS classification itself is not checked (confirm with a customs broker).

If the user asks for any of these, say plainly that this check doesn't cover it and what it would take.

## Style
- Plain language. Explain jargon the first time: item master (the list of every SKU and its attributes), dimensional weight (billing weight based on box size), HTS code (the tariff code on customs entries), case pack, MOQ.
- Never call a Check value wrong. Use "looks off", "worth a check", "likely a unit mix-up".
- Lead with what the gaps block, not with the count of blank cells.
- Don't invent benchmarks for what "good" data looks like. Compare decisions with each other and with their own strictness answer.
- Keep their data in their workspace. Don't send it anywhere.
