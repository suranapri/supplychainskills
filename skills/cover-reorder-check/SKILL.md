---
name: cover-reorder-check
description: Screens a multi-channel brand's stock by SKU and location (FBA, AWD, 3PLs, own warehouse) for stockout risk, reorder need and overstock, using real supplier lead times measured from PO history, with safety stock and reorder points shown step by step and transfer suggestions. Use when someone asks "which SKUs will stock out", "when should I reorder", "do I have too much stock", "are my reorder points right", "how long do my suppliers really take", "weeks of cover by location", or shares the Cover & Reorder Check input template.
---

# Cover & Reorder Check

Answers one question for a brand (typically under $100M, selling on Amazon, its own site and wholesale from FBA, AWD and one or more 3PLs or warehouses): **which SKUs will stock out or pile up at each location, given how long suppliers really take?**

Each SKU at each location gets a status, **Stockout risk**, **Reorder now**, **Overstock**, **No sales, stock held**, **Healthy** or **Reserve** (AWD stock counted toward the FBA location it feeds), with the reorder point, safety stock and order-up-to level worked out in the open, and a plain-English action. The SKU view compares the lead time in the brand's system with what its POs actually took, which is often the biggest finding.

This is a screen to show where to act first, not a forecast and not a purchase plan. Say so whenever you present results.

## Files in this skill

- `assets/cover_reorder_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, SKU_Master, Inventory_by_Location, Sales_by_Location, Purchase_Orders, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional pet supplies brand, 12 SKUs across FBA, AWD and two 3PLs, with PO history. Use it for a demo run.
- `scripts/analyze.py`: runs the screen, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, default assumptions, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, status rules in order, glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/cover_reorder_input_template.xlsx` and point them to the Read_Me tab, which lists where each column comes from (Seller Central FBA and AWD inventory, shipments in transit, weekly sales by channel, 3PL portal, Shopify, ERP or PO tracker such as NetSuite). Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead (an FBA inventory report, a 3PL stock file, a PO register, weekly sales), map them onto the four data tabs yourself: one row per SKU per location for stock, one row per SKU per selling location for 12 weeks of sales, one row per PO line. Show them the mapping and anything you had to derive (e.g. weekly buckets from daily orders, location names made to match), and confirm before running.
- Two things to get right while mapping:
  - **Inbound vs open POs.** Units already shipped and on the way to a location go in Inventory_by_Location (Inbound). POs the supplier hasn't shipped go on Purchase_Orders. The same units must not be in both.
  - **AWD and other reserve stock.** It doesn't sell from where it sits. Give it a stock row with "Feeds location" set to the FBA location, and no sales row.

### 2. Understand how the brand runs inventory (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set how much safety stock is held, how much one order should cover, and when stock counts as too much. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. How often do you want to get through a lead time without running out? (90% / 95% / 97.5% / 99%)
2. How often do you place POs for a typical SKU, in weeks?
3. Above how many weeks of cover does a SKU count as overstocked?
4. Typical supplier lead time in weeks (used only where PO history is thin and no system lead time is given)?
5. Weeks to get stock from your warehouse or 3PL into FBA or AWD?
6. What does money cost you per year (%)?

Don't suggest a service level or overstock limit as "the right one". If the user asks, explain the trade-off (higher service level = more stock) and let them choose. Also ask for the brand name for the outputs.

Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"service_level": "95%", "review_weeks": 4, "max_cover": 26, "default_lt": 10, "transfer_weeks": 2, "cost_of_capital": 0.1}`. Use the exact option text for the service level.

### 3. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only --as-of YYYY-MM-DD
```
Tell the user about every warning it prints (sales with no stock row, AWD rows with no "Feeds location", blank weeks in the middle of a sales row, open POs past their expected date, a PO destination that matches no location, inbound units equal to an open PO at the same location, missing costs). Also look yourself for what the checks can't see: a location spelled two ways ("FBA-US" and "FBA US"), weekly figures that look monthly, receipt dates that are booking dates rather than sellable dates. Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name" --as-of YYYY-MM-DD
```
Use the date of the stock snapshot for `--as-of` (default today); open-PO and inbound arrival weeks are measured from it. `openpyxl` and `python-docx` are required (`pip install` if an import fails). The workbook recalculates on open in Excel; if LibreOffice is available you can recalculate so cached values are stored.

Outputs in OUT_DIR:
- `Cover_reorder_results.xlsx`: Summary (counts by status, units short, excess $, lead time check), Location_Results (inputs + live formulas: demand, safety stock, reorder point, order-up-to, position, cover, status, action), SKU_Summary (actual vs system lead time, network cover, suggested supplier order), Transfers (as run), Purchase_Orders (lead time and arrival per PO line), Assumptions (editable; everything updates), Brand_Profile, Notes
- `Cover_reorder_memo.docx`: about 3 pages: bottom line, stockout risks, reorder list and supplier orders, overstock, transfers, lead time check, data to check, how their answers shaped it, how numbers are built, caveats, what this skill does not include

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: how many SKU-locations are at stockout risk, below reorder point and overstocked; the excess stock at cost; and the lead time finding if any SKU's POs take 2+ weeks longer than the system assumes.
- A short table of **Stockout risk** rows (runs out in, next stock in, where it comes from). Separate the ones an open PO already covers (expedite) from the ones with nothing on the way (order now).
- **Transfers before purchases**: where spare stock at a 3PL can cover a shortage at FBA, say so first. Then the suggested supplier orders from SKU_Summary.
- **Lead times**: name SKUs where actual and system lead times differ by 2+ weeks and what that does to the reorder point.
- The 3-4 caveats that matter most for *this* result, not all of them. For example: SKUs flagged for a demand shift (the 12-week average may mislead), new SKUs with few weeks of sales, stockout-corrected demand, open POs past their date.
- The open questions from the memo's last section, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with a different service level, order cycle or overstock limit, and explain they can also change the blue cells on the Assumptions tab themselves.

## What this skill does not include

- **A full demand forecast.** It uses the last 12 weeks (corrected for stockout days) as the run rate. Seasonality, promotions, launches and trend are not projected forward; big recent shifts are only flagged.
- **Executing transfers.** Transfers are suggestions. Freight cost, carton and pallet sizes, Amazon inbound rules, capacity limits and prep are not checked, and nothing is moved out of FBA or AWD.
- **Changing ERP or MRP settings.** Suggested reorder points and measured lead times are not pushed into any system.
- **Multi-echelon optimization.** Each location is judged on its own and the network view simply adds locations up; the best split of stock across FBA, AWD and 3PLs is not solved.

Say this when you present results, and end the memo with it (the memo's last section does this as open questions).

## Style
- Plain language. Explain jargon the first time: weeks of cover (how long stock lasts at the current rate), reorder point (the stock level at which to order so the next delivery lands before you run out), safety stock (the buffer for demand and lead time swings), order-up-to level (reorder point plus one order cycle of demand), service level.
- Show the math when asked: every number on Location_Results is a live formula.
- Never call a status an instruction. Use "screens as", "at risk of", "looks overstocked", "worth moving".
- Don't invent benchmarks. Service level, order cycle and overstock limit come from the brand's answers; don't call their choice good or bad, describe the trade-off.
- Keep their data in their workspace. Don't send it anywhere.
