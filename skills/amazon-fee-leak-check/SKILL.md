---
name: amazon-fee-leak-check
description: Finds the Amazon FBA fees a brand is paying that it could avoid (aged inventory surcharge, storage on excess stock including Q4 peak, low-inventory-level fees, wrong size tier from over-measured dimensions, and costlier inbound placement options) by SKU, in $ per year, with the fix for each, from Seller Central's FBA Inventory and Fee Preview reports in an Excel template. Use when someone asks "which Amazon fees can I avoid", "why are my FBA fees so high", "am I paying too much in storage or aged inventory fees", "low inventory fee", "is Amazon charging the wrong size tier", "inbound placement fee", "Amazon fee leak", or shares the Amazon Fee Leak Check input template.
---

# Amazon Fee Leak Check

Gives a brand selling through FBA (typically multi-channel, under $100M revenue) a per-SKU view of the Amazon fees it pays that it doesn't have to: what each leak costs a year at today's levels, and the fix. It answers one question: **which Amazon fees are we paying that we could avoid?**

The point it makes that the fee lines in Seller Central miss: most avoidable FBA fees come from stock decisions (too much, too little, too old, measured wrong), not from the rate card, so they can be fixed without negotiating anything.

This is a check to decide where to act first, not an exact saving. The yearly figures assume today's stock, sales and fees carry on unchanged. Say so whenever you present results.

## Files in this skill

- `assets/amazon_fee_leak_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, FBA_Inventory, Inbound_Shipments, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional camping brand with 16 SKUs and 4 inbound shipments. Use it for a demo run.
- `scripts/analyze.py`: runs the check, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, fee rates (dated), profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, fee rates and their source, glossary. Read it if the user asks how a number was built.

If the `assets/` files are missing, run `python scripts/make_template.py assets/amazon_fee_leak_input_template.xlsx` and `python scripts/make_template.py assets/sample_input_illustrative.xlsx --sample`.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/amazon_fee_leak_input_template.xlsx` and point them to the Read_Me tab, which names the two Seller Central reports and which report column goes in each template column. Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach raw exports instead (FBA Inventory report, Fee Preview report, a Send to Amazon screenshot), map them onto FBA_Inventory (one row per SKU) and Inbound_Shipments (one row per shipment plan) yourself. Join the two reports on SKU. Show them the mapping and anything you derived (for example ounces converted to pounds, or age bands added together) and confirm before running.
- Their own dimensions come from the item master (NetSuite, Cin7, Linnworks), the packaging spec, or a tape measure. Without them the size-tier check is skipped, which is fine for a first run.
- Inbound_Shipments is optional. Without it, placement fees are not checked.

### 2. Understand how the brand runs Amazon (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set how many days of stock at FBA count as excess and how readily aged stock is flagged for removal. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. What matters most for Amazon over the next 12 months? (Margin / Growth (stay in stock) / Cash (less stock at Amazon))
2. Days from deciding to replenish FBA until units are available to sell?
3. Where does FBA replenishment come from? (AWD / Own warehouse or 3PL / Direct from supplier)
4. How readily should the check recommend removing or liquidating aged stock? (Cautious / Balanced / Aggressive)
5. Has the Professional account been on FBA for less than 365 days? (Yes / No; new sellers are exempt from the low-inventory-level fee)

Also ask for the brand name for the outputs. Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"goal": "Margin", "lead_time": 30, "source": "Own warehouse or 3PL", "removal_stance": "Balanced", "new_seller": "No"}`. Use the exact option text.

### 3. Check the fee rates are current
The Assumptions tab holds Amazon's fee rates with the date they were checked (`RATES_AS_OF` in `scripts/schema.py`). If the run date is after a known Amazon fee change, tell the user and, if web search is available, look up the current rate card and update the yellow cells before running. From 1 Feb 2027 Amazon folds the aged surcharge into an age-based storage fee and changes how the low-inventory fee is measured; the 2026 rates are a proxy until the 2027 card is entered.

### 4. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning it prints (missing Amazon dimensions, units shipped in 30 days above 90 days, aged units above stock, size tier differs but no fee at their dimensions, no shipments listed, duplicate SKUs). Also look yourself for anything the checks can't see, such as weights entered in ounces, a 90-day column that looks like 30 days, or one SKU listed under two FNSKUs. Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 5. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
Add `--as-of YYYY-MM-DD` if the reports are not from today. `openpyxl` and `python-docx` are required (`pip install` if an import fails). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook is set to recalculate on open in Excel either way.

Outputs in OUT_DIR:
- `Fee_leak_results.xlsx`: Summary (each leak in $ per year, SKUs affected, what to do, top 10 SKUs), SKU_Results (inputs + live formulas, biggest leak and fix per SKU), Inbound_Shipments (chosen vs cheaper placement option), Assumptions (fee rates and settings; editable, everything updates), Brand_Profile, Notes
- `Fee_leak_memo.docx`: about 3 pages: bottom line, leaks by type, aged stock, excess stock, low-inventory fees, size tier, placement, how their answers shaped it, how numbers are built, caveats, what the check does not include

### 6. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: total avoidable fees per year, the two or three biggest leak types, and the SKUs that carry most of it.
- A short table of the top SKUs (leak per year, biggest leak, fix).
- The trade-off that matters for *this* result: fixing low-inventory fees adds storage, and pulling stock to cut storage can trigger low-inventory fees. The target days of supply is the balance point; say what it was set to and why.
- For size-tier flags, say the fee difference is only priced where they entered the fee at their own dimensions, and that a re-measurement request goes through Seller Support.
- The 3-4 caveats that matter most for this result, not all of them (for example, the aged surcharge is a floor when the report gives one figure per band; 2027 rates not yet entered).
- The "What this check does not include" list, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with a different goal or removal stance, and explain they can also change the blue cells on the Assumptions tab themselves.

## What this skill does not include

- Advertising spend and ad efficiency (ACoS, TACoS)
- Referral fees and category disputes
- Reimbursement claims for lost, damaged or mis-received units
- Vendor Central (1P) deductions, chargebacks and shortage claims (planned as a later version)
- Returns processing, removal, disposal and FBA prep or labeling fees
- AWD storage and processing fees, and Multi-Channel Fulfillment fees
- The account-level storage utilization surcharge (ends 31 Jan 2027)

When presenting, turn these into questions a deeper analysis would answer: replenishment cadence per SKU, the right AWD / 3PL / FBA stock mix, inbound strategy across a quarter of shipments, full Amazon margin after ads, returns and referral fees, reimbursements owed, and what the 2027 fee structure does SKU by SKU. The memo's last section lists them.

## Style
- Plain language. Explain jargon the first time: days of supply (how long stock at FBA lasts at the current sales rate), aged inventory surcharge (Amazon's monthly charge on units stored over 180 days), size tier (the band Amazon puts a product in by its measured size and weight, which sets its fees), placement option (how Amazon splits an inbound shipment across fulfillment centers).
- Never call a fix an instruction. Use "looks avoidable", "worth acting on", "flagged for".
- Removing stock means a removal or liquidation order after a promotion has been tried, not throwing stock away. Say this whenever removal comes up.
- Don't invent benchmarks. Every fee rate is on the Assumptions tab with its date and source; compare SKUs with each other, not with an industry figure.
- Keep their data in their workspace. Don't send it anywhere.
