---
name: weekly-supply-chain-scorecard
description: Builds a one-page weekly supply chain scorecard for a multi-channel e-commerce brand from raw weekly exports (sales by SKU and channel, inventory by location, shipped orders, PO lines). Reports in-stock rate, weeks of cover, sell-through, on-time ship, fulfillment cost per order, PO on-time and inventory $ against last week and the 4-week average, with fixed written definitions and the exceptions that need a decision at the top. Use when someone asks for a "weekly supply chain report", "weekly KPI pack", "ops scorecard", "what happened this week and what needs a decision", or shares the Weekly Scorecard input template.
---

# Weekly Supply Chain Scorecard

Gives a brand (multi-channel, typically under $100M revenue, selling on its own site, marketplaces and wholesale) the same one-page read every week: what happened, how it compares with last week and the last 4 weeks, and which items need a decision now. It answers **"What happened this week, and what needs a decision?"**

The point it makes that a pile of exports misses: a KPI is only useful if it means the same thing every week. Every definition is written down on one editable Definitions tab, confirmed once with the brand and then kept fixed, so a move in a number is a move in the business, not in the maths.

This is a read of the week, not a diagnosis. It shows where to look; it doesn't say why. Say so when you present results.

## Files in this skill

- `assets/weekly_scorecard_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, Definitions, Sales, Inventory, Shipments, PO_Lines)
- `assets/sample_input_illustrative.xlsx`: a fictional bedding and bath brand, 16 SKUs, 6 weeks, Shopify + Amazon + wholesale, two 3PLs plus FBA. Use it for a demo run.
- `scripts/analyze.py`: builds the scorecard workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, definitions and defaults, KPI list, profile questions and how answers map to thresholds
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: every KPI formula, status rules, SKU flags, decision ordering, glossary. Read it if the user asks how a number was built.

If the assets folder is empty, regenerate both files:
```bash
python scripts/make_template.py assets/weekly_scorecard_input_template.xlsx
python scripts/make_template.py assets/sample_input_illustrative.xlsx --sample
```

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/weekly_scorecard_input_template.xlsx` and point them to the Read_Me tab, which lists where each tab comes from in Shopify, Seller Central / Vendor Central, the 3PL portal (ShipBob, Extensiv, ShipHero) and an ERP such as NetSuite or Cin7. Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead, map them onto the four data tabs yourself: Sales (one row per week per SKU per channel; daily rows are fine), Inventory (one snapshot per week per SKU per location), Shipments (one row per shipped order), PO_Lines (open lines plus lines received in the last 8 weeks). Show them the mapping and anything you had to derive, and confirm before running.
- Ask for at least 5 weeks (this week + 4 for the average); 8 is better.

### 2. Confirm definitions and how the brand runs the week (always before the first run)
Read the Brand_Profile tab and ask every unanswered question (AskUserQuestion if available, otherwise plain text). The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. Which day does your reporting week end on? (Sunday / Saturday)
2. Typical supplier lead time, PO to on hand, in weeks?
3. What matters most this quarter? (Availability / Cash / Cost / Balanced). It sets the order of the decision list and two thresholds.
4. Have you confirmed the definitions on the Definitions tab?

**First run with a brand: walk through the Definitions tab with them.** Read each KPI definition and setting back in one line each (in stock = at least 1 unit across all locations; active SKU = sold in the last 8 weeks; run rate = last 4 weeks; ship SLA = 2 days when there's no ship-by date; PO grace = 0 days; alert thresholds 10% / 3 points; overstock above 26 weeks). Ask which, if any, don't match how they run the business, and whether they have targets for any KPI. Targets are theirs to set: never suggest a number. Change the Definitions tab to match, then set `definitions_confirmed` to "Yes, confirmed". On later weeks, don't change definitions unless the user asks; if they do, say that earlier weeks are no longer comparable.

Also ask for the brand name for the outputs. Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"week_end": "Sunday", "lead_time": 10, "priority": "Balanced", "definitions_confirmed": "Yes, confirmed"}`. Use the exact option text.

### 3. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only --profile profile.json
```
Tell the user about every warning (too few weeks, missing inventory snapshots, an incomplete current week, SKUs that sell but have no inventory rows, missing costs, duplicate rows, ship dates before order dates, PO lines without an original due date). Also look yourself for what the checks can't see: a location or channel spelled two ways, a week that looks like a partial export, a PO whose "original due date" was overwritten by the new ETA. Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
Add `--as-of YYYY-MM-DD` if the data was pulled on another day. `openpyxl` and `python-docx` are required (`pip install` if an import fails). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook recalculates on open in Excel either way.

Outputs in OUT_DIR:
- `Weekly_scorecard_results.xlsx`: Scorecard (the one page: decisions needed, KPI table with live formulas, commentary), KPI_Trend (every week, live formulas), SKU_Status (every SKU this week with its flag), Definitions (editable; everything updates), Brand_Profile, the four data tabs with calculated columns, SKU_Week (helper for the in-stock rate), Notes
- `Weekly_scorecard_memo.docx`: about 2-3 pages: bottom line, decisions needed, KPI table, what moved, definitions used, caveats, what this scorecard does not include

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: revenue vs last week and the 4-week average, how many items need a decision, and which KPIs are off track.
- **Decisions needed**, in the order the workbook gives (it follows their priority), each with the one question to decide. Out-of-stock and late-PO items first unless their priority says otherwise.
- **What moved**: the 2-3 commentary lines that explain the biggest changes (for example, one warehouse's on-time ship falling, or a stockout on a top seller).
- The 2-3 caveats that matter most for *this* week (for example, cover looks long after a stockout because the run rate is depressed; FBA orders aren't in on-time ship).
- The open questions from the memo's last section, framed as what a deeper look would answer. Don't oversell.

Offer to rerun with a different priority, or with targets once they have them.

## What this skill does not include

- **Building a dashboard or BI tool.** It produces a workbook and memo from exports each week; it does not set up a live dashboard.
- **Setting KPI targets.** Targets come from the brand. Without them, each week is compared with the brand's own 4-week average.
- **S&OP process design.** It does not design the meeting cadence, the monthly planning cycle or how this review feeds it.
- **Automated data feeds.** The brand pastes exports; nothing is pulled from Shopify, Seller Central, the 3PL or the ERP automatically.
- **Decision rights and metric governance.** It lists decisions; it does not decide who owns each KPI or who makes each call.
- **Root-cause analysis.** It shows what moved and where; it doesn't establish why.

The memo and the Notes tab end with these as open questions a deeper analysis would answer.

## Style
- Plain language. Explain jargon the first time: run rate (average weekly units over the last few weeks), weeks of cover, sell-through, in-stock rate.
- Never call a flag an instruction. Use "needs a decision", "worth a look", "looks low on cover". The Decide column is a question, not an order.
- Don't invent benchmarks or targets. If asked whether a number is "good", compare it with their own 4-week average and trend, not an industry figure.
- Keep definitions fixed. If the user changes one, say that week-to-week comparisons before the change no longer hold.
- Keep their data in their workspace. Don't send it anywhere.
