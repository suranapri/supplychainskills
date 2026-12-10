---
name: what-should-i-sell
description: Screens a multi-channel e-commerce brand's SKUs into Push, Keep, Fix or Cut, judged on profit after channel fees, fulfillment, ads, returns, the cost of the stock each SKU ties up and per-SKU overhead, using 12 months of sales by channel plus today's inventory from an Excel template. Use when someone asks "what should I sell", "which SKUs should I cut", "where should I put ad spend", "which products actually make money", "SKU rationalization", or shares the What should I sell input template.
---

# What should I sell? Push / Keep / Fix / Cut

Gives a brand (typically $1M-$25M, selling on its own site, marketplaces and wholesale) a per-SKU, numbers-first view of where the money is made. Each SKU is rated **Push**, **Keep**, **Fix**, **Cut**, **Too new** or **Insufficient data**, with a plain-English reason and a separate inventory action (reorder, pause, sell down, clear).

The point it makes that revenue rankings miss: a SKU can sell well and still lose money once you count the stock it sits on and the overhead of keeping it live. This screen ranks on net profit, not revenue.

This is a screen to decide where to look harder, not an instruction to delist. Say so whenever you present results.

## Files in this skill

- `assets/what_should_i_sell_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, Sales_by_Channel, SKU_Inventory, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional cookware brand with 23 SKUs across Shopify, Amazon and wholesale. Use it for a demo run.
- `scripts/analyze.py`: runs the screen, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, default assumptions, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, verdict rules in order, glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/what_should_i_sell_input_template.xlsx` and point them to the Read_Me tab, which lists where each column comes from in Shopify, Amazon and a wholesale/ERP system. Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead (a Shopify sales report, an Amazon business report, an inventory file), map the columns onto Sales_by_Channel (one row per SKU per channel) and SKU_Inventory (one row per SKU) yourself. Show them the mapping and anything you had to derive or split, and confirm before running.
- Two tabs, on purpose: channel economics differ (Amazon fees, wholesale price), so profit is built per channel first, then added up per SKU.

### 2. Understand how the brand thinks (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set what counts as worth pushing, what stock and SKU overhead cost, and how readily SKUs are cut. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. What matters most for the range over the next 12 months? (Profit / Growth / Cash (free up inventory) / Simpler range)
2. What does money cost you per year (%)?
3. What does keeping one more SKU live cost a year in team time and fixed costs? (Low ~$500 / Medium ~$1,500 / High ~$3,000)
4. Typical supplier lead time, PO to on hand, in weeks?
5. How readily should the screen recommend cutting? (Cautious / Balanced / Aggressive)
6. Are there SKUs you keep even when they lose money? (marked / not marked yet / no)

Also ask for the brand name for the outputs. If the answer to Q6 is "Yes, not marked yet", ask which SKUs and set Protect = Y for them before running. A protected SKU is never cut.

Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"goal": "Profit", "cost_of_capital": 0.1, "sku_overhead": "Medium (~$1,500)", "lead_time": 10, "cut_stance": "Balanced", "protect_status": "No"}`. Use the exact option text.

### 3. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning it prints (SKUs with sales but no inventory row, inventory rows with no sales, a channel with fees, fulfillment or returns blank throughout, no ad spend at all, cost above selling price, duplicates). Also look yourself for anything the checks can't see, such as a channel name spelled two ways ("Amazon" and "amazon US") or a 12-month figure that looks like 3 months. Ask whether to fix or proceed. Don't silently "correct" their numbers.

If ad spend can't be split by SKU, the total goes in "Ad spend NOT attributed to any SKU" on the Assumptions tab and is spread by revenue share. Mention that this flattens the picture.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
Add `--as-of YYYY-MM-DD` if the data snapshot is not from today. `openpyxl` and `python-docx` are required (`pip install` if an import fails). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook is set to recalculate on open in Excel either way.

Outputs in OUT_DIR:
- `What_to_sell_results.xlsx`: Summary (counts, revenue and profit share, cash to free up, profit curve), SKU_Results (inputs + live formulas, verdict, why, inventory action), Channel_View (profit per SKU per channel, losses in red), Assumptions (editable; everything updates), Brand_Profile, Notes
- `What_to_sell_memo.docx`: about 3 pages: bottom line, results by group, Push / Fix / Cut lists, stock to watch, how their answers shaped it, how numbers are built, caveats, open questions

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: counts per verdict with share of revenue, how concentrated profit is (how many SKUs make 80% of it, what the losers cost), and the cash that could be freed.
- A short table of Push SKUs (contribution %, trend, stock cover) and of Fix and Cut SKUs (net profit, why). Flag Push SKUs that are low on stock: reorder before spending to grow them.
- For Fix SKUs, name the leak and the channel where it happens (Channel_View shows it). That's where the action is.
- The 3-4 caveats that matter most for *this* result, not all of them. For example, if ad spend was spread by revenue share, say Push/Fix lines may move once spend is attributed. If a Cut SKU has a story behind it (entry product, retailer commitment), say mark it Protect and rerun.
- The open questions from the memo's last section, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with a different stance or goal (e.g. Aggressive vs Cautious, Cash vs Profit), and explain they can also change the blue cells on the Assumptions tab themselves.

## Style
- Plain language. Explain jargon the first time: contribution margin (what a sale leaves after all variable costs), carrying cost (what it costs a year to hold stock), weeks of cover, GMROI.
- Never call a verdict an instruction. Use "screens as", "looks like a cut", "worth pushing", "worth a closer look".
- Cutting means stop reordering and sell through first; delisting comes after. Say this whenever Cut SKUs come up.
- Don't invent benchmarks. If asked whether a margin is "good", compare it with the rest of their range, not an industry figure.
- Keep their data in their workspace. Don't send it anywhere.
