---
name: cash-locked-in-inventory
description: Shows a multi-channel e-commerce brand how much cash is tied up in stock by SKU and location, bands it as healthy, excess, slow or dead, recommends hold / mark down / liquidate per SKU with cash back and carrying cost avoided, and flags open POs to cut, from an Excel template of SKU sales, lead times, open POs and stock by location with aging. Use when someone asks "how much cash is stuck in inventory", "what should I do with dead stock", "should I mark down or liquidate", "which POs should I cut", "how much excess stock do we have", or shares the Cash locked in inventory input template.
---

# Cash locked in inventory

Gives a brand (typically under $100M revenue, selling on its own site, marketplaces and wholesale, with stock at a 3PL, Amazon FBA/AWD or its own warehouse) a numbers-first answer to: **how much cash is sitting in stock that isn't selling, and what should we do with it?**

For each SKU you get:
- a **stock band**: Healthy, Excess, Slow or Dead
- the **excess** above target cover (lead time + buffer), on hand and on open POs
- a **call** for the excess on hand: **Hold** (pause reorders), **Mark down** or **Liquidate**, with the cash it brings back and the carrying cost it avoids; or **Cut PO** where only open orders are too big

The point it makes: a lot of trapped cash isn't in dead stock at all. Much of it sits in slow-moving SKUs that still sell, and in open POs above what you need.

Supplier payment terms and the cash conversion cycle are covered by the Supplier Terms & Cash Cycle skill, not this one.

This is a screen to decide where to look harder, not an instruction to discount or liquidate. Say so whenever you present results.

## How it fits with What Should I Sell

- **What Should I Sell** asks whether each SKU deserves a place in the range: profit after every cost, Push / Keep / Fix / Cut.
- **This skill** asks what to do with the stock and cash you have right now. It doesn't judge profitability and works without fee or ad data.
- Run What Should I Sell first if the question is the range. A SKU it rates Cut should have all its stock treated as excess here: say so if the user has both results.

## Files in this skill

- `assets/cash_locked_in_inventory_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, SKU_Master, Inventory_by_Location, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional home-textiles brand with 22 SKUs at a 3PL, Amazon FBA and AWD. Use it for a demo run.
- `scripts/analyze.py`: runs the screen, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, default assumptions, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, band and call rules in order, glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/cash_locked_in_inventory_input_template.xlsx` and point them to the Read_Me tab, which lists where each column comes from (Shopify and Amazon sales reports, Amazon Inventory Age, 3PL portal aging, ERP such as NetSuite for cost, POs and inventory by location). Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead (an inventory aging report, an Amazon Inventory Age file, a sales report, a PO list), map the columns onto SKU_Master (one row per SKU, including supplier lead time and units on order) and Inventory_by_Location (one row per SKU per location) yourself. Show them the mapping and anything you derived or added together (for example Amazon's 181-270 and 271-365 day buckets), and confirm before running.
- No aging report is fine: leave the age columns blank and the screen judges on days of inventory alone. Say so.
- No open PO list is fine: leave Units on order blank and the screen skips the Cut PO calls. Say so.

### 2. Understand how the brand thinks (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set what stock costs to hold, how long they're willing to wait for it to sell, and what clearing it is worth. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. What matters most for stock over the next 6-12 months? (Free up cash / Balance cash and margin / Protect margin)
2. What does money cost you per year (%)?
3. Typical supplier lead time, PO to on hand, in weeks? (used where SKU_Master has no lead time)
4. How deep a discount usually moves slow stock? (20% / 30% / 40% / 50%)
5. What % of landed cost would a liquidator pay? Ask for a real quote if they have one; otherwise say the 20% default is a placeholder.
6. Are there SKUs you never discount or liquidate? (marked / not marked yet / no)

Also ask for the brand name for the outputs. If the answer to Q6 is "Yes, not marked yet", ask which SKUs and set Protect = Y for them before running. Seasonal stock being held on purpose belongs here.

Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"goal": "Free up cash", "cost_of_capital": 0.1, "lead_time": 12, "markdown_depth": "30%", "liquidation_pct": 0.2, "protect_status": "No"}`. Use the exact option text.

### 3. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning it prints (stock with no SKU_Master row, SKUs with no stock rows, aging buckets larger than on hand, SKUs with no lead time, a lead time that looks like days, missing cost or price, cost above price, a 90-day rate far below the 12-month pace). Also look yourself for anything the checks can't see, such as a location spelled two ways ("FBA" and "Amazon FBA"), units in cases rather than eaches, or a 90-day window that includes a big stockout. Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
Add `--as-of YYYY-MM-DD` if the stock snapshot is not from today. `openpyxl` and `python-docx` are required (`pip install` if an import fails). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook is set to recalculate on open in Excel either way.

Outputs in OUT_DIR:
- `Cash_locked_results.xlsx`: Summary (headline cash figures, cash by band, by call and by location), SKU_Results (inputs + live formulas: band, excess, the three options' value, call, why, action), Location_View (stock and aged stock at cost per SKU per location), Assumptions (editable; everything updates), Brand_Profile, Notes
- `Cash_locked_memo.docx`: about 3 pages: bottom line, where the cash sits, Liquidate / Mark down / Hold lists, open POs to cut, how their answers shaped it, how numbers are built, caveats, what this skill does not include

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: stock at cost and days of inventory, how much is excess (on hand and on open POs), and the cash the Mark down and Liquidate calls would bring back.
- A short table of Liquidate and Mark down SKUs (excess at cost, cash back, why), then the open POs worth cutting. Open POs come first in the conversation if they're large: cutting an order is the cheapest cash there is.
- The 3-4 caveats that matter most for *this* result, not all of them. For example, if a SKU's 90-day rate looks depressed by a stockout or season, say its excess may be overstated and offer to mark it Protect.
- The "What this skill does not include" questions from the memo's last section, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with a different goal (Free up cash vs Protect margin) or markdown and liquidation assumptions, and explain they can also change the blue cells on the Assumptions tab themselves.

## What this skill does not include

- Finding liquidation buyers or negotiating their offers
- Accounting write-downs, write-offs or inventory reserve entries. This is not accounting advice; point them to their accountant.
- Financing options such as inventory loans, supplier finance or early-pay programs
- A demand forecast: the sales rate is the last 90 days, not a forecast
- Supplier payment terms, deposits and the cash conversion cycle: use the Supplier Terms & Cash Cycle skill for those

When these come up, say plainly they're outside this screen. The memo's last section turns them into the open questions a deeper analysis (buying policy, open-to-buy) would answer.

## Style
- Plain language. Explain jargon the first time: target cover (stock needed until the next order lands), carrying cost (what it costs a year to hold stock), days of inventory.
- Never call a call an instruction. Use "screens as", "looks like a liquidation candidate", "worth marking down", "worth a closer look".
- Liquidating means getting quotes first; nothing is sold until a real offer is in. Say this whenever Liquidate calls come up.
- Don't invent benchmarks. If asked whether days of inventory is "good", compare across their own SKUs, not an industry figure.
- Keep their data in their workspace. Don't send it anywhere.
