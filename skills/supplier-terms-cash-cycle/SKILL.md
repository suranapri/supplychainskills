---
name: supplier-terms-cash-cycle
description: Shows a multi-channel e-commerce brand whether its supplier payment terms tie up cash before the stock sells. Works out the cash cycle by supplier and SKU from deposits, balance timing, real lead times and the sales rate, the cash sitting with suppliers for goods not yet on hand, and which change to terms (smaller deposit, later balance, or the brand's own proposal) frees the most cash. Use when someone asks "are our supplier terms killing our cash", "what's our cash conversion cycle", "how much cash is out in deposits", "which supplier should we renegotiate terms with", "what if we got net 60", or shares the Supplier terms and cash cycle input template.
---

# Supplier terms and cash cycle

Gives a brand (typically under $100M revenue, buying from overseas and domestic suppliers and selling on its own site, marketplaces and wholesale) a numbers-first answer to one question: **do our supplier payment terms tie up cash before the stock sells, and which change would free the most?**

For each supplier you get:
- **when the average dollar is paid**, in days before or after the goods arrive, from the deposit, the balance timing and the lead time
- the **cash cycle**: days from paying the supplier to having the sale's cash in the bank
- the **cash out before stock arrives**: on average, how much of your money sits with that supplier for goods still being made or shipped
- **deposits already paid** on open POs
- **ranked asks**: a smaller deposit, a later balance, or terms you propose, each with the one-time cash freed and the yearly financing saved

The point it makes: a 50% deposit on a 17-week lead time is cash out four months before the stock even arrives. One ask to the right supplier can free more cash than months of tighter buying.

This is a screen of where terms tie up cash, not financial advice and not a forecast of what a supplier will accept. Say so whenever you present results.

## How it fits with the other screens

- **Cash Locked in Inventory** looks at stock you already hold: what's slow or dead and whether to mark it down, liquidate or hold. This skill doesn't.
- **This skill** looks only at payment terms. Overstocked SKUs (more days of inventory than the threshold, or no sales) are flagged and left out of the cash cycle, so the cycle reflects terms rather than too much stock. If many SKUs are flagged, suggest running Cash Locked in Inventory next.

## Files in this skill

- `assets/supplier_terms_cash_cycle_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, Supplier_Terms, SKU_Master, PO_History, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional kitchenware brand with 18 SKUs from six suppliers (one not on Supplier_Terms) and 18 POs. Use it for a demo run.
- `scripts/analyze.py`: runs the screen, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, default assumptions, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, rules and glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/supplier_terms_cash_cycle_input_template.xlsx` and point them to the Read_Me tab, which lists where each column comes from (supplier agreements and PO terms, the ERP's vendor record and PO register such as NetSuite or QuickBooks, Shopify and Seller Central sales reports, 3PL and Amazon inventory reports). Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead (a vendor list with terms, a PO report, a sales report, an inventory report), map them onto Supplier_Terms (one row per supplier), SKU_Master (one row per SKU) and PO_History (one row per PO) yourself. Show them the mapping, including how you turned their terms into a deposit % and a balance timing (for example "30% with PO, 70% against bill of lading, ~5 weeks transit" = 30% and -35 days), and confirm before running.
- PO_History is optional but worth asking for: real lead times are often longer than the one people plan with, and that keeps deposits out longer.

### 2. Understand how the brand thinks (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set default terms, what money costs, and which asks are worth ranking. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. What does money cost you per year (%)?
2. Typical supplier lead time, PO to on hand, in weeks?
3. How do you usually pay suppliers? (used for suppliers not on Supplier_Terms)
4. Days from a sale until the cash is in the bank?
5. How many days can you comfortably fund cash being out?
6. Which change is more realistic to ask for? (Smaller deposits / More days to pay the balance / Either)

Also ask for the brand name for the outputs, and whether there are terms they already want to propose to a supplier (they go in the Proposed columns on Supplier_Terms).

Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"cost_of_capital": 0.1, "lead_time": 12, "default_terms": "Net 30 after goods arrive", "dso_days": 14, "cycle_limit": 150, "ask_type": "Either"}`. Use the exact option text.

### 3. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning it prints (suppliers on SKU_Master not on Supplier_Terms, blank deposits or balance timing, a balance timing that looks like the wrong sign, POs received before they were ordered, no PO history). Also look yourself for anything the checks can't see, such as one supplier spelled two ways, a deposit entered as 30 instead of 30%, or received dates that are really port arrival dates. Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
Add `--as-of YYYY-MM-DD` if the stock snapshot is not from today. `openpyxl` and `python-docx` are required (`pip install` if an import fails). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook is set to recalculate on open in Excel either way.

Outputs in OUT_DIR:
- `Supplier_terms_results.xlsx`: Summary (headline figures and top asks), Negotiation_Targets (every ask ranked by cash freed), Supplier_View (terms, lead time used, when the average dollar is paid, cash cycle and cash out before arrival per supplier; edit terms here and everything updates), SKU_Results (per SKU, live formulas), PO_Lead_Times, Assumptions (editable), Brand_Profile, Notes
- `Supplier_terms_memo.docx`: about 3 pages: bottom line, cash cycle by supplier, where terms tie up cash, which change frees the most, planned vs real lead times, SKUs where overstock drives the cycle, how their answers shaped it, how numbers are built, caveats, what this skill does not include

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: the cash cycle in days, the cash sitting with suppliers before stock arrives (and which suppliers account for most of it), and the single ask that frees the most cash.
- A short table of the top asks: supplier, ask, cash freed one-time, yearly saving. Say that asks on the same supplier don't add up.
- Any supplier whose real lead time runs well past the stated one: that's deposit cash out longer than planned.
- The 3-4 caveats that matter most for *this* result, not all of them. For example, if a supplier is seasonal, its daily cost of goods from the last 90 days may be off.
- The "What this skill does not include" questions from the memo's last section, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with different standard asks (Assumptions tab) or proposed terms per supplier, and explain they can also change the blue cells on Supplier_View themselves.

## What this skill does not include

- Negotiating with suppliers: what to offer in return, or how a supplier will respond
- Financing options such as supplier finance, inventory loans, trade credit insurance or early-pay programs
- Supplier risk: whether a supplier can afford longer terms, or what changing supplier would cost
- Slow and dead stock: what to mark down, liquidate or stop reordering. That's the Cash Locked in Inventory screen
- Accounting or financial advice

When these come up, say plainly they're outside this screen. The memo's last section turns them into the open questions a deeper analysis would answer.

## Style
- Plain language. Explain jargon the first time: cash cycle (days from paying the supplier to cash from the sale), deposit, balance, lead time, days of inventory.
- Never present an ask as what a supplier will accept. Use "worth asking for", "frees about", "worth a closer look".
- Cash freed is one-time; the yearly saving is what that cash would otherwise cost. Don't add the two together, and don't add asks on the same supplier.
- Don't invent benchmarks. If asked whether a cash cycle or deposit is "good", compare across their own suppliers, not an industry figure.
- Keep their data in their workspace. Don't send it anywhere.
