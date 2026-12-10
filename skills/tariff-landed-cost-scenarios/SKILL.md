---
name: tariff-landed-cost-scenarios
description: Shows what each tariff scenario does to landed cost and margin per SKU and per channel for a multi-channel e-commerce brand, using its own costs, duty rates and prices from an Excel template. Flags SKUs that turn unprofitable or fall below a margin floor, with break-even prices and the price needed to keep today's margin. Use when someone asks "what do tariffs do to my margin", "landed cost by SKU", "what if duties go up on China", "should we move production to Vietnam", "tariff scenarios", or shares the Tariff & Landed Cost Scenarios input template.
---

# Tariff & Landed Cost Scenarios

Gives a brand (typically under $100M, selling on its own site, marketplaces and wholesale) a per-SKU, numbers-first view of what tariff changes do to the business: landed cost from factory gate to warehouse, contribution after channel costs, and the dollar impact over the next 12 months under each scenario the brand wants to test (a rate change by origin, extra tariffs removed, moving production to another country).

The point it makes that a blended "tariffs cost us X%" misses: the same rate change hurts SKUs very differently depending on factory cost share, channel and price point. Low-price wholesale lines usually break first.

This is a scenario screen using the brand's own duty rates, not customs or legal advice. Say so whenever you present results.

## Files in this skill

- `assets/tariff_landed_cost_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, SKU_Costs, Channel_Prices, Scenarios, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional camping brand with 15 SKUs from five origins across Shopify, Amazon and wholesale, with four scenarios. Its duty rates are made up. Use it for a demo run.
- `scripts/analyze.py`: runs the scenarios, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, defaults, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, scenario rules, glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/tariff_landed_cost_input_template.xlsx` and point them to the Read_Me tab, which lists where each column comes from (supplier invoices or POs, freight forwarder invoices, the broker's entry summaries, 3PL invoices, Shopify, Amazon, and an ERP such as NetSuite). Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead (an ERP landed cost report, a broker's entry summary export, channel sales reports), map the columns onto SKU_Costs (one row per SKU) and Channel_Prices (one row per SKU per channel) yourself. Show them the mapping and anything you had to derive or split (for example freight per unit from a shipment invoice), and confirm before running.
- Duty rates come from the user, never from you. Do not fill in a tariff rate or HTS code from memory or a web search, even if asked. If they don't know a rate, tell them where it is (the entry summary, CBP Form 7501, or their broker) and let them enter it or an estimate they choose. If they enter estimates, mark the rate source accordingly so the memo says so.
- Help them write scenarios in plain words on the Scenarios tab: "China +20 points", "extra tariffs removed", "move SKU-A and SKU-B to Vietnam at 10% higher factory cost". Several rows with the same name apply together.

### 2. Understand how the brand runs (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set how much of a cost rise can be passed on, when a new rate actually hits, and what margin is too thin. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. When your costs go up, how much of the increase can you usually pass on in price? (None / About half / Most / All)
2. How many months of stock do you usually have on hand or already on the water?
3. Below what contribution margin would you stop selling a SKU on a channel?
4. Where do the duty rates in your file come from? (Broker entry summaries / Broker or advisor estimate / Our own estimate)

Also ask for the brand name for the outputs. Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"pass_through": "About half", "cover_months": 3, "margin_floor": 0.1, "rate_source": "Broker entry summaries (CBP Form 7501)"}`. Use the exact option text.

### 3. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning it prints (SKUs with no factory cost, no freight or no duty rate, percentages typed as whole numbers, channel rows with no matching SKU, channels with fees or fulfillment blank throughout, scenario rows that match no SKU or origin). Also look yourself for anything the checks can't see, such as the same country spelled two ways ("Viet Nam" and "Vietnam"), freight per shipment entered as freight per unit, or a wholesale price that looks like retail. Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
Add `--as-of YYYY-MM-DD` if the data is not from today. `openpyxl` and `python-docx` are required (`pip install` if an import fails). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook is set to recalculate on open in Excel either way.

Outputs in OUT_DIR:
- `Tariff_scenarios_results.xlsx`: Summary (each scenario's 12-month contribution, change, first-12-month hit, pass-through view, SKU-channels at risk), SKU_Impact (every SKU across scenarios, worst first), Assumptions (editable; everything updates), Landed_Cost (cost build per unit; blue inputs can be edited to test), Channel_Margins (margin, break-even price, price to keep today's margin, status), Scenarios (rules as entered), Brand_Profile, Notes
- `Tariff_scenarios_memo.docx`: about 3 pages: bottom line, scenarios compared, SKUs hit hardest, SKU-channels that turn unprofitable, SKU-channels already below the floor, how their answers shaped it, how numbers are built, caveats, what this skill does not include

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: today's contribution, the worst scenario's yearly cost and how much lands in the next 12 months, and what their usual price pass-through recovers.
- A short table of the scenarios (change in contribution, first-12-month hit, SKU-channels at risk).
- The SKU-channels that turn unprofitable or fall below their floor, with break-even price and the price needed to keep today's margin. Point out patterns (usually low-price wholesale lines and heavy, low-value items).
- Any SKU-channel already below the floor today: tariffs are not its only problem.
- The 3-4 caveats that matter most for *this* result, not all of them. Always include that rates are their inputs and should be confirmed with a licensed customs broker, and that prices and units are held constant.
- The "What this skill does not include" questions from the memo's last section, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with another scenario (another origin, a partial rate change, a different factory cost at a new origin) or a different pass-through answer, and explain they can also change the blue cells on the Assumptions and Landed_Cost tabs themselves.

## What this skill does not include

- **HTS classification rulings.** It uses the codes and rates the user enters and never classifies a product or checks a rate. Confirm with a licensed customs broker.
- **Duty drawback, refunds, foreign-trade zones or first-sale valuation.** Recovering duty already paid is not modelled.
- **Supplier negotiation.** It shows how much cost is at stake per SKU, not what to ask suppliers for or how.
- **Legal advice.** Nothing here is legal or customs advice, including on rules of origin or whether an origin move qualifies.
- **Demand response.** Prices and units are held at today's levels; it does not predict how customers or competitors react to a price rise.
- **Cash timing.** Duty is paid at entry, months before the unit sells; the extra cash tied up is not shown.

## Style
- Plain language. Explain jargon the first time: landed cost (everything to get a unit into your warehouse), FOB cost (the supplier price with goods loaded at origin), contribution margin (what a sale leaves after all variable costs), pass-through (the share of a cost rise added to price), HTS code (the classification code that sets the duty rate).
- Never present a duty rate, an HTS code or an origin move as settled. Use "at the rates you entered", "if that rate applies", "worth confirming with your broker".
- Never call a result an instruction. Use "screens as at risk", "worth a closer look", "the price that would keep today's margin".
- Don't invent benchmarks or rates. If asked whether a margin is "good", compare it with the rest of their range, not an industry figure.
- Keep their data in their workspace. Don't send it anywhere.
