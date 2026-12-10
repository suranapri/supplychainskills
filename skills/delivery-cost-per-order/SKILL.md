---
name: delivery-cost-per-order
description: Works out what each order costs to deliver from one carrier or 3PL shipment export, by zone, carrier, service and warehouse, and finds where the brand overpays on dim weight and on premium services (2-Day, Overnight) where ground would meet its promise. Use when someone asks "what does shipping cost us per order", "cost to deliver by zone", "are we paying for dim weight", "are we overusing 2-day or overnight", "where are we overpaying on shipping", or shares the Delivery cost per order input template.
---

# Delivery Cost per Order

Gives a multi-channel brand (typically under $100M, shipping DTC from one or more warehouses or 3PLs) a numbers-first answer to one question: **what does each order cost to deliver, and where am I overpaying?** From one shipment export it shows:

- Cost per order, per package and per unit, by zone, speed tier, ship-from location, carrier and service
- **Paid for air**: billed weight above actual weight, by box and by SKU, with its cost
- **Premium where ground would do**: 3-Day, 2-Day and Overnight packages, not chosen by the customer, going to lanes where ground already meets the brand's promise, and what they cost above ground

This is a first read to decide where to look harder, not a carrier invoice audit. Say so whenever you present results.

Delivery speed (how many customers get their order within 2 days) is a separate skill, 2-Day Delivery Reach. This skill uses delivery dates only to decide whether ground meets the promise on a lane, for the premium-service check.

## Files in this skill

- `assets/delivery_cost_per_order_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, Shipments, Service_Map, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional candle brand shipping ~2,000 packages over a quarter from a Reno 3PL and a Columbus warehouse. Use it for a demo run.
- `scripts/analyze.py`: runs the check, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, service tiers, default assumptions, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, rules and glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/delivery_cost_per_order_input_template.xlsx` and point them to the Read_Me tab, which says where each column comes from (UPS Billing Center and FedEx Billing Online invoice data, ShipStation and other shipping apps, Shopify Shipping, 3PL portals, Amazon MCF). Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead (a UPS invoice CSV, a 3PL shipments report), map the columns onto the Shipments tab (one row per package) yourself. Show them the mapping and anything you had to derive (zone from a zone chart, ounces to pounds, a combined cost from separate surcharge columns), and confirm before running.
- At least 4 weeks of shipments, ideally a full quarter. Mixing several carriers and ship-from locations in one file is expected. Delivery dates are optional.
- The Service_Map tab says which speed tier each service name is. Common names are filled in; unknown names are classified by keyword or flagged as Other.

### 2. Understand how the brand thinks (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set the promise premium services are judged against, how strict that check is, and the dim divisor. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. What delivery speed do you promise on your standard shipping option? (2 business days / 3 business days / 3-5 business days / 5+ or no promise)
2. How sure must ground be of meeting your promise before premium service counts as unnecessary? (Usually, 80% / Most of the time, 85% / Almost always, 95%)
3. Can customers choose and pay for faster shipping at checkout? (Yes, and the export marks those orders / Yes, but the export doesn't mark them / No, we choose the service)
4. What dim divisor is in your carrier contract? (a number, or blank if unsure)

Also ask for the brand name for the outputs. If customers can pay for speed and the export marks it, make sure those packages have Y in "Customer chose faster shipping?"; they are never counted as overspend.

Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"promise": "3 business days", "priority": "Usually (80% of ground packages on time)", "cust_choice": "Yes, and the export marks those orders", "divisor": 139}`. Use the exact option text.

### 3. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning it prints (rows without ship date or cost, missing zones, no delivery dates, unrecognised service names, billed weight below actual, packages over 150 lb, zero-cost labels, likely duplicates, short periods, no customer-paid flags). Also look yourself for anything the checks can't see: the same location spelled two ways ("Reno 3PL" and "RNO"), weights in ounces or kilograms, a 3PL charge that already includes pick and pack fees (that inflates shipping cost). Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
`openpyxl` and `python-docx` are required (`pip install` if an import fails). The workbook uses MAXIFS and NETWORKDAYS (Excel 2019 / Microsoft 365, Google Sheets, LibreOffice). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook is set to recalculate on open either way.

Outputs in OUT_DIR:
- `Delivery_cost_per_order_results.xlsx`: Summary (headline numbers; tables by zone, speed tier, ship-from location, carrier and service), Package_Results (inputs + live formulas per package), Orders, Ground_Check (does ground meet the promise, per ship-from and zone), Dim_Weight (by box and SKU), Rate_Estimates (editable cost per extra billed lb), Service_Map (editable tiers), Assumptions (editable; everything updates), Brand_Profile, Notes
- `Delivery_cost_per_order_memo.docx`: about 3 pages: bottom line, cost by zone, by node and carrier, dim weight, premium services, how their answers shaped it, how numbers are built, caveats, what the skill does not include

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: cost per order (and per year), the near-vs-far zone gap, and the total overpayment per year split into paid-for-air and premium overspend.
- A short table by zone (orders, cost per order, cost per unit, paid for air, premium overspend).
- The top 3 boxes or SKUs for dim weight, with the gap between actual and billed weight. Say these are right-sizing candidates to test, not a packaging order.
- Premium spend where ground would do, by lane. If customers can pay for speed but the export doesn't mark it, say the figure is an upper bound.
- The 3-4 caveats that matter most for *this* result (e.g. a short period, a peak-season quarter, a lane judged by rule of thumb, cost per extra lb estimated rather than from a rate card).
- The "What this skill does not include" questions below, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with a different promise or strictness, and explain they can also change the blue cells on the Assumptions, Service_Map and Rate_Estimates tabs themselves.

## What this skill does not include

The memo and the Notes tab end with these as open questions:
- **Delivery speed and 2-day reach**: how many customers get their order within 2 days, and how far the current network reaches on ground. Covered by the 2-Day Delivery Reach skill.
- **Carrier contract negotiation**: what rates, discounts and dim divisor the brand could get at its volume, and whether to run a carrier bid. The skill reads costs as billed; it doesn't price alternatives.
- **3PL invoice audit**: whether a 3PL bills pick, pack, storage, postage markup and surcharges correctly against its rate card. A planned add-on.
- **Choosing new warehouse locations**: whether a second or different ship-from location would cut cost per order and pay for itself. The skill measures cost from the nodes the brand already ships from.
- **Returns logistics**: the cost of return shipping and processing.

It also doesn't check individual charges against a contract, model peak-season surcharges separately, or forecast future shipping volume.

## Style
- Plain language. Explain jargon the first time: zone (carrier distance band from the ship-from ZIP, 2 = close, 8 = across the country), dim weight (what the carrier charges for box size instead of weight: length x width x height / divisor), billed weight, business days.
- Never call a finding an instruction. Use "looks like", "worth testing", "candidate", "worth a closer look".
- Don't invent benchmarks. If asked whether a cost per order is "good", compare zones, nodes, carriers and services within their own data, not an industry figure. Dim divisors and rules of thumb are dated, editable assumptions; say where they come from.
- Keep their data in their workspace. Don't send it anywhere.
