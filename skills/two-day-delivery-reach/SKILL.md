---
name: two-day-delivery-reach
description: Works out how many of a brand's customers get their order within 2 business days, how many its current warehouses could reach in 2 days on plain ground, and where it falls short by zone, warehouse, state and region, from one carrier or 3PL shipment export with ship and delivery dates. Use when someone asks "how many customers get it in 2 days", "how fast do we deliver", "can we offer 2-day shipping", "where are we slow", "which states miss our delivery promise", "do we rely on 2-day air to be fast", or shares the 2-Day Delivery Reach input template.
---

# 2-Day Delivery Reach

Gives a multi-channel brand (typically under $100M, shipping DTC from one or more warehouses or 3PLs) a numbers-first answer to one question: **how many of my customers can I reach in 2 days, and where do I fall short?** From one shipment export it shows:

- Share of orders actually delivered within 1, 2 and 3 business days and within the brand's own promise, and how long the rest took
- The 2-day reach the current warehouses give on plain ground: the share of orders going to zones ground covers in 2 days from the node they shipped from
- The gap between what customers get and what ground alone can do
- Where the shortfall is: lanes (warehouse and zone), regions and states with the most orders over 2 days or past the promise
- How many orders hit 2 days only because of a premium service the brand chose (count and share, no cost)

This is a read of what happened in the period, to decide where to look harder. It doesn't price anything. Say so whenever you present results.

## Files in this skill

- `assets/two_day_delivery_reach_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, Shipments, Service_Map, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional candle brand shipping ~2,000 packages over a quarter from a Reno 3PL and a Columbus warehouse. Use it for a demo run.
- `scripts/analyze.py`: runs the check, writes the results workbook and memo, prints a JSON summary. `--check-only` runs the data checks alone.
- `scripts/schema.py`: columns, service tiers, ZIP-to-state table, default assumptions, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: formulas, rules and glossary. Read it if the user asks how a number was built.

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/two_day_delivery_reach_input_template.xlsx` and point them to the Read_Me tab, which says where each column comes from (UPS Billing Center and Quantum View, FedEx Billing Online and FedEx reporting, ShipStation and other shipping apps, 3PL portals, Amazon MCF order report, Shopify orders export). Offer a demo run on the sample file meanwhile. Stop until they return with data.
- If they attach their own exports instead (a 3PL shipments report, a shipping-app label history), map the columns onto the Shipments tab (one row per package) yourself. Show them the mapping and anything you had to derive (zone from a zone chart, a delivery date joined from a tracking report by tracking number), and confirm before running.
- Delivery dates are what this skill runs on. Without them it can only show the rule-of-thumb reach, not actual speed: say so and ask whether a tracking or delivery report exists.
- At least 4 weeks of shipments, ideally a full quarter. Mixing several carriers and ship-from locations in one file is expected.
- The Service_Map tab says which speed tier each service name is. Common names are filled in; unknown names are classified by keyword or flagged as Other.

### 2. Understand how the brand thinks (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers set the promise the check measures against, how strict it is before calling a zone "reached by ground", and whose choice premium shipping was. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. What delivery speed do you promise on your standard shipping option? (2 business days / 3 business days / 3-5 business days / 5+ or no promise)
2. How sure do you want to be before calling a zone "reached by ground in time"? (Most packages arrive in time (80%) / Nearly all arrive in time (85%) / Almost every one arrives in time (95%))
3. Can customers choose and pay for faster shipping at checkout? (Yes, and the export marks those orders / Yes, but the export doesn't mark them / No, we choose the service)

Also ask for the brand name for the outputs. If customers can pay for speed and the export marks it, make sure those packages have Y in "Customer chose faster shipping?".

Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, e.g. `{"promise": "3 business days", "strictness": "Nearly all arrive in time (85%)", "cust_choice": "Yes, and the export marks those orders"}`. Use the exact option text.

### 3. Sanity-check the data before running
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning it prints (rows without a ship date, missing zones, missing or impossible delivery dates, transit over 15 business days, unrecognised service names, packages with no state or ZIP, repeated tracking numbers, short periods, no customer-paid flags). Also look yourself for anything the checks can't see: the same location spelled two ways ("Reno 3PL" and "RNO"), a delivery date that is really a "label created" date, a peak-season period. Ask whether to fix or proceed. Don't silently "correct" their data.

### 4. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --profile profile.json --brand "Brand name"
```
`openpyxl` and `python-docx` are required (`pip install` if an import fails). The workbook uses MAXIFS and NETWORKDAYS (Excel 2019 / Microsoft 365, Google Sheets, LibreOffice). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook is set to recalculate on open either way.

Outputs in OUT_DIR:
- `Two_day_reach_results.xlsx`: Summary (headline numbers; how long orders took; tables by zone, ship-from, region and service), Package_Results (inputs + live formulas per package), Orders, Zone_Reach (does ground get there in time, per lane), By_State (ranked by orders over 2 days), Service_Map (editable tiers), Assumptions (editable; everything updates), Regions (ZIP-to-state table), Brand_Profile, Notes
- `Two_day_reach_memo.docx`: about 3 pages: bottom line, how long orders took, speed by zone, what each warehouse reaches by ground, where you fall short, speed that depends on premium services, how their answers shaped it, how numbers are built, caveats, what the skill does not include

### 5. Present
Deliver both files, then in chat give:
- **Bottom line** in 2-3 sentences: share delivered within 2 days and within the promise, the ground reach the current warehouses give, and the gap between them.
- A short table by warehouse: orders, share within 2 days, ground reach in 2 days, and the zones ground covers in 2 days.
- Where they fall short: the busiest lanes where ground misses 2 days, and the top states by orders over 2 days.
- How many orders hit 2 days on a premium service the brand chose, and how many of those go to lanes ground can't reach in 2 days. Give counts and shares only; cost is a different question.
- The 3-4 caveats that matter most for *this* result (e.g. a short or peak-season period, a lane measured by rule of thumb, no customer-paid flag, a ship-date not order-date clock).
- The "What this skill does not include" questions below, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with a different promise or strictness, and explain they can also change the blue cells on the Assumptions, Service_Map and Regions tabs themselves.

## What this skill does not include

The memo and the Notes tab end with these as open questions:
- **Delivery cost and dim weight**: what each order costs to deliver, what box size adds, and whether premium services are worth what they cost. Covered by the Delivery Cost per Order skill.
- **Choosing new warehouse locations**: whether a second or different ship-from location would put more customers within 2 days and pay for itself. This skill measures reach from the nodes the brand already ships from; it doesn't re-zone orders from a hypothetical node.
- **Carrier negotiation**: whether another carrier, a regional carrier or a different ground service would be faster at the brand's volume.
- **Returns**: how quickly returns travel back and get processed.

It also doesn't measure order-to-ship time inside the warehouse, forecast peak-season transit times, or check carrier on-time guarantees for refunds.

## Style
- Plain language. Explain jargon the first time: zone (carrier distance band from the ship-from ZIP, 2 = close, 8 = across the country), lane (one warehouse to one zone), business days, ground reach.
- Never call a finding an instruction. Use "looks like", "worth testing", "worth a closer look".
- Don't invent benchmarks. If asked whether a 2-day share is "good", compare zones, warehouses and states within their own data, not an industry figure. Rules of thumb are dated, editable assumptions; say where they come from.
- Keep their data in their workspace. Don't send it anywhere.
