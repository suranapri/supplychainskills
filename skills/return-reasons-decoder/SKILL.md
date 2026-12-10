---
name: return-reasons-decoder
description: Reads a multi-channel e-commerce brand's return reasons and customer comments (Shopify, Amazon FBA, Loop, AfterShip, Happy Returns, wholesale), places every return in one of 9 fixed themes, ranks themes by units and cost, compares SKU and channel return rates with the brand's own average, and lists the fixable causes with who owns each fix and what customers actually said. Use when someone asks "why are customers returning this", "what's driving our returns", "categorize our return reasons", "which returns can we fix", "our return rate is too high", or shares the Return Reasons Decoder input template or a returns export.
---

# Return Reasons Decoder

Answers one question for a brand (typically under $100M, selling on its own site, marketplaces and wholesale): **why are customers sending things back, and what can we fix?**

Every return line ends up in one of 9 fixed themes: size or fit, not as described, defective or poor quality, arrived damaged, wrong item or missing parts, arrived too late, found a better price, changed mind, no reason. Themes are ranked by units and estimated cost. SKUs and channels get a return rate compared with the brand's own average. The output names the top fixable causes (SKU x theme), who owns each fix (listing content, packaging, warehouse picking, product quality) and the customers' own words.

The point it makes that a reason-code report misses: customers pick whatever code gets them free return shipping, so the comment is read and trusted over the code. A "defective" code with the comment "runs small" is a sizing problem.

This is a read of what customers say, not proof of the root cause. Say so whenever you present results.

## Files in this skill

- `assets/return_reasons_input_template.xlsx`: blank input template (Read_Me, Brand_Profile, Returns, Sales, Products, Assumptions)
- `assets/sample_input_illustrative.xlsx`: a fictional outdoor apparel and gear brand, 15 SKUs, about 2,200 return lines across Shopify, Amazon and wholesale. Use it for a demo run.
- `assets/sample_reasons_classified.csv`: the finished classification for the sample, so a demo run can skip step 4
- `scripts/analyze.py`: data check (`--check-only`), reasons export for classification (`--export-reasons`), and the run that writes the results workbook and memo
- `scripts/schema.py`: columns, the 9 themes, the reason-code map, profile questions and how answers map to parameters
- `scripts/make_template.py`: regenerates the template (`--sample` for the demo file)
- `references/methodology.md`: classification rules, formulas, glossary. **Read the classification rules before step 4.**

## Workflow

### 1. Get the data
- If the user hasn't attached a filled template, give them `assets/return_reasons_input_template.xlsx` and point them to the Read_Me tab, which lists where each column comes from (Amazon FBA customer returns report, Shopify returns, Loop / AfterShip / Happy Returns exports, wholesale credit memos). Offer a demo run on the sample meanwhile. Stop until they return with data.
- If they attach their own exports instead, map the columns onto the Returns tab (one row per returned SKU per return) and the Sales tab (units sold per SKU per channel, same dates). Typical mappings: Amazon `customer-comments` → Customer comment, `reason` → Reason code, `detailed-disposition` → Condition, `quantity` → Units returned. Show them the mapping and anything you derived, and confirm before running.
- Every line needs a reason code, a comment, or both. Refund can be blank (the Amazon returns report has none): it is estimated from the Sales tab.
- Sales is optional but without it there are no return rates. Ask for it.

### 2. Understand how the brand thinks (always do this before running)
Read the Brand_Profile tab. For every unanswered question, ask it. Use the AskUserQuestion tool if available, otherwise ask in plain text. Briefly say why: the answers decide how fixes are ranked, what a return costs and which reasons are trusted. The questions are in `scripts/schema.py` (`PROFILE_QUESTIONS`):

1. What do you most want from fixing returns? (Cut the cost of returns / Fewer returns / Better reviews and ratings)
2. When an item comes back, how much of its value do you typically lose? (Low ~20% / Medium ~50% / High ~80%)
3. How much do you trust the reason customers pick when they leave no comment? (Mostly / Not much)
4. How many units must a SKU sell before its return rate is judged?

Also ask for the brand name, and for their cost to process one return (label + receiving + inspection) if they know it. It goes on the Assumptions tab; left at $0 the cost counts lost product value only.

Write the answers to a JSON file using the keys in `PROFILE_QUESTIONS`, with the exact option text, e.g. `{"goal": "Cut the cost of returns", "loss_share": "Medium (~50%)", "code_trust": "Mostly", "min_units": 50}`.

### 3. Sanity-check the data
```bash
python scripts/analyze.py INPUT.xlsx --check-only
```
Tell the user about every warning: return period, SKU/channel pairs with returns but no sales row, more returned than sold, channel names spelled differently on the two tabs, missing refunds, lines with no reason at all. Also look yourself for what the checks can't see, such as returns and sales covering different months. Ask whether to fix or proceed. Don't silently "correct" their numbers.

### 4. Read and classify the reasons (Claude does this; it is the core of the skill)
```bash
python scripts/analyze.py INPUT.xlsx --export-reasons reasons_to_classify.csv [--previous reasons_classified_last_time.csv]
```
This writes one row per distinct reason code + comment pair (plus unknown codes with no comment), with how many lines and units each covers, the top SKUs, and a keyword `suggested_theme`. `--previous` carries over themes from an earlier run so only new comments need reading.

Then:
1. Read `references/methodology.md`, section "Classification rules for Claude".
2. Read every row's `customer_comment` (and `reason_code` when there is no comment) and write exactly one theme code into the `theme` column: SIZE_FIT, NOT_AS_DESCRIBED, QUALITY_DEFECT, DAMAGED_IN_TRANSIT, WRONG_OR_MISSING, LATE_DELIVERY, BETTER_PRICE, CHANGED_MIND or NO_REASON. Use `note` for anything worth flagging (two causes, possible abuse, wear after long use).
3. Treat `suggested_theme` as a hint only. It is wrong whenever a comment uses a word that sounds like another theme ("packaging torn" is damage, not quality; "defective" code with "too small" comment is size). Overrule it whenever the comment says otherwise.
4. For large files, work in batches (for example 200 rows at a time) and write the themes with a short Python script keyed on `reason_key`. Don't leave blanks.
5. Save the finished file as `reasons_classified.csv` and give it to the user with the results. It is the audit trail: they can check any line, and the next run reuses it with `--previous`.
6. Tell the user how many distinct comments you classified and the handful that were genuinely ambiguous, and how you placed them.

For a demo on the sample, use `assets/sample_reasons_classified.csv`.

### 5. Run
```bash
python scripts/analyze.py INPUT.xlsx OUT_DIR --classified reasons_classified.csv --profile profile.json --brand "Brand name"
```
`openpyxl` and `python-docx` are required (`pip install` if an import fails). If LibreOffice is available, optionally recalculate so cached values are stored; the workbook recalculates on open in Excel either way. If the run warns about unclassified lines, rerun step 4 with `--previous` and classify the blanks.

Outputs in OUT_DIR:
- `Return_reasons_results.xlsx`: Summary (headline numbers and themes), Fix_List (top fixable causes with comments and owners), Themes (units, cost, share, quotes per theme), SKU_View (return rate vs your own average, flag, units by theme, top theme), Channel_View, Returns_Classified (every line with its theme; change a theme code and every total updates), Taxonomy (edit owners), Assumptions, Sales, Brand_Profile, Notes
- `Return_reasons_memo.docx`: about 3-4 pages: bottom line, themes, fixable causes, high-return SKUs, channels, how their answers shaped it, how numbers are built, caveats, what this skill does not include

### 6. Present
Deliver the workbook, the memo and the classification file, then in chat give:
- **Bottom line** in 2-3 sentences: units and dollars returned, overall return rate, the top themes by cost, and the share of returns with a fixable cause.
- A short table of the top 5 fixable causes: SKU, theme, units, estimated cost, owner, one customer quote.
- SKUs flagged "High vs your range", with their top theme.
- What share of lines were placed from customers' own comments. If it is low, say the picture rests on reason codes and recommend making a comment or a specific reason required in their returns portal.
- The 3-4 caveats that matter most for *this* result, not all of them. For example: a big Changed mind or No reason share hides problems customers didn't explain; return and sales periods must match.
- The "What this skill does not include" questions from the memo's last section, framed as what a deeper analysis would answer. Don't oversell.

Offer to rerun with a different goal, and explain they can reclassify any line on Returns_Classified or edit owners on Taxonomy themselves.

## What this skill does not include

- **Return fraud or abuse detection**: wardrobing, empty boxes, switched items, serial returners. Every return is taken at face value.
- **Disposition decisions**: whether each returned unit should be restocked, refurbished, liquidated or destroyed, and what each route recovers. Value lost is one flat share.
- **Return policy design**: return windows, fees, exchange-first flows, keep-it refunds.
- **Search and cart-abandonment signals**, or any demand signal from before purchase. This skill reads only what customers say after buying, and does not feed returns, search or cart data into a forecast or plan.

## Style
- Plain language. Explain jargon the first time: return rate (units returned / units sold over the same dates), reason code vs customer comment, disposition.
- Quote customers exactly; never paraphrase a comment into something it didn't say.
- Never present a theme as a proven root cause. Use "customers say", "points to", "worth checking with the supplier / warehouse".
- Don't invent benchmarks. If asked whether a return rate is "good", compare it with the rest of their range and their own channels, not an industry figure.
- Keep their data in their workspace. Don't send it anywhere.
