# Supply Chain Skills

Free, practitioner-tested AI skills for supply chain work at multi-channel e-commerce brands. Each skill is a folder you give to Claude. It asks a few questions about how your business works, checks your data, and gives you back a live Excel workbook and a short memo.

Created by [Priyanka Surana](https://www.linkedin.com/in/priyanka-surana-patni/).

Website: [supplychainskills.ai](https://supplychainskills.ai)

## The skills

| Skill | The question it answers |
|---|---|
| [Amazon 1P vs FBA Screen](skills/amazon-1p-vs-fba-screen) | Which ASINs might do better sold wholesale to Amazon (1P), and which should stay on FBA? |
| [What Should I Sell](skills/what-should-i-sell) | Which SKUs to push, keep, fix or cut, judged on true profit after every cost? |
| [Tariff Landed Cost Scenarios](skills/tariff-landed-cost-scenarios) | What does each tariff scenario do to landed cost and margin, by SKU and channel? |
| [Amazon Fee Leak Check](skills/amazon-fee-leak-check) | Which Amazon FBA fees are you paying that you could avoid? |
| [Cash Locked in Inventory](skills/cash-locked-in-inventory) | How much cash is tied up in stock, and what should you hold, mark down or liquidate? |
| [Weekly Supply Chain Scorecard](skills/weekly-supply-chain-scorecard) | How did supply chain do this week, and what needs a decision? |
| [Data Readiness Check](skills/data-readiness-check) | Is your product data good enough to make supply chain decisions? |
| [Return Reasons Decoder](skills/return-reasons-decoder) | Why are customers returning things, and what does each reason cost? |
| [Cover and Reorder Check](skills/cover-reorder-check) | Which SKUs are about to stock out, need reordering now, or are overstocked? |
| [Delivery Cost per Order](skills/delivery-cost-per-order) | What does each order cost to deliver, and where do you overpay? |
| [Supplier Terms and Cash Cycle](skills/supplier-terms-cash-cycle) | Do your supplier payment terms tie up cash before the stock sells? |
| [2-Day Delivery Reach](skills/two-day-delivery-reach) | How many customers get their order in 2 days, and where do you fall short? |

## What's in each skill

```
skills/<skill-name>/
  SKILL.md                    what the skill does and the steps Claude follows
  references/methodology.md   formulas, rules and glossary
  scripts/                    schema.py, make_template.py, analyze.py
  assets/                     blank input template + an illustrative sample file
```

## How to use a skill

1. Download the skill folder (or the whole repo).
2. Add it to Claude as a skill (claude.ai: Settings → Capabilities → Skills, or drop it in your Claude Code skills folder).
3. Ask Claude the question in plain words, e.g. "should we go 1P or stay on FBA?". Claude hands you the input template, or runs a demo on the sample file.
4. Fill the template from your own exports and give it back. You get a workbook with live formulas and a short memo.

Your data stays in your own Claude workspace. Sample files use fictional brands and made-up numbers.

## Good to know

- Results are a read of your own data to decide where to look harder, not financial, legal or tax advice.
- Rules of thumb and defaults are dated and editable on each workbook's Assumptions tab.
- The skills are built only on public information, with nothing confidential or proprietary from any employer. They are not affiliated with or endorsed by Amazon or any other company named.

## Download a ready-made zip

Each skill has its own page on [supplychainskills.ai](https://supplychainskills.ai) with a zip you can upload to Claude straight away, plus the input template and a sample file.

## Ideas and feedback

Want a skill that isn't here yet? Vote or suggest one at [supplychainskills.ai/build-next](https://supplychainskills.ai/build-next/). Issues and pull requests are welcome too.

## License

[MIT](LICENSE). Free to use, change and share.
