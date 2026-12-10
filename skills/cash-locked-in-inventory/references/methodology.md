# Methodology: Cash locked in inventory

Stock figures are a snapshot as of the run date. The sales rate is the last 90 days. All stock values are at landed cost unless stated.

## Per SKU (SKU_Results)

```
Units on hand            = sum of units on hand across all locations
Share over 180 days      = (units aged 181-365 + units aged over 365) / units on hand
Inventory at cost        = units on hand x landed cost
Sales rate (per day)     = units sold last 90 days / 90
Days of inventory        = units on hand / sales rate                  (9999 if stock but no sales)
Target cover (days)      = (supplier lead time + safety buffer weeks) x 7   (lead time from SKU_Master; blank = your typical lead time)
Units above target       = on hand + on order - target cover x sales rate   (all of it if no sales)
Excess on order          = the smaller of units on order and units above target   (open POs absorb the excess first)
Excess on hand           = units above target - excess on order
Carrying cost of excess  = excess on hand x landed cost x carrying rate (cost of money + holding %)
```

## Stock band (applied in order)

1. Landed cost, net price or 90-day units missing → **Insufficient data**
2. Nothing on hand → **No stock**
3. No sales in 90 days, or days of inventory above the dead-stock days (default 365) → **Dead**
4. Days of inventory above the slow-stock days (default 180), or share over 180 days at or above the aged threshold (default 50%) → **Slow**
5. Any excess on hand → **Excess**
6. Otherwise → **Healthy**

## The call, for the excess on hand

Three options are valued, each as cash back net of selling and carrying cost:

```
Months to sell at full price  = excess on hand / sales rate / 30.4
Months to sell at markdown    = months at full price / markdown sales multiple
Hold        = excess x net price x (1 - selling costs %) - excess at cost x carrying rate x months at full price / 12 / 2
Mark down   = excess x net price x (1 - markdown %) x (1 - selling costs %) - excess at cost x carrying rate x months at markdown / 12 / 2
Liquidate   = excess at cost x liquidation recovery %
```

The carrying cost is halved because the pile shrinks steadily as it sells.

Hold is only possible if it sells within the longest wait (6 / 12 / 18 months for goal Free up cash / Balance / Protect margin); Mark down likewise. Liquidate is always possible. Rules in order:

1. Insufficient data → no call
2. Launched fewer than 3 months ago → **Too new**
3. Nothing on hand → **Cut PO** if open POs are above target, else **No stock**
4. No excess on hand → **Cut PO** if open POs are above target, else **No action**
5. Protected → **Hold (protected)**
6. Hold possible and worth at least as much as Mark down (if possible) and Liquidate → **Hold** (pause reorders)
7. Mark down possible and worth at least as much as Liquidate → **Mark down**
8. Otherwise → **Liquidate**

Any excess on open POs is added to the action ("also reduce open POs by...").

Brand level: days of inventory = total stock at cost / total cost of units sold per day.

Supplier payment terms, deposits and the cash conversion cycle are not part of this screen. They are covered by the Supplier Terms & Cash Cycle skill.

## How the brand's answers change parameters

| Answer | Effect |
|---|---|
| Goal = Free up cash | Longest wait 6 months; carrying rate +5 pts |
| Goal = Balance cash and margin | Longest wait 12 months |
| Goal = Protect margin | Longest wait 18 months |
| Cost of money | Added to the holding % to make the carrying rate |
| Lead time | Used for SKUs with no lead time on SKU_Master |
| Markdown depth | Discount used in the Mark down option |
| Liquidation recovery | % of landed cost a liquidator pays |
| Protect = Y on a SKU | Never marked down or liquidated |

## Glossary

- **Target cover**: how much stock you need on hand to keep selling until the next order arrives: lead time plus a safety buffer.
- **Excess**: stock (or open orders) above target cover.
- **Days of inventory**: how many days today's stock lasts at the current sales rate.
- **Carrying cost**: the yearly cost of holding stock: cost of money tied up, storage, insurance, shrink and obsolescence.
- **Liquidation**: selling stock in bulk to an off-price buyer for a fraction of cost, in exchange for cash now.
