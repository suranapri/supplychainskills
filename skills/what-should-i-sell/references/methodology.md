# Methodology: What should I sell? (Push / Keep / Fix / Cut)

Sales figures are the last 12 months unless stated. Stock figures are a snapshot as of the run date. All money is at landed cost unless stated.

## Per channel (Channel_View)

```
Landed cost of units sold = units sold x landed cost per unit
Unattributed ads share    = unattributed ad spend x channel-row revenue / total revenue
Contribution              = net revenue - landed cost of units sold - channel fees
                          - fulfillment & shipping - attributed ads - unattributed ads share - returns
Contribution margin       = contribution / net revenue
```

A SKU can make money on Shopify and lose it on Amazon. The SKU's "Channels losing money" count and the memo's Fix list name where.

## Per SKU (SKU_Results)

```
Product margin %        = (revenue - units x landed cost) / revenue        (is the product itself healthy?)
Contribution            = sum of channel contributions
Inventory value         = units on hand x landed cost
Carrying cost           = inventory value x carrying rate                  (cost of money + holding %)
SKU overhead            = fixed amount per live SKU per year               (from the profile)
Net profit              = contribution - carrying cost - SKU overhead
Trend                   = units last 3 months / units same 3 months last year - 1   (blank = treated as flat)
Weekly rate             = units last 3 months / 13
Weeks of cover          = (on hand + on order) / weekly rate               (999 if stock but no sales)
Aged share              = units older than 180 days / units on hand
Overstocked             = weeks of cover > overstock threshold, or aged share >= aged threshold
Excess units            = on hand + on order - target weeks x weekly rate  (all of it if no sales)
GMROI                   = product margin $ / inventory value
Profit class            = A if the SKU falls within the top 80% of positive net profit, B to 95%, C the rest, Loss if negative
```

## Verdict rules (applied in order; the first that fits decides)

1. Landed cost missing, or on-hand blank → **Insufficient data**
2. Launched fewer than 6 months ago → **Too new**
3. No sales in 12 months → **Cut** (Protected → **Fix**)
4. Net profit < 0:
   - Protected → **Fix** (reprice, repack or recost)
   - Contribution ≤ 0 (loses money on every sale):
     - growing (trend ≥ +10%) and stance is not Aggressive → **Fix**
     - product margin ≥ fixable threshold and demand not falling → **Fix** (the leak is in fees, fulfillment, ads or returns)
     - otherwise → **Cut**
   - Contribution > 0 (pays its own variable costs, but not stock and overhead):
     - demand falling (trend ≤ -20%) → **Cut**
     - overstocked → **Fix** (too much stock; sell down, reorder to target)
     - growing and stance is not Aggressive → **Keep** (small but growing)
     - otherwise → **Cut** (too small to justify the overhead)
5. Contribution margin < thin-margin threshold → **Fix**
6. Contribution margin ≥ push threshold and trend ≥ push trend → **Push**
7. Otherwise → **Keep** (with "reorder smaller" if demand is falling)

If any channel loses money, the reason adds how many.

## Inventory action (separate from the verdict)

| Situation | Action |
|---|---|
| Too new | Watch: build history |
| Cut | Stop reorders; clear units on hand; cancel open POs; delist once stock is gone |
| Overstocked | Pause reorders; excess above target cover shown in units and $ (or: clear aged units) |
| Push or Keep with cover below lead time + buffer | Reorder before pushing |
| Fix | Hold reorders to minimum until fixed |
| Otherwise | No change |

"Cash to free up" on the Summary = stock at cost in Cut SKUs + excess stock at cost on everything else.

## How the brand's answers change parameters

| Answer | Effect |
|---|---|
| Goal = Profit | Push threshold +5 pts (default 20% → 25%) |
| Goal = Growth | Push threshold -3 pts; thin-margin threshold -2 pts |
| Goal = Cash | Carrying rate +5 pts; overstock threshold capped at 20 weeks |
| Goal = Simpler range | SKU overhead x 1.5 |
| Cost of money | Added to the holding % to make the carrying rate |
| SKU overhead Low / Medium / High | $500 / $1,500 / $3,000 per SKU per year |
| Lead time | Low-cover warning below lead time + 4 weeks |
| Cut stance Cautious / Balanced / Aggressive | Loss-makers rated Fix if product margin ≥ 35% / 40% / 50%; Aggressive also stops sparing growing loss-makers |
| Protect = Y on a SKU | Never cut; rated Fix if it loses money |

## Glossary

- **Contribution margin**: what a sale leaves after every variable cost (product, channel fees, fulfillment, ads, returns), as a % of revenue.
- **Product margin**: revenue minus landed cost only. Healthy product margin with poor contribution means the problem is the channel, not the product.
- **Carrying cost**: the yearly cost of holding stock: cost of money tied up, storage, insurance, shrink and obsolescence.
- **SKU overhead**: the fixed cost of keeping a SKU live: listings, photos, planning, cycle counts, minimum order commitments.
- **Weeks of cover**: how many weeks current stock (plus open POs) lasts at the current sales rate.
- **GMROI**: gross margin return on inventory: product margin dollars earned per dollar of stock.
- **Profit curve** (or "whale curve"): cumulative profit by SKU from best to worst. It usually rises above 100% of total profit and then falls, because the tail gives profit back.
