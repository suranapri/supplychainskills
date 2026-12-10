# Methodology: Tariff & Landed Cost Scenarios

All money is per unit unless stated. Units and prices are the brand's own 12-month figures and are held constant in every scenario. Duty rates are the brand's inputs: nothing is looked up, checked or classified.

## Landed cost per unit (Landed_Cost)

```
Total duty rate   = general duty rate + additional tariffs
Duty per unit     = factory / FOB cost x total duty rate
Landed cost       = factory / FOB cost + inbound freight + duty per unit
                  + brokerage & entry fees + receiving & storage
Change vs today   = landed cost in the scenario - landed cost today   ($ and %)
Flag              = "Landed cost up X%" when the change is at least the flag % (default 5%)
```

Duty is charged on the factory / FOB cost, which is usually close to the declared customs value. If the brand's broker declares a different value (assists, royalties, a different Incoterm), that value belongs in the FOB column. Rates are added together, as stacked tariffs usually are. If a broker computes a stack differently, enter the effective combined rate as the additional tariff.

## Per SKU per channel per scenario (Channel_Margins)

```
Channel fees per unit          = net selling price x channel fee %
Contribution per unit          = price - landed cost - channel fees - fulfillment - other variable cost
Contribution margin            = contribution per unit / price
Contribution, 12m              = contribution per unit x units
Change vs today, 12m           = (contribution per unit - today's contribution per unit) x units
Break-even price               = (landed cost + fulfillment + other) / (1 - channel fee %)
Price to keep today's margin   = (landed cost + fulfillment + other) / (1 - channel fee % - today's margin)
Price with pass-through        = price + pass-through share x max(0, landed cost - today's landed cost)
Contribution with pass-through = same formula at the new price, units unchanged
Status                         = Loses money if contribution per unit < 0;
                                 Below floor if margin < the brand's floor; otherwise OK
```

Break-even and "price to keep today's margin" account for the channel fee rising with price.

## Scenario rules (Scenarios tab of the input)

Every scenario starts from today's inputs for each SKU. Rows with the same scenario name are applied top to bottom. A row applies to a SKU when:

- **Applies to origin** is blank, "All", or equals the SKU's country of origin today (not case-sensitive), and
- **Applies to SKUs** is blank or lists the SKU.

Each matching row then, in this order:

1. sets the additional tariff to **Set additional tariffs to** (if given)
2. adds **Change additional tariffs by** (percentage points, may be negative)
3. sets the general duty rate to **Set general duty rate to** (if given)
4. changes the country of origin to **Move to origin** (label only; the rates in that row carry the effect)
5. multiplies the factory cost by (1 + **Factory cost change**)
6. adds **Freight change per unit**

Rates below zero are floored at 0%. Brokerage, entry and storage fees per unit stay as entered.

## Scenario totals (Summary)

```
Contribution, 12m            = sum over SKU-channels
Change vs today              = scenario contribution - today's contribution
Hit in the first 12 months   = change x max(0, 12 - months of stock already landed) / 12
Change with pass-through     = sum of contribution with pass-through - today's contribution
```

The first-12-month figure reflects that stock on hand or on the water already paid today's duty. It is a simple pro-rata, not a month-by-month sell-through.

## How the brand's answers change parameters

| Answer | Effect |
|---|---|
| Pass-through: None / About half / Most / All | 0% / 50% / 80% / 100% of any landed cost increase added to price in the pass-through columns. Prices are not cut when costs fall |
| Months of stock already landed | First-12-month hit = (12 - months) / 12 of the yearly change, capped between 0 and 12 months |
| Margin floor | SKU-channels below it are flagged "Below floor" |
| Rate source | If rates are estimates rather than entry summaries, the memo says so in the bottom line |

## Glossary

- **Landed cost**: everything it costs to get one unit from the factory into your warehouse, ready to sell.
- **Factory / FOB cost**: the price paid to the supplier, with the goods loaded at the origin port. Usually the value duty is charged on.
- **General duty rate**: the normal duty rate for the product's HTS code (often called the MFN or column 1 rate).
- **Additional tariffs**: extra duties stacked on top of the general rate for certain origins or products.
- **HTS code**: the classification code that sets the duty rate. Only a broker or customs ruling can confirm it.
- **Contribution margin**: what a sale leaves after every variable cost, as a % of the selling price.
- **Pass-through**: the share of a cost increase that you add to your selling price.
