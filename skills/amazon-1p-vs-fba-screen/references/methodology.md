# Methodology: Amazon 1P vs FBA ASIN Screen

All figures are per unit, from the last 90 days, unless stated otherwise. "Price" means the average selling price (ASP) = product sales / units sold.

## FBA side (what you keep today)

```
Amazon fees per unit = price x referral % + FBA fulfillment fee
                     + (storage + inbound placement + AWD + other Amazon fees) / units
FBA profit per unit  = price - Amazon fees per unit
                     - (freight into AWD/FBA + advertising + returns) / units
                     - landed cost
FBA margin           = FBA profit per unit / price
```

## 1P side (what you would keep as a vendor)

```
Cost price           = Amazon's offered cost price, if entered
                       else price x (1 - expected front margin)
Allowances           = co-op + damage + other allowances           (% of cost price)
Cost of waiting      = cost price x cost of money x payment days / 365
1P profit per unit   = cost price x (1 - allowances - chargebacks)
                     - cost of waiting
                     - freight to Amazon (today's freight per unit x multiplier)
                     - advertising (today's ad spend per unit x 1P ad ratio)
                     - landed cost x (1 + own warehousing %)
1P margin            = 1P profit per unit / price
Gap                  = 1P margin - FBA margin                         (margin points)
```

FBA storage, AWD, placement and referral fees disappear in 1P. Your own warehousing appears instead, because you hold stock until Amazon raises a purchase order.

## Amazon's side (the CRaP check)

Amazon retail has to make money on the item too. If it can't, it tends to suppress the item, stop ordering it, or demand a lower cost price.

```
Amazon's fulfillment cost ≈ FBA fees (fulfillment + storage + placement) x 0.9
Amazon's profit %         = (price - cost price x (1 - allowances) - Amazon's fulfillment cost) / price
CRaP risk = High    if Amazon's profit % < minimum (default 5%)
          = Medium  if within 5 points of the minimum, or value density < $15 per cubic foot
          = Low     otherwise
```

## Break-even and the "win-win" test

```
Break-even cost price = (FBA profit per unit + 1P freight + 1P ads + landed cost x (1 + warehousing %))
                        / (1 - allowances - chargebacks - cost of money x days / 365)
Max Amazon margin     = 1 - break-even cost price / price
Win-win price exists? = Yes if Amazon's profit % at the break-even cost price >= its minimum
```

The max Amazon margin is the seller's negotiating line. If Amazon asks for more front margin than this, FBA keeps more per unit. If there's no win-win price, no cost price works for both sides.

## Verdict rules (applied in order)

1. Required data missing → **Insufficient data**
2. CRaP risk High → **Stay FBA**
3. Units in 90 days < minimum (default 300) → **Stay FBA**
4. Channel price conflict and the seller treats channel pricing as protected → **Stay FBA**
5. Gap ≥ hurdle:
   - with Medium CRaP risk, a channel conflict, or a cash constraint → **Borderline**
   - otherwise → **1P candidate**
6. 0 ≤ gap < hurdle → **Borderline**
7. Gap < 0 → **Stay FBA**

If FBA margin is negative, the reason adds: fix pack size, fees or ads first.

## How the seller's answers change parameters

| Answer | Effect |
|---|---|
| Hurdle choice 0-2 / 3-5 / 6+ points | Base hurdle 2% / 4% / 7% of price |
| Price control Critical / Important | Hurdle +2 / +1 point; Critical also makes channel conflicts deal-breakers |
| Other channels need protection = Yes | Channel conflicts become deal-breakers |
| Uncomfortable with PO swings | Hurdle +1 point |
| Goal = Volume growth | Hurdle -1 point |
| Ops readiness Ready / Partly / Not yet | Chargebacks 2% / 3% / 4% of cost price |
| Cost of money | Used for payment-terms cost; +5 points if terms would strain cash; +3 if cash flow is the top goal |
| Can't fund vendor terms | No ASIN rated above Borderline |
| Expected volume lift | Dollar totals only. Never changes a verdict. |

## Glossary

- **1P / Vendor Central**: you sell to Amazon at a cost price; Amazon owns the retail price and listing.
- **3P / FBA**: you sell to customers on Amazon and pay fees for fulfillment.
- **Front margin**: Amazon's markup expressed as (retail price - cost price) / retail price.
- **Co-op / allowances**: deductions Amazon takes from invoices for marketing, damage, freight and similar.
- **Chargebacks**: fines for operational non-compliance (late ASNs, labeling, shortages).
- **CRaP**: "Can't Realize a Profit". Amazon's term for items it loses money selling.
- **AWD**: Amazon Warehousing and Distribution, Amazon's upstream bulk storage.
- **Value density**: price per cubic foot of packaged item. Low values make fulfillment costs dominate.
