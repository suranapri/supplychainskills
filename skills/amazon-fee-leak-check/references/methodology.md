# Methodology: Amazon Fee Leak Check

Inventory and sales figures are a snapshot from the FBA Inventory report as of the run date. Dimensions and fees are from the Fee Preview report. Every $ figure is per year at today's levels unless stated.

## Fee rates (Assumptions tab)

US 2026 FBA rate card, checked 21 Nov 2026. Source: Amazon Seller Central US fee pages, as summarized at amzprep.com/amazon-fba-fees. 2027 changes: novadata.io/resources/news/amazon-2027-fba-fee-changes-us.

| Fee | Rate used |
|---|---|
| Monthly storage, standard-size | $0.78 per cu ft Jan-Sep, $2.40 Oct-Dec |
| Monthly storage, oversize (bulky, extra-large) | $0.56 per cu ft Jan-Sep, $1.40 Oct-Dec |
| Aged surcharge, 181-270 days | $0.50 per cu ft per month (Amazon: $0.50 / $1.00 / $1.50 by 30-day step; lowest used, so a floor) |
| Aged surcharge, 271-365 days | $5.45 per cu ft per month (Amazon: $5.45 / $5.70 / $5.90; lowest used) |
| Aged surcharge, 366-455 days | $6.90 per cu ft per month, minimum $0.30 per unit |
| Aged surcharge, 456+ days | $7.90 per cu ft per month, minimum $0.35 per unit |
| Low-inventory-level fee | Per unit shipped while under 28 days of supply, by size tier and band (under 14 / 14-20 / 21-27 days): small standard $0.89 / $0.63 / $0.32; large standard up to 3 lb $0.97 / $0.70 / $0.36; large standard 3-20 lb $1.11 / $0.87 / $0.47; small bulky $1.85 / $1.02 / $0.51; large bulky $2.09 / $1.15 / $0.57 |
| Fuel and logistics surcharge | 3.5% on fulfillment fees since 17 Apr 2026 |

Exemptions modelled: clothing, shoes, bags, jewelry and watches skip the 181-270 day aged tiers; Professional sellers in their first 365 days on FBA skip the low-inventory-level fee.

**From 1 Feb 2027** Amazon folds the aged surcharge into a single age-based monthly storage fee, ends the storage utilization surcharge, and applies the low-inventory-level fee only under 28 days of supply measured on shipments four weeks before and after the assessment date. Until the 2027 rate card is entered on the Assumptions tab, the 2026 rates are a proxy.

## Size tier (US, 2026, unit weight)

| Tier | Weight | Longest | Median | Shortest | Length + girth |
|---|---|---|---|---|---|
| Small standard | ≤ 1 lb | ≤ 15 in | ≤ 12 in | ≤ 0.75 in | |
| Large standard (split at 3 lb for the low-inventory fee) | ≤ 20 lb | ≤ 18 in | ≤ 14 in | ≤ 8 in | |
| Small bulky | ≤ 50 lb | ≤ 37 in | ≤ 28 in | ≤ 20 in | ≤ 130 in |
| Large bulky | ≤ 50 lb | ≤ 59 in | ≤ 33 in | ≤ 33 in | ≤ 130 in |
| Extra-large | anything bigger or heavier | | | | |

Length + girth = longest + 2 x (median + shortest). Amazon uses shipping weight (including dimensional weight) for some tiers, so borderline SKUs should be checked in the FBA Revenue Calculator. Standard tiers are stored at the standard-size rate; bulky and extra-large at the oversize rate.

## Per SKU (SKU_Results)

```
Unit volume (cu ft)        = Amazon longest x median x shortest / 1,728
Storage per cu ft per year = 9 x off-peak rate + 3 x Q4 peak rate          (standard or oversize)
Units per day              = units shipped last 30 days / 30
Days of supply             = units available / units per day                (999 if stock but no sales)
Units per year             = units shipped last 90 days x 4

Aged surcharge per month   = units 181-270 x volume x rate (0 for clothing etc.)
                           + units 271-365 x volume x rate
                           + units 366-455 x max(volume x rate, per-unit minimum)
                           + units 456+    x max(volume x rate, per-unit minimum)
                             (Amazon's own estimate from the FBA Inventory report replaces this if entered)
Aged surcharge per year    = per month x 12
Months to clear aged units = aged units / (units shipped last 90 days / 3)

Target days of supply      = max(goal days, lead time + 28)     goal days: Margin 45, Growth 60, Cash 35
Excess units               = max(0, available + inbound - target days x units per day)   (all of it if no sales)
Storage on excess per year = excess units x volume x storage per cu ft per year

Low-inventory fee per year = fee charged last 90 days x 4, if entered
                           = otherwise: rate(size tier, days-of-supply band) x units shipped last 30 days x 12,
                             only while days of supply < 28 and the seller is not exempt
Units to send              = target days x units per day - available - inbound   (only when under 28 days)

Size check                 = "Check" if any Amazon side exceeds yours by more than the tolerance (0.5 in),
                             Amazon weight exceeds yours by more than 0.1 lb, or the size tiers differ
Extra storage (size)       = max(0, Amazon volume - your volume) x units available x storage per cu ft per year
Extra fulfillment fee      = max(0, fee charged - fee at your dimensions) x (1 + fuel surcharge) x units per year
                             (only where the fee at your dimensions is entered)

Avoidable fees per year    = aged + excess storage + low-inventory fee + extra storage (size) + extra fulfillment fee
Biggest leak               = the largest of those five
```

The excess storage line and the size-tier storage line overlap slightly for an over-measured SKU that also has excess stock (the excess units are priced at Amazon's larger volume). The overlap is small next to the fee difference itself.

## Per shipment (Inbound_Shipments)

```
Cost of chosen option = placement fee + shipping cost
Cost of other option  = placement fee + shipping cost + extra prep or labor
Avoidable cost        = max(0, chosen - other)
Placement per year    = sum of avoidable cost x 12 / months of shipments listed
```

## Fix rules (What to do column)

| Situation | Fix shown |
|---|---|
| Aged surcharge and no sales in 90 days, or over 24 months to clear | Remove or liquidate the aged units |
| Aged surcharge, months to clear above the stance limit (Cautious 6 / Balanced 3 / Aggressive 1.5) | Promote or remove before the next surcharge tier |
| Aged surcharge, clears within the limit | Send no more until it clears |
| Excess units | Pause inbound; let AWD replenish in smaller lots / hold the rest at your warehouse or 3PL (by replenishment source) |
| Under 28 days of supply | Send the units needed to reach target cover |
| Low-inventory fee charged but supply now above 28 days | Keep supply above 28 days |
| Size check flagged | Ask Seller Support to re-measure |

## How the brand's answers change parameters

| Answer | Effect |
|---|---|
| Goal = Margin / Growth / Cash | Target days of supply at least 45 / 60 / 35 |
| Lead time to FBA | Target days of supply at least lead time + 28, so the next shipment lands before supply falls under 28 days |
| Replenishment source | Wording of the excess-stock fix |
| Removal stance Cautious / Balanced / Aggressive | Aged stock flagged for promotion or removal if it takes more than 6 / 3 / 1.5 months to sell |
| New to FBA (under 365 days) | Low-inventory-level fee set to zero |

## Glossary

- **Days of supply**: how many days the units available at FBA last at the last 30 days' sales rate.
- **Aged inventory surcharge**: Amazon's monthly charge, on top of storage, on units stored more than 180 days. It steps up sharply after 270 days.
- **Low-inventory-level fee**: a per-unit charge on units sold while a SKU has under 28 days of supply, because thin stock forces Amazon to ship from farther away.
- **Size tier**: the band Amazon puts a product in from its measured size and weight. It sets the fulfillment fee and whether storage is charged at the standard or oversize rate.
- **Placement option**: how Amazon splits an inbound shipment across fulfillment centers. A minimal split (one or few destinations) carries a placement fee; an Amazon-optimized split is free but means more destinations and freight.
- **Run rate**: the yearly cost if today's levels carry on unchanged.
