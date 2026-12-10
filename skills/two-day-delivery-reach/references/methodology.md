# Methodology: 2-Day Delivery Reach

One row per package. Dates are the ship date and the delivery date from tracking. No cost data is used.

## Per package (Package_Results)

```
Speed tier             = Service_Map lookup (Ground, Economy, 3-Day, 2-Day, Overnight, Other)
State                  = state column if filled, else ZIP3 lookup on the Regions tab
Business days transit  = NETWORKDAYS(ship date, delivery date) - 1       (weekends excluded, holidays not)
                         Shipped Monday, delivered Wednesday = 2
Within 2-day target    = transit <= 2-day target (Assumptions)
Within promise         = transit <= promise days (Brand_Profile)
Premium                = tier is 3-Day, 2-Day or Overnight
Premium you chose      = premium and the customer did NOT pay for faster shipping
Premium customer paid  = premium and marked Y in "Customer chose faster shipping?"
```

## Per lane: ship-from + zone (Zone_Reach)

```
Ground packages with a delivery date  = count, tier Ground
Share within 2-day target             = ground within target / ground with a date
Share within promise                  = ground within promise / ground with a date
Basis                                  = Measured if ground with a date >= minimum (default 10), else Rule of thumb
Ground reaches in 2 days               = Measured: share within 2 days >= threshold
                                          Rule of thumb: zone <= highest zone ground reaches in 2 days (default 3)
Ground reaches within promise          = Measured: share within promise >= threshold
                                          Rule of thumb: zone <= 3 (2-day promise), 5 (3-day promise), any zone (4+ days)
```

Threshold = the strictness answer: 80%, 85% or 95%. Template default 85% if not answered.

## Per order (Orders)

```
Ship-from, state, region, channel = first package's
Zone              = farthest package's zone
Days to deliver   = slowest package; only when every package has a delivery date
Within 1 / 2 / 3 days, within promise = days to deliver <= that many business days
Days past promise = MAX(0, days to deliver - promise)
Ground reaches in 2 days = Zone_Reach lookup for ship-from + zone
Hit 2 days using premium you chose = within 2 days AND at least one premium package you chose
...and ground can't reach in 2 days = the above AND the lane's ground reach in 2 days is No
                                       (these orders rely on premium service for their speed)
```

## Summary and By_State

- Speed shares = Yes / orders with a delivery date for every package.
- Orders where ground reaches in 2 days = share of orders going to a lane that ground covers in 2 days from the node they shipped from. This is the 2-day reach the current warehouses give on plain ground, whichever service was actually used.
- Gap = share actually delivered in 2 days minus ground reach. A large positive gap means premium services, or lucky lanes, carry the 2-day share.
- "How long orders took" counts orders by business days to deliver (0 to 5, then 6+), with a running total.
- By_State ranks states by orders that took longer than 2 business days. The memo lists states with at least the minimum number of orders with delivery dates (default 10).
- Regions are US Census regions; Alaska, Hawaii, territories and military mail are grouped as "Outside lower 48".

## How the brand's answers change parameters

| Answer | Effect |
|---|---|
| Promise 2 / 3 / 3-5 / 5+ business days | Promise days 2 / 3 / 5 / 7; rule-of-thumb reach within promise: zone 3 / zone 5 / all / all |
| Strictness 80% / 85% / 95% | Share of a lane's ground packages that must arrive in time before ground "reaches" it |
| Customers can pay for speed, export marks it | Marked packages counted as the customer's choice, not as premium you chose |
| Customers can pay for speed, export doesn't mark it | Premium you chose is overstated; the memo says so |

## Defaults and where they come from

| Assumption | Default | Source |
|---|---|---|
| 2-day target | 2 business days | Definition used for the "2-day" share |
| Strictness threshold | 85% | Used when the strictness question isn't answered |
| Minimum ground packages to measure a lane | 10 | Below this a lane uses the rule of thumb |
| Rule-of-thumb ground reach | Zone 3 in 2 days, zone 5 in 3 days | Rough rule for UPS / FedEx ground from one origin, as of Nov 2026. Used only when a lane has too few delivery dates. Replace with the carrier's time-in-transit map; carriers re-time their networks |
| Minimum orders to rank a state | 10 | Keeps tiny states off the top of the list |
| ZIP3 to state | USPS 3-digit prefixes | Approximate where a prefix crosses a state line; a state in the export always wins |

## Glossary

- **Zone**: the carrier's distance band between the ship-from ZIP and the destination. Zone 2 is local, zone 8 is across the lower 48.
- **Lane**: one ship-from location to one zone.
- **Speed tier**: Ground, Economy (slower hand-off services), 3-Day, 2-Day, Overnight. The last three are premium.
- **Business days in transit**: weekdays from ship date to delivery date, not counting the ship date.
- **Ground reach**: whether plain ground from a warehouse gets packages to a zone within the target, reliably enough to meet the strictness threshold.
