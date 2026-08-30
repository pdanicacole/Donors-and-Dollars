# Methodology

Every decision in this model, and why it was made that way.

## Why RFM at all

RFM has been in use since direct mail catalog retailers formalized it in the 1990s. It survived because it needs almost no data, it is auditable by a non-technical person, and it consistently outperforms the two things most nonprofits actually do instead: sorting by lifetime giving, and sorting by most recent gift.

Sorting by lifetime giving finds people who were generous once. Sorting by recency finds people who are warm but may be worth $20. RFM finds the intersections, and the intersections are where the money is.

It is a descriptive model. It reports behavior. It does not predict, and it should not be presented to a board as if it does.

## Recency

**Measured as:** days between the As-Of Date and the donor's most recent gift.

**Scored on:** quintiles of the file itself, reversed. Fewer days earns a higher score.

Recency is the strongest single predictor of the next gift in nearly every direct response dataset ever published, which is why it carries equal weight here despite being the simplest of the three measures.

Quintiles are used rather than fixed day thresholds because recency distributions differ enormously by organization. A monthly-giving-heavy file and an event-driven file have completely different recency curves, and a hardcoded "lapsed at 13 months" rule is wrong for at least one of them.

## Frequency

**Measured as:** count of lifetime gifts.

**Scored on:** fixed bands, editable on the Settings tab. Default: 10 or more gives a 5, 5 to 9 gives a 4, 3 to 4 gives a 3, 2 gives a 2, 1 gives a 1.

This is the one place the model breaks from quintile scoring, and it is a deliberate choice.

In most nonprofit files, single-gift donors make up somewhere between 30 and 60 percent of all constituents. When one value occupies more than a fifth of the distribution, quintile boundaries stop being meaningful. You end up with donors who gave once landing in three different score buckets depending on where the tie-breaking falls, and with a "4" and a "5" separated by a single gift. The scores look rigorous and mean nothing.

Fixed bands are less elegant and more honest. They are also visible and editable, so an organization whose file looks different can change them in one cell instead of arguing with the model.

## Monetary

**Measured as:** total lifetime hard-credit giving.

**Scored on:** quintiles of the file.

Lifetime giving is used rather than average gift or largest gift because it captures both generosity and duration, and because it is the number a gift officer will be asked about first.

Average gift is available on the RFM Engine tab as an unscored reference column. Largest gift is used separately to calculate upgrade asks on the Tier 1 tab.

## Segment assignment

The nine segments come from a single nested IF formula on RFM Engine column O. The rules are evaluated in order, and the first match wins.

| Order | Rule | Segment |
|---|---|---|
| 1 | R≥4 and F≥4 and M≥4 | Champions |
| 2 | R≥4 and F=1 | New Donors |
| 3 | R≥4 and M≥4 | Recent High Value |
| 4 | R≥3 and F≥4 | Loyal Donors |
| 5 | R≤2 and F≥3 and M≥4 | At Risk High Value |
| 6 | R≤2 and M≥4 | Lapsed High Value |
| 7 | R≤2 and F≥2 | Lapsing |
| 8 | R=1 | Dormant |
| 9 | anything remaining | Occasional Recent |

Order matters. New Donors is evaluated before Recent High Value so that a first-time $10,000 donor is treated as a new donor with a second-gift problem rather than as an established major donor, which is the mistake that loses them.

Nine segments is a deliberate ceiling. The canonical RFM grid has 125 cells and the common published version has eleven segments. Anything past about nine stops mapping to distinct actions a development shop can actually staff, and unmappable segments get ignored.

The rules are one visible formula rather than a lookup table because they are the part most likely to need changing, and a development director should be able to read them without opening a script.

## Tier 1 mid-level definition

A donor lands on the Tier 1 Pipeline tab when all three are true:

- lifetime giving at or above the floor (default $1,000)
- lifetime giving at or below the ceiling (default $25,000)
- R score at or above the minimum (default 2)

The ceiling exists so the tab does not fill up with donors who belong in a major gift portfolio. The recency minimum exists so it does not fill up with people who stopped giving during a previous administration.

All three thresholds are Settings inputs. The defaults are starting points, not benchmarks. Mid-level means something different at a $500,000 organization than at a $50,000,000 one, and the right way to set the floor is to look at your own giving distribution rather than to copy a number from a webinar.

**Sub-segments** split the list by readiness:

| Condition | Sub-segment |
|---|---|
| R≥4 and F≥3 | Upgrade Ready |
| R≥4 and F≤2 | Warm, Shallow History |
| R=3 | Steady |
| R≤2 | Re-Engage First |

**Suggested ask** = largest previous gift × upgrade multiplier, rounded up to the nearest increment. Default multiplier is 1.5x and the default increment is $250.

The multiplier is applied to the largest previous gift rather than the most recent or the average because upgrade research consistently finds that a donor's demonstrated capacity ceiling is the better anchor. The output is a conversation starter. No formula knows that a donor just put a second child through college.

## Known limitations

**Ties at quintile boundaries.** Where many donors share the same value, the split between two scores can be arbitrary. This is inherent to quintile scoring and is most visible on Monetary in files with heavy round-number giving.

**Small files.** Below roughly 300 donors, quintiles get noisy enough that the scores stop carrying much information. Fixed bands are the better approach at that scale.

**No time weighting.** A donor who gave twelve gifts across twelve years and one who gave twelve gifts across two years both score F=5. Velocity is not modeled.

**No channel or campaign attribution in scoring.** Fund, appeal, and channel are carried on the Gift Data tab and are available for filtering, but they do not affect scores.

**No household roll-up.** Each constituent ID is scored independently.

## Sample data

The included file is generated from nine behavioral archetypes with weights chosen to approximate the shape of a small-to-midsize donor file: a large one-time base, a thin mid-level tier, and a very small major donor tier. Gift amounts are drawn from a right-skewed distribution within each archetype's band and rounded the way people actually give. Roughly a third of gifts are shifted into November and December to reproduce year-end seasonality.

The generator is seeded, so the same seed produces the same file every time.

It is a plausible file, not a real one. It is there so the model can be evaluated without anyone having to hand over donor data, and its distributions should not be cited as sector benchmarks.
