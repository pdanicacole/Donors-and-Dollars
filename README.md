# RFM Donor Segmentation Engine

A working Recency / Frequency / Monetary scoring model for nonprofit donor files, built in Excel so a development team can actually use it without a data warehouse, a consultant, or a CRM upgrade.

Ships with a synthetic donor file so you can open it and see the whole model running before you put your own data anywhere near it.

---

## The problem this solves

Most small and midsize nonprofits know their top donors and their lapsed donors. What they cannot usually answer is the middle: who is quietly giving every year at $250, who used to give $5,000 and stopped fourteen months ago, and which forty people are one conversation away from a mid-level gift.

That information is already sitting in the gift table. It just needs to be scored.

RFM is the oldest and most durable way to do that. This repository is a complete, transparent implementation of it. Every calculation is a visible spreadsheet formula. There is no black box and nothing to trust on faith.

## What is in here

```
├── workbook/
│   └── RFM_Donor_Segmentation_Engine.xlsx   the model, seeded with synthetic data
├── data/
│   ├── donors_synthetic.csv                 1,200 invented constituent records
│   └── gifts_synthetic.csv                  6,699 invented gift transactions
├── scripts/
│   ├── generate_synthetic_donors.py         builds the sample data (stdlib only)
│   └── build_workbook.py                    builds the workbook from the CSVs
└── docs/
    └── METHODOLOGY.md                       scoring logic, segment rules, decisions
```

The workbook has six tabs: **Read Me**, **Settings**, **Gift Data**, **RFM Engine**, **Segment Summary**, and **Tier 1 Pipeline**.

## Quick start

**To look at the model:** open `workbook/RFM_Donor_Segmentation_Engine.xlsx`. It is already populated. Start on Segment Summary.

**To run it on your own data:**

1. Export gifts from your CRM with at minimum: gift ID, constituent ID, gift date, gift amount.
2. Paste them over the Gift Data tab, keeping those four leading columns in place.
3. Paste your unique constituent list into columns A through C of the RFM Engine tab, then drag the formulas in columns D through P down to match.
4. Set the As-Of Date on the Settings tab to your export date.
5. Adjust the frequency bands and the mid-level range on Settings to fit your file.

**To regenerate the sample data:**

```bash
python scripts/generate_synthetic_donors.py --donors 1200 --seed 42 --as-of 2026-08-30
python scripts/build_workbook.py
```

The generator uses the standard library only, so there is nothing to install. The build script needs `openpyxl`.

## How the scoring works

Each donor gets three scores from 1 to 5.

| Score | Based on | Method |
|---|---|---|
| **R** | Days since most recent gift | Quintiles of your own file, reversed so recent means high |
| **F** | Lifetime gift count | Fixed bands set on the Settings tab |
| **M** | Lifetime giving | Quintiles of your own file |

Frequency deliberately does not use quintiles. In most nonprofit files, somewhere between a third and half of all donors have given exactly once, which means a quintile split on frequency produces boundaries that are statistically real and practically useless. Fixed, editable bands are the honest choice. The full reasoning is in [METHODOLOGY.md](docs/METHODOLOGY.md).

The three scores feed one visible formula that assigns a segment:

| Segment | What it means | What to do about it |
|---|---|---|
| Champions | Recent, frequent, high value | Steward hard, then ask for leadership or legacy |
| Loyal Donors | Consistent, modest | Convert to monthly sustainers |
| Recent High Value | Gave big, not often | Personal cultivation before the moment cools |
| New Donors | One recent gift | Fast, warm second-gift ask |
| At Risk High Value | Were generous, now slipping | Gift officer call, not an appeal |
| Lapsed High Value | High lifetime, gone quiet | Find out what changed |
| Lapsing | Multiple gifts, drifting | Reactivation series with a program story |
| Occasional Recent | Recent, shallow history | Low-cost nurture |
| Dormant | Long inactive | Suppress from most mail, test win-back annually |

## The Tier 1 Pipeline tab

Segmentation that stops at a chart does not raise money. The Tier 1 tab turns the model into a working list: every donor inside the mid-level range, with a suggested upgrade ask calculated from their largest previous gift, a sub-segment telling you whether they are ready for an ask or need re-engagement first, and columns for owner, outreach status, next action date, and notes.

The suggested ask is a starting point for a human conversation, not a target. The multiplier that produces it is a single editable cell.

## Assumptions and limitations

Stated plainly, because a model whose assumptions are buried is a model nobody should trust.

- **Scores are relative to your own file.** A 5 in a 900-donor file is not a 5 in a 90,000-donor file. These are not sector benchmarks.
- **Hard credit only.** Soft credits are not scored. If your organization credits both, add them to the gift file before scoring and expect household numbers to move.
- **Payments, not pledges.** Gift Data should contain realized payments. Pledge balances will overstate Monetary.
- **No household or organization roll-up.** Each constituent ID is scored on its own. Spouses giving separately will appear as two donors.
- **RFM is descriptive, not predictive.** It tells you what someone has done. It does not model likelihood to give, and it does not replace wealth screening or a gift officer's judgment.
- **The Tier 1 donor list is a snapshot.** Every other column on that tab is live. Re-running `build_workbook.py` refreshes the list.

## A note on the data

Every donor, gift, name, and address in this repository is invented. The sample file is generated by a seeded script from a set of behavioral archetypes, not derived from, anonymized from, or sampled from any real organization's data. No real constituent information appears anywhere in this repository.

That is deliberate. Donor data is among the most sensitive information a nonprofit holds, and "anonymized" exports have a long history of not being.

## Roadmap

- Python implementation of the same scoring logic for larger files
- Year-over-year segment migration tracking to show donors moving between segments
- Retention and LYBUNT / SYBUNT views built on the same engine
- Google Sheets port

## License

MIT. Use it, fork it, put it in front of your board.

## Author

**Princess D. Cole, PMP, CSM**
Development Operations Manager. I build donor data systems that scale nonprofit fundraising.

If you use this at your organization and something breaks or something works, I would like to hear about it. Open an issue.
