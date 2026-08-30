#!/usr/bin/env python3
"""
Synthetic donor and gift data generator.

Produces two CSV files that mimic the shape of a real nonprofit CRM export
(constituent file + gift transaction file) without containing any real
donor information. Every name, address, and gift in the output is invented.

Standard library only. No pip install required.

Usage:
    python generate_synthetic_donors.py
    python generate_synthetic_donors.py --donors 2500 --seed 7 --outdir ../data
"""

import argparse
import csv
import os
import random
from datetime import date, timedelta

# --------------------------------------------------------------------------
# Name and address pools. Deliberately generic and fictional.
# --------------------------------------------------------------------------

FIRST_NAMES = [
    "Alma", "Beatriz", "Cedric", "Dolores", "Elias", "Fatima", "Gregory", "Hana",
    "Ibrahim", "Josephine", "Kwame", "Lorna", "Marcus", "Nadia", "Oscar", "Priya",
    "Quentin", "Rosalind", "Samuel", "Thandiwe", "Ulysses", "Vera", "Wendell",
    "Ximena", "Yusuf", "Zora", "Adele", "Bernard", "Clarice", "Desmond", "Esperanza",
    "Franklin", "Genevieve", "Hollis", "Imani", "Julius", "Katarina", "Leonard",
    "Marisol", "Nathaniel", "Odessa", "Percival", "Rashida", "Solomon", "Tabitha",
    "Umberto", "Violet", "Winston", "Yolanda", "Zachariah",
]

LAST_NAMES = [
    "Abernathy", "Balogun", "Castellanos", "Delacroix", "Eastwood", "Fairbanks",
    "Guzman", "Holloway", "Ishikawa", "Jendayi", "Kowalski", "Lindqvist", "Marchetti",
    "Nakamura", "Okonkwo", "Pemberton", "Quintanilla", "Rasmussen", "Santoro",
    "Thibodeaux", "Ustinov", "Vasquez", "Whitlock", "Xiong", "Yamamoto", "Zeller",
    "Ashford", "Beaumont", "Calloway", "Dubois", "Ellsworth", "Fontaine", "Gallagher",
    "Hargrove", "Ivanova", "Jamison", "Kensington", "Larkspur", "Montgomery",
    "Nightingale", "Ortega", "Pickering", "Ravenscroft", "Sinclair", "Tremaine",
]

ORG_SUFFIX = [
    "Family Foundation", "Community Trust", "Charitable Fund", "Group LLC",
    "Partners", "Holdings", "Associates", "Enterprises",
]

CITIES = [
    ("Riverton", "IL", "60007"), ("Fairhaven", "IL", "60302"),
    ("Northbrook Park", "IL", "60062"), ("Lakemont", "IL", "60540"),
    ("Ashwood", "IL", "60148"), ("Cedar Hollow", "IN", "46312"),
    ("Millbrook", "WI", "53142"), ("Stonegate", "IL", "60169"),
    ("Harborview", "MI", "49022"), ("Westfield Grove", "IL", "60510"),
]

STREETS = [
    "Maple", "Oakhurst", "Sycamore", "Bellevue", "Ridgeline", "Kestrel",
    "Juniper", "Fairmount", "Windermere", "Larkspur", "Thornton", "Halcyon",
]

FUNDS = ["General Operating", "Housing Program", "Youth Services",
         "Capital Campaign", "Emergency Fund", "Education Program"]

APPEALS = ["Year-End Appeal", "Spring Appeal", "Giving Tuesday", "Gala",
           "Monthly Sustainer", "Board Solicitation", "Unsolicited",
           "Direct Mail Acquisition", "Email Campaign", "Peer-to-Peer"]

CHANNELS = ["Online", "Check", "Direct Mail", "Event", "Stock/DAF", "Recurring ACH"]

# --------------------------------------------------------------------------
# Donor archetypes.
#
# Each archetype defines the behavior pattern the RFM model should be able to
# detect. Weights control how common each pattern is. These roughly mirror the
# shape of a small-to-midsize nonprofit file: a large one-time base, a thin
# mid-level tier, and a very small major donor tier.
#
#   weight            share of the file
#   gifts             (min, max) lifetime gift count
#   amount            (min, max) typical single gift amount
#   recency_days      (min, max) days since most recent gift
#   tenure_days       (min, max) days since first gift
# --------------------------------------------------------------------------

ARCHETYPES = {
    "one_time_lapsed": {
        "weight": 30, "gifts": (1, 1), "amount": (10, 150),
        "recency_days": (500, 1800), "tenure_days": (500, 1800),
    },
    "one_time_recent": {
        "weight": 14, "gifts": (1, 1), "amount": (10, 250),
        "recency_days": (5, 180), "tenure_days": (5, 180),
    },
    "occasional": {
        "weight": 16, "gifts": (2, 4), "amount": (25, 300),
        "recency_days": (120, 900), "tenure_days": (700, 2600),
    },
    "loyal_small": {
        "weight": 13, "gifts": (4, 9), "amount": (25, 200),
        "recency_days": (10, 300), "tenure_days": (900, 3200),
    },
    "sustainer": {
        "weight": 9, "gifts": (12, 48), "amount": (15, 100),
        "recency_days": (1, 45), "tenure_days": (400, 2900),
    },
    "mid_level": {
        "weight": 8, "gifts": (3, 12), "amount": (500, 4000),
        "recency_days": (10, 420), "tenure_days": (800, 3300),
    },
    "mid_level_lapsing": {
        "weight": 5, "gifts": (3, 10), "amount": (500, 3500),
        "recency_days": (500, 1400), "tenure_days": (1400, 3600),
    },
    "major": {
        "weight": 3, "gifts": (2, 6), "amount": (5000, 25000),
        "recency_days": (15, 500), "tenure_days": (1000, 4000),
    },
    "major_lapsed": {
        "weight": 2, "gifts": (2, 4), "amount": (4000, 15000),
        "recency_days": (900, 2200), "tenure_days": (2000, 4200),
    },
}


def weighted_archetype(rng):
    names = list(ARCHETYPES)
    weights = [ARCHETYPES[n]["weight"] for n in names]
    return rng.choices(names, weights=weights, k=1)[0]


def gift_amount(rng, low, high):
    """Right-skewed amount inside the band, then rounded the way people give."""
    raw = low * (high / low) ** (rng.random() ** 1.7)
    if raw < 100:
        return round(raw / 5) * 5 or 5
    if raw < 1000:
        return round(raw / 25) * 25
    if raw < 10000:
        return round(raw / 100) * 100
    return round(raw / 500) * 500


def seasonal_shift(rng, d):
    """Nudge a share of gifts into November and December to mimic year-end."""
    if rng.random() < 0.32:
        year = d.year
        month = rng.choice([11, 12, 12])
        day = rng.randint(1, 28)
        try:
            return date(year, month, day)
        except ValueError:
            return d
    return d


def build(donor_count, seed, as_of):
    rng = random.Random(seed)
    donors, gifts = [], []
    gift_id = 100000

    for i in range(1, donor_count + 1):
        donor_id = f"D{i:05d}"
        arch_name = weighted_archetype(rng)
        arch = ARCHETYPES[arch_name]

        is_org = rng.random() < (0.18 if arch_name in ("major", "major_lapsed", "mid_level") else 0.04)
        if is_org:
            display = f"{rng.choice(LAST_NAMES)} {rng.choice(ORG_SUFFIX)}"
            first, last, dtype = "", display, "Organization"
        else:
            first = rng.choice(FIRST_NAMES)
            last = rng.choice(LAST_NAMES)
            display = f"{first} {last}"
            dtype = "Individual"

        city, state, zipc = rng.choice(CITIES)
        address = f"{rng.randint(100, 9899)} {rng.choice(STREETS)} {rng.choice(['St', 'Ave', 'Rd', 'Ln', 'Ct'])}"

        n_gifts = rng.randint(*arch["gifts"])
        last_gift = as_of - timedelta(days=rng.randint(*arch["recency_days"]))
        first_gift = as_of - timedelta(days=rng.randint(*arch["tenure_days"]))
        if first_gift > last_gift:
            first_gift = last_gift

        # Spread the remaining gifts between the first and last gift dates.
        span = max((last_gift - first_gift).days, 1)
        dates = [last_gift, first_gift][:n_gifts]
        while len(dates) < n_gifts:
            dates.append(first_gift + timedelta(days=rng.randint(0, span)))
        dates.sort()

        is_recurring = arch_name == "sustainer"
        base_amt = gift_amount(rng, *arch["amount"])

        for gd in sorted(dates):
            if not is_recurring:
                gd = seasonal_shift(rng, gd)
            if gd > as_of:
                gd = as_of
            amt = base_amt if is_recurring else gift_amount(rng, *arch["amount"])
            appeal = "Monthly Sustainer" if is_recurring else rng.choice(APPEALS)
            channel = "Recurring ACH" if is_recurring else rng.choice(CHANNELS)
            if arch_name in ("major", "major_lapsed") and rng.random() < 0.5:
                channel = "Stock/DAF"
            gift_id += 1
            gifts.append({
                "gift_id": f"G{gift_id}",
                "donor_id": donor_id,
                "gift_date": gd.isoformat(),
                "gift_amount": amt,
                "fund": rng.choice(FUNDS),
                "appeal": appeal,
                "channel": channel,
            })

        donors.append({
            "donor_id": donor_id,
            "display_name": display,
            "first_name": first,
            "last_name": last,
            "donor_type": dtype,
            "address": address,
            "city": city,
            "state": state,
            "zip": zipc,
            "email": f"{donor_id.lower()}@example.invalid",
            "email_opt_in": "Yes" if rng.random() < 0.72 else "No",
            "is_recurring": "Yes" if is_recurring else "No",
            "behavior_profile": arch_name,
        })

    gifts.sort(key=lambda g: (g["gift_date"], g["gift_id"]))
    return donors, gifts


def write_csv(rows, path, fieldnames):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)


def main():
    p = argparse.ArgumentParser(description="Generate synthetic donor and gift data.")
    p.add_argument("--donors", type=int, default=1200, help="number of donor records (default 1200)")
    p.add_argument("--seed", type=int, default=42, help="random seed for reproducible output")
    p.add_argument("--as-of", default=None, help="analysis date, YYYY-MM-DD (default today)")
    p.add_argument("--outdir", default="data", help="output directory (default ./data)")
    args = p.parse_args()

    as_of = date.fromisoformat(args.as_of) if args.as_of else date.today()
    donors, gifts = build(args.donors, args.seed, as_of)

    write_csv(donors, os.path.join(args.outdir, "donors_synthetic.csv"), list(donors[0].keys()))
    write_csv(gifts, os.path.join(args.outdir, "gifts_synthetic.csv"), list(gifts[0].keys()))

    total = sum(g["gift_amount"] for g in gifts)
    print(f"as-of date      : {as_of}")
    print(f"donors written  : {len(donors):,}")
    print(f"gifts written   : {len(gifts):,}")
    print(f"total giving    : ${total:,.0f}")
    print(f"output directory: {os.path.abspath(args.outdir)}")


if __name__ == "__main__":
    main()
