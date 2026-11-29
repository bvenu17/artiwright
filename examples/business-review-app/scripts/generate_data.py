"""Writes the sample data in data/: Brightline, a made-up B2B software company, as its finance, CRM
and HR systems would export it, plus the notes its leadership team writes. Every figure in the notes
is computed from the tables, so the two always agree. The output is the same on every run.

    python scripts/generate_data.py
"""

import csv
import random
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

DATA = Path(__file__).resolve().parent.parent / "data"
rng = random.Random(7)

MONTHS = [date(2024 + (9 + i) // 12, (9 + i) % 12 + 1, 1) for i in range(24)]  # Oct 2024 to Sep 2026
SEGMENTS = ["Enterprise", "Mid-market", "Small business"]
REGIONS = ["North America", "EMEA", "APAC"]
# Starting ARR (Oct 2024, $), and monthly new-business, expansion and churn rates per segment.
START_ARR = {
    ("Enterprise", "North America"): 9_800_000,
    ("Enterprise", "EMEA"): 4_100_000,
    ("Enterprise", "APAC"): 1_200_000,
    ("Mid-market", "North America"): 5_300_000,
    ("Mid-market", "EMEA"): 2_400_000,
    ("Mid-market", "APAC"): 800_000,
    ("Small business", "North America"): 2_300_000,
    ("Small business", "EMEA"): 900_000,
    ("Small business", "APAC"): 300_000,
}
NEW_RATE = {"Enterprise": 0.0205, "Mid-market": 0.0175, "Small business": 0.0185}
EXPANSION_RATE = {"Enterprise": 0.0085, "Mid-market": 0.0060, "Small business": 0.0030}
CHURN_RATE = {"Enterprise": 0.0028, "Mid-market": 0.0060, "Small business": 0.0150}
REGION_GROWTH = {"North America": 1.0, "EMEA": 1.18, "APAC": 1.30}


def quarter(d: date) -> str:
    return f"Q{(d.month - 1) // 3 + 1} {d.year}"


def money(x: float) -> int:
    return int(round(x / 100.0) * 100)


def write(name: str, header: list[str], rows: list[list]) -> None:
    with open(DATA / name, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(header)
        w.writerows(rows)


def revenue() -> tuple[list[list], dict]:
    rows, arr = [], dict(START_ARR)
    for i, m in enumerate(MONTHS):
        quarter_end = m.month in (3, 6, 9, 12)
        for seg in SEGMENTS:
            for reg in REGIONS:
                start = arr[(seg, reg)]
                ramp = 1 + i * 0.012  # the sales team grows through the period
                new = start * NEW_RATE[seg] * REGION_GROWTH[reg] * ramp * (1.35 if quarter_end else 0.85)
                new *= rng.uniform(0.85, 1.15)
                expansion = start * EXPANSION_RATE[seg] * rng.uniform(0.7, 1.3)
                churn = start * CHURN_RATE[seg] * rng.uniform(0.6, 1.4)
                if seg == "Small business" and m >= date(2026, 7, 1):
                    churn *= 2.6  # a cheaper competitor starts winning small teams in Q3 2026
                    new *= 0.75
                end = start + new + expansion - churn
                arr[(seg, reg)] = end
                rows.append(
                    [
                        m.isoformat(),
                        quarter(m),
                        seg,
                        reg,
                        money((start + end) / 24),
                        money(new),
                        money(expansion),
                        money(churn),
                        money(end),
                    ]
                )
    return rows, arr


def customers(ending_arr: dict) -> list[list]:
    prefixes = [
        "Alder",
        "Bluewater",
        "Cobalt",
        "Dunmore",
        "Evermont",
        "Fairhaven",
        "Granite",
        "Harrow",
        "Ironvale",
        "Juniper",
        "Keystone",
        "Larkspur",
        "Meridian",
        "Northgate",
        "Oakline",
        "Pinecrest",
        "Quarryside",
        "Redfern",
        "Silverline",
        "Tidewater",
        "Upland",
        "Vantor",
        "Westbrook",
        "Yarrow",
        "Zephyrine",
        "Ashgrove",
        "Brightwater",
        "Calder",
        "Driftwood",
        "Elmstead",
        "Foxglove",
        "Glenmoor",
        "Hollis",
        "Ivory Gate",
        "Lumen",
        "Marlow",
        "Thornbury",
        "Wrenfield",
        "Cedarline",
        "Stonebridge",
        "Bellweather",
    ]
    industries = {
        "Healthcare": ["Health", "Clinics", "Medical Group"],
        "Financial services": ["Credit Union", "Bank", "Capital"],
        "Logistics": ["Logistics", "Freight", "Transport"],
        "Manufacturing": ["Manufacturing", "Industries", "Components"],
        "Retail": ["Retail", "Outfitters", "Markets"],
        "Insurance": ["Insurance", "Mutual", "Assurance"],
        "Energy": ["Energy", "Power", "Utilities"],
        "Public sector": ["County", "Water District", "Transit Authority"],
        "Technology": ["Labs", "Systems", "Software"],
    }
    counts = {"Enterprise": 38, "Mid-market": 64, "Small business": 84}
    seats = {"Enterprise": (900, 6000), "Mid-market": (150, 900), "Small business": (15, 150)}
    plans = {"Enterprise": "Enterprise", "Mid-market": "Business", "Small business": "Team"}
    csms = ["Priya Natarajan", "Marcus Hale", "Elena Duarte", "Tom Becker", "Aisha Rahman", "Jonas Lindqvist"]
    fixed = {  # accounts the notes talk about
        "Halcyon Health": ("Enterprise", "North America", "Healthcare"),
        "Halberd Energy": ("Enterprise", "North America", "Energy"),
        "Novari Insurance": ("Enterprise", "EMEA", "Insurance"),
        "Orchard Credit Union": ("Enterprise", "North America", "Financial services"),
        "Ridgeway Logistics": ("Mid-market", "North America", "Logistics"),
        "Pinecrest Retail": ("Small business", "North America", "Retail"),
        "Kestrel Freight": ("Mid-market", "EMEA", "Logistics"),
        "Meridian Clinics": ("Mid-market", "APAC", "Healthcare"),
    }
    used, accounts = set(fixed), []
    for name, (seg, reg, ind) in fixed.items():
        accounts.append([name, seg, reg, ind])
    for seg in SEGMENTS:
        have = sum(1 for a in accounts if a[1] == seg)
        while have < counts[seg]:
            ind = rng.choice(list(industries))
            name = f"{rng.choice(prefixes)} {rng.choice(industries[ind])}"
            if name in used:
                continue
            used.add(name)
            reg = rng.choices(REGIONS, weights=[62, 28, 10])[0]
            accounts.append([name, seg, reg, ind])
            have += 1
    # Each account's ARR is a share of its segment and region's ending ARR (Sep 2026), so the totals match.
    groups = defaultdict(list)
    for a in accounts:
        groups[(a[1], a[2])].append(a)
    rows = []
    for (seg, reg), members in groups.items():
        weights = [rng.paretovariate(1.6) for _ in members]
        total = sum(weights)
        for a, w in zip(members, weights):
            arr = ending_arr[(seg, reg)] * w / total
            since = date(2020, 1, 1) + timedelta(days=rng.randint(0, 2400))
            renewal = date(2026, 10, 1) + timedelta(days=rng.randint(0, 364))
            health = rng.choices(["Healthy", "Watch", "At risk"], weights=[72, 19, 9])[0]
            nps = {"Healthy": rng.randint(35, 80), "Watch": rng.randint(0, 40), "At risk": rng.randint(-40, 10)}[health]
            rows.append(
                [
                    a[0],
                    seg,
                    reg,
                    a[3],
                    plans[seg],
                    rng.randint(*seats[seg]),
                    int(round(arr, -1)),
                    since.isoformat(),
                    renewal.isoformat(),
                    health,
                    nps,
                    rng.randint(0, 4 if health == "Healthy" else 14),
                    rng.choice(csms),
                ]
            )
    by_name = {r[0]: r for r in rows}
    # The named accounts get the ARR the notes describe; the rest of their segment and region is scaled
    # so the totals still match the finance export.
    named_arr = {
        "Halcyon Health": 1_482_300,
        "Halberd Energy": 1_846_520,
        "Novari Insurance": 1_263_940,
        "Orchard Credit Union": 618_250,
        "Ridgeway Logistics": 214_380,
        "Pinecrest Retail": 18_640,
        "Kestrel Freight": 309_710,
        "Meridian Clinics": 142_930,
    }
    for (seg, reg), members in groups.items():
        named = [by_name[a[0]] for a in members if a[0] in named_arr]
        if not named:
            continue
        for r in named:
            r[6] = named_arr[r[0]]
        others = [by_name[a[0]] for a in members if a[0] not in named_arr]
        scale = (ending_arr[(seg, reg)] - sum(r[6] for r in named)) / sum(r[6] for r in others)
        for r in others:
            r[6] = int(round(r[6] * scale, -1))
    by_name["Halcyon Health"][5] = 4000
    by_name["Halcyon Health"][7:9] = ["2026-08-12", "2029-08-12"]
    by_name["Halberd Energy"][8:10] = ["2026-11-30", "At risk"]
    by_name["Novari Insurance"][8:10] = ["2026-12-15", "At risk"]
    by_name["Ridgeway Logistics"][5] = 300
    by_name["Ridgeway Logistics"][7] = "2026-07-20"
    by_name["Orchard Credit Union"][7] = "2026-09-03"
    by_name["Pinecrest Retail"][8:10] = ["2026-10-31", "At risk"]
    by_name["Meridian Clinics"][8] = "2027-03-18"
    for name in ("Halcyon Health", "Ridgeway Logistics", "Orchard Credit Union", "Kestrel Freight", "Meridian Clinics"):
        by_name[name][9] = "Healthy"
    # NPS and open tickets that agree with the health the notes give these accounts.
    for name, (nps, tickets) in {
        "Halberd Energy": (-12, 13), "Novari Insurance": (-6, 9), "Pinecrest Retail": (-31, 4),
        "Halcyon Health": (61, 3), "Ridgeway Logistics": (72, 1), "Orchard Credit Union": (58, 0),
        "Kestrel Freight": (49, 2), "Meridian Clinics": (44, 1),
    }.items():
        by_name[name][10:12] = [nps, tickets]
    rows.sort(key=lambda r: (SEGMENTS.index(r[1]), -r[6]))
    for i, r in enumerate(rows, 1):
        r.insert(0, f"ACC-{1000 + i}")
    return rows


def pipeline(customer_rows: list[list]) -> list[list]:
    owners = {
        "North America": ["Dana Whitfield", "Luis Moreno", "Grace Kim", "Owen Patel"],
        "EMEA": ["Sofia Romano", "Henrik Dahl", "Claire Dubois"],
        "APAC": ["Kenji Watanabe", "Mei Lin"],
    }
    products = ["Workflow Platform", "Approvals", "Audit Trail", "Analytics add-on"]
    amount = {"Enterprise": (120_000, 900_000), "Mid-market": (30_000, 220_000), "Small business": (4_000, 40_000)}
    rows = []
    for i in range(260):
        acct = rng.choice(customer_rows)
        seg, reg = acct[2], acct[3]
        kind = rng.choices(["New business", "Expansion"], weights=[62, 38])[0]
        name = (
            acct[1]
            if kind == "Expansion"
            else f"{rng.choice(['Aurora', 'Beacon', 'Crescent', 'Delta', 'Summit', 'Vista', 'Harbor', 'Atlas', 'Sterling', 'Cascade'])} {rng.choice(['Group', 'Partners', 'Holdings', 'Health', 'Foods', 'Logistics', 'Bank'])}"
        )
        created = date(2025, 10, 1) + timedelta(days=rng.randint(0, 360))
        close = created + timedelta(days=rng.randint(30, 160))
        if close <= date(2026, 9, 30):
            stage = rng.choices(
                ["Closed won", "Closed lost"], weights=[31, 69] if seg == "Small business" else [38, 62]
            )[0]
        else:
            stage = rng.choices(["Discovery", "Proposal", "Negotiation", "Commit"], weights=[35, 30, 22, 13])[0]
        prob = {"Discovery": 10, "Proposal": 30, "Negotiation": 60, "Commit": 85, "Closed won": 100, "Closed lost": 0}[
            stage
        ]
        rows.append(
            [
                f"OPP-{5000 + i}",
                name,
                seg,
                reg,
                kind,
                stage,
                prob,
                money(rng.uniform(*amount[seg])),
                created.isoformat(),
                close.isoformat(),
                quarter(close),
                rng.choice(owners[reg]),
                rng.choice(products),
            ]
        )
    rows.sort(key=lambda r: r[9])
    return rows


def headcount() -> list[list]:
    start = {"Engineering": 74, "Product": 14, "Sales": 38, "Marketing": 16, "Customer Success": 28, "G&A": 22}
    hires_per_quarter = {"Engineering": 4, "Product": 1, "Sales": 3, "Marketing": 1, "Customer Success": 2, "G&A": 1}
    salary = {
        "Engineering": 178_000,
        "Product": 168_000,
        "Sales": 142_000,
        "Marketing": 128_000,
        "Customer Success": 104_000,
        "G&A": 118_000,
    }
    other = {
        "Engineering": 210_000,
        "Product": 30_000,
        "Sales": 120_000,
        "Marketing": 260_000,
        "Customer Success": 35_000,
        "G&A": 190_000,
    }
    rows, heads = [], dict(start)
    for m in MONTHS:
        for dept in start:
            if m.month in (1, 4, 7, 10) and m > MONTHS[0]:
                heads[dept] += hires_per_quarter[dept] + rng.choice([-1, 0, 0, 1])
            payroll = heads[dept] * salary[dept] / 12
            rows.append(
                [
                    m.isoformat(),
                    quarter(m),
                    dept,
                    heads[dept],
                    money(payroll),
                    money(payroll * 1.22 + other[dept] * rng.uniform(0.9, 1.1)),
                ]
            )
    return rows


def m(x: float) -> str:
    return f"${x / 1e6:.1f}M" if abs(x) >= 1e6 else f"${x / 1e3:,.0f}K"


def pct(x: float) -> str:
    return f"{x * 100:.0f}%"


def notes(rev: list[list], cust: list[list], pipe: list[list], hc: list[list]) -> None:
    by_q = defaultdict(float)
    by_q_seg = defaultdict(float)
    arr_end = defaultdict(float)
    for r in rev:
        by_q[r[1]] += r[4]
        by_q_seg[(r[1], r[2])] += r[4]
        arr_end[r[0]] += r[8]
    q3, q2, q3_ly = by_q["Q3 2026"], by_q["Q2 2026"], by_q["Q3 2025"]
    arr_sep, arr_sep_ly = arr_end["2026-09-01"], arr_end["2025-09-01"]
    seg_share = {s: by_q_seg[("Q3 2026", s)] / q3 for s in SEGMENTS}
    seg_growth = {s: by_q_seg[("Q3 2026", s)] / by_q_seg[("Q2 2026", s)] - 1 for s in SEGMENTS}
    churn_q3 = sum(r[7] for r in rev if r[1] == "Q3 2026")
    churn_q2 = sum(r[7] for r in rev if r[1] == "Q2 2026")
    smb_churn_q3 = sum(r[7] for r in rev if r[1] == "Q3 2026" and r[2] == "Small business")
    smb_churn_q2 = sum(r[7] for r in rev if r[1] == "Q2 2026" and r[2] == "Small business")
    hc_sep = sum(r[3] for r in hc if r[0] == "2026-09-01")
    hc_jun = sum(r[3] for r in hc if r[0] == "2026-06-01")
    opex_q3 = sum(r[5] for r in hc if r[1] == "Q3 2026")
    q4_open = [p for p in pipe if p[10] == "Q4 2026"]
    q4_weighted = sum(p[7] * p[6] / 100 for p in q4_open)
    won_q3 = [p for p in pipe if p[5] == "Closed won" and p[10] == "Q3 2026"]
    closed_q3 = [p for p in pipe if p[5].startswith("Closed") and p[10] == "Q3 2026"]
    win_rate = len(won_q3) / len(closed_q3)
    at_risk = [c for c in cust if c[10] == "At risk" and c[9] < "2027-01-01"]
    at_risk_arr = sum(c[7] for c in at_risk)
    halberd = next(c for c in cust if c[1] == "Halberd Energy")
    novari = next(c for c in cust if c[1] == "Novari Insurance")
    halcyon = next(c for c in cust if c[1] == "Halcyon Health")
    q4_revenue_target = q3 * 1.08
    arr_target = arr_sep * 1.075

    (DATA / "notes").mkdir(exist_ok=True)
    (DATA / "notes" / "board-update-q3-2026.md").write_text(
        f"""# Board update: Q3 2026

*From the CEO to the board, October 6, 2026. Internal and unaudited; figures from the finance export
(revenue.csv) and the CRM (customers.csv, pipeline.csv).*

## Summary

Q3 revenue was {m(q3)}, up {pct(q3 / q2 - 1)} on Q2 ({m(q2)}) and up {pct(q3 / q3_ly - 1)} on Q3 2025. ARR closed
the quarter at {m(arr_sep)}, up {pct(arr_sep / arr_sep_ly - 1)} year on year. Enterprise carried the quarter; small
business is where we lost ground.

## Segments

- Enterprise: {pct(seg_share["Enterprise"])} of revenue, up {pct(seg_growth["Enterprise"])} on Q2. Halcyon Health
  signed a three-year contract for {halcyon[6]:,} seats in August after a six-week pilot.
- Mid-market: {pct(seg_share["Mid-market"])} of revenue, up {pct(seg_growth["Mid-market"])} on Q2. Ridgeway Logistics
  went live with 300 users in 14 days.
- Small business: {pct(seg_share["Small business"])} of revenue, up {pct(seg_growth["Small business"])} on Q2. Churned
  ARR in the segment rose from {m(smb_churn_q2)} in Q2 to {m(smb_churn_q3)} in Q3, mostly to a lower-priced
  competitor (see competitive-landscape.md).

## Retention and sales

Churned ARR across the company was {m(churn_q3)} in Q3 (Q2: {m(churn_q2)}). We won {len(won_q3)} of
{len(closed_q3)} opportunities that closed in Q3, a {pct(win_rate)} win rate. Q4 has {len(q4_open)} open
opportunities worth {m(sum(p[7] for p in q4_open))}, or {m(q4_weighted)} weighted by stage.

## Team and spend

Headcount went from {hc_jun} to {hc_sep} people in the quarter. Operating expenses were {m(opex_q3)} for Q3.

## What we need from the board

Approval of the Q4 plan (q4-2026-plan.md), including the EU data region and six more hires than the
annual plan assumed.
""",
        encoding="utf-8",
    )

    (DATA / "notes" / "q4-2026-plan.md").write_text(
        f"""# Q4 2026 plan

*Draft for the leadership team, October 2026.*

## Goals

- Revenue of {m(q4_revenue_target)} in Q4 (8% on Q3) and ARR of {m(arr_target)} by December 31.
- Renew Halberd Energy ({m(halberd[7])} ARR, renews {halberd[9]}) and Novari Insurance ({m(novari[7])} ARR, renews
  {novari[9]}). Both have made SCIM provisioning a condition of renewal.
- Bring small-business churn back to the Q2 level.

## Product

- Ship SCIM provisioning by November 15.
- Open the EU data region in Frankfurt in December; first customers move in January. The security
  review with the hosting provider is due October 30.
- Pilot usage-based pricing with 20 small-business customers, against the competitor's per-seat price.

## Team

Hire 12 people in Q4: 4 engineers (2 for SCIM and identity, 2 for the EU region), 3 account executives
(2 North America enterprise, 1 EMEA), 2 customer success managers (1 for Europe), 1 security
engineer, 1 product marketer and 1 finance analyst.

## Risks

- SCIM slipping past November 30 puts the Halberd and Novari renewals at risk: {m(halberd[7] + novari[7])} of ARR.
- {len(at_risk)} accounts marked "At risk" renew before the end of the year, with {m(at_risk_arr)} of ARR between them.
- EU region: the hosting provider's security review.
""",
        encoding="utf-8",
    )

    calls = [
        (
            "Halberd Energy",
            "Sep 18",
            "VP of IT",
            "Renewal is conditional on SCIM: their identity team will not approve another year of manual provisioning for 3,000 field staff. Asked for a dated commitment in writing. Otherwise positive on the approvals workflow.",
        ),
        (
            "Novari Insurance",
            "Sep 24",
            "Head of Operations",
            "Same SCIM requirement as Halberd, plus EU data residency for their Dublin team from Q1. They are evaluating a competitor in parallel; procurement wants an answer by mid-November.",
        ),
        (
            "Halcyon Health",
            "Sep 9",
            "CIO",
            "Rollout to 4,000 seats on track; 2,600 active so far. Audit trail and approvals were the deciding features. Would buy the Analytics add-on if it supported their BI tool.",
        ),
        (
            "Ridgeway Logistics",
            "Aug 28",
            "COO",
            "Live in 14 days with 300 users, replacing two older tools. Want usage reports by depot. Open to a case study.",
        ),
        (
            "Orchard Credit Union",
            "Sep 30",
            "CISO",
            "First financial-services customer; passed their security review in one round because of SOC 2 Type II. Asked about the EU region for a sister organisation.",
        ),
        (
            "Pinecrest Retail",
            "Jul 15",
            "Owner",
            "Moving to a cheaper competitor at about half our per-seat price. Price was the only reason given; they liked the product.",
        ),
        (
            "Kestrel Freight",
            "Sep 11",
            "IT Manager",
            "Expansion to two more depots likely in Q4 if the per-depot reports ship. Mentioned SCIM as nice to have.",
        ),
        (
            "Meridian Clinics",
            "Aug 20",
            "Practice Director",
            "Happy with approvals; asked for an APAC support window that overlaps their mornings. Renewal in March looks safe.",
        ),
    ]
    text = "# Customer call notes, Q3 2026\n\n*Summaries written by the account teams after each call.*\n"
    for name, day, who, summary in calls:
        acct = next(c for c in cust if c[1] == name)
        text += f"\n## {name} ({acct[2]}, {acct[3]})\n\n{day}, with their {who}. ARR {m(acct[7])}; renews {acct[9]}; health: {acct[10]}.\n\n{summary}\n"
    text += """
## What customers ask for most this quarter

1. SCIM provisioning for SSO: 11 requests, 2 tied to renewals.
2. An EU data region: 7 requests, mostly prospects.
3. Usage-based pricing for small teams: 5 requests.
"""
    (DATA / "notes" / "customer-calls-q3-2026.md").write_text(text, encoding="utf-8")

    (DATA / "notes" / "competitive-landscape.md").write_text(
        """# Competitive landscape

*Product marketing, updated September 2026.*

## Flowstack

Sells to small teams at about half our per-seat price, with a free tier up to 10 users. Weak on audit
trails and approvals; no SSO below its top plan. Most of our small-business losses this year went to
Flowstack.

## Corvane

Enterprise suite with workflow as one module. Wins on breadth when the buyer already uses its other
products; loses to us on time to value (their rollouts take months) and on audit trails. Already
offers SCIM and an EU region, which is why it comes up in the Halberd and Novari renewals.

## Where we win

Fast rollout (weeks, not months), the approvals workflow, and audit trails that pass security reviews
in regulated industries.
""",
        encoding="utf-8",
    )


def main() -> None:
    DATA.mkdir(exist_ok=True)
    rev, ending = revenue()
    write(
        "revenue.csv",
        [
            "month",
            "quarter",
            "segment",
            "region",
            "revenue_usd",
            "new_arr_usd",
            "expansion_arr_usd",
            "churned_arr_usd",
            "ending_arr_usd",
        ],
        rev,
    )
    cust = customers(ending)
    write(
        "customers.csv",
        [
            "account_id",
            "account_name",
            "segment",
            "region",
            "industry",
            "plan",
            "seats",
            "arr_usd",
            "customer_since",
            "renewal_date",
            "health",
            "nps",
            "open_tickets",
            "csm",
        ],
        cust,
    )
    pipe = pipeline(cust)
    write(
        "pipeline.csv",
        [
            "opportunity_id",
            "account_name",
            "segment",
            "region",
            "type",
            "stage",
            "probability_pct",
            "amount_usd",
            "created_date",
            "close_date",
            "close_quarter",
            "owner",
            "product",
        ],
        pipe,
    )
    hc = headcount()
    write("headcount.csv", ["month", "quarter", "department", "headcount", "payroll_usd", "opex_usd"], hc)
    notes(rev, cust, pipe, hc)
    print(
        f"revenue {len(rev)} rows, customers {len(cust)}, pipeline {len(pipe)}, headcount {len(hc)}; notes in data/notes/"
    )


if __name__ == "__main__":
    main()
