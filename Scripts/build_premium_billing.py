"""Synthetic Premium Billing files (January to December 2025).
All counts, rates and timings in this file are arbitrary choices for the exercise.

Built from the same people as Worker List.xlsx. Each monthly file shows what was
KNOWN when it ran, so changes often land late:
  - deaths are removed in the month they were reported, not the month after death
    (a few deaths from late 2024 were not reported until 2025)
  - people drop off when they no longer need coverage or when the policy is
    canceled for open receivables
  - rates change when a dependent ages out or a person turns 65, sometimes late
  - new retirees and surviving spouses are added during the year
The Worker List is true and correct as of 12/31/2025 (every death date is in it).
The truth for every event is in Answer Key/premium-billing-events.csv: the answer key.

Run:  python build_premium_billing.py   (rebuilds the Worker List too)
"""
import csv
from collections import Counter, defaultdict
import datetime as dt
import os
import random

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import build_worker_list as wl

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(os.path.dirname(HERE), "Data")                  # Data/: what Power BI reads
OUT_DIR = os.path.join(DATA, "Premium Billing")
CHECK = os.path.join(os.path.dirname(HERE), "Answer Key")           # kept out of Data on purpose
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
          "November", "December"]
R = random.Random(2025)

# Monthly rates (synthetic). The reports show only dollar amounts, never the tier.
MED = {"Pre-65 Single": 780.00, "Pre-65 + Spouse": 1560.00, "Pre-65 + Child": 1320.00, "Pre-65 Family": 2140.00,
       "Post-65 Single": 310.00, "Post-65 + Spouse": 620.00, "None": 0.00,
       "COBRA Single": 816.00, "COBRA + Spouse": 1632.00}
DEN = {"Single": 42.50, "+ Spouse": 85.00, "+ Child": 96.00, "Family": 138.00, "None": 0.00,
       "COBRA Dental Single": 43.35, "COBRA Dental + Spouse": 86.70}     # COBRA = 102% of the active rate
DRAFTERS = ["Vendor 1"] * 35 + ["Vendor 2"] * 25 + ["Internal ACH"] * 25 + ["Monthly check"] * 12 + \
           ["Annual payment"] * 3


def month_of(d):
    """Report month (1-12) a 2025 date falls in."""
    return d.month


def age_at(p, d):
    return wl.age_on(p["dob"], d)


def medicare_start(dob):
    """Medicare starts the 1st of the month a person turns 65, or the month before if born on the 1st."""
    try:
        b65 = dob.replace(year=dob.year + 65)
    except ValueError:                                   # Feb 29
        b65 = dt.date(dob.year + 65, 3, 1)
    first = b65.replace(day=1)
    if b65.day == 1:
        first = (first - dt.timedelta(days=1)).replace(day=1)
    return first


def turns_26_month(dob):
    """(year, month) of a dependent's 26th birthday."""
    return dob.year + 26, dob.month


def pick_lag():
    """Months between the correct change and the report that shows it."""
    return R.choices([0, 1, 2, 3, 4, 6], weights=[30, 35, 17, 9, 6, 3])[0]


class Enrollee:
    def __init__(self, p, start, med, den, drafter):
        self.p, self.start, self.end = p, start, 13          # in report months start..end-1
        self.med = {start: med}                               # month -> medical tier from that month on
        self.den = {start: den}
        self.drafter = drafter
        self.worker_type = "Retiree"

    def tier(self, table, m):
        return table[max(k for k in table if k <= m)]

    def amounts(self, m):
        med = MED[self.tier(self.med, m)]
        den = DEN[self.tier(self.den, m)]
        return med, den, round(med + den, 2)


def starting_tiers(p, on):
    if age_at(p, on) < 65:
        t = R.choices(["Single", "+ Spouse", "+ Child", "Family"], weights=[50, 30, 12, 8])[0]
        return {"Single": "Pre-65 Single", "+ Spouse": "Pre-65 + Spouse", "+ Child": "Pre-65 + Child",
                "Family": "Pre-65 Family"}[t], t
    t = R.choices(["Single", "+ Spouse"], weights=[60, 40])[0]
    med = R.choices(["Post-65 " + t, "None"], weights=[25, 75])[0]   # most retirees have dental only
    return med, t


def main():
    people = wl.make_people()
    region1 = [p for p in people if p["region1"] and p["status"] != "Active"]
    R.shuffle(region1)
    survivors_pool = [p for p in region1 if p["status"] == "Surviving spouse"][:14]
    rest = [p for p in region1 if p not in survivors_pool]
    jan_start = rest[:760]
    new_retiree_pool = [p for p in rest[760:] if p["status"] == "Retiree" and 60 <= age_at(p, wl.AS_OF) <= 67]
    new_retirees = new_retiree_pool[:30]
    never_enrolled = [p for p in rest[760:] if p not in new_retirees]

    jan1 = dt.date(2025, 1, 1)
    E, events = {}, []
    for p in jan_start:
        med, den = starting_tiers(p, jan1)
        E[p["pn"]] = Enrollee(p, 1, med, den, R.choice(DRAFTERS))
    for p in new_retirees:
        m = R.randint(2, 12)
        med, den = starting_tiers(p, dt.date(2025, m, 1))
        E[p["pn"]] = Enrollee(p, m, med, den, R.choice(DRAFTERS))
        events.append(dict(p=p, event="New retiree added", event_date=dt.date(2025, m, 1),
                           correct_month=m, report_month=m))

    def log(p, event, event_date, correct, report, note=""):
        events.append(dict(p=p, event=event, event_date=event_date, correct_month=correct,
                           report_month=report, note=note))

    busy = set()     # people who already have a removal

    # ---- deaths in 2025, reported late ----
    spouse_tier = [e for e in E.values() if e.start == 1 and e.p["status"] == "Retiree"
                   and e.den[1] in ("+ Spouse", "Family") and age_at(e.p, jan1) >= 66]
    other_old = [e for e in E.values() if e.start == 1 and age_at(e.p, jan1) >= 70 and e not in spouse_tier]
    R.shuffle(spouse_tier)
    R.shuffle(other_old)
    dying = spouse_tier[:17] + other_old[:20]
    survivors = iter(survivors_pool)
    added = 0
    for e in dying:
        dm = R.choices(range(1, 13), weights=[9] * 10 + [6, 3])[0]
        death = dt.date(2025, dm, R.randint(1, 28))
        e.p["dod"] = death
        correct = dm + 1                         # premium is owed through the month of death
        lag = pick_lag()
        report = min(correct + lag, 12) if dm < 12 else 13
        e.end = report
        busy.add(e.p["pn"])
        log(e.p, "Death", death, correct, report)
        # The first 20 deaths with a spouse on the plan bring the surviving spouse on, when the death is reported
        if e in spouse_tier and added < 10 and report <= 12:
            s = next(survivors)
            added += 1
            s["last"] = e.p["last"]
            hire, _ = s["rels"][-1]
            s["rels"][-1] = (hire, e.p["rels"][-1][1])                  # same division as the deceased
            med = "Pre-65 Single" if age_at(s, death) < 65 else R.choice(["Post-65 Single", "None"])
            E[s["pn"]] = Enrollee(s, report, med, "Single", e.drafter)
            log(s, "Surviving spouse added", death, correct, report,
                f"spouse of {e.p['pn']}; coverage continues from the month after the death")

    # ---- a couple of deaths from late 2024, not reported until 2025 ----
    late_2024 = [e for e in E.values() if e.start == 1 and e.p["pn"] not in busy and age_at(e.p, jan1) >= 75]
    for e, report in zip(R.sample(late_2024, 3), (2, 3, 5)):
        death = dt.date(2024, R.choice([10, 11, 12]), R.randint(1, 28))
        e.p["dod"] = death
        e.end = report
        busy.add(e.p["pn"])
        log(e.p, "Death (prior year)", death, 1 if death.month == 12 else 0, report,
            "should never have been on a 2025 report")

    # ---- no longer needs the coverage ----
    free = [e for e in E.values() if e.start == 1 and e.p["pn"] not in busy]
    for e in R.sample(free, 17):
        correct = R.randint(2, 12)
        report = min(correct + R.choices([0, 1, 2], weights=[60, 30, 10])[0], 12)
        e.end = report
        busy.add(e.p["pn"])
        log(e.p, "Dropped: coverage no longer needed", dt.date(2025, correct, 1), correct, report)

    # ---- retro-canceled for nonpayment (mostly people who pay by check) ----
    # Planted: they stop paying, a receivable builds, and the policy is later canceled back to the first
    # unpaid month. Billing ran until the cancel was processed, and no reversal is posted in the data.
    free = [e for e in E.values() if e.start == 1 and e.p["pn"] not in busy]
    checks = [e for e in free if e.drafter == "Monthly check"]
    for e in R.sample(checks, 7) + R.sample([e for e in free if e.drafter != "Monthly check"], 3):
        report = R.randint(5, 12)                       # month the cancel was processed (first month not billed)
        unpaid = R.choices([2, 3], weights=[60, 40])[0]
        first_unpaid = report - unpaid                  # the cancel is effective back to here
        e.end = report
        busy.add(e.p["pn"])
        log(e.p, "Retro-canceled for nonpayment (adjustment not made)", dt.date(2025, first_unpaid, 1), first_unpaid,
            report, f"canceled back to {MONTHS[first_unpaid - 1]}; billed through {MONTHS[report - 2]}; reversal never posted")

    # ---- turning 65: medical moves to the post-65 rate or ends ----
    for e in E.values():
        ms = medicare_start(e.p["dob"])
        b65 = ms
        if ms.year != 2025 or e.tier(e.med, 12).startswith("Post") or ms.month < e.start:
            continue
        correct = ms.month
        report = min(correct + R.choices([0, 1, 2], weights=[55, 30, 15])[0], 12)
        if report >= e.end:
            if correct < e.end:
                log(e.p, "Turned 65: coverage ended before the change posted", e.p["dob"], correct, e.end,
                    f"Medicare eligible from {ms:%m/%d/%Y}; billed the pre-65 rate until coverage ended")
            continue
        old = e.tier(e.med, report)
        new = R.choices(["Post-65 + Spouse" if "Spouse" in old or "Family" in old else "Post-65 Single", "None"],
                        weights=[25, 75])[0]
        e.med[report] = new
        log(e.p, f"Turned 65: medical {old} -> {new}", e.p["dob"], correct, report,
            f"Medicare eligible from {ms:%m/%d/%Y}")

    # ---- a dependent child turns 26 ----
    kids = [e for e in E.values() if e.start == 1 and e.den[1] in ("+ Child", "Family")]
    for e in R.sample(kids, min(10, len(kids))):
        correct = R.randint(2, 12)
        report = min(correct + pick_lag(), 12)
        if report >= e.end:
            continue
        old_d = e.tier(e.den, report)
        new_d = "Single" if old_d == "+ Child" else "+ Spouse"
        e.den[report] = new_d
        old_m = e.tier(e.med, report)
        if old_m.startswith("Pre-65"):
            e.med[report] = "Pre-65 Single" if new_d == "Single" else "Pre-65 + Spouse"
        log(e.p, f"Dependent aged out: dental {old_d} -> {new_d}", dt.date(2025, correct, 1), correct, report)

    # ---- a few retirees pay an annual premium; one of them paid in December 2024 ----
    with_events = {ev["p"]["pn"] for ev in events}
    annual_ok = sorted((e for e in E.values() if e.drafter == "Annual payment" and e.start == 1 and e.end == 13
                        and e.p["pn"] not in with_events and len(e.med) == 1 and len(e.den) == 1),
                       key=lambda e: e.p["pn"])
    annual = R.sample(annual_ok, 5)
    for e in E.values():
        if e.drafter == "Annual payment" and e not in annual:
            e.drafter = "Monthly check"

    # ---- Region 1 people who died before 2025 and were never on these reports ----
    for p in R.sample([p for p in never_enrolled if p["status"] == "Retiree"], 40):
        p["dod"] = wl.rand_date(dt.date(2023, 1, 1), dt.date(2024, 9, 30))

    # ---- COBRA (continuation): a small roster split across regions, with turnover ----
    # COBRA medical ends at 65, so the roster is people aged 23 to 63 at year-end.
    G = random.Random(45)
    young = lambda p: 23 <= age_at(p, wl.AS_OF) <= 63
    pools = {1: [p for p in people if p["region1"] and p["pn"] not in E and p["dod"] is None and young(p)],
             2: [p for p in people if not p["region1"] and p["dod"] is None and young(p)]}
    for pool in pools.values():
        G.shuffle(pool)
    cobra_tiers = [("COBRA Single", "None"), ("COBRA + Spouse", "None"), ("COBRA Single", "COBRA Dental Single"),
                   ("COBRA + Spouse", "COBRA Dental + Spouse"), ("None", "COBRA Dental Single")]
    cobra_drafters = ["Monthly check"] * 40 + ["Internal ACH"] * 40 + ["Vendor 1"] * 10 + ["Vendor 2"] * 10
    C = {}

    def add_cobra(d, m):
        p = pools[d].pop()
        med, den = G.choice(cobra_tiers)
        c = Enrollee(p, m, med, den, G.choice(cobra_drafters))
        c.worker_type, c.region = "COBRA", d
        C[p["pn"]] = c

    for d, n in {1: 12, 2: 12}.items():
        for _ in range(n):
            add_cobra(d, 1)
        for m in range(2, 13):         # each month one or two people end COBRA and are replaced
            for _ in range(G.choice([1, 1, 2])):
                live = [c for c in C.values() if c.region == d and c.start < m and c.end == 13]
                G.choice(live).end = m
                add_cobra(d, m)
    ALL = list(E.values()) + list(C.values())

    # ---- dependents: spouses and children of everyone on premium billing ----
    D = random.Random(26)
    ageout = {ev["p"]["pn"]: ev["correct_month"] for ev in events if ev["event"].startswith("Dependent aged out")}
    survivor_of = {}
    for ev in events:
        if ev["event"] == "Surviving spouse added":
            survivor_of[int(ev["note"].split()[2].rstrip(";"))] = ev["p"]
    deps = []                                     # [subscriber pn, first, last, relationship, dob]
    for e in ALL:
        sub_age = age_at(e.p, wl.AS_OF)
        tiers = (e.med[e.start], e.den[e.start])
        if any("Spouse" in t or "Family" in t for t in tiers):
            if e.p["pn"] in survivor_of:
                sp = survivor_of[e.p["pn"]]
                deps.append([e.p["pn"], sp["first"], sp["last"], "Spouse", sp["dob"]])
            else:
                age = max(30, sub_age + D.randint(-6, 4))
                dob = wl.rand_date(dt.date(2025 - age - 1, 12, 31) + dt.timedelta(days=1), dt.date(2025 - age, 12, 31))
                if medicare_start(dob).year == 2025:          # keep spouses from turning 65 this year
                    dob = dob.replace(year=dob.year - 1) if dob.month != 2 or dob.day != 29 else dt.date(dob.year - 1, 3, 1)
                deps.append([e.p["pn"], D.choice(wl.FIRST), e.p["last"], "Spouse", dob])
        if any(t in ("+ Child", "Family", "Pre-65 + Child", "Pre-65 Family") for t in tiers):
            if e.p["pn"] in ageout:                          # the one child, who turns 26 the month before the change
                m26 = ageout[e.p["pn"]] - 1
                deps.append([e.p["pn"], D.choice(wl.FIRST), e.p["last"], "Child",
                             dt.date(1999, m26, D.randint(1, 28))])
            else:
                for _ in range(D.randint(1, 3)):
                    age = D.randint(0, max(0, min(24, sub_age - 20)))
                    dob = wl.rand_date(dt.date(2025 - age - 1, 12, 31) + dt.timedelta(days=1), dt.date(2025 - age, 12, 31))
                    deps.append([e.p["pn"], D.choice(wl.FIRST), e.p["last"], "Child", dob])
    turning_26 = defaultdict(set)                   # month -> subscribers with a child turning 26
    for pn, f, l, rel, dob in deps:
        y, mo = turns_26_month(dob)
        if rel == "Child" and y == 2025:
            turning_26[mo].add(pn)
    wb = Workbook()
    ws = wb.active
    ws.title = "Dependents"
    ws.append(["Person Number", "Dependent First Name", "Dependent Last Name", "Relationship", "Date of Birth"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in sorted(deps, key=lambda r: (r[0], r[3] != "Spouse", r[4])):
        ws.append(r)
    for cell in ws.iter_rows(min_row=2, min_col=5, max_col=5):
        cell[0].number_format = "mm/dd/yyyy"
    for col, w in zip(range(1, 6), [14, 21, 21, 13, 14]):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A2"
    os.makedirs(DATA, exist_ok=True)
    wb.save(os.path.join(DATA, "Dependents.xlsx"))

    # ---- write the 12 monthly files ----
    os.makedirs(OUT_DIR, exist_ok=True)
    os.makedirs(CHECK, exist_ok=True)
    head = ["Person Number", "First Name", "Last Name", "Medical", "Dental", "Total Premium", "Payment Method",
            "Division", "Worker Type", "Effective Date", "Age at Effective Date", "Medicare Eligible",
            "Dependent Turning 26"]
    counts = []
    for m in range(1, 13):
        wb = Workbook()
        ws = wb.active
        ws.title = "Premium Billing"
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True)
        rows = []
        for e in ALL:
            if e.start <= m < e.end:
                med, den, tot = e.amounts(m)
                eff = dt.date(2025, m, 1)
                rows.append([e.p["pn"], e.p["first"], e.p["last"], med, den, tot, e.drafter,
                             e.p["rels"][-1][1]["division"], e.worker_type, eff, age_at(e.p, eff),
                             "Yes" if medicare_start(e.p["dob"]) <= eff else "No",
                             "Yes" if e.p["pn"] in turning_26[m] else "No"])
        rows.sort(key=lambda r: (r[8] != "Retiree", r[7], r[2], r[1], r[0]))
        for r in rows:
            ws.append(r)
        for col in (4, 5, 6):
            for cell in ws.iter_rows(min_row=2, min_col=col, max_col=col):
                cell[0].number_format = "#,##0.00"
        for cell in ws.iter_rows(min_row=2, min_col=10, max_col=10):
            cell[0].number_format = "mm/dd/yyyy"
        for col, w in zip(range(1, 14), [14, 13, 14, 11, 10, 14, 17, 24, 13, 14, 20, 17, 20]):
            ws.column_dimensions[get_column_letter(col)].width = w
        ws.freeze_panes = "A2"
        wb.save(os.path.join(OUT_DIR, f"{MONTHS[m - 1]}.xlsx"))
        counts.append(len(rows))

    # ---- answer key: what really happened, and what each late report cost ----
    def billed(e, months):
        return round(sum(e.amounts(x)[2] for x in months if e.start <= x < 13), 2)

    with open(os.path.join(CHECK, "premium-billing-events.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Person Number", "First Name", "Last Name", "Event", "Event Date", "Correct Report Month",
                    "Report Month It Appeared", "Months Late", "Premium Billed In Error", "Note"])
        for ev in sorted(events, key=lambda x: (x["report_month"], x["p"]["pn"])):
            p, e = ev["p"], E[ev["p"]["pn"]]
            late = max(ev["report_month"] - max(ev["correct_month"], 1), 0)
            err = ""
            if ev["event"].startswith(("Death", "Dropped", "Retro-canceled")):
                err = billed(e, range(max(ev["correct_month"], 1), min(ev["report_month"], 13)))
            name = lambda k: "after December" if k > 12 else (MONTHS[k - 1] if k >= 1 else "before January")
            w.writerow([p["pn"], p["first"], p["last"], ev["event"], ev["event_date"].isoformat(),
                        name(ev["correct_month"]), name(ev["report_month"]), late, err,
                        ev.get("note", "")])

    # ---- premium received: Vendor 1, Vendor 2 and Internal ACH, one file a month each ----
    # Clean reports that match the Premium Billing amount, except for a few people who are
    # always a little higher every month (planted: a few receipts run $4.00 or $1.00 high every month).
    RECEIPTS = {"Vendor 1": (4, 4.00), "Vendor 2": (1, 1.00), "Internal ACH": (2, 4.00)}
    # Accidental draft: a COBRA check payer is also drafted through Internal ACH in July (returned in August)
    A = random.Random(77)
    acc_e = A.choice(sorted((c for c in C.values() if c.drafter == "Monthly check" and c.start <= 7 and c.end > 8),
                            key=lambda c: c.p["pn"]))
    acc_m, acc_amt = 7, acc_e.amounts(7)[2]
    # The vendors draft in the month before the premium month (an arbitrary choice for the exercise).
    # Planted: a death or drop found after the draft still gets drafted, then refunded.
    VENDORS = ("Vendor 1", "Vendor 2")
    X = random.Random(20)
    late_found = []                                   # (enrollee, event, premium month drafted, date found)
    for ev in events:
        e = E.get(ev["p"]["pn"])
        if not ev["event"].startswith(("Death", "Dropped")) or not e or e.drafter not in VENDORS:
            continue
        r = ev["report_month"]
        if 2 <= r <= 12:
            found = dt.date(2025, r - 1, X.randint(1, 28))
            if found.day > 15:
                late_found.append([e, ev, r, found, None])
    draft_date = lambda src, m: (dt.date(2024, 12, 15) if m == 1 else dt.date(2025, m - 1, 15)) if src in VENDORS         else dt.date(2025, m, 1)
    dep_reg = defaultdict(lambda: {1: 0.0, 2: 0.0, 3: 0.0})   # (source, premium month) -> amount by account
    diffs = []
    for drafter, (n_people, extra) in RECEIPTS.items():
        all_year = sorted((e for e in E.values() if e.drafter == drafter and e.start == 1 and e.end == 13),
                          key=lambda e: e.p["pn"])
        higher = {e.p["pn"] for e in R.sample(all_year, n_people)}
        for e in all_year:
            if e.p["pn"] in higher:
                diffs.append([drafter, e.p["pn"], e.p["first"], e.p["last"], extra])
        folder = os.path.join(DATA, drafter)
        os.makedirs(folder, exist_ok=True)
        for m in range(1, 14 if drafter in VENDORS else 13):     # vendors also send January 2026 (drafted Dec 15)
            wb = Workbook()
            ws = wb.active
            ws.title = "Premium Received"
            ws.append(["Person Number", "First Name", "Last Name", "Premium Received", "Draft Date"])
            for c in ws[1]:
                c.font = Font(bold=True)
            rows = []
            dd = draft_date(drafter, m)
            reg = dep_reg[(drafter, m)]

            def add(e, amt, ex=0.0):
                rows.append([e.p["pn"], e.p["first"], e.p["last"], round(amt + ex, 2), dd])
                reg[1 if e.worker_type == "Retiree" else 2] += amt
                reg[3] += ex

            for e in ALL:
                ex = extra if e.p["pn"] in higher else 0.0
                if m <= 12 and e.drafter == drafter and e.start <= m < e.end:
                    add(e, e.amounts(m)[2], ex)
                elif m == 13 and e.drafter == drafter and e.end == 13:
                    add(e, e.amounts(12)[2], ex)
            for lf in late_found:
                if lf[0].drafter == drafter and lf[2] == m:          # drafted after the removal was found
                    lf[4] = lf[0].amounts(m - 1)[2]
                    add(lf[0], lf[4])
            if drafter == "Internal ACH" and m == acc_m:
                add(acc_e, acc_amt)
            for r in sorted(rows):
                ws.append(r)
            for cell in ws.iter_rows(min_row=2, min_col=4, max_col=4):
                cell[0].number_format = "#,##0.00"
            for cell in ws.iter_rows(min_row=2, min_col=5, max_col=5):
                cell[0].number_format = "mm/dd/yyyy"
            for col, w in zip(range(1, 6), [14, 13, 14, 17, 12]):
                ws.column_dimensions[get_column_letter(col)].width = w
            ws.freeze_panes = "A2"
            wb.save(os.path.join(folder, f"{MONTHS[m - 1]}.xlsx" if m <= 12 else "January 2026.xlsx"))
    with open(os.path.join(CHECK, "premium-received-differences.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Report", "Person Number", "First Name", "Last Name", "Higher Every Month By"])
        w.writerows(diffs)

    # ---- general ledger: 12 monthly reports, debit accounts only, no offsets ----
    # Account 1 retirees: Region 1, one row each for medical and dental; ties to that month's Premium Billing
    # Account 2 COBRA: one entry per COBRA person on that month's Premium Billing (24 a month)
    # Account 3 dependent life: the amount each person's receipts run high ($4.00 or $1.00)
    dep_life = {d[1]: d[4] for d in diffs}     # $4.00 (Vendor 1, Internal ACH) and $1.00 (Vendor 2)
    bu = lambda p: p["rels"][-1][1]["business_unit"]
    gl_dir = os.path.join(DATA, "Ledger Detail")
    os.makedirs(gl_dir, exist_ok=True)

    def write_gl_detail(skip=frozenset()):
      for m in range(1, 13):
        rows = []
        for e in E.values():
            if e.start <= m < e.end and (e.p["pn"], m) not in skip:
                med, den, _ = e.amounts(m)
                if med:
                    rows.append([e.p["pn"], 1, bu(e.p), med])
                rows.append([e.p["pn"], 1, bu(e.p), den])
                if e.p["pn"] in dep_life:
                    rows.append([e.p["pn"], 3, bu(e.p), dep_life[e.p["pn"]]])
        n_cobra = 0
        for c in C.values():
            if c.start <= m < c.end:
                rows.append([c.p["pn"], 2, bu(c.p), c.amounts(m)[2]])
                n_cobra += 1
        assert n_cobra == 24, (m, n_cobra)
        rows.sort(key=lambda r: (r[1], r[0], -r[3]))
        wb = Workbook()
        ws = wb.active
        ws.title = "Ledger Detail"
        ws.append(["Person Number", "Account Number", "Business Unit", "Debit"])
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in rows:
            ws.append(r)
        for cell in ws.iter_rows(min_row=2, min_col=4, max_col=4):
            cell[0].number_format = "#,##0.00"
        for col, w in zip(range(1, 5), [14, 16, 16, 12]):
            ws.column_dimensions[get_column_letter(col)].width = w
        ws.freeze_panes = "A2"
        wb.save(os.path.join(gl_dir, f"{MONTHS[m - 1]}.xlsx"))

    write_gl_detail()
    with open(os.path.join(CHECK, "gl-cobra-roster.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Person Number", "Region", "First Month", "Last Month", "Monthly Premium", "Payment Method"])
        for c in sorted(C.values(), key=lambda c: (c.region, c.start, c.p["pn"])):
            w.writerow([c.p["pn"], c.p["rels"][-1][1]["region"], MONTHS[c.start - 1], MONTHS[c.end - 2], c.amounts(c.start)[2], c.drafter])

    # ---- payment log: one book for the year (Check, Off-cycle, Return, Refund) ----
    # Payments in are positive; returns and refunds (money going back out) are negative.
    L = random.Random(1099)
    acct = lambda e: 1 if e.worker_type == "Retiree" else 2
    day = lambda m: dt.date(2025, m, L.randint(2, 26))
    log_rows, notes = [], []

    def entry(e, action, when, amount, note=""):
        log_rows.append([e.p["pn"], e.p["first"], e.p["last"], acct(e), action, when, round(amount, 2)])
        if note:
            notes.append([e.p["pn"], e.p["first"], e.p["last"], action, when.isoformat(), round(amount, 2), note])

    ev_by = defaultdict(list)
    for ev in events:
        ev_by[ev["p"]["pn"]].append(ev)

    # Annual payers: one check for the year; one of them paid in December 2024 (prior-year cutoff)
    for i, e in enumerate(sorted(annual, key=lambda e: e.p["pn"])):
        total = sum(e.amounts(m)[2] for m in range(1, 13))
        if i == 0:
            entry(e, "Check", dt.date(2024, 12, 18), total, "2025 annual premium paid in December 2024")
        else:
            entry(e, "Check", dt.date(2025, 1, L.randint(3, 24)), total, "2025 annual premium")

    # Monthly check payers: a check every month they are billed, except where they stopped paying
    for e in ALL:
        if e.drafter != "Monthly check":
            continue
        evs = ev_by.get(e.p["pn"], [])
        stop = 13
        for ev in evs:
            if ev["event"].startswith("Death") and ev["event_date"].year == 2025:
                stop = min(stop, ev["event_date"].month + 1)      # nobody pays after the death month
            elif ev["event"].startswith("Death"):
                stop = 1
            elif ev["event"].startswith("Retro-canceled"):
                stop = min(stop, max(ev["correct_month"], e.start))   # stopped paying at the first unpaid month
                notes.append([e.p["pn"], e.p["first"], e.p["last"], "Missed checks", "", "",
                              f"no checks from {MONTHS[stop - 1]}; retro-canceled back to {MONTHS[stop - 1]} in {MONTHS[ev['report_month'] - 1]}"])
        late = L.random() < 0.06 and e.start <= 10 and stop == 13
        late_m = L.randint(e.start, 10) if late else None
        for m in range(e.start, min(e.end, stop)):
            amt = e.amounts(m)[2]
            if m == late_m:
                continue
            if late_m and m == late_m + 1:
                entry(e, "Off-cycle", day(m), amt + e.amounts(late_m)[2],
                      f"{MONTHS[late_m - 1]} check came late, paid with {MONTHS[m - 1]}")
                continue
            entry(e, "Check", day(m), amt)

    # Returned drafts: people later canceled for receivables, plus a few that were paid again off-cycle
    drafted = lambda e: e.drafter in ("Vendor 1", "Vendor 2", "Internal ACH")
    for e in ALL:
        for ev in ev_by.get(e.p["pn"], []):
            if ev["event"].startswith("Retro-canceled") and drafted(e):
                for m in range(max(ev["correct_month"], e.start), ev["report_month"]):
                    entry(e, "Return", day(m), -e.amounts(m)[2],
                          f"draft returned; retro-canceled back to {MONTHS[ev['correct_month'] - 1]}")
    steady = [e for e in ALL if drafted(e) and e.start == 1 and e.end == 13 and e.p["pn"] not in ev_by]
    for e in L.sample(sorted(steady, key=lambda e: e.p["pn"]), 8):
        m = L.randint(1, 10)
        entry(e, "Return", day(m), -e.amounts(m)[2], f"draft returned in {MONTHS[m - 1]}")
        entry(e, "Off-cycle", day(m + 1), e.amounts(m)[2], f"returned {MONTHS[m - 1]} draft paid again")

    entry(acc_e, "Return", dt.date(2025, acc_m + 1, 6), -acc_amt,
          f"accidental Internal ACH draft in {MONTHS[acc_m - 1]} (pays by check) returned")

    # Planted refunds: vendor drafts taken after a removal was found, refunded to the payer. Some stay open.
    for e, ev, r, found, amt in late_found:
        note = f"drafted on {MONTHS[r - 2]} 20 for {MONTHS[r - 1]}; removal found {found:%m/%d}"
        if L.random() < 0.6:
            entry(e, "Refund", day(min(r + L.choice([0, 1]), 12)), -amt, f"refunded the payer: {note}")
        else:
            notes.append([e.p["pn"], e.p["first"], e.p["last"], "Reimbursement owed (not issued)", "", amt,
                          f"{note}; still open at 12/31/2025"])

    # Planted refunds: drafted people billed after a retro death, a late age-out or a late 65 change. Some stay open.
    refund_cases = []
    for e in ALL:
        if not (drafted(e) or e.drafter == "Annual payment"):
            continue
        for ev in ev_by.get(e.p["pn"], []):
            c, r = max(ev["correct_month"], 1), ev["report_month"]
            if r <= c:
                continue
            if ev["event"].startswith("Death"):
                over = sum(e.amounts(m)[2] for m in range(c, min(r, 13)))
            elif ev["event"].startswith(("Dependent aged out", "Turned 65")) and r <= 12:
                over = (e.amounts(r - 1)[2] - e.amounts(r)[2]) * (r - c)
            else:
                continue
            if over > 0:
                refund_cases.append((e, ev, round(over, 2)))
    for e, ev, over in refund_cases:
        if L.random() < 0.6:
            m = min(ev["report_month"] + L.choice([0, 1, 2]), 12)
            entry(e, "Refund", day(m), -over, f"{ev['event']}: {ev['report_month'] - max(ev['correct_month'], 1)} month(s) overbilled")
        else:
            notes.append([e.p["pn"], e.p["first"], e.p["last"], "Planted: refund not yet issued", "", over,
                          f"{ev['event']}: still open at 12/31/2025"])

    # ======================================================================================
    # LEDGER POSTINGS: the actual general ledger for the period, 12 monthly files, accounts 1-3.
    # Opening balance $500.00 credit (1/1/2025); closing balance $2,000.00 debit (12/31/2025),
    # account 1 (retirees). COBRA opens at a made-up $1,180.50 debit. One line per entry type: billing, deposits (lump per
    # source), check deposits (batched by deposit date), off-cycle, return, refund, retro
    # adjustments, reclass. Payments post a few days after receipt, so some cross month-end.
    # ======================================================================================
    Q = random.Random(4417)
    hi = {(d[0], d[1]): d[4] for d in diffs}
    jan26 = dt.date(2026, 1, 1)
    gl, key = [], []          # gl line: dict(date, acct, desc, debit, credit, journal, note)

    def gl_line(when, acct_no, desc, debit=0.0, credit=0.0, journal=None, note=""):
        gl.append(dict(date=when, acct=acct_no, desc=desc, debit=round(debit, 2), credit=round(credit, 2),
                       journal=journal, note=note))
        return gl[-1]

    lag = lambda d, lo=1, hi_=4: d + dt.timedelta(days=Q.randint(lo, hi_))

    gl_line(dt.date(2025, 1, 1), 1, "Beginning balance", credit=500.00, journal="BB")      # retirees: $500.00 credit
    gl_line(dt.date(2025, 1, 1), 2, "Beginning balance", debit=1180.50, journal="BB")      # COBRA: made-up opening

    for m in range(1, 13):
        # Billing: one debit per account, equal to that month's Premium Billing and ledger detail
        bill = {1: 0.0, 2: 0.0, 3: 0.0}
        for e in ALL:
            if e.start <= m < e.end:
                bill[acct(e)] += e.amounts(m)[2]
                if e.p["pn"] in dep_life:
                    bill[3] += dep_life[e.p["pn"]]
        j = f"BIL{m:02d}"
        for a in (1, 2, 3):
            gl_line(dt.date(2025, m, 1), a, "Premium billing", debit=bill[a], journal=j)


    # Vendor and internal ACH deposits: one lump per source per account, exactly what each receipt report shows.
    # Vendor drafts post in the draft month (the January 2025 draft posted in December 2024, before this GL starts).
    for (src, m), dep in sorted(dep_reg.items()):
        drafted_on = draft_date(src, m)
        if drafted_on.year < 2025:
            continue
        received = drafted_on if src in VENDORS else dt.date(2025, m, Q.randint(1, 3))
        when = lag(received, 1, 3)
        j = f"DEP{m:02d}{src[0]}{src[-1]}"
        for a in (1, 2, 3):
            if dep[a]:
                gl_line(when, a, f"Deposit - {src}", credit=dep[a], journal=j)

    # Check deposits: payment log checks batched by deposit date and account
    batches = defaultdict(float)
    for r in log_rows:
        if r[4] == "Check" and r[5].year == 2025:
            batches[(r[5], r[3])] += r[6]
    check_lines = []
    for (d, a), amt in sorted(batches.items()):
        check_lines.append(gl_line(lag(d, 1, 3), a, "Check deposit", credit=amt, journal=f"CHK{d:%m%d}"))

    # Off-cycle, return and refund: one line each, from the payment log
    for r in log_rows:
        if r[4] in ("Off-cycle", "Return", "Refund") and r[5].year == 2025:
            amt = abs(r[6])
            ln = gl_line(lag(r[5]), r[3], r[4], debit=amt if r[4] != "Off-cycle" else 0.0,
                         credit=amt if r[4] == "Off-cycle" else 0.0, journal=f"{r[4][:3].upper()}{r[0]}")
            ln["pn"] = r[0]

    # Retro adjustments: billing reversed for months after a death, late age-out or late 65 change,
    # posted when the change was found (the report month). Not every one has a refund behind it.
    for ev in events:
        e = (E.get(ev["p"]["pn"]) or C.get(ev["p"]["pn"]))
        c, r = max(ev["correct_month"], 1), ev["report_month"]
        if r <= c or r > 12:
            continue
        if ev["event"].startswith("Death"):
            amt, desc = sum(e.amounts(x)[2] for x in range(c, r)), "Retro death adjustment"
        elif ev["event"].startswith(("Dependent aged out", "Turned 65")):
            amt, desc = (e.amounts(r - 1)[2] - e.amounts(r)[2]) * (r - c), "Retro rate adjustment"
        else:
            continue
        if amt > 0:
            ln = gl_line(dt.date(2025, r, Q.randint(12, 24)), acct(e), desc, credit=amt, journal=f"ADJ{e.p['pn']}")
            ln["pn"] = e.p["pn"]

    # Cutoff misses inside the year: four late-month check batches post the next month
    late_month = [ln for ln in check_lines if ln["date"].month < 12 and ln["date"].day >= 22]
    for ln in Q.sample(late_month, 4):
        old = ln["date"]
        ln["date"] = dt.date(old.year, old.month + 1, Q.randint(1, 3))
        key.append(["Cutoff", ln["journal"], ln["acct"], ln["desc"], ln["credit"],
                    f"received {old:%m/%d}, posted {ln['date']:%m/%d}: in the {MONTHS[old.month]} file, not {MONTHS[old.month - 1]}"])

    # Misposts: three items hit the wrong account; one is reclassed later
    def pick(desc, a, month):
        return Q.choice([ln for ln in gl if ln["desc"] == desc and ln["acct"] == a and ln["date"].month == month])

    mp = pick("Check deposit", 2, 3)
    mp["acct"] = 1
    key.append(["Mispost", mp["journal"], 1, mp["desc"], mp["credit"], "COBRA check batch posted to account 1, never corrected"])
    for month in (5, 10):
        mp = pick("Deposit - Vendor 1", 3, month)
        mp["credit"] = round(mp["credit"] - 12.00, 2)
        gl_line(mp["date"], 1, mp["desc"], credit=12.00, journal=mp["journal"])
        key.append(["Mispost", mp["journal"], 1, mp["desc"], 12.00,
                    f"$12.00 of {MONTHS[month - 1]} dependent life went to the retiree account; account 3 looks unpaid but isn't"])
    off = [ln for ln in gl if ln["desc"] == "Off-cycle" and ln["acct"] == 1 and ln["date"].month >= 9]
    mp = Q.choice(off) if off else pick("Check deposit", 1, 10)
    mp["acct"] = 2
    key.append(["Mispost", mp["journal"], 2, mp["desc"], mp["credit"], "retiree payment posted to account 2, never corrected"])

    # Planted year-end cutoff: late-December check batches post in January 2026, and one December check
    # is short-paid. The retiree account's ending balance is an arbitrary round number.
    in_year = lambda ln: ln["date"] < jan26
    bal = lambda a=1: round(sum(ln["debit"] - ln["credit"] for ln in gl if in_year(ln) and ln["acct"] == a), 2)
    need = round(2000.00 - bal(), 2)
    dec_late = sorted([ln for ln in check_lines if ln["date"].month == 12 and ln["date"].day >= 15 and ln["acct"] == 1],
                      key=lambda ln: ln["date"])
    # Planted: costing not keyed. A few retirees' premiums never reach the GL for a run of months, though
    # Premium Billing bills them correctly, so the GL is short that billing.
    target = int(round(max(-need, 0) * 100)) + Q.randint(60000, 120000)   # leaves room for year-end cutoff checks
    with_events = {ev["p"]["pn"] for ev in events}
    cands = sorted((e for e in E.values() if e.start == 1 and e.end == 13 and e.p["pn"] not in with_events
                    and e.p["pn"] not in dep_life and e.drafter != "Annual payment" and len(e.med) == 1
                    and e.amounts(1)[2] >= 40), key=lambda e: e.p["pn"])
    Q.shuffle(cands)
    misses, picked, total = set(), [], 0
    for e in cands:
        if total >= target and len(picked) >= 4:
            break
        k = Q.randint(2, 4)
        start = Q.randint(1, 13 - k)
        months = list(range(start, start + k))
        amt = int(round(sum(e.amounts(m)[2] for m in months) * 100))
        total += amt
        picked.append((e, months, amt / 100))
        for m in months:
            misses.add((e.p["pn"], m))
            ln = next(x for x in gl if x["desc"] == "Premium billing" and x["acct"] == 1 and x["date"].month == m)
            ln["debit"] = round(ln["debit"] - e.amounts(m)[2], 2)
    for e, months, amt in picked:
        key.append(["Costing not keyed", f"BIL{months[0]:02d}", 1, "Premium billing", round(amt, 2),
                    f"person {e.p['pn']}: {MONTHS[months[0] - 1]} to {MONTHS[months[-1] - 1]} billed on Premium Billing but missing from the ledger; manual entry needed"])
    write_gl_detail(frozenset(misses))
    with open(os.path.join(CHECK, "costing-not-keyed.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Person Number", "First Name", "Last Name", "Months Missing From GL", "Amount Missing"])
        for e, months, amt in picked:
            w.writerow([e.p["pn"], e.p["first"], e.p["last"], ", ".join(MONTHS[m - 1] for m in months), round(amt, 2)])
    need = round(2000.00 - bal(), 2)
    cents = int(round(need * 100))
    if cents <= 0:
        raise SystemExit(f"balance {bal()}: need {need}")
    reach = {0: []}
    for ln in dec_late:
        v = int(round(ln["credit"] * 100))
        for s0, path in list(reach.items()):
            s1 = s0 + v
            if s1 <= cents and s1 not in reach:
                reach[s1] = path + [ln]
    best = max(reach)
    for ln in reach[best]:
        old = ln["date"]
        ln["date"] = dt.date(2026, 1, Q.randint(2, 5))
        key.append(["Cutoff (year-end)", ln["journal"], ln["acct"], ln["desc"], ln["credit"],
                    f"received {old:%m/%d/%Y}, posts {ln['date']:%m/%d/%Y}: not in any 2025 file"])
    short = round((cents - best) / 100, 2)
    if short:
        # one December check payer sends a check for less than billed
        cand = [r for r in log_rows if r[4] == "Check" and r[3] == 1 and r[5].month == 12 and r[5].year == 2025 and r[6] > short + 20
                and not any(ln["date"] >= jan26 and ln["journal"] == f"CHK{r[5]:%m%d}" for ln in gl)]
        r = Q.choice(sorted(cand))
        r[6] = round(r[6] - short, 2)
        notes.append([r[0], r[1], r[2], "Short-paid check", r[5].isoformat(), r[6],
                      f"check came in {short:,.2f} less than billed; balance still owed"])
        for ln in check_lines:
            if ln["journal"] == f"CHK{r[5]:%m%d}" and ln["acct"] == r[3]:
                ln["credit"] = round(ln["credit"] - short, 2)
                break
        key.append(["Short pay", f"CHK{r[5]:%m%d}", r[3], "Check deposit", short,
                    f"person {r[0]} paid {short:,.2f} less than billed in December"])
    assert bal() == 2000.00, bal()

    # Write the 12 monthly ledger postings files
    gl_dir2 = os.path.join(DATA, "Ledger Postings")
    os.makedirs(gl_dir2, exist_ok=True)
    gl.sort(key=lambda ln: (ln["date"], ln["journal"], ln["acct"]))
    post_no, tx = {}, 0
    for ln in gl:
        if ln["date"] >= jan26:
            continue
        tx += 1
        ln["tx"] = f"TX{tx:06d}"
        k = (ln["journal"], ln["date"].month)
        post_no.setdefault(k, f"{ln['date']:%y%m}-{len([1 for x in post_no if x[1] == ln['date'].month]) + 1:04d}")
        ln["post"] = post_no[k]
    for m in range(1, 13):
        wb = Workbook()
        ws = wb.active
        ws.title = "Ledger Postings"
        ws.append(["Transaction ID", "Post Number", "Accounting Date", "Account Number", "Description", "Debit",
                   "Credit"])
        for c_ in ws[1]:
            c_.font = Font(bold=True)
        for ln in gl:
            if ln["date"].year == 2025 and ln["date"].month == m:
                ws.append([ln["tx"], ln["post"], ln["date"], ln["acct"], ln["desc"], ln["debit"] or None,
                           ln["credit"] or None])
        for cell in ws.iter_rows(min_row=2, min_col=3, max_col=3):
            cell[0].number_format = "mm/dd/yyyy"
        for col in (6, 7):
            for cell in ws.iter_rows(min_row=2, min_col=col, max_col=col):
                cell[0].number_format = "#,##0.00"
        for col, w in zip(range(1, 8), [15, 13, 16, 16, 24, 13, 13]):
            ws.column_dimensions[get_column_letter(col)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(os.path.join(gl_dir2, f"{MONTHS[m - 1]}.xlsx"))

    # Answer key: every planted GL item, plus balances by account
    with open(os.path.join(CHECK, "ledger-postings-key.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        # The Ledger Postings lines carry no person number, so the key names the GL line itself
        # (Transaction ID, Post Number, Accounting Date) for checking a reconciliation against it.
        def gl_ref(row):
            item, journal, a_, desc, amt = row[:5]
            hits = [ln for ln in gl if ln.get("journal") == journal and ln["acct"] == a_ and ln["desc"] == desc]
            if len(hits) > 1:
                hits = [ln for ln in hits if amt in (ln["debit"], ln["credit"])] or hits
            ln = hits[0] if len(hits) == 1 else None
            if ln is None or "tx" not in ln:
                where = "removed: never posted" if item == "Refund not issued" else "not in a 2025 file"
                return ["", "", "", where]
            return [ln["tx"], ln["post"], ln["date"].isoformat(), ""]
        w.writerow(["Item", "Transaction ID", "Post Number", "Accounting Date", "Account", "Description", "Amount",
                    "Note"])
        for row in key:
            tx_, post_, date_, where = gl_ref(row)
            w.writerow([row[0], tx_, post_, date_, row[2], row[3], row[4], row[5] + (f" ({where})" if where else "")])
        for a in (1, 2, 3):
            b = round(sum(ln["debit"] - ln["credit"] for ln in gl if in_year(ln) and ln["acct"] == a), 2)
            w.writerow(["Ending balance 12/31/2025", "", "", "", a, "", b, "debit if positive, credit if negative"])
        acc_ln = next(ln for ln in gl if ln["journal"] == f"DEP{acc_m:02d}IH" and ln["acct"] == 2)
        w.writerow(["Accidental draft", acc_ln["tx"], acc_ln["post"], acc_ln["date"].isoformat(), 2,
                    "Deposit - Internal ACH", acc_amt,
                    f"person {acc_e.p['pn']} (COBRA, pays by check) drafted in {MONTHS[acc_m - 1]}; returned {MONTHS[acc_m]}"])
    print("Ledger postings lines:", sum(1 for ln in gl if in_year(ln)), " ending balances:", {a: bal(a) for a in (1, 2, 3)})

    log_rows.sort(key=lambda r: (r[5], r[0]))
    wb = Workbook()
    ws = wb.active
    ws.title = "Payment Log"
    ws.append(["Person Number", "First Name", "Last Name", "Account Number Affected", "Action", "Date", "Amount"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in log_rows:
        ws.append(r)
    for cell in ws.iter_rows(min_row=2, min_col=6, max_col=6):
        cell[0].number_format = "mm/dd/yyyy"
    for cell in ws.iter_rows(min_row=2, min_col=7, max_col=7):
        cell[0].number_format = "#,##0.00;-#,##0.00"
    for col, w in zip(range(1, 8), [14, 13, 14, 24, 11, 12, 12]):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(os.path.join(DATA, "Payment Log.xlsx"))
    with open(os.path.join(CHECK, "payment-log-notes.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Person Number", "First Name", "Last Name", "Item", "Date", "Amount", "Note"])
        w.writerows(notes)
    print("payment log rows:", len(log_rows), dict(Counter(r[4] for r in log_rows)))

    wl.save_worker_list(people)
    label_answer_key()
    print("monthly rows:", dict(zip(MONTHS, counts)))
    print("unique persons:", len(E), " events:", len(events))


def label_answer_key():
    """Adds a first column, Synthetic = Yes, to every answer key CSV, so a file shared alone still says so."""
    for name in sorted(os.listdir(CHECK)):
        if not name.endswith(".csv"):
            continue
        path = os.path.join(CHECK, name)
        with open(path, newline="", encoding="utf-8") as f:
            rows = list(csv.reader(f))
        if rows and rows[0][0] == "Synthetic":
            continue
        with open(path, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerows([["Synthetic"] + rows[0]] + [["Yes"] + r for r in rows[1:]])


if __name__ == "__main__":
    main()
