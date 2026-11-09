"""The shared synthetic worker list for Thomas Baynum's portfolio projects.

Every person, number, SSN and organization here is made up.
SSNs use area 900-999 with group 01-49: a range the SSA never issues and the IRS
does not use for ITINs, so no value can belong to a real person.

About 15,000 rows (one per payroll relationship), 8,000 unique persons.
Region 1 people are those whose most recent payroll relationship is in Region 1.
Organization: made-up divisions in 3 regions. All counts here are arbitrary choices for the exercise.
Fixed seed, so the file is the same every time it is built.
"""
import datetime as dt
import os
import random

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(os.path.dirname(HERE), "Data")      # Data/
OUT = os.path.join(DATA, "Worker List.xlsx")
AS_OF = dt.date(2025, 12, 31)

# ---- organization: 10 divisions in 3 regions; Region 1 is the billing region in this exercise ----
ORG_NAMES = ["Ashford", "Brightwater", "Calloway", "Dunmore", "Everly", "Fairbank", "Glenhaven", "Hollis",
             "Ironwood", "Juniper"]
REGION_OF = [1, 1, 1, 1, 2, 2, 2, 3, 3, 3]
ORGS = []
for i, name in enumerate(ORG_NAMES):
    ORGS.append(dict(region=REGION_OF[i],
                     division=f"{name} Division",
                     legal_entity=f"{name} Holdings LLC",
                     business_unit=f"{name} BU {i + 1:02d}"))
D1 = [o for o in ORGS if o["region"] == 1]
D2 = [o for o in ORGS if o["region"] != 1]          # everyone outside Region 1

FIRST = """Aaron Abigail Adrian Alexis Alice Allison Amber Amy Andre Andrea Angela Anthony April Arthur Ashley Audrey
Barbara Benjamin Beverly Bobby Bonnie Bradley Brandon Brenda Brian Brittany Bruce Bryan Carl Carla Carol Caroline
Catherine Charles Charlotte Cheryl Christopher Cindy Clara Clarence Craig Crystal Curtis Cynthia Dale Daniel Danielle
Darlene David Dean Deborah Debra Dennis Derek Diana Diane Donald Donna Doris Dorothy Douglas Earl Edith Edward Eleanor
Elizabeth Ellen Emily Emma Eric Ernest Ethel Eugene Evelyn Frances Francis Frank Fred Gail Gary Gene George Gerald
Gladys Glenda Gloria Gordon Grace Gregory Harold Harry Hazel Heather Helen Henry Howard Irene Jack Jacqueline James
Janet Janice Jason Jean Jeffrey Jennifer Jeremy Jerry Jesse Jessica Joan Joe Joel John Johnny Jonathan Joseph Joyce
Juanita Judith Judy Julia Julie Justin Karen Katherine Kathleen Keith Kelly Kenneth Kevin Kimberly Larry Laura Lawrence
Leonard Leslie Linda Lisa Lois Lori Louis Louise Lucille Margaret Marie Marilyn Mark Martha Martin Marvin Mary Matthew
Melissa Michael Michelle Mildred Nancy Nathan Nicholas Nicole Norma Pamela Patricia Patrick Paul Paula Peggy Peter
Philip Phyllis Rachel Ralph Randy Raymond Rebecca Regina Richard Rita Robert Roger Ronald Rose Roy Ruby Russell Ruth
Ryan Samuel Sandra Sara Scott Sharon Shirley Stanley Stephanie Stephen Steven Susan Teresa Terry Theresa Thomas
Timothy Tina Todd Tonya Tracy Vanessa Vernon Victoria Vincent Virginia Walter Wanda Wayne Wendy William Willie Yvonne""".split()
LAST = """Smith Johnson Williams Brown Jones Garcia Miller Davis Rodriguez Martinez Hernandez Lopez Gonzalez Wilson Anderson
Thomas Taylor Moore Jackson Martin Lee Perez Thompson White Harris Sanchez Clark Ramirez Lewis Robinson Walker
Young Allen King Wright Scott Torres Nguyen Hill Flores Green Adams Nelson Baker Hall Rivera Campbell Mitchell
Carter Roberts Gomez Phillips Evans Turner Diaz Parker Cruz Edwards Collins Reyes Stewart Morris Morales Murphy
Cook Rogers Gutierrez Ortiz Morgan Cooper Peterson Bailey Reed Kelly Howard Ramos Kim Cox Ward Richardson Watson
Brooks Chavez Wood James Bennett Gray Mendoza Ruiz Hughes Price Alvarez Castillo Sanders Patel Myers Long Ross
Foster Jimenez Powell Jenkins Perry Russell Sullivan Bell Coleman Butler Henderson Barnes Fisher Vasquez Simmons
Romero Jordan Patterson Alexander Hamilton Graham Reynolds Griffin Wallace Moreno West Cole Hayes Bryant Herrera
Gibson Ellis Tran Medina Aguilar Stevens Murray Ford Castro Marshall Owens Harrison Fernandez McDonald Woods
Washington Kennedy Wells Vargas Henry Chen Freeman Webb Tucker Guzman Burns Crawford Olson Simpson Porter Hunter
Gordon Mendez Silva Shaw Snyder Mason Dixon Munoz Hunt""".split()   # common surnames nationwide


def rand_date(start, end):
    return start + dt.timedelta(days=random.randint(0, (end - start).days))


def age_on(b, d):
    return d.year - b.year - ((d.month, d.day) < (b.month, b.day))


# ---- who is who ----
N_PERSONS, N_REGION1 = 8000, 1400
HEAD = ["Person Number", "Payroll Relationship", "Region", "Most Recent Hire Date", "First Name", "Last Name",
        "SSN (synthetic 900-range)", "Division", "Legal Entity", "Business Unit", "Date of Birth", "Age", "Date of Death",
        "Employee Status"]


def make_people():
    """One dict per person. Deaths for Region 1 people are left blank here:
    build_premium_billing.py decides them, so the Worker List and the monthly
    reports come from the same events."""
    random.seed(20251231)
    region1_status = ["Retiree"] * 1120 + ["Surviving spouse"] * 224 + ["Active"] * 56
    other_status = ["Active"] * 4700 + ["Retiree"] * 1650 + ["Surviving spouse"] * 250
    # Relationship counts: 3,000 x1, 3,300 x2, 1,300 x3, 400 x4 = 15,100 rows
    rel_counts = [1] * 3000 + [2] * 3300 + [3] * 1300 + [4] * 400
    random.shuffle(region1_status)
    random.shuffle(other_status)
    random.shuffle(rel_counts)

    person_numbers = random.sample(range(1000, 100000), N_PERSONS)      # 4-5 digits, unique
    ssn_pool = set()
    while len(ssn_pool) < N_PERSONS:
        ssn_pool.add(f"{random.randint(900, 999)}-{random.randint(1, 49):02d}-{random.randint(1, 9999):04d}")
    ssns = sorted(ssn_pool)
    random.shuffle(ssns)

    people = []
    for i in range(N_PERSONS):
        region1 = i < N_REGION1
        status = region1_status[i] if region1 else other_status[i - N_REGION1]
        n_rel = rel_counts[i]
        if status == "Active":
            age = random.randint(50, 64) if region1 else random.randint(21, 66)
        else:
            age = random.randint(58, 94)
        dob = rand_date(dt.date(AS_OF.year - age - 1, AS_OF.month, AS_OF.day) + dt.timedelta(days=1),
                        dt.date(AS_OF.year - age, AS_OF.month, AS_OF.day))
        assert age_on(dob, AS_OF) == age

        # Outside Region 1, a small share of retirees have died (status stays Retiree in this synthetic file)
        dod = None
        if not region1 and status == "Retiree" and random.random() < 0.04:
            dod = rand_date(dt.date(2023, 1, 1), AS_OF)

        # Hire dates: first job at 18-30, each later relationship after the one before.
        # Retirees and surviving spouses: last hire before age 64 and at least two years before 12/31/2025.
        first_hire = dt.date(dob.year + random.randint(18, 30), dob.month, min(dob.day, 28))
        last_possible = min(AS_OF - dt.timedelta(days=30), dod or AS_OF)
        if status != "Active":
            last_possible = min(last_possible, dt.date(dob.year + 64, dob.month, min(dob.day, 28)),
                                dt.date(2023, 12, 31))
        if first_hire >= last_possible:
            first_hire = last_possible - dt.timedelta(days=365 * n_rel)
        span = max((last_possible - first_hire).days, n_rel)
        cuts = sorted(random.sample(range(0, span), n_rel))
        hires = [first_hire + dt.timedelta(days=c) for c in cuts]

        # Earlier relationships can sit in any division; the most recent decides the region
        # most people stay in one division; about a quarter of earlier jobs were somewhere else
        home = random.choice(D1 if region1 else D2)
        orgs = [home if random.random() < 0.75 else random.choice(ORGS) for _ in range(n_rel - 1)] + [home]
        people.append(dict(pn=person_numbers[i], first=random.choice(FIRST), last=random.choice(LAST),
                           ssn=ssns[i], dob=dob, dod=dod, status=status, region1=region1,
                           rels=list(zip(hires, orgs))))
    return people


def save_worker_list(people, path=OUT):
    rows = []
    for p in people:
        age_shown = age_on(p["dob"], p["dod"]) if p["dod"] else age_on(p["dob"], AS_OF)
        for r, (hire, o) in enumerate(p["rels"]):
            rows.append([p["pn"], f"{p['pn']}-{r + 1}", o["region"], hire, p["first"], p["last"], p["ssn"],
                         o["division"], o["legal_entity"], o["business_unit"], p["dob"], age_shown,
                         p["dod"], p["status"]])
    random.Random(7).shuffle(rows)

    wb = Workbook()
    ws = wb.active
    ws.title = "Worker List"
    ws.append(HEAD)
    for c in ws[1]:
        c.font = Font(bold=True)
    for row in rows:
        ws.append(row)
    for col in (4, 11, 13):
        for cell in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            cell[0].number_format = "mm/dd/yyyy"
    for col, w in zip(range(1, len(HEAD) + 1), [14, 20, 9, 20, 13, 14, 13, 24, 24, 18, 14, 6, 14, 17]):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)
    print("saved", path, len(rows), "rows")


if __name__ == "__main__":
    # The Worker List depends on the benefits events (deaths), so build everything together.
    import build_premium_billing
    build_premium_billing.main()
