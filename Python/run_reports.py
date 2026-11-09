"""Builds the database, runs every SQL report, saves each one as a CSV, and checks the results
against the Power BI model and the answer key. Synthetic data only.

Run:  python run_reports.py
Output: Output/recon.db and Output/reports/*.csv
Exit code 0 means every check passed.
"""
import csv
import os
import sqlite3
import sys

import load_db

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SQL = os.path.join(ROOT, "SQL")
OUT = os.path.join(ROOT, "Output", "reports")
MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]

# What the Power BI model found on the same data (checked in DAX query view)
POWER_BI_CAUSES = {
    "Costing not keyed (GL missing)": 51, "Billed after death": 45, "Retro-canceled, not adjusted": 27,
    "Drafted after removal": 18, "Returned draft": 8, "Missed payment": 6,
    "Drafted in error": 1, "Short or unpaid": 1,
}
BALANCES = {  # account: (January opening, December ending)
    1: (-500.00, 2000.00), 2: (1180.50, 2150.85), 3: (None, 24.00),
}
CHECK_CUTOFF = -960.00   # late-December checks that post in January 2026


def run(db, name, p_month=None):
    with open(os.path.join(SQL, "reports", name), encoding="utf-8") as f:
        cur = db.execute(f.read(), {"p_month": p_month})
    cols = [c[0] for c in cur.description]
    return cols, [dict(zip(cols, r)) for r in cur.fetchall()]


def save(name, cols, rows):
    with open(os.path.join(OUT, name.replace(".sql", ".csv")), "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(rows)


def main():
    load_db.main()
    db = sqlite3.connect(load_db.DB)
    for script in ("02_match_receipts.sql", "10_views.sql"):
        db.executescript(open(os.path.join(SQL, script), encoding="utf-8").read())
    os.makedirs(OUT, exist_ok=True)

    results = {}
    for name in sorted(os.listdir(os.path.join(SQL, "reports"))):
        cols, rows = run(db, name)
        save(name, cols, rows)
        results[name] = rows
        print(f"  {name:32} {len(rows):5} rows")

    checks = []

    def check(label, ok, detail=""):
        checks.append(ok)
        print(f"  [{'PASS' if ok else 'FAIL'}] {label}{(': ' + detail) if detail else ''}")

    print("\nChecks")
    by_cause = {r["cause"]: r["person_months"] for r in results["r04_exceptions_by_cause.sql"]}
    check("Exceptions by cause match Power BI", by_cause == POWER_BI_CAUSES,
          f"{sum(by_cause.values())} person-months")

    # Costing not keyed: same people and months as the answer key, and the same dollars
    with open(os.path.join(ROOT, "Answer Key", "costing-not-keyed.csv"), newline="") as f:
        key = list(csv.DictReader(f))
    key_pm = {(int(r["Person Number"]), f"2025-{MONTHS.index(m.strip()) + 1:02d}-01")
              for r in key for m in r["Months Missing From GL"].split(",")}
    costing = [r for r in results["r03_exceptions.sql"] if r["cause"] == "Costing not keyed (GL missing)"]
    sql_pm = {(r["person_number"], r["report_month"]) for r in costing}
    key_total = round(sum(float(r["Amount Missing"]) for r in key), 2)
    sql_total = round(sum(r["billed"] for r in costing), 2)
    check("Costing not keyed matches the answer key", sql_pm == key_pm and sql_total == key_total,
          f"{len(sql_pm)} person-months, ${sql_total:,.2f}")

    ties = results["r02_tie_outs.sql"]
    year = {c: round(sum(r[c] for r in ties), 2) for c in ties[0] if c != "report_month"}
    check("Ledger detail vs billing = the costing gap", year["ledger_detail_vs_billing"] == -key_total,
          f"${year['ledger_detail_vs_billing']:,.2f}")
    check("Checks vs payment log = the December cutoff", year["checks_vs_payment_log"] == CHECK_CUTOFF,
          f"${year['checks_vs_payment_log']:,.2f}")
    for c in ("billing_vs_ledger_detail", "vendor1_deposit_vs_report", "vendor2_deposit_vs_report", "ach_deposit_vs_report"):
        check(f"Tie-out {c} is 0.00 every month", all(r[c] == 0 for r in ties))

    rf = results["r01_roll_forward.sql"]
    check("Roll-forward check is 0.00 on every row", all(r["check_should_be_zero"] == 0 for r in rf))
    for acct, (opening, ending) in BALANCES.items():
        rows = [r for r in rf if r["account_number"] == acct]
        jan = next(r for r in rows if r["report_month"] == "2025-01-01")
        dec = next(r for r in rows if r["report_month"] == "2025-12-01")
        ok = dec["ending_balance"] == ending and (opening is None or jan["opening_balance"] == opening)
        check(f"Account {acct} balances match Power BI", ok,
              f"opening ${jan['opening_balance']:,.2f}, ending ${dec['ending_balance']:,.2f}")

    bad = [r for r in results["r06_load_checks.sql"] if r["failures"]]
    check("Load and data quality checks are all 0", not bad, "; ".join(r["check_name"] for r in bad))

    print(f"\n{sum(checks)} of {len(checks)} checks passed. Reports saved to {OUT}")
    db.close()
    return 0 if all(checks) else 1


if __name__ == "__main__":
    sys.exit(main())
