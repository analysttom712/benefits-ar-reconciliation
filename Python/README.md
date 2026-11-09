# Python: extract, load and check

*Synthetic data only. Every person, SSN, ID and amount is made up and planted for this exercise.*

These four scripts take the raw reports (Excel files and vendor PDFs), load them into one SQLite database, run the SQL reports, and check the answers against the Power BI model and the answer key.

Claude (AI) wrote the Python, SQL and DAX at my direction; I set the vendor formats, matching rules and checks, and reviewed every result.

## Run it

```bash
pip install openpyxl pypdf reportlab
python make_vendor_pdfs.py
python run_reports.py
```

`run_reports.py` rebuilds the database every time, so it always starts clean. It exits with code 0 only if every check passes.

## The scripts, in order

| Script | What it does | How it proves it worked |
|---|---|---|
| `make_vendor_pdfs.py` | Prints the Vendor 1 and Vendor 2 tables as PDF reports, each in its own layout | n/a (it creates the test input) |
| `extract_vendor_pdfs.py` | Reads the PDFs back into rows, one parser per vendor layout | Each file must match its own footer (record count and total) |
| `load_db.py` | Builds `Output/recon.db` from every source file | Rebuilds each month's billing from the date ranges and compares it to the original report. Logs every file in `load_log`. |
| `run_reports.py` | Runs the SQL, saves each report as a CSV, runs 13 checks | Prints PASS or FAIL for each check |

## The vendor reports

In this scenario, neither vendor sends the person number, so people have to be matched by SSN:

| | Vendor 1 | Vendor 2 |
|---|---|---|
| Name | First and last name, separate columns | "First Last" in one column |
| SSN | Last 4 only: `XXX-XX-1234` | Last 4 only: `XXX-XX-1234` |
| Amount | One total distribution, like `$1,416.00` | One collected amount, like `1416.00` |
| Draft date | Once, in the header | On every line |
| Footer | `Report total: $117,560.50  Members: 285` | `TOTAL COLLECTED 97185.40  COUNT 201` |

The extract reads the PDF text in layout mode, so each printed line stays one line. Then it splits columns wherever there are two or more spaces. A file that fails its own footer check is logged and **not loaded**, so a bad extract can't quietly change the numbers.

## Effective dating

HR systems usually keep history as date ranges, not monthly snapshots: a row is true from `effective_start_date` through `effective_end_date`, and the current row ends `9999-12-31`. `load_db.py` turns the source files into that shape:

- **Worker list → `assignment_history`.** Each payroll relationship runs from its hire date to the day before the next hire.
- **12 monthly billing reports → `benefit_enrollment_history`.** Months in a row with the same values for a person collapse into one range: 9,344 billing rows become 901 ranges.

The load then proves nothing was lost. For each month it asks the database which ranges cover that day and compares the result to the original report, row for row. If anything differs, the load stops.

## What the checks compare

| Check | Expected | Where the expected number comes from |
|---|---|---|
| Exceptions by cause | 157 person-months, same count for each of the 8 causes | The Power BI model, checked in DAX query view |
| Costing not keyed | Same 51 person-months and $20,783.50 | The answer key |
| Ledger detail vs billing, for the year | ($20,783.50), the costing gap | The answer key |
| Checks vs payment log, for the year | ($960.00), the December cutoff | The Power BI tie-out page |
| Billing, Vendor 1, Vendor 2 and ACH tie-outs | $0.00 every month | The Power BI tie-out page |
| Roll-forward | Opening + activity − ending = $0.00 on every row | Arithmetic |
| Account balances | ($500.00) to $2,000.00; $1,180.50 to $2,150.85; dependent life ends at $24.00 | The Power BI roll-forward page |
| Load and data quality | Every check counts 0 | `SQL/reports/r06_load_checks.sql` |
