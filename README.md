# Benefits receivables reconciliation (synthetic data)

A Power BI model that ties out a year of benefits premiums across billing, three payment channels, a payment log and the general ledger, and gives every difference a cause and a next step. The same reconciliation is rebuilt in Python and SQL, starting from the vendor PDFs, and gets the same answers. Case study: [analysttom712.github.io/projects/benefits-ledger.html](https://analysttom712.github.io/projects/benefits-ledger.html).

## Data

Every file is synthetic: made-up people, organizations, IDs, rates and amounts. `Data/` holds the worker list, dependents, a payment log, and monthly files for premium billing, two vendor receipt reports, internal ACH receipts, ledger detail and ledger postings. SSN-format values are in the 900 range with middle digits 01–49: never issued as SSNs and not used for ITINs.

In a setup like this, vendor reports often arrive as PDFs. `Data/Vendor PDFs/` has them:
- In this scenario, neither vendor sends a person number.
- Both show only the last 4 of the SSN, and one amount per person.
- The two vendors use different layouts.

Power BI starts from the cleaned tables. The Python and SQL version starts from the PDFs.

## Model

A star schema with four dimensions: Dim Person, Dim Month, Dim Account and Dim Dependent. Six fact tables hang off them: Fact Billing, Fact Receipts, Fact Payment Log, Fact Ledger Postings, Fact Ledger Detail and Fact Person Month. Fact Person Month brings billed, drafted, paid and GL amounts for each person and month into one row, so every difference has a cause. All totals come from the `_Measures` table.

![Power BI model view: four dimensions, six fact tables and the measures table](Screenshots/model-diagram.png)

## Answer key

`Answer Key/` lists every problem planted in the exercise: late-reported deaths, late Medicare and age-out changes, vendor drafts after a removal, cutoff timing, misposts, premiums missing from the ledger because costing wasn't keyed, and retro cancellations that were never reversed. Use it to check the model's results.

## How to open

Open `Portfolio_Recon.pbip` in Power BI Desktop. In Transform data, set the `DataFolder` parameter to your copy of the `Data` folder, then refresh.

## Python and SQL version

```bash
pip install openpyxl pypdf reportlab
cd Python
python run_reports.py
```

This extracts the vendor PDFs, matches every line to a person by SSN, and loads everything into SQLite with effective-dated HR tables. Then it runs six SQL reports and checks 13 results against the Power BI model and the answer key. Reports are saved to `Output/reports/`. Details: [Python/README.md](Python/README.md) and [SQL/README.md](SQL/README.md).

## Credits

I designed the scenario, the planted problems and the tie-outs. Claude (AI) wrote the Python, SQL and DAX at my direction; I set the vendor formats, matching rules and checks, and reviewed every result. `Scripts/` generates the data and the Power BI files.
