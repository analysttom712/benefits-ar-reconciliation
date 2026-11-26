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

## What the business should do

The reconciliation flagged 157 person-months for action across 2025. Most of the dollars come from three process gaps, not one-off mistakes, so the fixes below are listed by the dollars they cover. All amounts come from `Output/reports/` and are synthetic. They show scale and priority, not any real employer's results.

1. **Check that costing is keyed when someone enrolls.** $20,783.50 was billed to 18 people over 51 person-months but never reached the ledger, because costing wasn't set up. Members paid, so the shortfall sits only in the ledger. Compare the billing report with ledger detail every month. That tie-out showed a gap every month in 2025, from $42.50 in January to $3,228.00 in November. A setup miss would have been caught in its first month instead of building up all year.
2. **Post the reversal in the same month as the retro cancellation.** 27 person-months for 11 people ($19,273.85) were canceled but never reversed. They still read as money owed to us. Treat a cancellation as done only once its reversal has posted.
3. **Get deaths into the HR system faster.** 24 people were billed for 45 person-months after their date of death ($10,415.00), so refunds are due to estates. Check monthly against a death notification source instead of waiting for a family to call.
4. **Stop vendor drafts on the day someone is removed.** 18 people were drafted $7,120.00 after removal, and each one is owed a refund. Send removals to the vendors in the same cycle, then confirm the next draft file leaves them out.
5. **Give collections an owner and a deadline.** There are 6 missed payments ($2,761.00), 8 returned drafts ($2,295.00) and 1 short payment ($26.00). Each needs an owner, a collection attempt and a date to cancel coverage under the plan's rules.
6. **Schedule Medicare and age-out changes ahead of time.** 5 Medicare rate changes and 7 dependent age-outs were processed late. Birth dates show who turns 65 or 26, so build a 60-day look-ahead list instead of reacting after billing is already wrong.
7. **Label timing differences so nobody works them as errors.** Some checks post the month after they're logged and clear the next month. December's ($960.00) is checks received in late December that post in January. Note the cutoff in the year-end close.

The load checks found no data problems: every file matched its own totals, every receipt matched one person, and there were no duplicates or overlaps. The gaps are in the process, not the data.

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
