# SQL: matching and reports

*Synthetic data only. Every person, SSN, ID and amount is made up and planted for this exercise.*

The same reconciliation as the Power BI model, written in SQL. It runs in SQLite through `Python/run_reports.py` and gets the same answers as the DAX: 157 person-months needing action, the $20,783.50 costing gap and the ($960.00) December check cutoff.

Claude (AI) wrote the Python, SQL and DAX at my direction; I set the vendor formats, matching rules and checks, and reviewed every result.

## Files, in the order they run

| File | What it is |
|---|---|
| `01_schema.sql` | The tables. HR tables are effective-dated. |
| `02_match_receipts.sql` | Matches every vendor and ACH line to a person, and records how it matched |
| `10_views.sql` | Shared views: billing by month, journal entries grouped, and the person-month match with a cause for every row |
| `reports/r01_roll_forward.sql` | Opening + each kind of entry = ending, by account and month |
| `reports/r02_tie_outs.sql` | Six tie-outs by month: $0.00 means two sources agree |
| `reports/r03_exceptions.sql` | Every person-month that needs action, with cause and next step |
| `reports/r04_exceptions_by_cause.sql` | The same, summed by cause |
| `reports/r05_medicare_and_age_outs.sql` | Rate changes keyed late |
| `reports/r06_load_checks.sql` | Load and data quality checks: every count should be 0 |

## Report style

Each report is one query that takes one month parameter, `:p_month`, so it runs for one month or for all of them.

- `:p_month = '2025-03-01'` runs March only.
- `:p_month = NULL` runs every month.

## The matching rules (`02_match_receipts.sql`)

| Source | Sends | Match rule |
|---|---|---|
| Internal ACH | Person number | Direct |
| Vendor 1 and Vendor 2 | SSN last 4 + name | Tier 1: last 4 + first name + last name. Tier 2: last 4 + last name. |

A line is matched only if its best tier finds **exactly one** person. If it finds none or more than one, the line stays unmatched and the reason is recorded in `match_method`. Then it shows on the load checks report instead of being guessed.

Why two tiers: the last 4 digits alone repeat often (about 1,900 shared groups among 8,000 people). Last 4 + first and last name is unique in this data. Tier 2 is there for a nickname or a typo in the first name.

## Effective dating

A row is true from `effective_start_date` through `effective_end_date`. To get what was true on a day, join on that day:

```sql
LEFT JOIN assignment_history a
  ON a.person_number = pm.person_number
 AND pm.report_month BETWEEN a.effective_start_date AND a.effective_end_date
```

`billing_month` rebuilds each month's billing the same way: a person is billed in every month whose first day falls inside one of their enrollment ranges.

## The cause rules (`10_views.sql`, `person_month`)

Every person-month gets exactly one cause. The rules are checked **in order**, and the first one that fits wins, the same as the DAX `SWITCH ( TRUE (), ... )`:

1. Coverage month in 2026 → prepaid next year
2. Billed for a month after the date of death → billed after death
3. Billed, but nothing reached the ledger detail → costing not keyed
4. Billed, nothing paid, and dropped before December (not an annual payer) → retro-canceled, not adjusted
5. Not billed, but drafted → drafted after removal
6. Drafted, but pays by check → drafted in error
7. Annual payer → annual payment (timing)
8. Not billed, but paid → received, not billed
9. A returned draft left a shortfall → returned draft
10. Paid equals billed → ties
11. The extra equals that person's dependent life → dependent life in receipt
12. An off-cycle payment made up a past month → off-cycle catch-up
13. Billed and nothing paid → missed payment
14. Underpaid → short or unpaid
15. Overpaid → overpaid

Ties, dependent life in receipt, off-cycle catch-up, annual payment and prepaid next year need no action. Everything else does.

## Notes for other databases

The SQL is mostly standard: CTEs, `CASE`, `COALESCE`, `UNION`, window functions and `BETWEEN` on dates. The SQLite-specific parts are the date functions (start and end of month); other databases have their own versions. It has only been run in SQLite.
