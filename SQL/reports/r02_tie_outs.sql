-- Report 2: Six tie-outs by month (synthetic data only)
-- Each column compares two sources. 0.00 means they agree.
-- Parameter :p_month = a month start, or NULL for all of 2025.
WITH months AS (
    SELECT month_start FROM month_calendar
    WHERE month_start BETWEEN '2025-01-01' AND '2025-12-01'
      AND (:p_month IS NULL OR month_start = :p_month)
),
gl AS (
    SELECT report_month,
           SUM(CASE WHEN entry_group = 'Billing' THEN net ELSE 0 END) AS billing_journal,
           SUM(CASE WHEN entry_group = 'Checks'  THEN net ELSE 0 END) AS checks_posted,
           SUM(CASE WHEN deposit_source = 'Vendor 1'     THEN credit ELSE 0 END) AS vendor1_deposit,
           SUM(CASE WHEN deposit_source = 'Vendor 2'     THEN credit ELSE 0 END) AS vendor2_deposit,
           SUM(CASE WHEN deposit_source = 'Internal ACH' THEN credit ELSE 0 END) AS ach_deposit
    FROM ledger_posting_grouped
    GROUP BY report_month
),
detail AS (
    SELECT report_month,
           SUM(debit) AS detail_all,
           SUM(CASE WHEN account_number <> 3 THEN debit ELSE 0 END) AS detail_premium
    FROM ledger_detail
    GROUP BY report_month
),
billing AS (
    SELECT report_month, SUM(total_premium) AS billed
    FROM billing_month
    GROUP BY report_month
),
receipts AS (                                 -- vendors are matched by the month they drafted
    SELECT draft_month,
           SUM(CASE WHEN source = 'Vendor 1'     THEN amount ELSE 0 END) AS vendor1,
           SUM(CASE WHEN source = 'Vendor 2'     THEN amount ELSE 0 END) AS vendor2,
           SUM(CASE WHEN source = 'Internal ACH' THEN amount ELSE 0 END) AS ach
    FROM premium_receipt
    GROUP BY draft_month
),
checks_logged AS (
    SELECT date(action_date, 'start of month') AS report_month, SUM(amount) AS logged
    FROM payment_log
    WHERE action = 'Check'
    GROUP BY date(action_date, 'start of month')
)
SELECT
    m.month_start AS report_month,
    ROUND(COALESCE(gl.billing_journal, 0) - COALESCE(d.detail_all, 0), 2)  AS billing_vs_ledger_detail,
    ROUND(COALESCE(d.detail_premium, 0) - COALESCE(b.billed, 0), 2)        AS ledger_detail_vs_billing,
    ROUND(COALESCE(gl.vendor1_deposit, 0) - COALESCE(r.vendor1, 0), 2)     AS vendor1_deposit_vs_report,
    ROUND(COALESCE(gl.vendor2_deposit, 0) - COALESCE(r.vendor2, 0), 2)     AS vendor2_deposit_vs_report,
    ROUND(COALESCE(gl.ach_deposit, 0) - COALESCE(r.ach, 0), 2)             AS ach_deposit_vs_report,
    ROUND(-COALESCE(gl.checks_posted, 0) - COALESCE(c.logged, 0), 2)       AS checks_vs_payment_log
FROM months m
LEFT JOIN gl              ON gl.report_month = m.month_start
LEFT JOIN detail d        ON d.report_month = m.month_start
LEFT JOIN billing b       ON b.report_month = m.month_start
LEFT JOIN receipts r      ON r.draft_month = m.month_start
LEFT JOIN checks_logged c ON c.report_month = m.month_start
ORDER BY m.month_start;
