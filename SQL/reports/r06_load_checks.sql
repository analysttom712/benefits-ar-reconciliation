-- Report 6: Load and data quality checks (synthetic data only)
-- Each check counts the rows that break it. Every count should be 0.
SELECT 'Files that failed their own footer or line checks' AS check_name,
       (SELECT COUNT(*) FROM load_log WHERE status <> 'OK') AS failures
UNION ALL
SELECT 'Receipt lines not matched to a person',
       (SELECT COUNT(*) FROM premium_receipt WHERE person_number IS NULL)
UNION ALL
SELECT 'Vendor lines whose name differs from the person record',
       (SELECT COUNT(*)
        FROM premium_receipt r
        JOIN person p ON p.person_number = r.person_number
        WHERE r.source <> 'Internal ACH'
          AND (upper(r.first_name) <> upper(p.first_name) OR upper(r.last_name) <> upper(p.last_name)))
UNION ALL
SELECT 'People billed twice in the same month',
       (SELECT COUNT(*) FROM (SELECT 1 FROM billing_month
                              GROUP BY person_number, report_month HAVING COUNT(*) > 1))
UNION ALL
SELECT 'Overlapping enrollment ranges',
       (SELECT COUNT(*)
        FROM benefit_enrollment_history a
        JOIN benefit_enrollment_history b
          ON a.person_number = b.person_number
         AND a.effective_start_date < b.effective_start_date
         AND b.effective_start_date <= a.effective_end_date)
UNION ALL
SELECT 'Overlapping assignment ranges',
       (SELECT COUNT(*)
        FROM assignment_history a
        JOIN assignment_history b
          ON a.person_number = b.person_number
         AND a.effective_start_date < b.effective_start_date
         AND b.effective_start_date <= a.effective_end_date)
UNION ALL
SELECT 'Billed people missing from the worker list',
       (SELECT COUNT(DISTINCT b.person_number)
        FROM billing_month b LEFT JOIN person p ON p.person_number = b.person_number
        WHERE p.person_number IS NULL)
UNION ALL
SELECT 'Ledger detail people missing from the worker list',
       (SELECT COUNT(DISTINCT l.person_number)
        FROM ledger_detail l LEFT JOIN person p ON p.person_number = l.person_number
        WHERE p.person_number IS NULL)
UNION ALL
SELECT 'Duplicate SSNs',
       (SELECT COUNT(*) FROM (SELECT ssn FROM person GROUP BY ssn HAVING COUNT(*) > 1))
UNION ALL
SELECT 'Blank amounts on any money table',
       (SELECT COUNT(*) FROM premium_receipt WHERE amount IS NULL)
     + (SELECT COUNT(*) FROM ledger_detail WHERE debit IS NULL)
     + (SELECT COUNT(*) FROM payment_log WHERE amount IS NULL);
