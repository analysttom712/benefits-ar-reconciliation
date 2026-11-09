-- Report 4: Exceptions by cause (synthetic data only)
-- Amounts are paid minus billed: negative is underpaid, positive is collected and owed back.
-- Parameter :p_month = a month start, or NULL for every month.
SELECT
    cause,
    next_step,
    COUNT(*) AS person_months,
    COUNT(DISTINCT person_number) AS people,
    ROUND(SUM(billed), 2) AS billed,
    ROUND(SUM(difference), 2) AS amount
FROM person_month
WHERE needs_action = 'Yes'
  AND (:p_month IS NULL OR report_month = :p_month)
GROUP BY cause, next_step
ORDER BY person_months DESC, cause;
