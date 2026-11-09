-- Report 3: Person-months that need action, with the cause and the next step (synthetic data only)
-- Division comes from the assignment in effect on the first day of that month (effective dating).
-- Parameter :p_month = a month start, or NULL for every month.
SELECT
    pm.report_month,
    pm.person_number,
    p.first_name,
    p.last_name,
    a.division,
    pm.account_number,
    pm.payment_method,
    pm.cause,
    pm.next_step,
    pm.billed,
    pm.paid,
    pm.difference
FROM person_month pm
JOIN person p
  ON p.person_number = pm.person_number
LEFT JOIN assignment_history a
  ON a.person_number = pm.person_number
 AND pm.report_month BETWEEN a.effective_start_date AND a.effective_end_date
WHERE pm.needs_action = 'Yes'
  AND (:p_month IS NULL OR pm.report_month = :p_month)
ORDER BY pm.cause, pm.report_month, p.last_name;
