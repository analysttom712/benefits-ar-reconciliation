-- Report 5: Rate changes keyed late (synthetic data only)
--   Late Medicare: Medicare eligible but still billed a pre-65 medical rate
--                  (the highest post-65 rate is 620.00).
--   Late age-out:  after the month a child turns 26, dental should drop. Same dental = late.
-- Parameter :p_month = a month start, or NULL for every month.
WITH flag_month AS (
    SELECT person_number, MIN(report_month) AS flag_month
    FROM billing_month
    WHERE dependent_turning_26 = 'Yes'
    GROUP BY person_number
),
dental_at_flag AS (
    SELECT f.person_number, f.flag_month, b.dental AS dental_at_flag
    FROM flag_month f
    JOIN billing_month b
      ON b.person_number = f.person_number
     AND b.report_month = f.flag_month
)
SELECT 'Late Medicare change' AS issue, b.report_month, b.person_number, p.first_name, p.last_name,
       b.medical, b.dental, b.total_premium
FROM billing_month b
JOIN person p ON p.person_number = b.person_number
WHERE b.worker_type = 'Retiree'
  AND b.medicare_eligible = 'Yes'
  AND b.medical > 620
  AND (:p_month IS NULL OR b.report_month = :p_month)
UNION ALL
SELECT 'Late age-out', b.report_month, b.person_number, p.first_name, p.last_name,
       b.medical, b.dental, b.total_premium
FROM billing_month b
JOIN dental_at_flag f ON f.person_number = b.person_number
JOIN person p ON p.person_number = b.person_number
WHERE b.report_month > f.flag_month
  AND b.dental = f.dental_at_flag
  AND (:p_month IS NULL OR b.report_month = :p_month)
ORDER BY 1, 2, 5;
