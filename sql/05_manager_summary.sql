-- Manager view: which managers' teams hold the most approved unusual access.
-- MGR_ID is the employee's manager. The data does not say who approved each request,
-- so this shows where to start reviews, not who made a mistake.
-- Only managers with at least 10 requests are kept.

SELECT
    MGR_ID                                                   AS manager_id,
    COUNT(*)                                                 AS team_requests,
    SUM(CASE WHEN ACTION = 1 AND baseline_status = 'Outside baseline' THEN 1 ELSE 0 END) AS unusual_approved,
    ROUND(1.0 * SUM(CASE WHEN ACTION = 1 AND baseline_status = 'Outside baseline' THEN 1 ELSE 0 END)
          / COUNT(*), 4)                                     AS unusual_approved_share
FROM access_baseline
GROUP BY MGR_ID
HAVING COUNT(*) >= 10
ORDER BY unusual_approved DESC, unusual_approved_share DESC;
