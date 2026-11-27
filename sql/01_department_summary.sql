-- Approval and denial rates for each department.
-- Only departments with at least 50 requests are kept, so small groups do not skew the rates.

SELECT
    ROLE_DEPTNAME                                   AS department,
    COUNT(*)                                        AS total_requests,
    SUM(ACTION)                                     AS approved,
    COUNT(*) - SUM(ACTION)                          AS denied,
    ROUND(1.0 * (COUNT(*) - SUM(ACTION)) / COUNT(*), 4) AS denial_rate
FROM access_requests
GROUP BY ROLE_DEPTNAME
HAVING COUNT(*) >= 50
ORDER BY denial_rate DESC;
