-- Does unusual access get denied more often?
-- Compares the denial rate inside and outside the department baseline.

SELECT
    baseline_status,
    COUNT(*)                                            AS total_requests,
    SUM(ACTION)                                         AS approved,
    COUNT(*) - SUM(ACTION)                              AS denied,
    ROUND(1.0 * (COUNT(*) - SUM(ACTION)) / COUNT(*), 4) AS denial_rate
FROM access_baseline
GROUP BY baseline_status
ORDER BY denial_rate DESC;
