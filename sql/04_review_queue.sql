-- Review queue: access that was APPROVED but sits outside the department baseline.
-- These are the grants a reviewer should check first (least privilege).

SELECT
    request_id,
    RESOURCE,
    MGR_ID,
    ROLE_DEPTNAME AS department,
    ROLE_CODE,
    dept_resource_requests,
    company_resource_requests,
    baseline_status
FROM access_baseline
WHERE ACTION = 1
  AND baseline_status = 'Outside baseline'
ORDER BY company_resource_requests ASC;
