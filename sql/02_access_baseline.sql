-- Access baseline: how often each resource is requested inside each department,
-- and how often it is requested across the whole company.
-- A resource that only one person in a department has asked for is "outside the baseline".

DROP TABLE IF EXISTS access_baseline;

CREATE TABLE access_baseline AS
WITH dept_size AS (
    SELECT ROLE_DEPTNAME, COUNT(*) AS dept_requests
    FROM access_requests
    GROUP BY ROLE_DEPTNAME
),
dept_resource AS (
    SELECT ROLE_DEPTNAME, RESOURCE, COUNT(*) AS dept_resource_requests
    FROM access_requests
    GROUP BY ROLE_DEPTNAME, RESOURCE
),
company_resource AS (
    SELECT RESOURCE, COUNT(*) AS company_resource_requests
    FROM access_requests
    GROUP BY RESOURCE
)
SELECT
    r.request_id,
    r.ACTION,
    r.RESOURCE,
    r.MGR_ID,
    r.ROLE_DEPTNAME,
    r.ROLE_FAMILY,
    r.ROLE_CODE,
    s.dept_requests,
    dr.dept_resource_requests,
    cr.company_resource_requests,
    CASE
        WHEN s.dept_requests < 50 THEN 'Not assessed (small department)'
        WHEN dr.dept_resource_requests = 1 THEN 'Outside baseline'
        ELSE 'Within baseline'
    END AS baseline_status
FROM access_requests r
JOIN dept_size s         ON r.ROLE_DEPTNAME = s.ROLE_DEPTNAME
JOIN dept_resource dr    ON r.ROLE_DEPTNAME = dr.ROLE_DEPTNAME AND r.RESOURCE = dr.RESOURCE
JOIN company_resource cr ON r.RESOURCE = cr.RESOURCE;
