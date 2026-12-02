CREATE OR REPLACE TABLE segment_summary AS
WITH totals AS (
    SELECT count(*) AS all_postings FROM jobs
)
SELECT
    tech_segment,
    count(*) AS postings,
    round(count(*) / sum(count(*)) OVER (), 4) AS share_of_tech,
    round(count(*) / any_value(all_postings), 4) AS share_of_all_postings,
    round(avg(CASE WHEN salary_m_vnd IS NOT NULL THEN 1 ELSE 0 END), 4) AS salary_disclosed_share,
    median(salary_m_vnd) AS median_salary_m_vnd,
    round(avg(CASE WHEN exp_years <= 1 THEN 1 ELSE 0 END), 4) AS entry_level_share,
    count(*) FILTER (WHERE contract_type LIKE '%Thực tập%') AS internship_postings
FROM tech_jobs, totals
GROUP BY tech_segment
UNION ALL
SELECT
    'All tech roles',
    count(*),
    1.0,
    round(count(*) / any_value(all_postings), 4),
    round(avg(CASE WHEN salary_m_vnd IS NOT NULL THEN 1 ELSE 0 END), 4),
    median(salary_m_vnd),
    round(avg(CASE WHEN exp_years <= 1 THEN 1 ELSE 0 END), 4),
    count(*) FILTER (WHERE contract_type LIKE '%Thực tập%')
FROM tech_jobs, totals
UNION ALL
SELECT
    'All postings (market)',
    count(*),
    NULL,
    1.0,
    round(avg(CASE WHEN salary_m_vnd IS NOT NULL THEN 1 ELSE 0 END), 4),
    median(salary_m_vnd),
    round(avg(CASE WHEN exp_years <= 1 THEN 1 ELSE 0 END), 4),
    count(*) FILTER (WHERE contract_type LIKE '%Thực tập%')
FROM jobs
ORDER BY postings DESC;
