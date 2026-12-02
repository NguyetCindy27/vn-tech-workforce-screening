CREATE OR REPLACE TABLE salary_by_experience AS
WITH banded AS (
    SELECT
        tech_segment AS segment,
        salary_m_vnd,
        CASE
            WHEN exp_years <= 1 THEN '0-1 yr'
            WHEN exp_years <= 4 THEN '2-4 yrs'
            ELSE '5+ yrs'
        END AS experience_band
    FROM tech_jobs
    UNION ALL
    SELECT
        'All tech roles',
        salary_m_vnd,
        CASE WHEN exp_years <= 1 THEN '0-1 yr' WHEN exp_years <= 4 THEN '2-4 yrs' ELSE '5+ yrs' END
    FROM tech_jobs
    UNION ALL
    SELECT
        'All postings (market)',
        salary_m_vnd,
        CASE WHEN exp_years <= 1 THEN '0-1 yr' WHEN exp_years <= 4 THEN '2-4 yrs' ELSE '5+ yrs' END
    FROM jobs
)
SELECT
    segment,
    experience_band,
    count(*) AS postings,
    count(salary_m_vnd) AS postings_with_salary,
    median(salary_m_vnd) AS median_salary_m_vnd,
    quantile_cont(salary_m_vnd, 0.25) AS p25_salary_m_vnd,
    quantile_cont(salary_m_vnd, 0.75) AS p75_salary_m_vnd
FROM banded
GROUP BY segment, experience_band
ORDER BY segment, experience_band;

CREATE OR REPLACE TABLE salary_gap AS
SELECT
    segment,
    max(median_salary_m_vnd) FILTER (WHERE experience_band = '0-1 yr') AS entry_median,
    max(median_salary_m_vnd) FILTER (WHERE experience_band = '2-4 yrs') AS mid_median,
    round(max(median_salary_m_vnd) FILTER (WHERE experience_band = '2-4 yrs')
        / max(median_salary_m_vnd) FILTER (WHERE experience_band = '0-1 yr') - 1, 4) AS mid_vs_entry_premium
FROM salary_by_experience
GROUP BY segment
ORDER BY segment;
