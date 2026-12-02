CREATE OR REPLACE TABLE raw AS
SELECT * FROM read_csv('data/raw/VietJobs.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE jobs AS
WITH numbered AS (
    SELECT
        *,
        row_number() OVER (PARTITION BY job_title, location, description ORDER BY job_title) AS dup_rank
    FROM raw
)
SELECT
    trim(job_title) AS job_title,
    lower(trim(job_title)) AS title_lc,
    lower(trim(location)) AS location,
    category,
    contract_type,
    technical_skills,
    experience_required,
    CASE
        WHEN experience_required = 'Không yêu cầu' THEN 0.0
        WHEN experience_required LIKE '% tháng' THEN CAST(split_part(experience_required, ' ', 1) AS DOUBLE) / 12
        WHEN experience_required LIKE '% năm' THEN CAST(split_part(experience_required, ' ', 1) AS DOUBLE)
    END AS exp_years,
    CASE
        WHEN salary_avg LIKE '% triệu' THEN CAST(split_part(salary_avg, ' ', 1) AS DOUBLE)
    END AS salary_m_vnd
FROM numbered
WHERE dup_rank = 1;

CREATE OR REPLACE TABLE quality AS
SELECT 'raw_rows' AS metric, count(*)::DOUBLE AS value FROM raw
UNION ALL SELECT 'duplicates_removed', (SELECT count(*) FROM raw) - (SELECT count(*) FROM jobs)
UNION ALL SELECT 'clean_rows', count(*) FROM jobs
UNION ALL SELECT 'negotiable_salary_share', avg(CASE WHEN salary_m_vnd IS NULL THEN 1 ELSE 0 END) FROM jobs
UNION ALL SELECT 'unparsed_experience', count(*) FILTER (WHERE exp_years IS NULL) FROM jobs;
