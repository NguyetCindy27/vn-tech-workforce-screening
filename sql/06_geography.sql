CREATE OR REPLACE TABLE geography AS
WITH city AS (
    SELECT
        CASE
            WHEN location LIKE '%hà nội%' OR location LIKE '%hà đông%' THEN 'Hanoi'
            WHEN location LIKE '%hồ chí minh%' THEN 'Ho Chi Minh City'
            WHEN location LIKE '%đà nẵng%' THEN 'Da Nang'
            ELSE 'Other provinces'
        END AS city,
        1 AS is_any,
        0 AS is_tech
    FROM jobs
    UNION ALL
    SELECT
        CASE
            WHEN location LIKE '%hà nội%' OR location LIKE '%hà đông%' THEN 'Hanoi'
            WHEN location LIKE '%hồ chí minh%' THEN 'Ho Chi Minh City'
            WHEN location LIKE '%đà nẵng%' THEN 'Da Nang'
            ELSE 'Other provinces'
        END,
        0,
        1
    FROM tech_jobs
)
SELECT
    city,
    sum(is_any) AS all_postings,
    sum(is_tech) AS tech_postings,
    round(sum(is_tech) / sum(sum(is_tech)) OVER (), 4) AS share_of_tech,
    round(sum(is_tech) / sum(is_any), 4) AS tech_intensity
FROM city
GROUP BY city
ORDER BY tech_postings DESC;
