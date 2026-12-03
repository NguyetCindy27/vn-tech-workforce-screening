-- Tinix Vietnamese Job Descriptions: clean, deduplicate, parse salary and experience.
-- Input: table `raw` (the parquet file loaded as-is).

-- Step 1: normalise text. A small share of titles are stored in decomposed Unicode (NFD),
-- which breaks Vietnamese keyword matching, so everything is NFC-normalised first.
CREATE OR REPLACE TABLE norm AS
WITH label_years AS (
    -- single-label categories used mostly in 2026 come from a different site than the
    -- single-label categories used in 2022-2025 (e.g. "IT phần mềm" vs "IT Phần mềm")
    SELECT job_industry,
           count(*) FILTER (WHERE year = 2026) > count(*) FILTER (WHERE year < 2026) AS mostly_2026
    FROM raw GROUP BY job_industry
)
SELECT
    id,
    year,
    nfc_normalize(trim(job_title)) AS job_title,
    lower(nfc_normalize(trim(job_title))) AS title_lc,
    nfc_normalize(trim(coalesce(company_name, ''))) AS company_name,
    -- company key: lower case, drop legal-form words and punctuation so that
    -- "Công ty TNHH ABC" and "CÔNG TY TNHH ABC." match
    trim(regexp_replace(regexp_replace(lower(nfc_normalize(coalesce(company_name, ''))),
        'công ty|cổ phần|trách nhiệm hữu hạn|tnhh|cp|jsc|co\.|ltd|vietnam|việt nam', '', 'g'),
        '[^\pL\pN]+', ' ', 'g')) AS company_key,
    lower(nfc_normalize(coalesce(location, ''))) AS location,
    job_type,
    job_industry,
    lower(nfc_normalize(coalesce(job_industry, ''))) AS ind_lc,
    experience_level,
    job_position,
    salary,
    md5(coalesce(job_description, '')) AS desc_hash,
    lower(nfc_normalize(coalesce(requirements, '') || ' ' || coalesce(job_description, ''))) AS text_lc,
    -- The category labels follow different taxonomies, which identifies the source site.
    CASE
        WHEN job_industry LIKE '%,%' THEN 'Source A (multi-tag)'
        WHEN job_industry LIKE '% / %' THEN 'Source B (slash)'
        WHEN job_industry LIKE '% - %' THEN 'Source C (dash)'
        WHEN label_years.mostly_2026 THEN 'Source E (single label, 2026 style)'
        ELSE 'Source D (single label)'
    END AS source_style
FROM raw LEFT JOIN label_years USING (job_industry);

-- Step 2: exact duplicates (same title, company, location and description).
CREATE OR REPLACE TABLE dedup1 AS
SELECT * FROM (
    SELECT *, row_number() OVER (PARTITION BY title_lc, company_key, location, desc_hash ORDER BY year DESC, id) AS rk
    FROM norm
) WHERE rk = 1;

-- Step 3: reposts. The same company posting the same title in the same year is flagged
-- as a repost (even if the description was edited or it appeared on another site).
-- The main analysis drops flagged rows; a robustness check keeps them.
CREATE OR REPLACE TABLE jobs AS
SELECT
    * EXCLUDE (rk, rk2),
    rk2 > 1 AS is_repost,
    -- Monthly salary midpoint in million VND. Weekly/daily pay and "under X" are left null.
    CASE
        WHEN s IS NULL OR regexp_matches(s, 'tuần|ngày|giờ|dưới') THEN NULL
        WHEN regexp_matches(s, 'usd') THEN avg_num * 26000 / 1e6        -- USD at ~26,000 VND
        WHEN regexp_matches(s, 'triệu') THEN avg_num
        WHEN regexp_matches(s, 'vnd') THEN avg_num / 1e6
    END AS salary_raw_m,
    CASE
        WHEN e = 'không' THEN 0.0
        WHEN regexp_matches(e, '^dưới') THEN e_first / 2
        WHEN regexp_matches(e, '^lên đến') THEN NULL
        ELSE e_first
    END AS exp_years
FROM (
    SELECT
        *,
        lower(salary) AS s,
        lower(trim(experience_level)) AS e,
        -- numbers in the salary text: VND amounts lose their thousand separators,
        -- "triệu" amounts keep a decimal comma/point
        list_avg(list_transform(
            regexp_extract_all(
                CASE WHEN regexp_matches(lower(salary), 'triệu') THEN replace(lower(salary), ',', '.')
                     ELSE replace(replace(lower(salary), '.', ''), ',', '') END,
                '[0-9]+(\.[0-9]+)?'),
            lambda x: TRY_CAST(x AS DOUBLE))) AS avg_num,
        TRY_CAST(replace(regexp_extract(lower(experience_level), '[0-9]+([,.][0-9]+)?'), ',', '.') AS DOUBLE) AS e_first
    FROM (
        SELECT *, row_number() OVER (PARTITION BY title_lc, company_key, year ORDER BY id) AS rk2
        FROM dedup1
    )
) t
;

-- Implausible monthly salaries are treated as missing.
ALTER TABLE jobs ADD COLUMN salary_m_vnd DOUBLE;
UPDATE jobs SET salary_m_vnd = CASE WHEN salary_raw_m BETWEEN 2 AND 200 THEN salary_raw_m END;

CREATE OR REPLACE TABLE quality AS
SELECT 'raw_rows' AS metric, count(*)::DOUBLE AS value FROM raw
UNION ALL SELECT 'exact_duplicates_removed', (SELECT count(*) FROM raw) - (SELECT count(*) FROM dedup1)
UNION ALL SELECT 'reposts_flagged', count(*) FILTER (WHERE is_repost) FROM jobs
UNION ALL SELECT 'clean_rows', count(*) FILTER (WHERE NOT is_repost) FROM jobs
UNION ALL SELECT 'salary_missing_share', avg((salary_m_vnd IS NULL)::INT) FROM jobs WHERE NOT is_repost
UNION ALL SELECT 'experience_missing_share', avg((exp_years IS NULL)::INT) FROM jobs WHERE NOT is_repost;
