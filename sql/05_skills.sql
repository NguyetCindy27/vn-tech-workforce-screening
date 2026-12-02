CREATE OR REPLACE TABLE tech_skills_long AS
SELECT DISTINCT
    t.posting_id,
    t.tech_segment,
    CASE
        WHEN regexp_matches(s.skill, 'sql|mysql|postgres|oracle|t-sql|pl/sql') THEN 'SQL & relational databases'
        WHEN regexp_matches(s.skill, 'python|pandas|numpy') THEN 'Python'
        WHEN regexp_matches(s.skill, '^java$|spring|java ') THEN 'Java'
        WHEN regexp_matches(s.skill, 'javascript|typescript|react|angular|vue|node') THEN 'JavaScript / TypeScript'
        WHEN regexp_matches(s.skill, 'c#|\.net|asp') THEN 'C# / .NET'
        WHEN regexp_matches(s.skill, 'aws|azure|gcp|google cloud|cloud') THEN 'Cloud (AWS / Azure / GCP)'
        WHEN regexp_matches(s.skill, 'docker|kubernetes|k8s|ci/cd|jenkins|gitlab ci|terraform|devops') THEN 'Docker, Kubernetes & CI/CD'
        WHEN regexp_matches(s.skill, 'linux|unix|shell|bash') THEN 'Linux & scripting'
        WHEN regexp_matches(s.skill, 'network|mạng|ccna|firewall|security|bảo mật') THEN 'Networking & security'
        WHEN regexp_matches(s.skill, 'agile|scrum|kanban|jira|confluence') THEN 'Agile / Scrum & Jira'
        WHEN regexp_matches(s.skill, 'power bi|tableau|excel|looker') THEN 'BI & Excel'
        WHEN regexp_matches(s.skill, 'machine learning|deep learning|tensorflow|pytorch|scikit|nlp|llm|computer vision') THEN 'Machine learning'
        WHEN regexp_matches(s.skill, 'test|selenium|kiểm thử|qa') THEN 'Software testing'
        WHEN regexp_matches(s.skill, 'uml|bpmn|requirement|yêu cầu|nghiệp vụ|use case') THEN 'Requirements & modelling'
    END AS skill_group
FROM (SELECT row_number() OVER () AS posting_id, * FROM tech_jobs) t,
     unnest(regexp_extract_all(lower(coalesce(t.technical_skills, '')), '''([^'']+)''', 1)) AS s(skill);

CREATE OR REPLACE TABLE skill_demand AS
WITH n AS (SELECT count(*) AS tech_postings FROM tech_jobs)
SELECT
    skill_group,
    count(DISTINCT posting_id) AS postings,
    round(count(DISTINCT posting_id) / any_value(tech_postings), 4) AS share_of_tech_postings
FROM tech_skills_long, n
WHERE skill_group IS NOT NULL
GROUP BY skill_group
ORDER BY postings DESC;

CREATE OR REPLACE TABLE skill_demand_by_segment AS
WITH seg AS (SELECT tech_segment, count(*) AS seg_postings FROM tech_jobs GROUP BY tech_segment)
SELECT
    l.tech_segment,
    l.skill_group,
    count(DISTINCT l.posting_id) AS postings,
    round(count(DISTINCT l.posting_id) / any_value(seg.seg_postings), 4) AS share_of_segment
FROM tech_skills_long l
JOIN seg USING (tech_segment)
WHERE l.skill_group IS NOT NULL
GROUP BY l.tech_segment, l.skill_group
ORDER BY l.tech_segment, postings DESC;
