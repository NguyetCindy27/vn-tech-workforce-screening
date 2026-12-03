-- Skill groups detected in requirements + description text (Tinix has no skills column).
CREATE OR REPLACE TABLE skill_patterns AS
SELECT * FROM (VALUES
    ('SQL & relational databases', '\b(sql|mysql|postgres\w*|oracle|t-sql|pl/sql|sql server)\b'),
    ('Python', '\b(python|pandas|numpy)\b'),
    ('Java', '\b(java|spring|spring boot)\b'),
    ('JavaScript / TypeScript', 'javascript|typescript|reactjs|react\.js|\b(react|angular|vue|vuejs|nodejs|node\.js)\b'),
    ('C# / .NET', 'c#|\.net\b|asp\.net|\bdotnet\b'),
    ('Cloud (AWS / Azure / GCP)', '\b(aws|azure|gcp|google cloud)\b'),
    ('Docker, Kubernetes & CI/CD', 'docker|kubernetes|\bk8s\b|ci/cd|jenkins|gitlab ci|terraform'),
    ('Linux & scripting', '\b(linux|unix|shell script|bash)\b'),
    ('Networking & security', 'ccna|firewall|tường lửa|\b(lan|wan|vpn|tcp/ip)\b|quản trị mạng|an ninh mạng|bảo mật'),
    ('Agile / Scrum & Jira', '\b(agile|scrum|kanban|jira|confluence)\b'),
    ('BI & Excel', 'power bi|tableau|looker|\bexcel\b'),
    ('Machine learning', 'machine learning|deep learning|tensorflow|pytorch|scikit|\b(nlp|llm|computer vision)\b'),
    ('Software testing', 'selenium|kiểm thử|test case|testcase|\b(qa|tester)\b'),
    ('Requirements & modelling', '\b(uml|bpmn|use case|user story|srs|brd)\b|phân tích yêu cầu|phân tích nghiệp vụ|quy trình nghiệp vụ|đặc tả'),
    ('ERP platforms', '\b(erp|odoo|sap|misa|fast accounting)\b'),
    ('C/C++ & embedded', 'c\+\+|nhúng|embedded|firmware|vi điều khiển|\b(stm32|arduino|rtos)\b'),
    ('Hardware & office IT', 'phần cứng|máy in|sửa chữa máy|lắp đặt|cài đặt phần mềm|cài đặt hệ điều hành|office 365|microsoft 365|camera|thiết bị văn phòng|\bhelpdesk\b')
) t(skill_group, pattern);

CREATE OR REPLACE TABLE family_skills AS
SELECT f.posting_id, f.role_family, p.skill_group
FROM role_families f JOIN skill_patterns p ON regexp_matches(f.skills_lc, p.pattern);

