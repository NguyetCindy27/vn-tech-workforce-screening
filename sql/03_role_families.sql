CREATE OR REPLACE TABLE role_families AS
WITH base AS (
    SELECT
        row_number() OVER () AS posting_id,
        *,
        text_lc AS skills_lc
    FROM tech_jobs
),
fe AS (
    SELECT
        *,
        regexp_matches(skills_lc, 'react|angular|vue|html|css|flutter|android|ios|swift|kotlin|react native|figma') AS has_fe_skill,
        regexp_matches(skills_lc, 'java|\.net|c#|node|php|python|golang|spring|laravel|django|sql|microservice|api') AS has_be_skill
    FROM base
)
SELECT
    *,
    CASE
        WHEN regexp_matches(title_lc, 'revit|autocad|công trình|xây dựng') THEN 'Not tech (excluded)'
        WHEN regexp_matches(title_lc, 'lãnh đạo kỹ thuật|tech lead|trưởng nhóm|giám đốc|head of|trưởng phòng|trưởng bộ phận|kiến trúc sư|architect|(^|[^\pL])cto($|[^\pL])|quản lý kỹ thuật') THEN 'Leadership & architecture (excluded)'
        WHEN tech_segment = 'Data & AI' AND regexp_matches(title_lc, 'analyst|phân tích|bi|business intelligence|insight|quản trị dữ liệu|master data|crm') AND NOT regexp_matches(title_lc, 'dba|database|cơ sở dữ liệu') THEN 'Data analysis & BI'
        WHEN tech_segment = 'Data & AI' AND regexp_matches(title_lc, 'scien|khoa học dữ liệu|research|nghiên cứu|machine learning|deep learning|computer vision|nlp|ml engineer|mlops|(^|[^\pL])ml($|[^\pL])') THEN 'Data science & ML research'
        WHEN tech_segment = 'Data & AI' AND regexp_matches(title_lc, '(^|[^\pL])(ai|genai|llm)($|[^\pL])|trí tuệ nhân tạo|chatbot') THEN 'AI application engineering'
        WHEN tech_segment = 'Data & AI' THEN 'Data engineering & databases'
        WHEN regexp_matches(title_lc, 'nhúng|embedded|firmware|iot|autosar|vi điều khiển') THEN 'Embedded & IoT'
        WHEN regexp_matches(title_lc, 'brse|comtor|cầu nối|it communicator') THEN 'IT bridge (BrSE / Comtor)'
        WHEN (regexp_matches(title_lc, 'business analyst|phân tích kinh doanh|phân tích nghiệp vụ') OR regexp_matches(job_title, '(^|[^\pL])BA($|[^\pL])')) THEN 'Business analysis'
        WHEN tech_segment = 'IT Business & Product' THEN 'Project & product management'
        WHEN regexp_matches(title_lc, 'bảo mật hệ thống|bảo mật thông tin|bảo mật mạng|security|an ninh mạng|an toàn thông tin|redteam|(^|[^\pL])soc($|[^\pL])') THEN 'Cybersecurity'
        WHEN regexp_matches(title_lc, 'devops|cloud|sre|đám mây') THEN 'DevOps & cloud'
        WHEN tech_segment = 'Infrastructure, Cloud & Security' AND regexp_matches(title_lc, 'helpdesk|helpdest|help desk|support|hỗ trợ|kỹ thuật viên|kỹ thuật máy tính|nhân viên it|it executive|phần cứng|eod|giám sát') THEN 'Helpdesk & IT support'
        WHEN tech_segment = 'Infrastructure, Cloud & Security' THEN 'System & network administration'
        WHEN regexp_matches(title_lc, 'test|kiểm thử|(^|[^\pL])qa($|[^\pL])|(^|[^\pL])qc($|[^\pL])|kiểm tra thủ công') THEN 'Software testing'
        WHEN regexp_matches(title_lc, 'triển khai|hỗ trợ phần mềm|erp|odoo|sap|huấn luyện viên phần mềm|tư vấn triển khai') THEN 'Software implementation & ERP'
        WHEN regexp_matches(title_lc, 'game|unity|unreal|cocos|trò chơi') THEN 'Game development'
        WHEN regexp_matches(title_lc, 'mobile|android|ios|flutter|react native|swift|kotlin') THEN 'Mobile development'
        WHEN regexp_matches(title_lc, 'fullstack|full-stack|full stack') THEN 'Backend & full-stack development'
        WHEN regexp_matches(title_lc, 'front|giao diện|góc cạnh|ui developer|reactjs|vuejs|angular') THEN 'Frontend web development'
        WHEN regexp_matches(title_lc, 'back|phụ trợ|server|java|\.net|php|node|python|golang|c#|fullstack|full-stack|full stack|stack đầy đủ|thống nhất') THEN 'Backend & full-stack development'
        WHEN has_fe_skill AND NOT has_be_skill AND regexp_matches(skills_lc, 'flutter|android|ios|swift|kotlin|react native') THEN 'Mobile development'
        WHEN has_fe_skill AND NOT has_be_skill THEN 'Frontend web development'
        WHEN has_be_skill THEN 'Backend & full-stack development'
        ELSE 'Software engineering (unspecified)'
    END AS role_family
FROM fe;
