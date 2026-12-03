CREATE OR REPLACE TABLE tech_jobs AS
WITH flags AS (
    SELECT
        *,
        regexp_matches(ind_lc, 'it phần mềm|it phần cứng|công nghệ thông tin|cntt|việc làm it|phần mềm|software') AS in_it_category,
        regexp_matches(title_lc, 'cnc|plc|giày|hệ thống điện|hvac|điều hòa|phay|tiện|lập trình cam|khuôn|báo cháy|tự động hóa|nội thất|e-learning|recruiter|tuyển dụng|user acquisition|chăm sóc khách hàng|kết nối khách hàng|kinh doanh|data kho|kho |chốt đơn|gán nhãn|xác thực dữ liệu|giảng viên|photographer|editor|seo|sáng tạo|kịch bản|sales|sale |bán hàng|tư vấn|telesales|business development|phát triển thị trường|marketing|tiếp thị|content|nội dung|nhập liệu|data entry|biên tập|thiết kế đồ|designer|kế toán|tài khoản|dán nhãn|huấn luyện viên ai|nhân viên dữ liệu|xử lý dữ liệu|thu ngân|nhà hàng|f&b|brand|trợ giảng|customer experience') AS non_tech_title
    FROM jobs
)
SELECT
    * EXCLUDE (in_it_category, non_tech_title),
    CASE
        WHEN in_it_category AND regexp_matches(title_lc, 'phân tích kinh doanh') THEN 'IT Business & Product'
        WHEN regexp_matches(title_lc, 'it comtor|brse|cầu nối') THEN 'IT Business & Product'
        WHEN non_tech_title THEN NULL
        WHEN regexp_matches(title_lc, 'data analyst|data engineer|data scientist|data platform|data & insights|bi analyst|phân tích dữ liệu|kỹ sư dữ liệu|khoa học dữ liệu|dữ liệu lớn|big data|hệ thống dữ liệu|quản trị dữ liệu|master data|database|cơ sở dữ liệu|business intelligence|machine learning|deep learning|computer vision|ai engineer|kỹ sư ai|thực tập sinh ai|ai consultant|ai researcher|r&d ai|(^|[^\pL\pN])(bi|ml|nlp|dba|llm|ai|genai)($|[^\pL\pN])')
            THEN 'Data & AI'
        WHEN regexp_matches(title_lc, 'devops|cloud|system admin|sysadmin|quản trị hệ thống|quản trị mạng|network|security|bảo mật hệ thống|bảo mật thông tin|bảo mật mạng|an ninh mạng|an toàn thông tin|helpdesk|help desk|it support|kỹ thuật máy tính|data center|trung tâm dữ liệu|kỹ sư mạng|kỹ sư hệ thống|system engineer|cntt|(^|[^\pL\pN])(sre|it)($|[^\pL\pN])')
            OR (in_it_category AND regexp_matches(title_lc, 'hạ tầng'))
            THEN 'Infrastructure, Cloud & Security'
        WHEN regexp_matches(title_lc, 'business analyst|phân tích nghiệp vụ|product owner|product manager|scrum|brse|it comtor|solution architect|kiến trúc sư giải pháp')
            OR regexp_matches(job_title, '(^|[^\pL\pN])(BA|PO)($|[^\pL\pN])')
            OR (in_it_category AND regexp_matches(title_lc, 'project manager|quản lý dự án|chủ sở hữu sản phẩm|quản lý sản phẩm|phân tích kinh doanh'))
            THEN 'IT Business & Product'
        WHEN regexp_matches(title_lc, 'developer|wordpress|lập trình|programmer|phát triển phần mềm|software|phần mềm|backend|back-end|frontend|front-end|fullstack|full-stack|full stack|mobile app|android|flutter|react|golang|nodejs|node\.js|automation test|nhà phát triển|tech lead|lãnh đạo kỹ thuật|trưởng nhóm công nghệ|giám đốc công nghệ|embedded|nhúng|firmware|(^|[^\pL\pN])(ios|java|php|python|dev|\.net)($|[^\pL\pN])')
            OR (in_it_category AND regexp_matches(title_lc, 'tester|kiểm thử|test lead|(^|[^\pL\pN])(qa|qc)($|[^\pL\pN])'))
            OR regexp_matches(title_lc, 'kiểm thử phần mềm|software test|tester')
            THEN 'Software Engineering'
    END AS tech_segment
FROM flags;

DELETE FROM tech_jobs WHERE tech_segment IS NULL;
