"""Vietnamese version of the workbook: translate every visible label, rename sheets, keep formulas live.

Usage: python src/workbook_vi.py  (run after build_workbook.py; reads model/VN_Tech_Workforce_Screening_EN.xlsx, writes model/VN_Tech_Workforce_Screening.xlsx)
"""
import re
from pathlib import Path

from openpyxl import load_workbook

from xl_layout import polish

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "model" / "VN_Tech_Workforce_Screening_EN.xlsx"
OUT = ROOT / "model" / "VN_Tech_Workforce_Screening.xlsx"

SHEETS = {
    "Read me": "Hướng dẫn", "Data quality": "Chất lượng dữ liệu", "Family metrics": "Chỉ số nhóm nghề", "Scoring": "Chấm điểm",
    "Robustness": "Độ ổn định", "Trend": "Xu hướng", "Inputs": "Thông số đầu vào", "Engine": "Bảng tính toán", "Hurdle": "Hòa vốn",
    "Cash flow": "Dòng tiền", "Scenarios": "Kịch bản", "Sensitivity": "Độ nhạy", "Value check": "Kiểm tra lợi ích", "KPIs": "Chỉ tiêu thí điểm",
}

FAMILY = {
    "Backend & full-stack development": "Backend & Full-stack", "Frontend web development": "Frontend", "Mobile development": "Mobile",
    "AI application engineering": "Kỹ sư AI", "Software testing": "Kiểm thử phần mềm (Tester/QA)", "Data analysis & BI": "Phân tích dữ liệu & BI",
    "Data science & ML research": "Data Science & Machine Learning", "Data engineering & databases": "Data Engineer & DBA",
    "Business analysis": "Phân tích nghiệp vụ (BA)", "Game development": "Lập trình game", "Software implementation & ERP": "Triển khai phần mềm & ERP",
    "DevOps & cloud": "DevOps & Cloud", "IT bridge (BrSE / Comtor)": "Kỹ sư cầu nối (BrSE) & Comtor", "System & network administration": "Quản trị hệ thống & mạng",
    "Helpdesk & IT support": "IT Helpdesk & hỗ trợ kỹ thuật", "Project & product management": "Quản lý dự án & sản phẩm (PM/PO)",
    "Cybersecurity": "An toàn thông tin", "Embedded & IoT": "Lập trình nhúng & IoT",
}

# model inputs and engine columns (variable names in the English file)
VAR = {
    "participants": "Số học viên", "months": "Thời gian khóa học", "allowance": "Phụ cấp học viên",
    "partner_share": "Tỷ lệ phụ cấp đối tác chi trả", "mentor_ratio": "Số học viên trên một mentor", "mentor_time": "Tỷ lệ thời gian của mentor",
    "mentor_gross": "Lương mentor", "tools": "Công cụ, hạ tầng", "curriculum": "Thiết kế chương trình", "cohorts": "Số khóa dùng chung chương trình",
    "pm_fte": "Nhân sự điều phối", "pm_gross": "Lương điều phối", "on_cost": "Bảo hiểm doanh nghiệp đóng", "completion": "Tỷ lệ hoàn thành",
    "pass_rate": "Tỷ lệ đạt bài cuối khóa", "accept_rate": "Tỷ lệ nhận việc", "junior_shock": "Mức giảm cơ hội cho người mới",
    "absorption": "Tỷ lệ vào đúng vị trí cần tuyển", "entry_salary": "Lương nhân sự mới", "cph_months": "Chi phí tuyển ngoài",
    "ramp_external": "Hội nhập khi tuyển ngoài", "ramp_pilot": "Hội nhập của học viên", "ramp_gap": "Mức thiếu hụt năng suất khi hội nhập",
    "attrition_external": "Nghỉ việc năm đầu, tuyển ngoài", "attrition_pilot": "Nghỉ việc năm đầu, học viên", "discount_rate": "Lãi suất chiết khấu",
    "loaded_salary": "Lương gồm bảo hiểm", "mentor_cost_pm": "Chi phí mentor/học viên/tháng", "cost_fixed": "Chi phí cố định mỗi khóa",
    "cost_per_participant": "Chi phí biến đổi/học viên", "cost_pv_factor": "Hệ số chiết khấu chi phí", "cost_programme": "Chi phí toàn chương trình (hiện giá)",
    "cost_partner": "Phần đối tác chi trả (hiện giá)", "cost_company": "Chi phí của chủ đầu tư (hiện giá)", "conversion": "Tỷ lệ học viên được tuyển",
    "hires": "Số nhân sự được tuyển", "absorbed_hires": "Số nhân sự vào đúng vị trí cần", "v_recruit": "Lợi ích: tránh chi phí tuyển ngoài",
    "v_ramp": "Lợi ích: rút ngắn hội nhập", "replacement_cost": "Chi phí thay thế một người nghỉ sớm", "v_risk": "Lợi ích: giảm nghỉ việc sớm",
    "benefit_pv_factor": "Hệ số chiết khấu lợi ích", "value_per_hire": "Lợi ích trên mỗi nhân sự (hiện giá)",
    "hurdle_per_hire": "Lợi ích tối thiểu để hòa vốn", "hurdle_months_salary": "Lợi ích tối thiểu (số tháng lương)",
    "bcr_company": "B/C, quan điểm chủ đầu tư", "bcr_programme": "B/C, toàn chương trình", "hires_needed": "Số nhân sự cần để hòa vốn",
    "max_allowance": "Phụ cấp tối đa để hòa vốn", "needed_ramp_saving": "Số tháng hội nhập cần rút ngắn để hòa vốn",
    "case": "Mã trường hợp", "track": "Phương án", "label": "Nội dung", "role_family": "Nhóm nghề",
}

SCEN = {
    "Base": "Phương án cơ sở", "Partner pays half the allowance (company view)": "Đối tác chi trả ½ phụ cấp",
    "Only half the hires fill planned openings": "Chỉ ½ nhân sự vào đúng vị trí cần", "Entry-level accessibility shock (data, 2022-25)": "Cơ hội cho người mới giảm",
    "Agency hiring is the alternative": "So với tuyển qua headhunter", "Pilot ramp-up no better than external": "Hội nhập không nhanh hơn tuyển ngoài",
}
TRACK = {"Backend & full-stack + AI module": "Backend + AI", "Software testing + BA pathway": "Kiểm thử + BA"}

T = {
    # Read me
    "Vietnam tech workforce screening — workbook guide": "Nghiên cứu thị trường và thẩm định dự án đào tạo nhân lực công nghệ – hướng dẫn sử dụng file",
    "Question": "Câu hỏi nghiên cứu",
    "Which technology skill segments should a hypothetical technology group prioritise for a workforce-development pilot, and what incremental hiring value per hire would be required to justify it?":
        "Tập đoàn công nghệ giả định nên ưu tiên đào tạo nhóm kỹ năng nào trong chương trình thí điểm, và mỗi nhân sự được tuyển sau đào tạo cần mang lại lợi ích tối thiểu bao nhiêu để chương trình hòa vốn?",
    "Part 1": "Phần 1",
    "Market screen of 2025-2026 Vietnamese job postings (Tinix Vietnamese Job Descriptions, CC BY-NC 4.0). Sheets: Data quality, Family metrics, Scoring, Robustness, Trend.":
        "Phân tích tin tuyển dụng tại Việt Nam giai đoạn 2025–2026 (bộ dữ liệu Tinix Vietnamese Job Descriptions, giấy phép CC BY-NC 4.0). Các sheet: Chất lượng dữ liệu, Chỉ số nhóm nghề, Chấm điểm, Độ ổn định, Xu hướng.",
    "Part 2": "Phần 2",
    "Hurdle model per 100 participants for two tracks. Sheets: Inputs, Engine, Hurdle, Cash flow, Scenarios, Sensitivity, Value check, KPIs.":
        "Mô hình chi phí – lợi ích cho 100 học viên của hai phương án đào tạo. Các sheet: Thông số đầu vào, Bảng tính toán, Hòa vốn, Dòng tiền, Kịch bản, Độ nhạy, Kiểm tra lợi ích, Chỉ tiêu thí điểm.",
    "Not a forecast": "Không phải dự báo",
    "Part 2 asks how much value each hire must create (the hurdle) and compares it with a value estimate built from inputs that still need validation. It does not predict that the pilot will succeed.":
        "Phần 2 xác định lợi ích tối thiểu mỗi nhân sự được tuyển phải mang lại để chương trình hòa vốn, rồi so sánh với lợi ích ước tính từ các thông số đầu vào. Mô hình không dự báo kết quả của chương trình thí điểm.",
    "Units": "Đơn vị",
    "Money in million VND (M VND). Shares as fractions shown in %. 'Per hire' = per pilot graduate who fills a junior opening the group would otherwise fill externally.":
        "Tiền tính bằng triệu đồng. Tỷ lệ ghi dạng phần trăm. \"Trên mỗi nhân sự\" là trên mỗi học viên được tuyển vào vị trí mà chủ đầu tư vốn phải tuyển từ bên ngoài.",
    "Colours": "Màu chữ và màu nền",
    "Blue = input you can change (Inputs sheet). Green = link to another sheet. Black = formula. Yellow fill = key assumption to validate first.":
        "Chữ xanh dương: thông số đầu vào, có thể thay đổi ở sheet Thông số đầu vào. Chữ xanh lá: liên kết sang sheet khác. Chữ đen: công thức. Nền vàng: giả định ảnh hưởng nhiều nhất, cần thay bằng số liệu thực tế trước tiên.",
    "Input tags": "Loại thông số",
    "Data = measured in Part 1; Benchmark = published figure; Assumption = judgement to validate; Design = choice the programme owner controls.":
        "Dữ liệu: đo từ Phần 1. Tham chiếu: số liệu đã công bố. Giả định: ước tính, sẽ được cập nhật bằng số liệu thực tế. Thiết kế: lựa chọn của chủ đầu tư.",
    "Company vs programme view": "Quan điểm chủ đầu tư và toàn chương trình",
    "Company BCR counts only the group's cost. Programme BCR counts every party's cost (e.g. a partner paying part of the allowance). Cost moved to a partner does not disappear.":
        "B/C theo quan điểm chủ đầu tư chỉ tính chi phí chủ đầu tư bỏ ra. B/C toàn chương trình tính chi phí của mọi bên, kể cả phần phụ cấp do đối tác chi trả. Chi phí chuyển sang đối tác không mất đi.",
    "Timing": "Thời điểm ghi nhận",
    "Measured from programme start: costs at the programme midpoint, benefits 6 months after the programme ends, both discounted at the annual rate in Inputs. The Cash flow sheet applies the same timing to three cohorts run back to back.":
        "Tính từ ngày khóa học bắt đầu: chi phí ghi ở giữa khóa, lợi ích ghi 6 tháng sau khi khóa kết thúc, cả hai được chiết khấu theo lãi suất năm ở sheet Thông số đầu vào. Sheet Dòng tiền áp dụng cùng quy ước cho 3 khóa liên tiếp.",
    "Legal note": "Căn cứ pháp lý",
    "The 3-month base length is modelled as a design constraint for an on-the-job training arrangement (Labour Code 2019, Art. 61: practice periods up to 3 months; trainees who take part in work are paid as agreed). The actual legal classification and pay must be validated before implementation; this workbook is not legal advice.":
        "Thời lượng 3 tháng dựa trên quy định về học nghề, tập nghề để làm việc cho người sử dụng lao động (Điều 61 Bộ luật Lao động 2019: thời hạn tập nghề không quá 3 tháng; người học nghề, tập nghề trực tiếp hoặc tham gia lao động được trả lương theo thỏa thuận). Hình thức hợp đồng và mức chi trả cụ thể do bộ phận pháp chế của chủ đầu tư rà soát trước khi triển khai.",
    "Context": "Bối cảnh",
    "The group is hypothetical. Company-specific parameters are assumptions, tagged in the Inputs sheet so that they can be replaced with internal data.":
        "Chủ đầu tư là tập đoàn công nghệ giả định. Các thông số riêng của chủ đầu tư là giả định, được đánh dấu ở sheet Thông số đầu vào để thay bằng số liệu nội bộ.",
    # Data quality
    "Cleaning steps and checks": "Các bước làm sạch và kiểm tra dữ liệu",
    "Source: Tinix Vietnamese Job Descriptions (Hugging Face, 2026), 2022-2026 postings": "Nguồn: Tinix Vietnamese Job Descriptions (Hugging Face, 2026), tin đăng giai đoạn 2022–2026",
    "Metric": "Chỉ tiêu", "Value": "Giá trị", "Rows in the raw file": "Số dòng trong file gốc",
    "Exact duplicates removed (same title, company, location, description)": "Tin trùng lặp đã loại (trùng tiêu đề, công ty, địa điểm, mô tả)",
    "Reposts flagged (same company and title in the same year)": "Tin đăng lại đã đánh dấu (cùng công ty và tiêu đề trong cùng năm)",
    "Rows after cleaning": "Số dòng sau khi làm sạch", "Salary missing or unparseable (clean rows)": "Thiếu lương hoặc lương không đọc được (sau làm sạch)",
    "Experience missing (clean rows)": "Thiếu yêu cầu kinh nghiệm (sau làm sạch)", "Tech postings by year and source (reposts removed)": "Số tin ngành công nghệ theo năm và nguồn (đã bỏ tin đăng lại)",
    "Year": "Năm", "Source (inferred from category taxonomy)": "Nguồn (suy ra từ cách ghi nhãn ngành nghề)", "All postings": "Tất cả tin", "Tech postings": "Tin ngành công nghệ",
    "Source A (multi-tag)": "Nguồn A (nhiều nhãn)", "Source B (slash)": "Nguồn B (nhãn có dấu /)", "Source C (dash)": "Nguồn C (nhãn có dấu -)",
    "Source D (single label)": "Nguồn D (một nhãn)", "Source E (single label, 2026 style)": "Nguồn E (một nhãn, kiểu 2026)",
    "Manual audit of 100 random postings (before the fixes it led to)": "Kiểm tra thủ công 100 tin ngẫu nhiên (trước khi sửa quy tắc phân loại)",
    "Correctly identified as tech": "Xác định đúng là tin ngành công nghệ", "Assigned to the right family": "Xếp đúng nhóm nghề",
    "Errors found (e.g. 'Ba Vì' matched BA, 'Factory' matched CTO, 'Cloud Pot' restaurant matched cloud) were fixed in the SQL rules; see results/audit_sample_100.csv.":
        "Các lỗi phát hiện được (ví dụ \"Ba Vì\" bị nhận nhầm là BA, \"Factory\" bị nhận nhầm là CTO, nhà hàng \"Cloud Pot\" bị nhận nhầm là cloud) đã được sửa trong quy tắc SQL; chi tiết ở results/audit_sample_100.csv.",
    # Family metrics
    "Role-family metrics, 2025-2026 postings (reposts removed)": "Chỉ số theo nhóm nghề, tin đăng 2025–2026 (đã bỏ tin đăng lại)",
    "One family = one training programme. Leadership and unspecified postings are excluded.": "Mỗi nhóm nghề ứng với một chương trình đào tạo. Không tính tin tuyển vị trí quản lý và tin không rõ nhóm nghề.",
    "Role family": "Nhóm nghề", "Postings": "Số tin", "Companies": "Số công ty", "Entry share (<=1 yr)": "Tỷ lệ tin nhận người ≤ 1 năm kinh nghiệm",
    "Salary disclosed": "Tỷ lệ tin công khai lương", "n salary 2-4 yrs": "Số tin có lương, 2–4 năm", "Median salary 2-4 yrs (M VND)": "Lương trung vị 2–4 năm (triệu đồng)",
    "n salary <=1 yr": "Số tin có lương, ≤ 1 năm", "Median salary <=1 yr (M VND)": "Lương trung vị ≤ 1 năm (triệu đồng)", "Transferability": "Khả năng chuyển đổi",
    "Top skill groups": "Nhóm kỹ năng phổ biến nhất", "Hanoi share": "Tỷ lệ tin ở Hà Nội", "Rubric: assessable": "Thang chấm: đo lường được",
    "Rubric: prerequisites": "Thang chấm: yêu cầu đầu vào", "Rubric: practice cost": "Thang chấm: chi phí thực hành", "Buildability (1-5)": "Mức độ dễ đào tạo (1–5)",
    "Strategic fit": "Mức phù hợp chiến lược", "Fit note": "Ghi chú", "Core": "Cốt lõi", "Conditional": "Có điều kiện", "Non-core": "Không cốt lõi",
    "Software development": "Phát triển phần mềm", "Data and AI services": "Dịch vụ dữ liệu và AI", "Software development and solutions": "Phát triển phần mềm và giải pháp",
    "IT services and solutions": "Dịch vụ và giải pháp CNTT", "Infrastructure and cloud services": "Dịch vụ hạ tầng và điện toán đám mây",
    "Offshore software services": "Dịch vụ phần mềm cho thị trường nước ngoài", "IT services and security": "Dịch vụ CNTT và an toàn thông tin",
    "Data and AI services; long-horizon talent, better suited to a degree programme than a short pilot": "Dịch vụ dữ liệu và AI; cần thời gian đào tạo dài, phù hợp với chương trình đại học hơn khóa thí điểm ngắn hạn",
    "Only if the group has a game business": "Chỉ phù hợp nếu chủ đầu tư có mảng kinh doanh game",
    "Only if the group runs infrastructure or managed services": "Chỉ phù hợp nếu chủ đầu tư vận hành hạ tầng hoặc dịch vụ quản trị",
    "Mostly an internal support role in every industry; core only if the group sells outsourced IT support": "Chủ yếu là vị trí hỗ trợ nội bộ ở mọi ngành; chỉ là mảng cốt lõi nếu chủ đầu tư cung cấp dịch vụ hỗ trợ CNTT thuê ngoài",
    "Only if the group builds hardware or IoT products": "Chỉ phù hợp nếu chủ đầu tư phát triển sản phẩm phần cứng hoặc IoT",
    "Orange n = fewer than 20 salaried postings: treat the pay signal as weak. Rubric (blue) is a 0-2 judgement on three questions; buildability = 1 + sum x 4/6.":
        "Số tin màu cam: dưới 20 tin có lương, chỉ tiêu lương kém tin cậy. Thang chấm (chữ xanh dương) cho điểm 0–2 ở ba câu hỏi; mức độ dễ đào tạo = 1 + tổng điểm × 4/6.",
    # Scoring
    "Scoring: min-max normalised criteria (0-100) and weighted totals": "Chấm điểm: chuẩn hóa min–max các tiêu chí (0–100) và tổng điểm có trọng số",
    "Change the blue weights to test your own view; ranks update.": "Thay đổi trọng số (chữ xanh dương) để thử phương án khác; thứ hạng tự cập nhật.",
    "Weight set": "Bộ trọng số", "Demand": "Nhu cầu", "Entry openness": "Mức mở cho người mới", "Pay signal": "Mức lương", "Buildability": "Mức độ dễ đào tạo",
    "Sum": "Tổng", "Equal": "Trọng số bằng nhau", "Entry-first": "Ưu tiên người mới", "No judgement": "Không dùng điểm chủ quan", "Pay-first": "Ưu tiên lương",
    "Demand (0-100)": "Nhu cầu (0–100)", "Entry openness (0-100)": "Mức mở cho người mới (0–100)", "Pay signal (0-100)": "Mức lương (0–100)",
    "Transferability (0-100)": "Khả năng chuyển đổi (0–100)", "Buildability (0-100)": "Mức độ dễ đào tạo (0–100)",
    "Demand uses log(postings) so the largest family does not dominate. Strategic fit is a gate applied after scoring: Non-core families are not candidates even if they rank high.":
        "Tiêu chí nhu cầu dùng log(số tin) để nhóm nghề lớn nhất không lấn át các nhóm khác. Mức phù hợp chiến lược là điều kiện lọc sau khi chấm điểm: nhóm nghề không cốt lõi bị loại dù xếp hạng cao.",
    # Robustness
    "How stable is the Base ranking?": "Độ ổn định của thứ hạng theo bộ trọng số cơ sở",
    "Each column re-scores the families on a different sample. Bootstrap: 300 resamples of employers (company clusters).":
        "Mỗi cột chấm lại các nhóm nghề trên một mẫu khác. Bootstrap: 300 lần tái chọn mẫu theo công ty.",
    "Main (2025-26, reposts removed)": "Mẫu chính (2025–2026, đã bỏ tin đăng lại)", "Reposts kept": "Giữ tin đăng lại", "2025 only": "Chỉ năm 2025", "2026 only": "Chỉ năm 2026",
    "Sources weighted equally": "Các nguồn có trọng số bằng nhau", "Bootstrap p05": "Bootstrap, phân vị 5%", "Bootstrap median": "Bootstrap, trung vị",
    "Bootstrap p95": "Bootstrap, phân vị 95%", "P(top 3)": "Tỷ lệ nằm trong top 3", "P(top 5)": "Tỷ lệ nằm trong top 5",
    # Trend
    "Trend inside one consistent source (Source D, 2022-2025)": "Xu hướng trong cùng một nguồn (nguồn D, 2022–2025)",
    "Only one source is used so that changes in the source mix cannot create a trend.": "Chỉ dùng một nguồn để thay đổi cơ cấu nguồn không tạo ra xu hướng giả.",
    "Entry-level (<=1 yr) share of postings, same source": "Tỷ lệ tin nhận người ≤ 1 năm kinh nghiệm, cùng nguồn", "Entry-level postings": "Số tin nhận người mới", "Entry share": "Tỷ lệ tin nhận người mới",
    # Inputs
    "Part 2 inputs (per 100 participants, M VND)": "Thông số đầu vào của Phần 2 (100 học viên, triệu đồng)",
    "Change base values (blue) to test your own view. Low/high feed the Sensitivity sheet.": "Thay đổi giá trị cơ sở (chữ xanh dương) để thử phương án khác. Giá trị thấp và cao dùng cho sheet Độ nhạy.",
    "Input": "Thông số", "Unit": "Đơn vị", "Tag": "Loại", "Backend low": "Backend, thấp", "Backend base": "Backend, cơ sở", "Backend high": "Backend, cao",
    "Testing low": "Kiểm thử, thấp", "Testing base": "Kiểm thử, cơ sở", "Testing high": "Kiểm thử, cao", "Basis / source": "Căn cứ, nguồn",
    "people": "người", "Design": "Thiết kế", "Assumption": "Giả định", "Benchmark": "Tham chiếu", "Data": "Dữ liệu",
    "M VND / month": "triệu đồng/tháng", "share of allowance": "tỷ lệ trên phụ cấp", "participants / mentor": "học viên/mentor", "share of mentor time": "tỷ lệ thời gian",
    "M VND / participant-month": "triệu đồng/học viên/tháng", "M VND / programme": "triệu đồng/chương trình", "FTE": "người (quy đổi toàn thời gian)",
    "share": "tỷ lệ", "months of salary": "tháng lương", "per year": "/năm",
    "Basis of the model (per 100 participants), not a recommended cohort size": "Quy mô dùng để tính toán, không phải quy mô khóa học đề xuất",
    "Corporate fresher programmes for graduates run 1-3 months, and on-the-job practice (tap nghe) is capped at 3 months (Labour Code 2019, Art. 61); full-time bootcamps from zero run 5-6 months":
        "Chương trình fresher của doanh nghiệp thường kéo dài 1–3 tháng; thời hạn tập nghề không quá 3 tháng (Điều 61 Bộ luật Lao động 2019); khóa bootcamp toàn thời gian cho người chưa có nền tảng kéo dài 5–6 tháng",
    "Monthly allowance per participant; one large outsourcer advertised up to 8.4M (2021). Trainees who take part in real work are paid as agreed (Labour Code 2019, Art. 61), so zero is not modelled":
        "Phụ cấp hằng tháng cho mỗi học viên; một doanh nghiệp outsourcing lớn từng công bố mức tới 8,4 triệu (2021). Người học nghề, tập nghề tham gia lao động được trả lương theo thỏa thuận (Điều 61 Bộ luật Lao động 2019) nên mô hình không xét mức 0",
    "Share of the allowance paid by a partner. Lowers the group's cost (company view), not the programme's cost (programme view)":
        "Tỷ lệ phụ cấp do đối tác chi trả. Làm giảm chi phí của chủ đầu tư, không làm giảm chi phí toàn chương trình",
    "Mentors work with groups; 1 mentor per 8-15 learners": "Mentor kèm theo nhóm, 1 mentor cho 8–15 học viên",
    "Share of the mentor's working time spent on the cohort (opportunity cost included)": "Tỷ lệ thời gian làm việc của mentor dành cho khóa học (đã tính chi phí cơ hội)",
    "Senior engineer gross pay; above the Part 1 mid-level pay signal (17.5-25M)": "Lương gộp của kỹ sư cấp cao; cao hơn mức lương cấp trung ở Phần 1 (17,5–25 triệu)",
    "Cloud and LLM API credits (backend), test tooling (testing)": "Chi phí cloud và API mô hình ngôn ngữ lớn (backend), công cụ kiểm thử (kiểm thử)",
    "Curriculum and assessment design, incl. AI module for backend": "Thiết kế chương trình và bài đánh giá, gồm học phần AI cho backend",
    "Cohorts that reuse the curriculum; design cost is spread over them": "Số khóa dùng chung chương trình; chi phí thiết kế được phân bổ cho các khóa",
    "Programme coordinator": "Nhân sự điều phối chương trình", "Coordinator gross pay": "Lương gộp của nhân sự điều phối",
    "Mandatory employer social, health and unemployment insurance (2026)": "Bảo hiểm xã hội, bảo hiểm y tế, bảo hiểm thất nghiệp bắt buộc doanh nghiệp đóng (2026)",
    "Share of participants who finish": "Tỷ lệ học viên hoàn thành khóa học", "Share of finishers who pass the final assessment": "Tỷ lệ học viên hoàn thành đạt bài đánh giá cuối khóa",
    "Offer acceptance": "Tỷ lệ học viên nhận lời mời làm việc",
    "Entry-level accessibility shock: relative fall in the entry-level share of postings in one consistent source, 2022-2025 (backend 25.0%->15.1%, count 80->35; testing 28.6%->25.4%, count 20->15). The share is used because the source itself shrank 31%":
        "Mức giảm cơ hội cho người mới: mức giảm tương đối của tỷ lệ tin nhận người mới trong cùng một nguồn, 2022–2025 (backend 25,0% → 15,1%, từ 80 xuống 35 tin; kiểm thử 28,6% → 25,4%, từ 20 xuống 15 tin). Dùng tỷ lệ vì tổng số tin của nguồn này giảm 31%",
    "Share of pilot hires that fill junior openings the group would otherwise fill externally; 1.0 = cohort sized to the hiring plan":
        "Tỷ lệ học viên được tuyển vào vị trí mà chủ đầu tư vốn phải tuyển từ bên ngoài; 100% nghĩa là quy mô khóa học khớp kế hoạch tuyển dụng",
    "Part 1: median advertised salary at <=1 year experience (backend n=290, testing n=90)": "Phần 1: lương trung vị trong tin tuyển dụng yêu cầu ≤ 1 năm kinh nghiệm (backend 290 tin, kiểm thử 90 tin)",
    "External cost per hire only (job ads, recruiter and interview time; excludes lost productivity). Base 1 month is a judgement for direct hiring without an agency; high = agency fee 20% x 13-month salary":
        "Chỉ gồm chi phí tuyển dụng bên ngoài (đăng tin, thời gian tuyển dụng và phỏng vấn; không gồm năng suất bị mất). Mức cơ sở 1 tháng lương là ước tính cho trường hợp tự tuyển, không qua headhunter; mức cao = phí headhunter 20% × 13 tháng lương",
    "Time to full productivity for a normal external hire; engineering leaders commonly cite 3-6 months; TopDev (2023) reports that 65% of Vietnamese IT graduates need 3-6 months of in-company training":
        "Thời gian để nhân sự tuyển ngoài làm việc độc lập; thường được nêu là 3–6 tháng; theo TopDev (2023), 65% sinh viên CNTT mới tốt nghiệp cần 3–6 tháng đào tạo tại doanh nghiệp",
    "KEY: ramp-up of a pilot graduate who already worked on the group's stack": "QUAN TRỌNG: thời gian hội nhập của học viên đã quen với công nghệ của chủ đầu tư",
    "Average productivity shortfall during ramp-up (linear ramp = 50%)": "Mức thiếu hụt năng suất bình quân trong thời gian hội nhập (tăng đều thì bằng 50%)",
    "First-year attrition of external junior hires; Vietnam IT annual attrition cited at 18-24%": "Tỷ lệ nghỉ việc năm đầu của nhân sự mới tuyển ngoài; tỷ lệ nghỉ việc hằng năm ngành IT Việt Nam được nêu ở mức 18–24%",
    "KEY: first-year attrition of pilot graduates": "QUAN TRỌNG: tỷ lệ nghỉ việc năm đầu của học viên được tuyển",
    "Annual discount rate. Timing convention from programme start: costs at the programme midpoint, benefits 6 months after the programme ends":
        "Lãi suất chiết khấu năm. Tính từ ngày khóa học bắt đầu: chi phí ghi ở giữa khóa, lợi ích ghi 6 tháng sau khi khóa kết thúc",
    # Engine
    "Calculation engine: one row per case": "Bảng tính toán: mỗi dòng là một trường hợp",
    "Every case recomputes the full model. Hurdle, Cash flow, Scenarios and Sensitivity read from here.": "Mỗi trường hợp tính lại toàn bộ mô hình. Các sheet Hòa vốn, Kịch bản, Độ nhạy và Dòng tiền lấy số liệu từ đây.",
    # Hurdle
    "Hurdle per 100 participants (base inputs)": "Lợi ích tối thiểu để hòa vốn, 100 học viên (thông số cơ sở)",
    "Hurdle = the value each absorbed hire must create for the company to break even. BCR = value per hire / hurdle.":
        "Lợi ích tối thiểu để hòa vốn = lợi ích mỗi nhân sự được tuyển phải mang lại để chủ đầu tư hòa vốn. B/C = lợi ích ước tính trên mỗi nhân sự / lợi ích tối thiểu.",
    "Line": "Khoản mục", "Programme cost (all parties, PV)": "Chi phí toàn chương trình, mọi bên (hiện giá)", "M VND": "triệu đồng",
    "  of which paid by a partner": "  trong đó đối tác chi trả", "Cost to the group (PV)": "Chi phí của chủ đầu tư (hiện giá)",
    "Cost per participant (variable)": "Chi phí biến đổi trên mỗi học viên", "Conversion: participant -> hire": "Tỷ lệ học viên được tuyển",
    "Hires filling planned openings": "Số nhân sự vào đúng vị trí cần tuyển", "HURDLE: value needed per hire": "LỢI ÍCH TỐI THIỂU ĐỂ HÒA VỐN trên mỗi nhân sự",
    "  = months of loaded entry salary": "  tương đương số tháng lương (gồm bảo hiểm)", "Recruiting cost avoided (PV)": "Chi phí tuyển ngoài tránh được (hiện giá)",
    "Ramp-up saved (PV)": "Rút ngắn hội nhập (hiện giá)", "Early-attrition risk reduced (PV)": "Giảm nghỉ việc sớm (hiện giá)",
    "ESTIMATED VALUE per hire (PV)": "LỢI ÍCH ƯỚC TÍNH trên mỗi nhân sự (hiện giá)", "BCR, company view": "B/C, quan điểm chủ đầu tư", "x": "lần",
    "BCR, programme view": "B/C, toàn chương trình", "Hires needed to break even": "Số nhân sự cần để hòa vốn", "people / 100": "người/100 học viên",
    "Break-even allowance": "Phụ cấp tối đa để hòa vốn", "Ramp-up saving needed for BCR = 1": "Số tháng hội nhập cần rút ngắn để B/C = 1",
    # Scenarios
    "Stress scenarios (one change at a time from base)": "Các kịch bản rủi ro (mỗi kịch bản thay đổi một yếu tố so với phương án cơ sở)",
    "Partner co-funding changes the company view only; the programme view shows the full economic cost.": "Đối tác cùng chi trả chỉ làm thay đổi B/C theo quan điểm chủ đầu tư; B/C toàn chương trình phản ánh toàn bộ chi phí.",
    "Scenario": "Kịch bản", "Backend BCR (company)": "B/C Backend (chủ đầu tư)", "Backend BCR (programme)": "B/C Backend (toàn chương trình)",
    "Testing BCR (company)": "B/C Kiểm thử (chủ đầu tư)", "Testing BCR (programme)": "B/C Kiểm thử (toàn chương trình)", "What changes": "Yếu tố thay đổi",
    "All inputs at base": "Mọi thông số ở mức cơ sở", "partner_share = 50%": "Đối tác chi trả 50% phụ cấp",
    "absorption = 50% (no approved openings for the rest)": "Chỉ 50% nhân sự vào đúng vị trí cần (số còn lại không có vị trí được duyệt)",
    "conversion cut by the observed fall in entry-level share: backend -40%, testing -11%": "Tỷ lệ được tuyển giảm theo mức giảm tỷ lệ tin nhận người mới đã quan sát: backend −40%, kiểm thử −11%",
    "cost per external hire = 2.6 months of salary (agency 20% x 13 months)": "Chi phí tuyển ngoài = 2,6 tháng lương (phí headhunter 20% × 13 tháng)",
    "ramp_pilot = ramp_external (the training saves no ramp-up time)": "Hội nhập của học viên bằng tuyển ngoài (đào tạo không rút ngắn thời gian hội nhập)",
    # Sensitivity
    "One-way sensitivity of company BCR (tornado data)": "Phân tích độ nhạy một chiều của B/C theo quan điểm chủ đầu tư",
    "Each input moved to its low and high value with all others at base. Sorted by swing at build time; values are live.":
        "Mỗi lần chỉ đổi một thông số sang mức thấp hoặc cao, các thông số khác giữ ở mức cơ sở. Sắp xếp theo mức chênh lệch B/C; giá trị tự cập nhật.",
    "Low": "Thấp", "High": "Cao", "BCR at low": "B/C ở mức thấp", "BCR at high": "B/C ở mức cao", "Swing": "Chênh lệch",
    # Value check
    "Worked example: the three value parts do not overlap (backend, base)": "Ví dụ tính: ba khoản lợi ích không trùng nhau (Backend, phương án cơ sở)",
    "Each part measures a different economic loss avoided for one hire.": "Mỗi khoản là một loại chi phí khác nhau tránh được cho một nhân sự.",
    "Why it is separate": "Vì sao tính riêng", "Entry salary (gross, M VND/month)": "Lương nhân sự mới (lương gộp, triệu đồng/tháng)",
    "Part 1 data: median advertised salary at <=1 year experience": "Dữ liệu Phần 1: lương trung vị trong tin yêu cầu ≤ 1 năm kinh nghiệm",
    "Loaded salary (+ employer insurance)": "Lương gồm bảo hiểm doanh nghiệp đóng", "Cost of one month of a new hire to the group": "Chi phí một tháng của một nhân sự mới đối với chủ đầu tư",
    "1. Recruiting cost avoided": "1. Chi phí tuyển ngoài tránh được", "External search cost only: ads, agency fee, recruiter time. No productivity in it.":
        "Chỉ gồm chi phí tìm người bên ngoài: đăng tin, phí headhunter, thời gian của bộ phận tuyển dụng. Không gồm năng suất.",
    "2. Ramp-up saved": "2. Rút ngắn hội nhập",
    "(external ramp - pilot ramp) months x 50% productivity gap x loaded salary: salary paid for work not yet done":
        "(hội nhập tuyển ngoài − hội nhập học viên) tháng × 50% thiếu hụt năng suất × lương gồm bảo hiểm: phần lương trả khi nhân sự chưa làm việc độc lập",
    "   Replacement cost of one early leaver": "   Chi phí thay thế một người nghỉ sớm",
    "A NEW search + a NEW full ramp-up for the replacement hire (not the original hire's)": "Chi phí tuyển người MỚI cộng thời gian hội nhập đầy đủ của người MỚI (không phải của người đã nghỉ)",
    "3. Early-attrition risk reduced": "3. Giảm nghỉ việc sớm", "(external attrition - pilot attrition) x replacement cost: expected replacement avoided":
        "(tỷ lệ nghỉ việc tuyển ngoài − tỷ lệ nghỉ việc học viên) × chi phí thay thế: chi phí thay thế kỳ vọng tránh được",
    "Sum before discounting": "Tổng trước chiết khấu", "Benefit discount factor": "Hệ số chiết khấu lợi ích",
    "Benefits 6 months after the programme ends, discounted at the annual rate": "Lợi ích ghi 6 tháng sau khi khóa kết thúc, chiết khấu theo lãi suất năm",
    "Value per hire (PV)": "Lợi ích trên mỗi nhân sự (hiện giá)", "Must equal Engine value_per_hire": "Phải bằng giá trị ở sheet Bảng tính toán",
    "Check: difference to Engine": "Kiểm tra: chênh lệch so với Bảng tính toán", "Should be 0": "Phải bằng 0", "Not counted": "Không tính",
    "Salary differences between levels; employer brand; tester-to-BA pathway (reported, not monetised)": "Chênh lệch lương giữa các cấp; thương hiệu tuyển dụng; lộ trình từ kiểm thử sang BA (có nêu, không quy ra tiền)",
    # KPIs
    "Pilot gates and KPIs": "Điều kiện triển khai và chỉ tiêu đánh giá khóa thí điểm",
    "Mandatory = stop or redesign if missed. Adjustable = levers the owner can tune between cohorts. Thresholds link to the base model (testing track).":
        "Bắt buộc: không đạt thì dừng hoặc thiết kế lại. Điều chỉnh được: các yếu tố chủ đầu tư có thể thay đổi giữa các khóa. Ngưỡng lấy từ phương án cơ sở của Kiểm thử + BA.",
    "Type": "Loại", "KPI / gate": "Chỉ tiêu, điều kiện", "Definition": "Định nghĩa", "Threshold (testing base)": "Ngưỡng (Kiểm thử, cơ sở)", "When": "Thời điểm",
    "Mandatory": "Bắt buộc", "Approved junior openings before intake": "Vị trí tuyển dụng đã duyệt trước khi tuyển sinh",
    "Openings approved by hiring managers (role, timing, location) >= expected hires": "Số vị trí được quản lý tuyển dụng duyệt (vị trí, thời điểm, địa điểm) ≥ số nhân sự dự kiến tuyển",
    "Before start": "Trước khi khai giảng", "Baseline and exit skill assessment": "Bài kiểm tra kỹ năng đầu và cuối khóa",
    "Same test before and after the programme, to separate the programme's effect from intake quality": "Cùng một bài kiểm tra trước và sau khóa học để tách tác động của khóa học khỏi chất lượng đầu vào",
    "Done for 100%": "Thực hiện với 100% học viên", "Start and end": "Đầu và cuối khóa", "Matched comparison group": "Nhóm đối chứng",
    "External freshers hired in the same period for the same roles, with similar intake test scores": "Nhân sự mới tuyển ngoài cùng kỳ, cùng vị trí, có điểm kiểm tra đầu vào tương đương",
    "Defined before intake": "Xác định trước khi tuyển sinh", "Conversion (participant -> hire)": "Tỷ lệ học viên được tuyển",
    "completion x pass x acceptance; break-even needs at least this": "Tỷ lệ hoàn thành × tỷ lệ đạt × tỷ lệ nhận việc; tối thiểu bằng mức này để hòa vốn",
    "End of programme": "Cuối khóa học", "Time to independent work": "Thời gian đến khi làm việc độc lập",
    "Months until the new hire handles routine tasks without a mentor; must beat external hires by": "Số tháng đến khi nhân sự mới tự xử lý công việc thường ngày không cần mentor; phải ngắn hơn tuyển ngoài ít nhất",
    "Months 1-6 after hire": "Tháng 1–6 sau khi tuyển", "First-year attrition of pilot hires": "Tỷ lệ nghỉ việc năm đầu của học viên được tuyển",
    "Must stay at or below": "Không vượt quá", "12 months after hire": "12 tháng sau khi tuyển", "Actual cost to the group per hire": "Chi phí thực tế của chủ đầu tư trên mỗi nhân sự",
    "Must stay at or below the hurdle": "Không vượt quá lợi ích tối thiểu để hòa vốn", "Adjustable": "Điều chỉnh được",
    "Allowance and partner co-funding": "Phụ cấp và phần đối tác cùng chi trả", "Break-even allowance at base (company view)": "Phụ cấp tối đa để hòa vốn ở phương án cơ sở (quan điểm chủ đầu tư)",
    "Each cohort": "Mỗi khóa", "Mentor ratio and time share": "Tỷ lệ mentor và thời gian mentor", "Base participants per mentor": "Số học viên trên một mentor ở phương án cơ sở",
    "Programme length": "Thời lượng khóa học", "Base months (3-month cap for on-the-job practice to be validated legally)": "Số tháng ở phương án cơ sở (thời hạn tập nghề không quá 3 tháng theo Điều 61 Bộ luật Lao động 2019)",
    "Curriculum reuse": "Dùng lại chương trình đào tạo", "Cohorts over which design cost is spread": "Số khóa được phân bổ chi phí thiết kế", "Yearly": "Hằng năm",
    # Cash flow
    "Cash flow of three cohorts run back to back (company view, M VND)": "Dòng tiền từ 3 khóa đào tạo liên tiếp (quan điểm chủ đầu tư, triệu đồng)",
    "Curriculum design paid at month 0; each cohort's running cost at its midpoint; its benefit 6 months after it ends. Reads every input from Engine.":
        "Chi phí thiết kế chương trình chi ở tháng 0; chi phí mỗi khóa ghi ở giữa khóa; lợi ích ghi 6 tháng sau khi khóa kết thúc. Mọi thông số lấy từ sheet Bảng tính toán.",
    "Indicator": "Chỉ tiêu", "Backend + AI, base": "Backend + AI, cơ sở", "Backend + AI, partner pays half the allowance": "Backend + AI, đối tác chi trả ½ phụ cấp",
    "Testing + BA, base": "Kiểm thử + BA, cơ sở", "Testing + BA, partner pays half the allowance": "Kiểm thử + BA, đối tác chi trả ½ phụ cấp",
    "NPV at the discount rate (M VND)": "NPV theo lãi suất chiết khấu (triệu đồng)", "IRR (% per year)": "IRR (%/năm)",
    "Benefit-cost ratio (PV benefits / PV costs)": "Tỷ số B/C (hiện giá lợi ích / hiện giá chi phí)", "Discounted payback (month)": "Thời gian hoàn vốn có chiết khấu (tháng)",
    "IRR below the discount rate means the programme does not pay for itself; NPV and the ratio give the same answer.":
        "IRR thấp hơn lãi suất chiết khấu nghĩa là chương trình không hoàn vốn; NPV và tỷ số B/C cho cùng kết luận.",
    "Month": "Tháng", "Item": "Khoản mục", "Curriculum design (paid once)": "Thiết kế chương trình (chi một lần)",
    "Half-month timeline (used for IRR and payback)": "Dòng thời gian theo nửa tháng (dùng để tính IRR và thời gian hoàn vốn)", "Discount factor": "Hệ số chiết khấu",
    "Flow": "Dòng tiền", "Cumulative PV": "Hiện giá cộng dồn", "Payback month": "Tháng hoàn vốn", "Not reached": "Không hoàn vốn", "n/a": "không xác định",
}

VI_WIDTHS = {
    "Hướng dẫn": {"A": 30}, "Thông số đầu vào": {"A": 30, "B": 26}, "Hòa vốn": {"A": 48, "D": 20},
    "Chấm điểm": {"A": 36, "B": 14}, "Bảng tính toán": {"C": 36},
    "Kiểm tra lợi ích": {"A": 46}, "Chỉ tiêu thí điểm": {"A": 18, "B": 42, "C": 94, "E": 25}, "Dòng tiền": {"A": 10, "B": 46},
    "Kịch bản": {"A": 40}, "Độ nhạy": {"A": 30, "H": 30},
}

UNIT = {"months": "tháng", "cohorts": "khóa"}     # words that are also variable names elsewhere

SKILLS = [("SQL & relational databases", "SQL & CSDL quan hệ"), ("Software testing", "Kiểm thử phần mềm"), ("Requirements & modelling", "Phân tích yêu cầu & mô hình hóa"),
          ("Machine learning", "Học máy"), ("ERP platforms", "Nền tảng ERP"), ("Linux & scripting", "Linux & script"), ("Networking & security", "Mạng & bảo mật"),
          ("Hardware & office IT", "Phần cứng & tin học văn phòng"), ("C/C++ & embedded", "C/C++ & lập trình nhúng")]


def tr(v, sheet=""):
    if sheet == "Scoring" and v == "Base":
        return "Cơ sở"
    if v in T:
        return T[v]
    if v in FAMILY:
        return FAMILY[v]
    if v in VAR:
        return VAR[v]
    if v in SCEN:
        return SCEN[v]
    if v in TRACK:
        return TRACK[v]
    m = re.fullmatch(r"(\w+) (low|high)", v)
    if m and m.group(1) in VAR:
        return f"{VAR[m.group(1)]}, mức {'thấp' if m.group(2) == 'low' else 'cao'}"
    m = re.fullmatch(r"(Total|Rank): (.+)", v)
    if m:
        ws = "Cơ sở" if m.group(2) == "Base" else T.get(m.group(2), m.group(2))
        return f"{'Tổng điểm' if m.group(1) == 'Total' else 'Thứ hạng'}: {ws}"
    m = re.fullmatch(r"(Only|Without) (Source .+)", v)
    if m:
        return f"{'Chỉ' if m.group(1) == 'Only' else 'Không có'} {T[m.group(2)][0].lower() + T[m.group(2)][1:]}"
    m = re.fullmatch(r"(20\d\d) (postings|share)", v)
    if m:
        return f"{'Số tin' if m.group(2) == 'postings' else 'Tỷ lệ'} {m.group(1)}"
    m = re.fullmatch(r"Cohort (\d): (running cost|benefit of absorbed hires)", v)
    if m:
        return f"Khóa {m.group(1)}: " + ("chi phí vận hành" if m.group(2) == "running cost" else "lợi ích từ nhân sự được tuyển")
    m = re.fullmatch(r"(.+): flow", v)
    if m and m.group(1) in T:
        return f"{T[m.group(1)]}: dòng tiền"
    if any(a in v for a, _ in SKILLS) or ";" in v and all(p.strip() in dict(SKILLS) or "/" in p or "&" in p for p in v.split(";")):
        out = v
        for a, b in SKILLS:
            out = out.replace(a, b)
        return out
    return None


def main():
    wb = load_workbook(SRC)
    missing = set()
    for ws in wb.worksheets:
        unit_cols = {c.column for row in ws.iter_rows(max_row=8) for c in row if c.value == "Unit"}
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    for en, vi in SHEETS.items():
                        c.value = re.sub(r"(?<![\w'])'?" + re.escape(en) + r"'?!", f"'{vi}'!", c.value)
                    for en in ("Not reached", "n/a"):
                        c.value = c.value.replace(f'"{en}"', f'"{T[en]}"')
                elif isinstance(v, str) and v.strip() and not re.fullmatch(r"[\d\s.,%:/()-]+", v):
                    if re.fullmatch(r"(base|scen|sens)_\d.*", v):   # internal case ids stay as they are
                        continue
                    t = UNIT.get(v) if c.column in unit_cols and c.row > 4 else None
                    t = t or tr(v, ws.title)
                    if t is None:
                        missing.add((ws.title, v))
                    else:
                        c.value = t
    for ws in wb.worksheets:
        ws.title = SHEETS[ws.title]
        if ws.print_title_rows or ws.print_title_cols:      # titles were set on the old sheet name
            rows, cols = ws.print_title_rows, ws.print_title_cols
            ws.print_title_rows = rows.split("!")[-1].replace("$", "") if rows else None
            ws.print_title_cols = cols.split("!")[-1].replace("$", "") if cols else None
    for ws in wb.worksheets:                                  # row heights are recomputed for the Vietnamese text
        for r in list(ws.row_dimensions):
            ws.row_dimensions[r].height = None
    for ws in wb.worksheets:                                  # Vietnamese labels need wider label columns
        for col, w in VI_WIDTHS.get(ws.title, {}).items():
            ws.column_dimensions[col].width = w
    polish(wb, footer="Trang &P/&N")
    wb.save(OUT)
    print(OUT.name, "untranslated:", len(missing))
    for m in sorted(missing):
        print("  ", m)


if __name__ == "__main__":
    main()
