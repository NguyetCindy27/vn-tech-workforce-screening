// Vietnamese deck. Every number comes from results/deck_data.json (built by export_deck_data.py).
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const ROOT = path.resolve(__dirname, "..");
const D = JSON.parse(fs.readFileSync(path.join(ROOT, "results", "deck_data.json"), "utf8"));
const OUT = path.join(ROOT, "deck", "VN_Tech_Workforce_Screening_Deck.pptx");

const THEME = {
  name: "Workforce Screening",
  headFontFace: "Arial",
  bodyFontFace: "Arial",
  colors: {
    dk1: "262626", lt1: "FFFFFF", dk2: "1F3864", lt2: "EEF2F8",
    accent1: "2F5597", accent2: "C55A11", accent3: "7F7F7F", accent4: "8FAADC",
    accent5: "D9E1F2", accent6: "548235", hlink: "2F5597", folHlink: "1F3864",
  },
};
const HEX = { navy: "1F3864", blue: "2F5597", orange: "C55A11", grey: "7F7F7F", tint: "EEF2F8", light: "BFCBE0", ink: "262626", green: "548235" };

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "Tran Anh Nguyet";
pres.title = "Nghiên cứu thị trường và thẩm định dự án đào tạo nhân lực công nghệ";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

pres.defineSlideMaster({
  title: "COVER",
  background: { color: HEX.navy },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.3, w: 8.4, h: 1.8, fontFace: "Arial", fontSize: 28, bold: true, color: C.background1, valign: "middle", align: "center" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.5, w: 8.4, h: 0.6, fontFace: "Arial", fontSize: 16, color: C.accent5, valign: "top", align: "center" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: "FFFFFF" },
  margin: [0.5, 0.5, 0.45, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.25, w: 9.0, h: 0.9, fontFace: "Arial", fontSize: 21, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: 9.0, y: 5.25, w: 0.5, h: 0.25, fontFace: "Arial", fontSize: 9, color: C.accent3, align: "right" },
});

const head = (slide, title) => slide.addText(title, { placeholder: "title" });
const T = (slide, text, opts) => slide.addText(text, { isTextBox: true, fontFace: "Arial", color: C.text1, margin: 0, ...opts });
const source = (slide, text) => T(slide, text, { x: 0.5, y: 4.9, w: 9.0, h: 0.3, fontSize: 9, color: C.accent3, valign: "bottom", objectName: "source" });
const vn = (x, d = 0) => Number(x).toFixed(d).replace(".", ",").replace(/\B(?=(\d{3})+(?!\d))/g, (m, o, s) => (s.indexOf(",") >= 0 && o > s.indexOf(",") ? "" : "."));
const n0 = (x) => Math.round(x).toLocaleString("de-DE");
const pct = (v) => Math.round(v * 100) + "%";
const neg = (x, d = 0) => vn(x, d).replace("-", "−");
const fam = (name) => D.families.find((f) => f.name === name);
const VI = {
  "Backend & full-stack development": "Backend & Full-stack", "Frontend web development": "Frontend", "Mobile development": "Mobile",
  "AI application engineering": "Kỹ sư AI", "Software testing": "Kiểm thử phần mềm (Tester/QA)", "Data analysis & BI": "Phân tích dữ liệu & BI",
  "Data science & ML research": "Data Science & Machine Learning", "Data engineering & databases": "Data Engineer & DBA",
  "Business analysis": "Phân tích nghiệp vụ (BA)", "Game development": "Lập trình game", "Software implementation & ERP": "Triển khai phần mềm & ERP",
  "DevOps & cloud": "DevOps & Cloud", "IT bridge (BrSE / Comtor)": "Kỹ sư cầu nối (BrSE) & Comtor", "System & network administration": "Quản trị hệ thống & mạng",
  "Helpdesk & IT support": "IT Helpdesk & hỗ trợ kỹ thuật", "Project & product management": "Quản lý dự án & sản phẩm (PM/PO)", "Cybersecurity": "An toàn thông tin", "Embedded & IoT": "Lập trình nhúng & IoT",
};
const TRK = Object.keys(D.tracks);
const B = D.tracks[TRK[0]], TS = D.tracks[TRK[1]];
const bb = B.base, tb = TS.base;
const Q = D.quality;

function card(slide, x, y, w, h, name, head, body, opts = {}) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: opts.fill || HEX.tint }, line: { color: opts.fill || HEX.tint }, objectName: name + "-bg" });
  T(slide, head, { x: x + 0.18, y: y + 0.14, w: w - 0.36, h: 0.5, fontSize: opts.headSize || 13.5, bold: true, color: opts.headColor || C.text2, fontFace: "Arial", valign: "top", objectName: name + "-head" });
  const top = opts.top || 0.7;
  T(slide, body, { x: x + 0.18, y: y + top, w: w - 0.36, h: h - top - 0.12, fontSize: opts.size || 12, valign: "top", color: C.text1, objectName: name + "-body", paraSpaceAfter: 3 });
}
const chartBase = (extra) => ({
  catAxisLabelColor: "595959", valAxisLabelColor: "595959", catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
  dataLabelFontFace: "+mn-lt", legendFontFace: "+mn-lt", titleFontFace: "+mn-lt", catAxisLabelFontSize: 10, valAxisLabelFontSize: 9,
  valGridLine: { color: "E5E5E5", size: 0.5 }, catGridLine: { style: "none" }, dataLabelFontSize: 9, ...extra,
});

// 1. Cover -------------------------------------------------------------------------------------------
pres.addSection({ title: "Mở đầu" });
{
  const s = pres.addSlide({ masterName: "COVER", sectionTitle: "Mở đầu" });
  s.addText("NGHIÊN CỨU THỊ TRƯỜNG VÀ THẨM ĐỊNH DỰ ÁN ĐÀO TẠO NHÂN LỰC CÔNG NGHỆ", { placeholder: "title" });
  s.addText("Người thực hiện: Trần Ánh Nguyệt", { placeholder: "body" });
  s.addNotes("Hai câu hỏi chính: (1) nhóm kỹ năng nào nên được chọn để đào tạo, dựa trên dữ liệu tuyển dụng; (2) mỗi nhân sự được tuyển sau đào tạo cần mang lại lợi ích tối thiểu bao nhiêu để chương trình hòa vốn.");
}

// 2. Introduction ----------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Mở đầu" });
  head(s, "1. Mở đầu");
  card(s, 0.5, 1.2, 3.3, 2.15, "c1", "Bối cảnh",
    "Chủ đầu tư (tập đoàn công nghệ giả định) đang tuyển nhân sự mới từ bên ngoài, chưa có chương trình đào tạo riêng. Dự án xem xét mở khóa đào tạo ngắn hạn, sau đó tuyển học viên đạt yêu cầu. Phân tích ở mức nghiên cứu tiền khả thi.", { top: 0.55 });
  card(s, 0.5, 3.5, 3.3, 1.6, "c2", "Mục tiêu",
    "Xác định nhóm kỹ năng công nghệ nên đào tạo dựa trên dữ liệu tuyển dụng thị trường. Xác định lợi ích tối thiểu trên mỗi nhân sự để chương trình hòa vốn và đánh giá hiệu quả phương án.", { top: 0.55 });
  T(s, "Phạm vi và giả định", { x: 4.0, y: 1.1, w: 5.5, h: 0.3, fontSize: 13, bold: true, color: C.text2, objectName: "scope-head" });
  const bi = B.inputs, ti = TS.inputs, tr = (v) => vn(v, Number.isInteger(v) ? 0 : 1);
  const th = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy } } });
  const lab = (t) => ({ text: t, options: { bold: true, color: HEX.navy } });
  const both = (t) => ({ text: t, options: { colspan: 2, align: "center" } });
  const GA = { color: HEX.orange, bold: true };
  const mix = (a, b, span) => ({ text: [{ text: a }, { text: b, options: GA }], options: span ? { colspan: 2, align: "center" } : {} });
  const ga = (t) => ({ text: t, options: GA });
  const rows = [
    [th("Thông số"), th("Backend + AI"), th("Kiểm thử + BA")],
    [lab("Quy mô và phụ cấp"), both(`${bi.participants} học viên/khóa, ${bi.months} tháng; phụ cấp ${tr(bi.allowance)} triệu đồng/tháng`)],
    [lab("Hình thức"), both("Học nghề, tập nghề để làm việc cho chủ đầu tư (Điều 61 Bộ luật Lao động 2019)")],
    [lab("Thiết kế chương trình (3 khóa)"), `${tr(bi.curriculum)} triệu đồng`, `${tr(ti.curriculum)} triệu đồng`],
    [lab("Mentor"), `1 người/${bi.mentor_ratio} học viên, ${pct(bi.mentor_time)} thời gian, lương ${tr(bi.mentor_gross)} triệu`, `1 người/${ti.mentor_ratio} học viên, ${pct(ti.mentor_time)} thời gian, lương ${tr(ti.mentor_gross)} triệu`],
    [lab("Điều phối"), both(`${tr(bi.pm_fte)} người, lương ${tr(bi.pm_gross)} triệu đồng/tháng`)],
    [lab("Công cụ, hạ tầng"), `${tr(bi.tools)} triệu/học viên/tháng`, `${tr(ti.tools)} triệu/học viên/tháng`],
    [lab("Bảo hiểm doanh nghiệp đóng"), both(`${vn(bi.on_cost * 100, 1)}% tiền lương`)],
    [lab("Tỷ lệ hoàn thành / đạt / nhận việc"), ga(`${pct(bi.completion)} / ${pct(bi.pass_rate)} / ${pct(bi.accept_rate)}`), ga(`${pct(ti.completion)} / ${pct(ti.pass_rate)} / ${pct(ti.accept_rate)}`)],
    [lab("Lương nhân sự mới (từ dữ liệu)"), `${tr(bi.entry_salary)} triệu đồng/tháng`, `${tr(ti.entry_salary)} triệu đồng/tháng`],
    [lab("Chi phí tuyển ngoài"), both(`${tr(bi.cph_months)} tháng lương`)],
    [lab("Hội nhập: tuyển ngoài / học viên"), mix(`${tr(bi.ramp_external)} / `, `${tr(bi.ramp_pilot)} tháng`), mix(`${tr(ti.ramp_external)} / `, `${tr(ti.ramp_pilot)} tháng`)],
    [lab("Nghỉ việc năm đầu: tuyển ngoài / học viên"), mix(`${pct(bi.attrition_external)} / `, `${pct(bi.attrition_pilot)}`), mix(`${pct(ti.attrition_external)} / `, `${pct(ti.attrition_pilot)}`)],
    [lab("Lãi suất chiết khấu"), both(`${pct(bi.discount_rate)}/năm (kiểm tra thêm 6–20%), quan điểm chủ đầu tư`)],
  ];
  s.addTable(rows, { x: 4.0, y: 1.42, w: 5.5, colW: [2.15, 1.675, 1.675], fontFace: "Arial", fontSize: 8, valign: "middle", margin: 0.04,
    border: { type: "solid", pt: 0.5, color: "D9D9D9" }, rowH: 0.21, objectName: "scope-table" });
  T(s, [{ text: "Phần màu cam là chỉ số ước tính cho học viên. ", options: { bold: true, color: HEX.orange } }, { text: "Chương trình chưa triển khai nên chưa có số liệu thực tế; các chỉ số này sẽ được thống kê lại trong khóa thí điểm." }], { x: 4.0, y: 4.8, w: 5.5, h: 0.36, fontSize: 8.5, valign: "top", objectName: "scope-note" });
  s.addNotes("Hai câu hỏi chính: nhóm kỹ năng nào nên được chọn để đào tạo, và mỗi nhân sự được tuyển sau đào tạo cần mang lại lợi ích tối thiểu bao nhiêu để chương trình hòa vốn.");
}

// 2b. Need for investment ---------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Mở đầu" });
  head(s, "2. Sự cần thiết đầu tư");
  const stats = [
    ["55%", "doanh nghiệp cho rằng khó tuyển IT do thiếu ứng viên có kỹ năng cao; 34,3% cho rằng do nguồn cung ứng viên hạn chế", "TopCV, khảo sát quý 3/2025"],
    ["49,6%", "doanh nghiệp gặp khó do phải cạnh tranh nhân sự IT với các công ty công nghệ lớn", "TopCV, khảo sát quý 3/2025"],
    ["76,8%", "doanh nghiệp tuyển IT cấp trung và 62,2% tuyển cấp cao; nhu cầu tập trung vào người có kinh nghiệm", "ITviec, báo cáo 2025–2026"],
  ];
  stats.forEach(([num, txt, src], i) => {
    const y = 1.25 + i * 1.2;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y, w: 4.45, h: 1.08, rectRadius: 0.08, fill: { color: HEX.tint }, line: { color: HEX.tint }, objectName: `stat-${i}-bg` });
    T(s, num, { x: 0.65, y, w: 1.45, h: 1.08, fontSize: 24, bold: true, color: i === 1 ? C.accent2 : C.accent1, valign: "middle", objectName: `stat-${i}-num` });
    T(s, txt, { x: 2.15, y: y + 0.12, w: 2.7, h: 0.66, fontSize: 10.5, valign: "top", objectName: `stat-${i}-txt` });
    T(s, src, { x: 2.15, y: y + 0.78, w: 2.7, h: 0.22, fontSize: 8.5, italic: true, color: C.accent3, objectName: `stat-${i}-src` });
  });
  card(s, 5.15, 1.25, 4.35, 1.55, "need", "Thiếu người làm được việc ngay, không thiếu người mới",
    "Doanh nghiệp ưu tiên nhân sự có kinh nghiệm và phải cạnh tranh để tuyển. Người mới tốt nghiệp nhiều nhưng chưa đáp ứng ngay yêu cầu. Tự đào tạo giúp có nhân sự làm được việc sớm hơn và giảm phụ thuộc vào tuyển ngoài.", { size: 10.5 });
  card(s, 5.15, 2.9, 4.35, 1.95, "role", "Vai trò của dữ liệu tuyển dụng thị trường",
    [
      { text: "Chủ đầu tư giả định chưa có số liệu tuyển dụng nội bộ, nên dữ liệu thị trường được dùng để:", options: { breakLine: true } },
      { text: "Chọn nhóm kỹ năng có nhu cầu rộng, để học viên không được tuyển vẫn có cơ hội việc làm", options: { bullet: true, breakLine: true } },
      { text: "Ước tính lương nhân sự mới và chi phí khi tuyển ngoài", options: { bullet: true, breakLine: true } },
      { text: "Quy mô khóa do số vị trí cần tuyển nội bộ quyết định (mục 12)", options: { bullet: true } },
    ], { size: 10, headColor: C.accent2, top: 0.55 });
  source(s, "Nguồn: TopCV, Báo cáo thị trường tuyển dụng 2025–2026 (hơn 3.000 đáp viên, quý 3/2025; Tuổi Trẻ, 31/12/2025); ITviec, Báo cáo lương và thị trường tuyển dụng IT 2025–2026.");
  s.addNotes("Số liệu lấy từ báo cáo 2025–2026 của TopCV và ITviec. Nguyên nhân khó tuyển chủ yếu là thiếu kỹ năng, không phải thiếu người. Nhu cầu nghiêng về người có kinh nghiệm cũng là rủi ro cho khóa đào tạo người mới; rủi ro này được đưa vào kịch bản 'Cơ hội cho người mới giảm'. Dữ liệu tin tuyển dụng không thay thế nhu cầu nội bộ: nó dùng để chọn hướng kỹ năng và định giá phương án tuyển ngoài.");
}

// 3. Data --------------------------------------------------------------------------------------------
pres.addSection({ title: "Phân tích thị trường" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phân tích thị trường" });
  head(s, "3. Tổng quan dữ liệu");
  const info = [
    ["Nguồn", "Tinix Vietnamese Job Descriptions (Hugging Face, công bố 04/2026, giấy phép CC BY-NC 4.0)"],
    ["Quy mô", `${n0(Q.raw_rows)} tin tuyển dụng, mọi ngành nghề`],
    ["Thời gian", "2022–2026; dữ liệu năm 2026 chưa đủ cả năm"],
    ["Phạm vi", "Gom từ 5 trang tuyển dụng tại Việt Nam"],
    ["Thông tin mỗi tin", "Chức danh, công ty, mức lương, kinh nghiệm yêu cầu, ngành, mô tả và yêu cầu công việc"],
    ["Hạn chế", "Không ghi tin lấy từ trang nào; chỉ có năm đăng, không có ngày đăng"],
  ];
  const H2 = (t) => ({ text: t, options: { bold: true, color: HEX.navy, fill: { color: HEX.tint } } });
  s.addTable(info.map(([k, v]) => [H2(k), { text: v }]), { x: 0.5, y: 1.25, w: 4.5, colW: [1.35, 3.15], fontFace: "Arial", fontSize: 10.5, valign: "middle",
    border: { type: "solid", pt: 0.5, color: "D9D9D9" }, rowH: [0.55, 0.42, 0.42, 0.42, 0.62, 0.55], objectName: "data-info" });
  const tb = D.tech_by_source, yrs = ["2022", "2023", "2024", "2025", "2026"], srcs = ["A", "B", "C", "D", "E"];
  s.addChart(pres.charts.BAR, srcs.map((k) => ({ name: "Nguồn " + k, labels: yrs, values: yrs.map((y) => (tb[k] && tb[k][y]) || 0) })), chartBase({
    x: 5.2, y: 1.2, w: 4.3, h: 3.25, barDir: "col", barGrouping: "stacked", chartColors: ["8FAADC", "BFBFBF", "7F7F7F", HEX.blue, HEX.orange],
    showTitle: true, title: "Số tin ngành công nghệ theo năm và nguồn", titleFontSize: 10.5, titleColor: "262626", showLegend: true, legendPos: "b", legendFontSize: 9,
    valAxisLabelFormatCode: "#,##0", barGapWidthPct: 55, objectName: "source-chart",
  }));
  T(s, "Nguồn A chỉ có tin từ năm 2025, nguồn E chỉ có tin từ năm 2026. Cơ cấu nguồn thay đổi mạnh giữa các năm.", { x: 5.25, y: 4.45, w: 4.25, h: 0.42, fontSize: 9.5, italic: true, color: C.accent2, objectName: "source-note" });
  source(s, "Nguồn: Tinix Vietnamese Job Descriptions. Biểu đồ tính trên tin ngành công nghệ, đã loại tin trùng và tin đăng lại.");
  s.addNotes("Bộ dữ liệu gom tin từ 5 trang nhưng không ghi tên trang. Nguồn A đến E là ký hiệu, được xác định từ cách ghi nhãn ngành (xem slide phương pháp).");
}

// 3b. Method -----------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phân tích thị trường" });
  head(s, "4. Phương pháp xử lý và phân tích");
  const col = (x, head0, items, name) => {
    T(s, head0, { x, y: 1.2, w: 4.3, h: 0.32, fontSize: 13, bold: true, color: C.text2, objectName: name + "-head" });
    items.forEach(([b1, rest], i) => {
      T(s, String(i + 1), { x, y: 1.62 + i * 0.64, w: 0.3, h: 0.3, fontSize: 13, bold: true, valign: "top", color: C.accent1, objectName: `${name}${i}-n` });
      T(s, [{ text: b1 + " ", options: { bold: true, color: HEX.navy } }, { text: rest }], { x: x + 0.35, y: 1.62 + i * 0.64, w: 3.95, h: 0.6, fontSize: 10.5, valign: "top", objectName: `${name}${i}-t` });
    });
  };
  col(0.5, "Làm sạch dữ liệu", [
    ["Chuẩn hóa dữ liệu:", "đưa mức lương và số năm kinh nghiệm về cùng đơn vị"],
    ["Loại tin trùng lặp:", "bỏ các tin giống hệt nhau"],
    ["Đánh dấu tin đăng lại:", "cùng công ty, chức danh, năm chỉ được đếm một lần"],
    ["Xác định nguồn của từng tin:", "dựa vào cách ghi nhãn ngành của mỗi trang"],
    ["Phân loại tin ngành công nghệ:", "chia thành 18 nhóm nghề theo chức danh, kiểm tra thủ công một mẫu ngẫu nhiên"],
  ], "c");
  col(5.2, "Phân tích", [
    ["Chấm điểm nhóm nghề:", "5 tiêu chí có trọng số, thang 0–100"],
    ["Kiểm tra độ ổn định của thứ hạng:", "thay bộ trọng số, tách theo nguồn, theo năm, tái chọn mẫu bootstrap theo công ty"],
    ["Lựa chọn phương án đào tạo:", "theo khả năng đào tạo ngắn hạn và mức phù hợp với chủ đầu tư"],
    ["Lập mô hình chi phí – lợi ích:", "tính tỷ số B/C theo quan điểm chủ đầu tư"],
    ["Phân tích độ nhạy và rủi ro:", "lần lượt thay đổi từng yếu tố đầu vào"],
  ], "a");
  source(s, "Mọi so sánh giữa các năm chỉ thực hiện trong cùng một nguồn, do cơ cấu nguồn thay đổi giữa các năm.");
  s.addNotes("Các bước làm sạch tạo ra tập dữ liệu tin tuyển dụng ngành công nghệ đủ tin cậy để phân tích. Phần phân tích đi theo trình tự: xếp hạng nhóm nghề, kiểm tra độ ổn định, lựa chọn phương án, đánh giá chi phí – lợi ích và phân tích độ nhạy và rủi ro.");
}

// 3c. Data processing results ------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phân tích thị trường" });
  head(s, "5. Kết quả xử lý dữ liệu");
  const flow = [
    [n0(Q.raw_rows), "tin tuyển dụng ban đầu", C.accent1],
    ["− " + n0(Q.exact_duplicates_removed), "tin trùng lặp hoàn toàn", C.accent3],
    ["− " + n0(Q.reposts_flagged), "tin đăng lại", C.accent3],
    [n0(Q.clean_rows), "tin sau làm sạch, mọi ngành nghề", C.accent1],
    [n0(D.n_tech_main), "tin ngành công nghệ 2025–2026, chia thành 18 nhóm nghề", C.accent2],
  ];
  flow.forEach(([num, lab, col], i) => {
    T(s, num, { x: 0.5, y: 1.25 + i * 0.6, w: 1.75, h: 0.5, fontSize: 20, bold: true, align: "right", color: col, objectName: `flow${i}-n` });
    T(s, lab, { x: 2.4, y: 1.25 + i * 0.6, w: 2.3, h: 0.5, fontSize: 11, valign: "middle", objectName: `flow${i}-t` });
  });
  s.addShape(pres.shapes.LINE, { x: 0.6, y: 3.0, w: 4.0, h: 0, line: { color: "BFBFBF", width: 0.75 }, objectName: "flow-line" });
  T(s, "Kiểm tra thủ công 100 tin ngẫu nhiên: 96% đúng là tin ngành công nghệ, 93% xếp đúng nhóm nghề. Các lỗi phát hiện đã được sửa trong quy tắc phân loại.", { x: 0.5, y: 4.3, w: 4.2, h: 0.6, fontSize: 10, italic: true, color: C.accent2, objectName: "audit-note" });
  const fams = D.families.slice().sort((a, b) => a.postings - b.postings);
  s.addChart(pres.charts.BAR, [{ name: "Số tin", labels: fams.map((f) => VI[f.name]), values: fams.map((f) => f.postings) }], chartBase({
    x: 4.9, y: 1.15, w: 4.6, h: 3.75, barDir: "bar", chartColors: [HEX.blue], showValue: true, dataLabelFormatCode: "0", dataLabelPosition: "outEnd", dataLabelFontSize: 7.5,
    valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisLabelFontSize: 7.5, catAxisLabelFrequency: 1, barGapWidthPct: 35,
    showTitle: true, title: "Số tin theo nhóm nghề, 2025–2026", titleFontSize: 10.5, titleColor: "262626", objectName: "family-chart",
  }));
  source(s, "Nguồn: Tinix Vietnamese Job Descriptions, sau xử lý. Số tin nhóm nghề không gồm tin đăng lại.");
  s.addNotes("Kết quả các bước làm sạch: từ 606.878 tin ban đầu còn 519.297 tin sau khi loại tin trùng và tin đăng lại. Tập dùng để phân tích là 5.838 tin ngành công nghệ năm 2025–2026. Backend & Full-stack có nhiều tin nhất.");
}

// 4. Ranking -----------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phân tích thị trường" });
  head(s, "6. Xếp hạng nhóm nghề");
  const top = D.families.slice(0, 10).slice().reverse();
  s.addChart(pres.charts.BAR, [{ name: "Điểm tổng hợp (trọng số cơ sở)", labels: top.map((f) => VI[f.name]), values: top.map((f) => f.total) }], chartBase({
    x: 0.4, y: 1.25, w: 5.6, h: 3.6, barDir: "bar", chartColors: [HEX.blue], showValue: true, dataLabelFormatCode: "0", dataLabelPosition: "outEnd",
    valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisLabelFontSize: 10, barGapWidthPct: 45, objectName: "rank-chart",
  }));
  T(s, "Tỷ lệ nằm trong top 5 qua 300 lần tái chọn mẫu bootstrap theo công ty", { x: 6.25, y: 1.3, w: 3.25, h: 0.5, fontSize: 11.5, bold: true, color: C.text2, objectName: "boot-head" });
  D.families.slice(0, 6).forEach((f, i) => {
    T(s, VI[f.name], { x: 6.25, y: 1.85 + i * 0.42, w: 2.35, h: 0.38, fontSize: 11, valign: "middle", objectName: `boot-${i}-name` });
    T(s, pct(f.p_top5), { x: 8.6, y: 1.85 + i * 0.42, w: 0.9, h: 0.38, fontSize: 13, bold: true, align: "right", valign: "middle", color: f.p_top5 >= 0.7 ? C.accent1 : C.accent3, objectName: `boot-${i}-p` });
  });
  T(s, "Xét riêng năm 2025 hoặc riêng nguồn A, Kiểm thử đứng hạng 1–3.", { x: 6.25, y: 4.35, w: 3.25, h: 0.4, fontSize: 9, italic: true, color: C.accent3, objectName: "boot-note" });
  source(s, "5 tiêu chí, thang 0–100: nhu cầu (log số tin) 25%, cơ hội cho người mới 25%, lương 2–4 năm kinh nghiệm 20%, kỹ năng dùng chung 15%, khả năng xây dựng chương trình 15%. Thứ hạng được kiểm tra lại với 5 bộ trọng số, theo từng nguồn và từng năm.");
  s.addNotes("Tiêu chí 'khả năng xây dựng chương trình' được chấm theo 3 câu hỏi có/không. Khi bỏ tiêu chí này, các nhóm dẫn đầu vẫn giữ nguyên thứ hạng.");
}

// 5. Gate --------------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phân tích thị trường" });
  head(s, "7. Lựa chọn phương án đào tạo");
  const ai = D.overlap["AI application engineering"], be = D.overlap["Backend & full-stack development"], te = D.overlap["Software testing"], ba = D.overlap["Business analysis"];
  const H = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy }, fontSize: 11 } });
  const r = (a, b, c, d, hl) => [a, b, c, d].map((t, i) => ({ text: t, options: { fontSize: 10, bold: i === 0 || i === 2, color: i === 2 ? (hl ? HEX.green : HEX.orange) : HEX.ink, fill: { color: hl ? "F3F7EE" : "FFFFFF" } } }));
  const fb = fam("Business analysis"), fd = fam("Data science & ML research"), fh = fam("Helpdesk & IT support");
  s.addTable([
    [H("Nhóm nghề"), H("Số liệu"), H("Đánh giá"), H("Lý do")],
    r("Backend & Full-stack + mô-đun AI", `Hạng 1. Tin Kỹ sư AI yêu cầu Python ${pct(ai["Python"])}, ML/LLM ${pct(ai["Machine learning"])}. Tin backend yêu cầu SQL ${pct(be["SQL & relational databases"])}`, "Chọn", "Kỹ sư AI cần nền backend cộng thêm ML/LLM, nên AI được dạy thành một mô-đun trong chương trình backend", true),
    r("Kiểm thử + lộ trình BA", `Hạng 5, ${pct(fam("Software testing").entry)} số tin nhận người mới. Kỹ năng phân tích yêu cầu xuất hiện ở ${pct(te["Requirements & modelling"])} tin kiểm thử và ${pct(ba["Requirements & modelling"])} tin BA`, "Chọn", "Đào tạo được trong 3 tháng, chi phí thấp hơn backend, đầu ra dễ đánh giá. Kỹ năng gần với BA nên có thể làm bước đệm sang BA", true),
    r("Phân tích nghiệp vụ (BA)", `${n0(fb.postings)} tin (xếp thứ hai). Tỷ trọng tăng trong giai đoạn 2022–2025`, "Không mở riêng", `Khó đào tạo ngắn hạn (${vn(fb.build, 1)}/5) do cần hiểu quy trình phát triển phần mềm và quản lý. Đào tạo qua lộ trình từ kiểm thử`),
    r("Data Science & Machine Learning", `${n0(fd.postings)} tin. Lương 2–4 năm kinh nghiệm ${vn(fd.pay_mid)} triệu, cao nhất`, "Chưa chọn", "Cần nền tảng toán và nghiên cứu nhiều năm, phù hợp với đào tạo đại học hơn khóa ngắn hạn của doanh nghiệp"),
    r("IT Helpdesk & hỗ trợ kỹ thuật", `${n0(fh.postings)} tin, nhiều cơ hội cho người mới`, "Loại", "Không thuộc lĩnh vực kinh doanh cốt lõi của chủ đầu tư"),
  ], { x: 0.5, y: 1.3, w: 9.0, colW: [1.85, 2.75, 1.05, 3.35], rowH: [0.32, 0.62, 0.62, 0.55, 0.55, 0.45], border: { type: "solid", pt: 0.5, color: "D9D9D9" }, fontFace: "Arial", valign: "middle", objectName: "gate-table" });
  source(s, "Tỷ lệ kỹ năng: phần trăm số tin trong nhóm nghề có nhắc đến kỹ năng đó trong mô tả và yêu cầu công việc, giai đoạn 2025–2026.");
  s.addNotes("Xếp hạng thị trường là điều kiện cần. Điều kiện đủ là đào tạo được trong khoảng 3 tháng và phù hợp với lĩnh vực kinh doanh cốt lõi của chủ đầu tư.");
}

// 6. Hurdle ------------------------------------------------------------------------------------------
pres.addSection({ title: "Hiệu quả chương trình" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Hiệu quả chương trình" });
  head(s, "8. Chi phí và lợi ích");
  const cats = ["Backend + AI", "Kiểm thử + BA"];
  s.addChart(pres.charts.BAR, [
    { name: "Lợi ích tối thiểu để hòa vốn", labels: cats, values: [bb.hurdle_per_hire, tb.hurdle_per_hire] },
    { name: "Lợi ích ước tính", labels: cats, values: [bb.value_per_hire, tb.value_per_hire] },
  ], chartBase({
    x: 0.4, y: 1.25, w: 4.6, h: 3.55, barDir: "col", chartColors: [HEX.orange, HEX.blue],
    showValue: true, dataLabelFormatCode: "0", dataLabelPosition: "outEnd", showLegend: true, legendPos: "b", legendFontSize: 9.5,
    valAxisMaxVal: 50, valAxisMinVal: 0, valAxisLabelFormatCode: "0", showTitle: true, title: "Triệu đồng/nhân sự được tuyển, đã chiết khấu", titleFontSize: 10.5, titleColor: "262626", barGapWidthPct: 60, objectName: "value-chart",
  }));
  const step = (i, head, body) => {
    T(s, head, { x: 5.3, y: 1.3 + i * 0.86, w: 4.2, h: 0.3, fontSize: 12, bold: true, color: C.text2, objectName: `logic-${i}-h` });
    T(s, body, { x: 5.3, y: 1.6 + i * 0.86, w: 4.2, h: 0.52, fontSize: 10.5, valign: "top", objectName: `logic-${i}-b` });
  };
  step(0, "Chi phí cho 100 học viên (quan điểm chủ đầu tư)", `Hiện giá ${vn(bb.company_cost / 1000, 2)} tỷ và ${vn(tb.company_cost / 1000, 2)} tỷ đồng, gồm thiết kế chương trình (phân bổ cho 3 khóa), điều phối, phụ cấp 5 triệu/tháng, mentor, công cụ`);
  step(1, "Số nhân sự được tuyển vào vị trí đang cần", `${vn(bb.absorbed, 0)} và ${vn(tb.absorbed, 0)} người = 100 × tỷ lệ hoàn thành × tỷ lệ đạt bài cuối khóa × tỷ lệ nhận việc`);
  step(2, "Lợi ích: phần tiết kiệm so với tuyển ngoài", `Chi phí tuyển dụng ${vn(bb.v_recruit)} và ${vn(tb.v_recruit)}, rút ngắn đào tạo hội nhập ${vn(bb.v_ramp)} và ${vn(tb.v_ramp)}, giảm nghỉ việc sớm ${vn(bb.v_risk)} và ${vn(tb.v_risk)} triệu. Không tính chênh lệch lương.`);
  step(3, "Lợi ích tối thiểu = chi phí / số nhân sự được tuyển", `Tương đương ${vn(bb.hurdle_months_salary, 1)} và ${vn(tb.hurdle_months_salary, 1)} tháng lương nhân sự mới (đã gồm 21,5% bảo hiểm doanh nghiệp đóng)`);
  source(s, "Lương nhân sự mới (từ dữ liệu): 15 và 12,5 triệu. Đào tạo hội nhập: tuyển ngoài 4 và 3 tháng (TopDev 2023: 3–6 tháng), học viên 2 và 1,5 tháng (giả định quan trọng nhất). Lãi suất chiết khấu 10%/năm.");
  s.addNotes("Ba khoản lợi ích ứng với ba khoản chi phí tiết kiệm được: chi phí tuyển dụng, lương trả trong thời gian nhân sự chưa làm việc độc lập, chi phí tuyển người thay thế khi nghỉ việc sớm. Sheet “Minh họa lợi ích” trong file Excel có ví dụ tính toán.");
}

// 6b. Cash flow over three cohorts --------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Hiệu quả chương trình" });
  head(s, "9. Dòng tiền và chỉ tiêu hiệu quả");
  const MONTHS = [0, 3, 6, 9, 12, 15];
  const cum = (cf) => MONTHS.map((m) => cf.flows.filter((f) => f[0] <= m).reduce((a, f) => a + f[2] / Math.pow(1 + TS.inputs.discount_rate, f[0] / 12), 0) / 1000);
  const labels = MONTHS.map((m) => `Tháng ${m}`);
  s.addChart(pres.charts.LINE, [
    { name: "Phương án cơ sở", labels, values: cum(TS.cashflow.base) },
    { name: "Đối tác chi trả ½ phụ cấp", labels, values: cum(TS.cashflow.partner) },
  ], chartBase({
    x: 0.4, y: 1.25, w: 4.7, h: 3.55, chartColors: [HEX.orange, HEX.blue], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 6,
    showLegend: true, legendPos: "b", legendFontSize: 9.5, valAxisLabelFormatCode: "0.0", showValue: false,
    showTitle: true, title: "Kiểm thử + BA: dòng tiền chiết khấu cộng dồn (tỷ đồng)", titleFontSize: 10.5, titleColor: "262626", objectName: "cf-chart",
  }));
  const th = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy }, align: "center" } });
  const lab = (t) => ({ text: t, options: { bold: true, color: HEX.navy } });
  const cell = (cf) => [neg(cf.npv / 1000, 2), cf.irr == null ? "–" : neg(cf.irr * 100, 0) + "%", cf.payback_month == null ? "Không hoàn vốn" : `Tháng ${vn(cf.payback_month, 0)}`];
  const rows = [
    [th("Phương án"), th("NPV (tỷ đồng)"), th("IRR (%/năm)"), th("Hoàn vốn")],
    [lab("Backend + AI, cơ sở"), ...cell(B.cashflow.base)],
    [lab("Backend + AI, đối tác chi trả ½ phụ cấp"), ...cell(B.cashflow.partner)],
    [lab("Kiểm thử + BA, cơ sở"), ...cell(TS.cashflow.base)],
    [lab("Kiểm thử + BA, đối tác chi trả ½ phụ cấp"), ...cell(TS.cashflow.partner)],
  ];
  s.addTable(rows, { x: 5.35, y: 1.25, w: 4.15, colW: [1.75, 0.8, 0.65, 0.95], fontFace: "Arial", fontSize: 8.5, valign: "middle", align: "center", margin: 0.04,
    border: { type: "solid", pt: 0.5, color: "D9D9D9" }, rowH: 0.36, objectName: "cf-table" });
  const rs = (V) => V.rate_sens, lo = (V) => rs(V)[0].bcr, hi = (V) => rs(V)[rs(V).length - 1].bcr;
  card(s, 5.35, 3.2, 4.15, 1.62, "cf-note", "Lãi suất chiết khấu",
    `Với lãi suất từ 6% đến 20%/năm, B/C của phương án cơ sở chỉ thay đổi từ ${vn(lo(B), 2)} xuống ${vn(hi(B), 2)} (Backend + AI) và từ ${vn(lo(TS), 2)} xuống ${vn(hi(TS), 2)} (Kiểm thử + BA), vẫn dưới 1. Dòng tiền ngắn, dưới 18 tháng, nên kết luận ít phụ thuộc vào lãi suất.`, { size: 9.5, top: 0.45, headSize: 11 });
  source(s, "Ba khóa liên tiếp, mỗi khóa 3 tháng. Chi phí thiết kế chương trình chi ở tháng 0; chi phí mỗi khóa ghi ở giữa khóa; lợi ích ghi 6 tháng sau khi khóa kết thúc. IRR thấp hơn lãi suất chiết khấu 10% là không đạt.");
  s.addNotes("Bảng dòng tiền từ 3 khóa đào tạo cho thấy cùng kết luận với tỷ số B/C: phương án cơ sở không hoàn vốn, NPV âm và IRR âm. Khi đối tác chi trả một nửa phụ cấp, NPV dương và chương trình hoàn vốn ở tháng 15, sau khi khóa thứ ba tạo ra lợi ích.");
}

// 7. Scenarios ---------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Hiệu quả chương trình" });
  head(s, "10. Phân tích độ nhạy và rủi ro");
  const SC = Object.keys(B.scenarios);
  const SCVI = {
    "Base": "Phương án cơ sở", "Partner pays half the allowance (company view)": "Đối tác chi trả ½ phụ cấp",
    "Only half the hires fill planned openings": "Chỉ ½ nhân sự vào đúng vị trí cần", "Entry-level accessibility shock (data, 2022-25)": "Cơ hội cho người mới giảm",
    "Agency hiring is the alternative": "So với tuyển qua headhunter", "Pilot ramp-up no better than external": "Hội nhập không nhanh hơn tuyển ngoài",
  };
  const order = SC.slice().reverse();
  s.addChart(pres.charts.BAR, [
    { name: "Backend + AI", labels: order.map((k) => SCVI[k]), values: order.map((k) => B.scenarios[k].company) },
    { name: "Kiểm thử + BA", labels: order.map((k) => SCVI[k]), values: order.map((k) => TS.scenarios[k].company) },
  ], chartBase({
    x: 0.4, y: 1.25, w: 5.7, h: 3.6, barDir: "bar", chartColors: [HEX.blue, HEX.orange], showValue: true, dataLabelFormatCode: "0.00",
    dataLabelPosition: "outEnd", showLegend: true, legendPos: "b", legendFontSize: 9, valAxisMinVal: 0, valAxisMaxVal: 1.6, valAxisLabelFormatCode: "0.0",
    showTitle: true, title: "B/C theo quan điểm chủ đầu tư (≥ 1 là hòa vốn)", titleFontSize: 10.5, titleColor: "262626", barGapWidthPct: 40, catAxisLabelFontSize: 9.5, objectName: "scen-chart",
  }));
  const pb = B.scenarios["Partner pays half the allowance (company view)"], pt = TS.scenarios["Partner pays half the allowance (company view)"];
  const sb = B.scenarios["Entry-level accessibility shock (data, 2022-25)"], st = TS.scenarios["Entry-level accessibility shock (data, 2022-25)"];
  const rb = B.scenarios["Base"].max_ramp, rt = TS.scenarios["Base"].max_ramp;
  card(s, 6.3, 1.25, 3.2, 1.15, "k1", "Đối tác chia sẻ chi phí",
    `Đối tác chi trả ½ phụ cấp: B/C của chủ đầu tư tăng lên ${vn(pb.company, 2)} và ${vn(pt.company, 2)}; tính trên toàn chương trình vẫn là ${vn(pb.programme, 2)} và ${vn(pt.programme, 2)}.`, { size: 9.5, top: 0.42, headSize: 11 });
  card(s, 6.3, 2.48, 3.2, 1.2, "k3", "Thời gian hội nhập tối đa để hòa vốn",
    `Phương án cơ sở: ${vn(rb, 1)} và ${vn(rt, 1)} tháng, khó đạt được. Khi đối tác chi trả ½ phụ cấp: ${vn(pb.max_ramp, 1)} và ${vn(pt.max_ramp, 1)} tháng, cao hơn mức ước tính ${vn(B.inputs.ramp_pilot, 0)} và ${vn(TS.inputs.ramp_pilot, 1)} tháng.`, { size: 9.5, top: 0.42, headSize: 11 });
  card(s, 6.3, 3.76, 3.2, 1.1, "k2", "Backend chịu ảnh hưởng lớn hơn",
    `Giai đoạn 2022–2025, tỷ trọng tin nhận người mới giảm 40% ở backend và 11% ở kiểm thử. B/C giảm còn ${vn(sb.company, 2)} và ${vn(st.company, 2)}.`, { size: 9.5, top: 0.42, headSize: 11, headColor: C.accent2 });
  source(s, "Mỗi kịch bản chỉ thay đổi một yếu tố so với phương án cơ sở. Mức giảm cơ hội cho người mới được đo trong một nguồn cố định, chưa đủ cơ sở để quy cho AI do giai đoạn này trùng với đợt suy giảm ngành CNTT năm 2023.");
  s.addNotes("B/C của hai chương trình gần bằng nhau nên chưa thể kết luận chương trình nào hiệu quả hơn. Kiểm thử được ưu tiên vì rủi ro thấp hơn: thiệt hại nhỏ hơn nếu không đạt và ít chịu ảnh hưởng khi cơ hội cho người mới giảm.");
}

// 8. Conclusion -------------------------------------------------------------------------------------------
pres.addSection({ title: "Kết luận và kiến nghị" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận và kiến nghị" });
  head(s, "11. Kết luận");
  const be = fam("Backend & full-stack development"), te = fam("Software testing");
  const sBe = B.scenarios["Entry-level accessibility shock (data, 2022-25)"], sTest = TS.scenarios["Entry-level accessibility shock (data, 2022-25)"];
  const big = (x, t, col) => T(s, t, { x: x + 0.18, y: 3.55, w: 2.54, h: 0.6, fontSize: 22, bold: true, fontFace: "Arial", color: col, objectName: "big-" + x });
  card(s, 0.5, 1.3, 2.9, 3.0, "c1", "Nhóm kỹ năng được chọn",
    `Backend & Full-stack nằm trong top 3 ở ${pct(be.p_top3)} số lần tái chọn mẫu bootstrap. Kiểm thử nằm trong top 5 ở ${pct(te.p_top5)} số lần, ${pct(te.entry)} số tin nhận người dưới 1 năm kinh nghiệm.`);
  card(s, 3.55, 1.3, 2.9, 3.0, "c2", "Hiệu quả phương án",
    `Lợi ích ước tính trên mỗi nhân sự chỉ đạt ${pct(bb.bcr)} (Backend + AI) và ${pct(tb.bcr)} (Kiểm thử + BA) mức cần để hòa vốn; NPV tính cho cả 3 khóa đào tạo là ${neg(B.cashflow.base.npv / 1000, 2)} và ${neg(TS.cashflow.base.npv / 1000, 2)} tỷ đồng. Nguyên nhân chính là chi phí, chủ yếu là phụ cấp học viên.`, { headColor: C.accent2 });
  card(s, 6.6, 1.3, 2.9, 3.0, "c3", "Mức độ rủi ro",
    `B/C của hai chương trình gần bằng nhau. Kiểm thử + BA có rủi ro thấp hơn do chi phí thấp hơn và ít chịu ảnh hưởng khi cơ hội cho người mới giảm (B/C còn ${vn(sTest.company, 2)} so với ${vn(sBe.company, 2)} của Backend + AI).`);
  big(0.5, "Hạng 1 và 5", C.accent1); big(3.55, `B/C ${vn(bb.bcr, 2)} và ${vn(tb.bcr, 2)}`, C.accent2); big(6.6, "Kiểm thử + BA", C.accent1);
  source(s, `B/C: tỷ số lợi ích/chi phí theo quan điểm chủ đầu tư, quy mô 100 học viên, đã chiết khấu. B/C ≥ 1 là hòa vốn. Số liệu ghi theo thứ tự Backend + AI, Kiểm thử + BA.`);
  s.addNotes("Ba kết luận: nhóm kỹ năng được chọn, phương án hiện tại chưa đạt hòa vốn do chi phí, và Kiểm thử + BA có rủi ro thấp hơn.");
}

// 9. Recommendation ----------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận và kiến nghị" });
  head(s, "12. Kiến nghị");
  const BL = (t, last) => ({ text: t, options: { bullet: true, breakLine: !last } });
  card(s, 0.5, 1.25, 2.9, 2.7, "data", "1. Tổng hợp dữ liệu nội bộ",
    [BL("Số vị trí cần tuyển theo nhóm nghề trong 12 tháng"), BL("Thời gian tuyển một vị trí"), BL("Chi phí tuyển dụng thực tế trên một nhân sự"), BL("Thời gian hội nhập và tỷ lệ nghỉ việc năm đầu của nhân sự mới", true)], { size: 10.5 });
  card(s, 3.55, 1.25, 2.9, 2.7, "cond", "2. Thí điểm một khóa Kiểm thử + BA khi đủ điều kiện",
    [BL("Đủ vị trí tuyển dụng đã được duyệt cho số học viên dự kiến"), BL("Có đối tác cùng chi trả phụ cấp, hình thức pháp lý đã được rà soát"), BL("Có bài kiểm tra kỹ năng đầu và cuối khóa"), BL("Có nhóm đối chứng: nhân sự tuyển ngoài cùng kỳ", true)], { size: 10.5 });
  card(s, 6.6, 1.25, 2.9, 2.7, "kpi", "3. Đánh giá theo chỉ tiêu, không đạt thì dừng",
    [BL(`Tỷ lệ học viên được tuyển ≥ ${pct(tb.hires_needed / 100)}`), BL(`Thời gian hội nhập ngắn hơn tuyển ngoài ≥ ${vn(TS.inputs.ramp_external - TS.inputs.ramp_pilot, 1)} tháng`), BL(`Tỷ lệ nghỉ việc năm đầu ≤ ${pct(TS.inputs.attrition_pilot)}`), BL(`Chi phí của chủ đầu tư ≤ ${vn(tb.hurdle_per_hire)} triệu/nhân sự được tuyển`, true)], { size: 10.5, headColor: C.accent2 });
  T(s, "Hạn chế của phân tích", { x: 0.5, y: 4.05, w: 9.0, h: 0.28, fontSize: 11.5, bold: true, color: C.text2, objectName: "lim-head" });
  T(s, "Tin tuyển dụng phản ánh nhu cầu chung của thị trường, không thay thế số liệu tuyển dụng nội bộ của chủ đầu tư. Số liệu nguồn cung lấy từ báo cáo của nền tảng tuyển dụng, không phải thống kê chính thức. Dữ liệu chỉ phản ánh giai đoạn 2025–2026 từ nhiều nguồn. Các giả định về thời gian hội nhập, tỷ lệ nghỉ việc và tỷ lệ được tuyển sẽ được cập nhật bằng số liệu thực tế từ khóa thí điểm. Mô hình xác định mức lợi ích tối thiểu cần đạt, không dự báo kết quả của chương trình. Lợi ích kinh tế – xã hội (học viên không được tuyển vẫn có kỹ năng để làm việc nơi khác) chưa được định lượng.", { x: 0.5, y: 4.33, w: 9.0, h: 0.62, fontSize: 10, valign: "top", objectName: "lim-body" });
  s.addNotes("Dữ liệu nội bộ được tổng hợp trước để xác định quy mô khóa và thay các giả định bằng số liệu thực tế. Sau đó thí điểm một khóa quy mô nhỏ có đo lường. Chỉ mở rộng khi khóa thí điểm đạt các chỉ tiêu, sau đó mới xem xét chương trình Backend + AI.");
}

(async () => {
  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
