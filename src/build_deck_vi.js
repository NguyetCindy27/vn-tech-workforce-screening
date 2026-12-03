// Vietnamese deck. Every number comes from results/deck_data.json (built by export_deck_data.py).
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const ROOT = path.resolve(__dirname, "..");
const D = JSON.parse(fs.readFileSync(path.join(ROOT, "results", "deck_data.json"), "utf8"));
const OUT = path.join(ROOT, "deck", "VN_Tech_Workforce_Screening_Deck_VI.pptx");

const THEME = {
  name: "Workforce Screening",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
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
pres.title = "Sàng lọc nhân lực công nghệ Việt Nam";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

pres.defineSlideMaster({
  title: "COVER",
  background: { color: HEX.navy },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.0, w: 8.8, h: 1.9, fontFace: "Cambria", fontSize: 30, bold: true, color: C.background1, valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.05, w: 8.8, h: 1.0, fontFace: "Calibri", fontSize: 16, color: C.accent5, valign: "top" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: "FFFFFF" },
  margin: [0.5, 0.5, 0.45, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.25, w: 9.0, h: 0.9, fontFace: "Cambria", fontSize: 21, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { text: { text: "Sàng lọc nhân lực công nghệ Việt Nam  ·  tập đoàn giả định, tham số doanh nghiệp mang tính minh họa", options: { x: 0.5, y: 5.25, w: 7.5, h: 0.25, fontFace: "Calibri", fontSize: 9, color: C.accent3, margin: 0 } } },
  ],
  slideNumber: { x: 9.0, y: 5.25, w: 0.5, h: 0.25, fontFace: "Calibri", fontSize: 9, color: C.accent3, align: "right" },
});

const T = (slide, text, opts) => slide.addText(text, { isTextBox: true, fontFace: "Calibri", color: C.text1, margin: 0, ...opts });
const source = (slide, text) => T(slide, text, { x: 0.5, y: 4.9, w: 9.0, h: 0.3, fontSize: 9, color: C.accent3, valign: "bottom", objectName: "source" });
const vn = (x, d = 0) => Number(x).toFixed(d).replace(".", ",").replace(/\B(?=(\d{3})+(?!\d))/g, (m, o, s) => (s.indexOf(",") >= 0 && o > s.indexOf(",") ? "" : "."));
const n0 = (x) => Math.round(x).toLocaleString("de-DE");
const pct = (v) => Math.round(v * 100) + "%";
const fam = (name) => D.families.find((f) => f.name === name);
const VI = {
  "Backend & full-stack development": "Backend & full-stack", "Frontend web development": "Frontend", "Mobile development": "Mobile",
  "AI application engineering": "Kỹ sư ứng dụng AI", "Software testing": "Kiểm thử phần mềm", "Data analysis & BI": "Phân tích dữ liệu & BI",
  "Data science & ML research": "Data science & nghiên cứu ML", "Data engineering & databases": "Kỹ sư dữ liệu & CSDL",
  "Business analysis": "Phân tích nghiệp vụ (BA)", "Game development": "Phát triển game", "Software implementation & ERP": "Triển khai phần mềm & ERP",
  "DevOps & cloud": "DevOps & cloud", "IT bridge (BrSE / Comtor)": "Cầu nối IT (BrSE/Comtor)", "System & network administration": "Quản trị hệ thống & mạng",
  "Helpdesk & IT support": "Helpdesk & hỗ trợ IT", "Project & product management": "Quản lý dự án & sản phẩm", "Cybersecurity": "An ninh mạng", "Embedded & IoT": "Nhúng & IoT",
};
const TRK = Object.keys(D.tracks);
const B = D.tracks[TRK[0]], TS = D.tracks[TRK[1]];
const bb = B.base, tb = TS.base;
const Q = D.quality;

function card(slide, x, y, w, h, name, head, body, opts = {}) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: opts.fill || HEX.tint }, line: { color: opts.fill || HEX.tint }, objectName: name + "-bg" });
  T(slide, head, { x: x + 0.18, y: y + 0.14, w: w - 0.36, h: 0.5, fontSize: 13.5, bold: true, color: opts.headColor || C.text2, fontFace: "Cambria", valign: "top", objectName: name + "-head" });
  T(slide, body, { x: x + 0.18, y: y + 0.7, w: w - 0.36, h: h - 0.82, fontSize: 12, valign: "top", color: C.text1, objectName: name + "-body", paraSpaceAfter: 3 });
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
  s.addText("Nên đào tạo nhóm kỹ năng công nghệ nào, và chương trình phải đạt ngưỡng nào mới đáng đầu tư?", { placeholder: "title" });
  s.addText(`Sàng lọc ${n0(Q.raw_rows)} tin tuyển dụng tại Việt Nam (2022–2026) cho chương trình phát triển nhân lực của một tập đoàn công nghệ giả định`, { placeholder: "body" });
  T(s, "Trần Ánh Nguyệt  ·  Tháng 12/2026\nSố liệu thị trường có nguồn; mọi tham số riêng của doanh nghiệp là giả định minh họa, cần kiểm chứng", { x: 0.6, y: 4.45, w: 8.8, h: 0.7, fontSize: 12, color: C.accent4, objectName: "byline" });
  s.addNotes("Câu hỏi gồm hai phần: thị trường cho biết nên chọn nhóm kỹ năng nào; mô hình ngưỡng cho biết mỗi người tuyển được phải tạo ra bao nhiêu giá trị thì chương trình mới hòa vốn.");
}

// 2. Summary -------------------------------------------------------------------------------------------
pres.addSection({ title: "Tóm tắt" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Tóm tắt" });
  s.addText("Thị trường đủ rõ để chọn nhóm kỹ năng; chưa đủ để duyệt đầu tư theo thiết kế hiện tại", { placeholder: "title" });
  const be = fam("Backend & full-stack development"), te = fam("Software testing");
  const big = (x, t, col) => T(s, t, { x: x + 0.18, y: 3.55, w: 2.54, h: 0.6, fontSize: 26, bold: true, fontFace: "Cambria", color: col, objectName: "big-" + x });
  card(s, 0.5, 1.3, 2.9, 3.0, "c1", "1. Chọn: Backend + AI và Kiểm thử + BA",
    `Backend & full-stack đứng đầu ${pct(be.p_top3)} số lần lấy mẫu lại (top 3). Kiểm thử nằm trong top 5 ở ${pct(te.p_top5)} số lần và có ${pct(te.entry)} tin nhận người ≤ 1 năm kinh nghiệm.`);
  card(s, 3.55, 1.3, 2.9, 3.0, "c2", "2. Thiết kế hiện tại chưa qua ngưỡng",
    `Mỗi người tuyển được phải tạo ${vn(bb.hurdle_per_hire)} / ${vn(tb.hurdle_per_hire)} triệu đồng; ước tính chỉ tạo ${vn(bb.value_per_hire)} / ${vn(tb.value_per_hire)} triệu. BCR ${vn(bb.bcr, 2)} và ${vn(tb.bcr, 2)}. Nút thắt là chi phí, chủ yếu phụ cấp, không phải nhu cầu.`, { headColor: C.accent2 });
  card(s, 6.6, 1.3, 2.9, 3.0, "c3", "3. Làm một khóa kiểm chứng, chưa mở rộng",
    "Ưu tiên kiểm thử trước vì rủi ro thấp hơn, khi có đủ: vị trí tuyển đã duyệt, phụ cấp cùng chi trả, bài kiểm tra kỹ năng đầu và cuối khóa, nhóm đối chứng tuyển ngoài cùng kỳ.");
  big(0.5, "Hạng 1 | 5", C.accent1); big(3.55, `BCR ${vn(bb.bcr, 2)} | ${vn(tb.bcr, 2)}`, C.accent2); big(6.6, "4 điều kiện", C.accent1);
  source(s, `BCR = giá trị ước tính mỗi người / ngưỡng, góc nhìn tập đoàn, mỗi 100 học viên. Số trước: Backend + AI; số sau: Kiểm thử + BA.`);
  s.addNotes("Ba thông điệp: chọn gì, vì sao chưa nên làm ngay, làm gì tiếp theo. Kết luận không phải 'không đầu tư' mà là 'kiểm chứng trước khi đầu tư'.");
}

// 3. Data --------------------------------------------------------------------------------------------
pres.addSection({ title: "Thị trường" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Thị trường" });
  s.addText("Dữ liệu gộp từ 5 trang tuyển dụng: phải làm sạch và tách nguồn trước khi tin con số", { placeholder: "title" });
  const steps = [
    [n0(Q.raw_rows), "tin tuyển dụng 2022–2026 (Tinix Vietnamese Job Descriptions)"],
    [n0(Q.exact_duplicates_removed), "tin trùng y hệt đã loại"],
    [n0(Q.reposts_flagged), "tin đăng lại (cùng công ty, chức danh, năm) đã gắn cờ"],
    [n0(D.n_tech_main), "tin công nghệ 2025–2026 đưa vào chấm điểm, chia 18 nhóm nghề"],
  ];
  steps.forEach(([big, lab], i) => {
    T(s, big, { x: 0.5, y: 1.3 + i * 0.78, w: 1.55, h: 0.5, fontSize: 22, bold: true, fontFace: "Cambria", color: i === 3 ? C.accent2 : C.accent1, objectName: `step${i}-num` });
    T(s, lab, { x: 2.1, y: 1.3 + i * 0.78, w: 2.4, h: 0.62, fontSize: 11.5, valign: "middle", objectName: `step${i}-lab` });
  });
  const h = D.helpdesk_single_label;
  s.addChart(pres.charts.LINE, [
    { name: "Gộp cả trang mới 2026", labels: h.d_plus_e.map((r) => String(r.year)), values: h.d_plus_e.map((r) => r.share) },
    { name: "Chỉ một nguồn ổn định", labels: h.source_d_only.map((r) => String(r.year)), values: h.source_d_only.map((r) => r.share) },
  ], chartBase({
    x: 4.8, y: 1.3, w: 4.7, h: 3.0, chartColors: [HEX.orange, HEX.blue], lineSize: 2, lineDataSymbolSize: 6,
    showTitle: true, title: "Tỷ trọng Helpdesk trong tin công nghệ, nhóm nguồn nhãn đơn", titleFontSize: 11, titleColor: "262626",
    showLegend: true, legendPos: "b", legendFontSize: 9, valAxisLabelFormatCode: "0%", valAxisMaxVal: 0.4, valAxisMinVal: 0,
    showValue: false, objectName: "helpdesk-chart",
  }));
  T(s, "Năm 2026 một trang mới dùng nhãn gần giống trang cũ. Gộp chung thì Helpdesk như \"rơi\" từ 22% xuống 1%: đó là đổi nguồn, không phải thị trường đổi.", { x: 4.8, y: 4.32, w: 4.7, h: 0.55, fontSize: 10.5, italic: true, color: C.accent2, objectName: "helpdesk-note" });
  source(s, "Kiểm tra thủ công 100 tin ngẫu nhiên: 96% đúng là tin công nghệ, 93% đúng nhóm nghề; các lỗi tìm được đã sửa trong quy tắc phân loại.");
  s.addNotes("Đây là phần làm sạch dữ liệu: khử trùng hai bước, suy ra nguồn từ cách đặt nhãn ngành, kiểm tra thủ công. Ví dụ Helpdesk cho thấy vì sao phải tách nguồn trước khi so sánh theo năm.");
}

// 4. Ranking -----------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Thị trường" });
  s.addText("Backend & full-stack đứng đầu ổn định; năm nhóm đầu đều là phát triển và kiểm thử phần mềm", { placeholder: "title" });
  const top = D.families.slice(0, 10).slice().reverse();
  s.addChart(pres.charts.BAR, [{ name: "Điểm tổng (trọng số cơ sở)", labels: top.map((f) => VI[f.name]), values: top.map((f) => f.total) }], chartBase({
    x: 0.4, y: 1.25, w: 5.6, h: 3.6, barDir: "bar", chartColors: [HEX.blue], showValue: true, dataLabelFormatCode: "0", dataLabelPosition: "outEnd",
    valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisLabelFontSize: 10, barGapWidthPct: 45, objectName: "rank-chart",
  }));
  T(s, "Xác suất lọt top 5 khi lấy mẫu lại theo công ty (300 lần)", { x: 6.25, y: 1.3, w: 3.25, h: 0.5, fontSize: 11.5, bold: true, color: C.text2, objectName: "boot-head" });
  D.families.slice(0, 6).forEach((f, i) => {
    T(s, VI[f.name], { x: 6.25, y: 1.85 + i * 0.42, w: 2.35, h: 0.38, fontSize: 11, valign: "middle", objectName: `boot-${i}-name` });
    T(s, pct(f.p_top5), { x: 8.6, y: 1.85 + i * 0.42, w: 0.9, h: 0.38, fontSize: 13, bold: true, align: "right", valign: "middle", color: f.p_top5 >= 0.7 ? C.accent1 : C.accent3, objectName: `boot-${i}-p` });
  });
  T(s, "Kiểm thử còn đứng hạng 1–3 khi xét riêng năm 2025 hoặc nguồn A; Backend luôn ở hạng ≤ 4 trong mọi phép kiểm tra.", { x: 6.25, y: 4.42, w: 3.25, h: 0.5, fontSize: 9.5, italic: true, color: C.accent3, objectName: "boot-note" });
  source(s, "5 tiêu chí chuẩn hóa 0–100: nhu cầu (log số tin) 25%, mở cho người mới 25%, lương 2–4 năm 20%, kỹ năng dùng chung 15%, dễ xây chương trình 15%. Thứ hạng kiểm tra lại với 5 bộ trọng số, từng nguồn, từng năm.");
  s.addNotes("Điểm 'dễ xây chương trình' là chấm theo 3 câu hỏi có/không rõ ràng; bỏ tiêu chí này (bộ 'No judgement') thì thứ hạng đầu vẫn giữ.");
}

// 5. Gate --------------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Thị trường" });
  s.addText("Thị trường hấp dẫn chưa chắc hợp với một khóa đào tạo ngắn: chọn 2, gác lại 3", { placeholder: "title" });
  const ai = D.overlap["AI application engineering"], be = D.overlap["Backend & full-stack development"], te = D.overlap["Software testing"], ba = D.overlap["Business analysis"];
  const H = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy }, fontSize: 11 } });
  const r = (a, b, c, d, hl) => [a, b, c, d].map((t, i) => ({ text: t, options: { fontSize: 10, bold: i === 0 || i === 2, color: i === 2 ? (hl ? HEX.green : HEX.orange) : HEX.ink, fill: { color: hl ? "F3F7EE" : "FFFFFF" } } }));
  const fb = fam("Business analysis"), fd = fam("Data science & ML research"), fh = fam("Helpdesk & IT support");
  s.addTable([
    [H("Nhóm"), H("Tín hiệu từ dữ liệu"), H("Quyết định"), H("Lý do")],
    r("Backend & full-stack + mô-đun AI", `Hạng 1. Tin kỹ sư ứng dụng AI cần Python ${pct(ai["Python"])}, ML/LLM ${pct(ai["Machine learning"])}; backend cần SQL ${pct(be["SQL & relational databases"])}`, "Chọn", "Ứng dụng AI = backend cộng nền ML/LLM, nên dạy thành mô-đun trong chương trình backend", true),
    r("Kiểm thử + lộ trình BA", `Hạng 5, ${pct(fam("Software testing").entry)} tin cho người mới. Phân tích yêu cầu: ${pct(te["Requirements & modelling"])} tin kiểm thử, ${pct(ba["Requirements & modelling"])} tin BA`, "Chọn", "Ngắn, rẻ, dễ chấm điểm; kỹ năng giao với BA nên kiểm thử là đường vào BA", true),
    r("Phân tích nghiệp vụ (BA)", `${n0(fb.postings)} tin, đông thứ hai; tỷ trọng tăng 2022–2025`, "Không làm riêng", `Khó đào tạo ngắn hạn (${vn(fb.build, 1)}/5): cần hiểu quy trình phần mềm và quản lý; đi qua lộ trình từ kiểm thử`),
    r("Data science & nghiên cứu ML", `${n0(fd.postings)} tin; lương 2–4 năm ${vn(fd.pay_mid)} triệu, cao nhất`, "Ngoài thí điểm", "Cần nền toán và nghiên cứu nhiều năm; hợp chương trình đại học tuyển chọn kỹ hơn khóa ngắn của doanh nghiệp"),
    r("Helpdesk & hỗ trợ IT", `${n0(fh.postings)} tin, mở cho người mới`, "Loại", "Nằm ngoài lĩnh vực cốt lõi của một tập đoàn công nghệ"),
  ], { x: 0.5, y: 1.3, w: 9.0, colW: [1.85, 2.75, 1.05, 3.35], rowH: [0.32, 0.62, 0.62, 0.55, 0.55, 0.45], border: { type: "solid", pt: 0.5, color: "D9D9D9" }, fontFace: "Calibri", valign: "middle", objectName: "gate-table" });
  source(s, "Tỷ lệ = phần trăm tin trong nhóm có nhắc đến nhóm kỹ năng đó trong yêu cầu và mô tả công việc (2025–2026).");
  s.addNotes("Đây là cổng phù hợp chiến lược: xếp hạng thị trường là điều kiện cần, khả năng đào tạo trong 3 tháng và mức phù hợp với lĩnh vực cốt lõi là điều kiện đủ.");
}

// 6. Hurdle ------------------------------------------------------------------------------------------
pres.addSection({ title: "Mô hình ngưỡng" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Mô hình ngưỡng" });
  s.addText(`Mỗi người tuyển được phải tạo ${vn(bb.hurdle_per_hire)} / ${vn(tb.hurdle_per_hire)} triệu đồng; ước tính chỉ đạt ${vn(bb.value_per_hire)} / ${vn(tb.value_per_hire)} triệu`, { placeholder: "title" });
  const cats = ["Backend + AI", "Kiểm thử + BA"];
  s.addChart(pres.charts.BAR, [
    { name: "Ngưỡng: giá trị cần đạt", labels: cats, values: [bb.hurdle_per_hire, tb.hurdle_per_hire] },
    { name: "Giá trị ước tính", labels: cats, values: [bb.value_per_hire, tb.value_per_hire] },
  ], chartBase({
    x: 0.4, y: 1.25, w: 4.6, h: 3.55, barDir: "col", chartColors: [HEX.orange, HEX.blue],
    showValue: true, dataLabelFormatCode: "0", dataLabelPosition: "outEnd", showLegend: true, legendPos: "b", legendFontSize: 9.5,
    valAxisMaxVal: 50, valAxisMinVal: 0, valAxisLabelFormatCode: "0", showTitle: true, title: "Triệu đồng mỗi người tuyển, đã chiết khấu", titleFontSize: 10.5, titleColor: "262626", barGapWidthPct: 60, objectName: "value-chart",
  }));
  const step = (i, head, body) => {
    T(s, head, { x: 5.3, y: 1.3 + i * 0.86, w: 4.2, h: 0.3, fontSize: 12, bold: true, color: C.text2, objectName: `logic-${i}-h` });
    T(s, body, { x: 5.3, y: 1.6 + i * 0.86, w: 4.2, h: 0.52, fontSize: 10.5, valign: "top", objectName: `logic-${i}-b` });
  };
  step(0, "Chi phí / 100 học viên (góc nhìn tập đoàn)", `${vn(bb.company_cost / 1000, 2)} tỷ | ${vn(tb.company_cost / 1000, 2)} tỷ: thiết kế chương trình chia 3 khóa, điều phối, phụ cấp 5 triệu/tháng, mentor 1:12 và 1:15, công cụ`);
  step(1, "Số người tuyển lấp đúng vị trí cần tuyển", `${vn(bb.absorbed, 0)} | ${vn(tb.absorbed, 0)} người = 100 × hoàn thành × đạt bài cuối khóa × nhận offer`);
  step(2, "Giá trị = chỉ phần lợi thêm so với tuyển ngoài", `Phí tuyển tránh được ${vn(bb.v_recruit)} | ${vn(tb.v_recruit)} + làm quen nhanh hơn ${vn(bb.v_ramp)} | ${vn(tb.v_ramp)} + giảm nghỉ sớm ${vn(bb.v_risk)} | ${vn(tb.v_risk)}. Không tính chênh lệch lương.`);
  step(3, "Ngưỡng = chi phí / số người tuyển được", `Tương đương ${vn(bb.hurdle_months_salary, 1)} | ${vn(tb.hurdle_months_salary, 1)} tháng lương người mới (đã gồm 21,5% bảo hiểm phía doanh nghiệp)`);
  source(s, "Lương người mới (dữ liệu): 15 | 12,5 triệu. Thời gian làm quen của người tuyển ngoài 4 | 3 tháng (thường 3–6 tháng); học viên 2 | 1,5 tháng là giả định then chốt. Chiết khấu 10%/năm.");
  s.addNotes("Ba phần giá trị đo ba tổn thất khác nhau: chi phí tìm người, lương trả cho thời gian chưa làm hết việc, chi phí tuyển người thay thế khi nghỉ sớm. Sheet 'Value check' trong Excel có ví dụ số.");
}

// 7. Scenarios ---------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Mô hình ngưỡng" });
  s.addText("Kết quả phụ thuộc vào thiết kế chương trình hơn là nhu cầu thị trường", { placeholder: "title" });
  const SC = Object.keys(B.scenarios);
  const SCVI = {
    "Base": "Cơ sở", "Partner pays half the allowance (company view)": "Đối tác trả ½ phụ cấp",
    "Only half the hires fill planned openings": "Chỉ ½ số người lấp vị trí thật", "Entry-level accessibility shock (data, 2022-25)": "Sốc cơ hội cho người mới (dữ liệu)",
    "Agency hiring is the alternative": "Phương án khác là thuê headhunter", "Pilot ramp-up no better than external": "Học viên làm quen chậm như tuyển ngoài",
  };
  const order = SC.slice().reverse();
  s.addChart(pres.charts.BAR, [
    { name: "Backend + AI", labels: order.map((k) => SCVI[k]), values: order.map((k) => B.scenarios[k].company) },
    { name: "Kiểm thử + BA", labels: order.map((k) => SCVI[k]), values: order.map((k) => TS.scenarios[k].company) },
  ], chartBase({
    x: 0.4, y: 1.25, w: 5.7, h: 3.6, barDir: "bar", chartColors: [HEX.blue, HEX.orange], showValue: true, dataLabelFormatCode: "0.00",
    dataLabelPosition: "outEnd", showLegend: true, legendPos: "b", legendFontSize: 9, valAxisMinVal: 0, valAxisMaxVal: 1.6, valAxisLabelFormatCode: "0.0",
    showTitle: true, title: "BCR góc nhìn tập đoàn (≥ 1 là hòa vốn)", titleFontSize: 10.5, titleColor: "262626", barGapWidthPct: 40, catAxisLabelFontSize: 9.5, objectName: "scen-chart",
  }));
  const pb = B.scenarios["Partner pays half the allowance (company view)"], pt = TS.scenarios["Partner pays half the allowance (company view)"];
  const sb = B.scenarios["Entry-level accessibility shock (data, 2022-25)"], st = TS.scenarios["Entry-level accessibility shock (data, 2022-25)"];
  card(s, 6.3, 1.3, 3.2, 1.75, "k1", "Chi phí chỉ chuyển chỗ, không biến mất",
    `Đối tác trả nửa phụ cấp: BCR của tập đoàn lên ${vn(pb.company, 2)} | ${vn(pt.company, 2)}, nhưng BCR toàn chương trình vẫn ${vn(pb.programme, 2)} | ${vn(pt.programme, 2)}.`);
  card(s, 6.3, 3.15, 3.2, 1.7, "k2", "Backend nhạy hơn với cú sốc người mới",
    `Tỷ trọng tin nhận người mới 2022→2025: backend −40% (80→35 tin), kiểm thử −11% (20→15). BCR còn ${vn(sb.company, 2)} | ${vn(st.company, 2)}.`, { headColor: C.accent2 });
  source(s, "Mỗi kịch bản đổi một yếu tố so với cơ sở. Sốc người mới đo trong một nguồn ổn định; không quy nguyên nhân cho AI vì giai đoạn này có cả đợt suy giảm ngành IT 2023.");
  s.addNotes("Hai chương trình có BCR gần bằng nhau nên không kết luận chương trình nào 'hiệu quả hơn'. Ưu tiên kiểm thử là ưu tiên theo rủi ro: mất ít hơn nếu thất bại và ít nhạy với cú sốc người mới.");
}

// 8. Recommendation ----------------------------------------------------------------------------------
pres.addSection({ title: "Đề xuất" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Đề xuất" });
  s.addText("Đề xuất: một khóa kiểm chứng kiểm thử, có điều kiện đầu vào và chỉ số dừng rõ ràng", { placeholder: "title" });
  card(s, 0.5, 1.3, 4.35, 2.55, "cond", "Chỉ chạy khi đủ 4 điều kiện",
    [
      { text: "Vị trí tuyển người mới đã được duyệt, đủ cho số người dự kiến tuyển", options: { bullet: true, breakLine: true } },
      { text: "Phụ cấp có bên cùng chi trả; hình thức pháp lý và mức trả được kiểm tra trước", options: { bullet: true, breakLine: true } },
      { text: "Bài kiểm tra kỹ năng đầu và cuối khóa", options: { bullet: true, breakLine: true } },
      { text: "Nhóm đối chứng: fresher tuyển ngoài cùng kỳ, năng lực đầu vào tương đương", options: { bullet: true } },
    ]);
  card(s, 5.0, 1.3, 4.5, 2.55, "kpi", "Dừng hoặc thiết kế lại nếu không đạt",
    [
      { text: `Tỷ lệ học viên → người được tuyển ≥ ${pct(tb.hires_needed / 100)}`, options: { bullet: true, breakLine: true } },
      { text: `Nhanh làm việc độc lập hơn người tuyển ngoài ≥ ${vn(TS.inputs.ramp_external - TS.inputs.ramp_pilot, 1)} tháng`, options: { bullet: true, breakLine: true } },
      { text: `Nghỉ việc năm đầu ≤ ${pct(TS.inputs.attrition_pilot)}`, options: { bullet: true, breakLine: true } },
      { text: `Chi phí thực tế của tập đoàn ≤ ${vn(tb.hurdle_per_hire)} triệu mỗi người tuyển`, options: { bullet: true } },
    ], { headColor: C.accent2 });
  T(s, "Hạn chế", { x: 0.5, y: 4.0, w: 9.0, h: 0.28, fontSize: 11.5, bold: true, color: C.text2, objectName: "lim-head" });
  T(s, "Tin tuyển dụng đo cơ hội trên thị trường, không đo nhu cầu nội bộ của một tập đoàn. Dữ liệu là ảnh chụp 2025–2026 từ nhiều nguồn, cần chạy lại khi có dữ liệu mới. Các giả định về thời gian làm quen, nghỉ việc và tỷ lệ chuyển đổi chỉ có thể kiểm chứng bằng chính khóa đầu tiên. Mô hình trả lời \"cần đạt ngưỡng nào\", không dự báo chương trình sẽ thành công.", { x: 0.5, y: 4.28, w: 9.0, h: 0.62, fontSize: 10.5, valign: "top", objectName: "lim-body" });
  s.addNotes("Bước tiếp theo không phải đầu tư lớn mà là thu thập dữ liệu nội bộ còn thiếu bằng một khóa nhỏ có đo lường. Nếu khóa đầu đạt các ngưỡng thì mới mở rộng, sau đó mới cân nhắc backend + AI.");
}

(async () => {
  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
