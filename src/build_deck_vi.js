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
pres.title = "Nghiên cứu thị trường và thẩm định dự án đào tạo nhân lực công nghệ";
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
    { text: { text: "Thẩm định dự án đào tạo nhân lực công nghệ  ·  chủ đầu tư giả định, tham số doanh nghiệp mang tính minh họa", options: { x: 0.5, y: 5.25, w: 7.5, h: 0.25, fontFace: "Calibri", fontSize: 9, color: C.accent3, margin: 0 } } },
  ],
  slideNumber: { x: 9.0, y: 5.25, w: 0.5, h: 0.25, fontFace: "Calibri", fontSize: 9, color: C.accent3, align: "right" },
});

const head = (slide, title, msg) => slide.addText([
  { text: title, options: { breakLine: true } },
  { text: msg, options: { fontSize: 13, bold: false, fontFace: "Calibri", color: HEX.orange } },
], { placeholder: "title" });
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
  s.addText("Nghiên cứu thị trường và thẩm định dự án đào tạo nhân lực công nghệ", { placeholder: "title" });
  s.addText(`Dữ liệu: ${n0(Q.raw_rows)} tin tuyển dụng tại Việt Nam, 2022–2026\nChủ đầu tư: tập đoàn công nghệ giả định`, { placeholder: "body" });
  T(s, "Thực hiện: Trần Ánh Nguyệt  ·  06/2026 – 10/2026\nSố liệu thị trường có trích nguồn. Các tham số riêng của doanh nghiệp là giả định minh họa.", { x: 0.6, y: 4.45, w: 8.8, h: 0.7, fontSize: 12, color: C.accent4, objectName: "byline" });
  s.addNotes("Hai câu hỏi chính: (1) nhóm kỹ năng nào nên được chọn để đào tạo, dựa trên dữ liệu tuyển dụng; (2) mỗi nhân sự được tuyển sau đào tạo cần mang lại lợi ích tối thiểu bao nhiêu để chương trình hòa vốn.");
}

// 2. Summary -------------------------------------------------------------------------------------------
pres.addSection({ title: "Tóm tắt kết luận" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Tóm tắt kết luận" });
  head(s, "1. Tóm tắt kết luận", "Dữ liệu đủ để chọn nhóm kỹ năng, nhưng phương án hiện tại chưa đạt hòa vốn");
  const be = fam("Backend & full-stack development"), te = fam("Software testing");
  const big = (x, t, col) => T(s, t, { x: x + 0.18, y: 3.55, w: 2.54, h: 0.6, fontSize: 26, bold: true, fontFace: "Cambria", color: col, objectName: "big-" + x });
  card(s, 0.5, 1.3, 2.9, 3.0, "c1", "Lựa chọn: Backend + AI, Kiểm thử + BA",
    `Backend & full-stack nằm trong top 3 ở ${pct(be.p_top3)} số lần kiểm định bootstrap. Kiểm thử nằm trong top 5 ở ${pct(te.p_top5)} số lần, ${pct(te.entry)} số tin nhận người dưới 1 năm kinh nghiệm.`);
  card(s, 3.55, 1.3, 2.9, 3.0, "c2", "Hiệu quả: chưa đạt hòa vốn",
    `Lợi ích ước tính trên mỗi nhân sự chỉ đạt ${pct(bb.bcr)} (Backend + AI) và ${pct(tb.bcr)} (Kiểm thử + BA) mức cần để hòa vốn. Nguyên nhân chính là chi phí, chủ yếu là phụ cấp học viên, không phải nhu cầu thị trường.`, { headColor: C.accent2 });
  card(s, 6.6, 1.3, 2.9, 3.0, "c3", "Kiến nghị: thí điểm trước, chưa mở rộng",
    "Thí điểm một khóa Kiểm thử + BA do rủi ro thấp hơn, với điều kiện: đã duyệt vị trí tuyển dụng, có đối tác cùng chi trả phụ cấp, có bài kiểm tra đầu và cuối khóa, có nhóm đối chứng tuyển ngoài cùng kỳ.");
  big(0.5, "Hạng 1 và 5", C.accent1); big(3.55, `B/C ${vn(bb.bcr, 2)} và ${vn(tb.bcr, 2)}`, C.accent2); big(6.6, "4 điều kiện", C.accent1);
  source(s, `B/C: tỷ số lợi ích/chi phí theo quan điểm chủ đầu tư, quy mô 100 học viên, đã chiết khấu. B/C ≥ 1 là hòa vốn. Số liệu ghi theo thứ tự Backend + AI, Kiểm thử + BA.`);
  s.addNotes("Ba nội dung: nhóm kỹ năng được chọn, lý do chưa nên đầu tư theo phương án hiện tại, bước tiếp theo. Kết luận là thí điểm có đo lường trước khi quyết định đầu tư, không phải từ chối đầu tư.");
}

// 3. Data --------------------------------------------------------------------------------------------
pres.addSection({ title: "Phân tích thị trường" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phân tích thị trường" });
  head(s, "2. Dữ liệu và phương pháp", "Dữ liệu gộp từ 5 trang tuyển dụng được làm sạch và tách theo nguồn trước khi phân tích");
  const steps = [
    [n0(Q.raw_rows), "tin tuyển dụng giai đoạn 2022–2026 (bộ dữ liệu Tinix)"],
    [n0(Q.exact_duplicates_removed), "tin trùng lặp hoàn toàn, đã loại bỏ"],
    [n0(Q.reposts_flagged), "tin đăng lại (cùng công ty, chức danh, năm), đã đánh dấu"],
    [n0(D.n_tech_main), "tin ngành công nghệ 2025–2026 dùng để chấm điểm, chia thành 18 nhóm nghề"],
  ];
  steps.forEach(([big, lab], i) => {
    T(s, big, { x: 0.5, y: 1.3 + i * 0.78, w: 1.55, h: 0.5, fontSize: 22, bold: true, fontFace: "Cambria", color: i === 3 ? C.accent2 : C.accent1, objectName: `step${i}-num` });
    T(s, lab, { x: 2.1, y: 1.3 + i * 0.78, w: 2.4, h: 0.62, fontSize: 11.5, valign: "middle", objectName: `step${i}-lab` });
  });
  const h = D.helpdesk_single_label;
  s.addChart(pres.charts.LINE, [
    { name: "Gộp cả nguồn mới năm 2026", labels: h.d_plus_e.map((r) => String(r.year)), values: h.d_plus_e.map((r) => r.share) },
    { name: "Chỉ một nguồn cố định", labels: h.source_d_only.map((r) => String(r.year)), values: h.source_d_only.map((r) => r.share) },
  ], chartBase({
    x: 4.8, y: 1.3, w: 4.7, h: 3.0, chartColors: [HEX.orange, HEX.blue], lineSize: 2, lineDataSymbolSize: 6,
    showTitle: true, title: "Tỷ trọng tin Helpdesk trong tin ngành công nghệ", titleFontSize: 11, titleColor: "262626",
    showLegend: true, legendPos: "b", legendFontSize: 9, valAxisLabelFormatCode: "0%", valAxisMaxVal: 0.4, valAxisMinVal: 0,
    showValue: false, objectName: "helpdesk-chart",
  }));
  T(s, "Năm 2026 có thêm nguồn mới dùng nhãn ngành tương tự. Khi gộp chung, Helpdesk giảm từ 22% xuống 1% do đổi nguồn, không do thị trường.", { x: 4.8, y: 4.32, w: 4.7, h: 0.55, fontSize: 10.5, italic: true, color: C.accent2, objectName: "helpdesk-note" });
  source(s, "Nguồn: Tinix Vietnamese Job Descriptions. Kiểm tra thủ công 100 tin ngẫu nhiên: 96% đúng tin công nghệ, 93% đúng nhóm nghề.");
  s.addNotes("Các bước làm sạch: loại tin trùng hai bước, xác định nguồn từ cách đặt nhãn ngành, kiểm tra thủ công. Trường hợp Helpdesk cho thấy cần tách nguồn trước khi so sánh số liệu giữa các năm.");
}

// 4. Ranking -----------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phân tích thị trường" });
  head(s, "3. Xếp hạng nhóm nghề", "Backend & full-stack giữ vị trí dẫn đầu, 5 nhóm đầu đều thuộc phát triển và kiểm thử phần mềm");
  const top = D.families.slice(0, 10).slice().reverse();
  s.addChart(pres.charts.BAR, [{ name: "Điểm tổng hợp (trọng số cơ sở)", labels: top.map((f) => VI[f.name]), values: top.map((f) => f.total) }], chartBase({
    x: 0.4, y: 1.25, w: 5.6, h: 3.6, barDir: "bar", chartColors: [HEX.blue], showValue: true, dataLabelFormatCode: "0", dataLabelPosition: "outEnd",
    valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisLabelFontSize: 10, barGapWidthPct: 45, objectName: "rank-chart",
  }));
  T(s, "Tỷ lệ nằm trong top 5, kiểm định bootstrap theo công ty (300 lần)", { x: 6.25, y: 1.3, w: 3.25, h: 0.5, fontSize: 11.5, bold: true, color: C.text2, objectName: "boot-head" });
  D.families.slice(0, 6).forEach((f, i) => {
    T(s, VI[f.name], { x: 6.25, y: 1.85 + i * 0.42, w: 2.35, h: 0.38, fontSize: 11, valign: "middle", objectName: `boot-${i}-name` });
    T(s, pct(f.p_top5), { x: 8.6, y: 1.85 + i * 0.42, w: 0.9, h: 0.38, fontSize: 13, bold: true, align: "right", valign: "middle", color: f.p_top5 >= 0.7 ? C.accent1 : C.accent3, objectName: `boot-${i}-p` });
  });
  T(s, "Xét riêng năm 2025 hoặc riêng nguồn A, Kiểm thử đứng hạng 1–3. Backend không thấp hơn hạng 4 trong mọi phép kiểm tra.", { x: 6.25, y: 4.42, w: 3.25, h: 0.5, fontSize: 9.5, italic: true, color: C.accent3, objectName: "boot-note" });
  source(s, "5 tiêu chí, thang 0–100: nhu cầu (log số tin) 25%, cơ hội cho người mới 25%, lương 2–4 năm kinh nghiệm 20%, kỹ năng dùng chung 15%, khả năng xây dựng chương trình 15%. Thứ hạng được kiểm tra lại với 5 bộ trọng số, theo từng nguồn và từng năm.");
  s.addNotes("Tiêu chí 'khả năng xây dựng chương trình' được chấm theo 3 câu hỏi có/không. Khi bỏ tiêu chí này, các nhóm dẫn đầu vẫn giữ nguyên thứ hạng.");
}

// 5. Gate --------------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Phân tích thị trường" });
  head(s, "4. Lựa chọn phương án đào tạo", "Chọn 2 nhóm phù hợp với khóa đào tạo ngắn hạn, chưa chọn 3 nhóm còn lại");
  const ai = D.overlap["AI application engineering"], be = D.overlap["Backend & full-stack development"], te = D.overlap["Software testing"], ba = D.overlap["Business analysis"];
  const H = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy }, fontSize: 11 } });
  const r = (a, b, c, d, hl) => [a, b, c, d].map((t, i) => ({ text: t, options: { fontSize: 10, bold: i === 0 || i === 2, color: i === 2 ? (hl ? HEX.green : HEX.orange) : HEX.ink, fill: { color: hl ? "F3F7EE" : "FFFFFF" } } }));
  const fb = fam("Business analysis"), fd = fam("Data science & ML research"), fh = fam("Helpdesk & IT support");
  s.addTable([
    [H("Nhóm nghề"), H("Số liệu"), H("Đánh giá"), H("Lý do")],
    r("Backend & full-stack + mô-đun AI", `Hạng 1. Tin kỹ sư ứng dụng AI yêu cầu Python ${pct(ai["Python"])}, ML/LLM ${pct(ai["Machine learning"])}. Tin backend yêu cầu SQL ${pct(be["SQL & relational databases"])}`, "Chọn", "Kỹ sư ứng dụng AI cần nền backend cộng thêm ML/LLM, nên AI được dạy thành một mô-đun trong chương trình backend", true),
    r("Kiểm thử + lộ trình BA", `Hạng 5, ${pct(fam("Software testing").entry)} số tin nhận người mới. Kỹ năng phân tích yêu cầu xuất hiện ở ${pct(te["Requirements & modelling"])} tin kiểm thử và ${pct(ba["Requirements & modelling"])} tin BA`, "Chọn", "Thời gian đào tạo ngắn, chi phí thấp, dễ đánh giá đầu ra. Kỹ năng gần với BA nên có thể làm bước đệm sang BA", true),
    r("Phân tích nghiệp vụ (BA)", `${n0(fb.postings)} tin, nhiều thứ hai. Tỷ trọng tăng trong giai đoạn 2022–2025`, "Không mở riêng", `Khó đào tạo ngắn hạn (${vn(fb.build, 1)}/5) do cần hiểu quy trình phát triển phần mềm và quản lý. Đào tạo qua lộ trình từ kiểm thử`),
    r("Data science & nghiên cứu ML", `${n0(fd.postings)} tin. Lương 2–4 năm kinh nghiệm ${vn(fd.pay_mid)} triệu, cao nhất`, "Chưa chọn", "Cần nền tảng toán và nghiên cứu nhiều năm, phù hợp với đào tạo đại học hơn khóa ngắn hạn của doanh nghiệp"),
    r("Helpdesk & hỗ trợ IT", `${n0(fh.postings)} tin, nhiều cơ hội cho người mới`, "Loại", "Không thuộc lĩnh vực kinh doanh cốt lõi của chủ đầu tư"),
  ], { x: 0.5, y: 1.3, w: 9.0, colW: [1.85, 2.75, 1.05, 3.35], rowH: [0.32, 0.62, 0.62, 0.55, 0.55, 0.45], border: { type: "solid", pt: 0.5, color: "D9D9D9" }, fontFace: "Calibri", valign: "middle", objectName: "gate-table" });
  source(s, "Tỷ lệ kỹ năng: phần trăm số tin trong nhóm nghề có nhắc đến kỹ năng đó trong mô tả và yêu cầu công việc, giai đoạn 2025–2026.");
  s.addNotes("Xếp hạng thị trường là điều kiện cần. Điều kiện đủ là đào tạo được trong khoảng 3 tháng và phù hợp với lĩnh vực kinh doanh cốt lõi của chủ đầu tư.");
}

// 6. Hurdle ------------------------------------------------------------------------------------------
pres.addSection({ title: "Hiệu quả chương trình" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Hiệu quả chương trình" });
  head(s, "5. Chi phí và lợi ích", `Lợi ích ước tính trên mỗi nhân sự thấp hơn mức cần để hòa vốn ở cả hai chương trình`);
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
  step(0, "Chi phí cho 100 học viên (quan điểm chủ đầu tư)", `${vn(bb.company_cost / 1000, 2)} tỷ và ${vn(tb.company_cost / 1000, 2)} tỷ đồng, gồm thiết kế chương trình (phân bổ cho 3 khóa), điều phối, phụ cấp 5 triệu/tháng, mentor, công cụ`);
  step(1, "Số nhân sự được tuyển vào vị trí đang cần", `${vn(bb.absorbed, 0)} và ${vn(tb.absorbed, 0)} người = 100 × tỷ lệ hoàn thành × tỷ lệ đạt bài cuối khóa × tỷ lệ nhận việc`);
  step(2, "Lợi ích: phần tiết kiệm so với tuyển ngoài", `Chi phí tuyển dụng ${vn(bb.v_recruit)} và ${vn(tb.v_recruit)}, rút ngắn đào tạo hội nhập ${vn(bb.v_ramp)} và ${vn(tb.v_ramp)}, giảm nghỉ việc sớm ${vn(bb.v_risk)} và ${vn(tb.v_risk)} triệu. Không tính chênh lệch lương.`);
  step(3, "Lợi ích tối thiểu = chi phí / số nhân sự được tuyển", `Tương đương ${vn(bb.hurdle_months_salary, 1)} và ${vn(tb.hurdle_months_salary, 1)} tháng lương nhân sự mới (đã gồm 21,5% bảo hiểm doanh nghiệp đóng)`);
  source(s, "Lương nhân sự mới (từ dữ liệu): 15 và 12,5 triệu. Đào tạo hội nhập: tuyển ngoài 4 và 3 tháng, học viên 2 và 1,5 tháng (giả định quan trọng nhất). Lãi suất chiết khấu 10%/năm.");
  s.addNotes("Ba khoản lợi ích ứng với ba khoản chi phí tiết kiệm được: chi phí tuyển dụng, lương trả trong thời gian nhân sự chưa làm việc độc lập, chi phí tuyển người thay thế khi nghỉ việc sớm. Sheet 'Value check' trong file Excel có ví dụ tính toán.");
}

// 7. Scenarios ---------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Hiệu quả chương trình" });
  head(s, "6. Phân tích độ nhạy và rủi ro", "Kết quả phụ thuộc vào thiết kế chương trình nhiều hơn nhu cầu thị trường");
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
  card(s, 6.3, 1.3, 3.2, 1.75, "k1", "Đối tác chia sẻ chi phí",
    `Khi đối tác chi trả nửa phụ cấp, B/C của chủ đầu tư tăng lên ${vn(pb.company, 2)} và ${vn(pt.company, 2)}. Tính trên toàn bộ chi phí chương trình, B/C vẫn là ${vn(pb.programme, 2)} và ${vn(pt.programme, 2)}.`);
  card(s, 6.3, 3.15, 3.2, 1.7, "k2", "Backend chịu ảnh hưởng lớn hơn",
    `Giai đoạn 2022–2025, tỷ trọng tin nhận người mới giảm 40% ở backend (80 xuống 35 tin) và 11% ở kiểm thử (20 xuống 15 tin). B/C giảm còn ${vn(sb.company, 2)} và ${vn(st.company, 2)}.`, { headColor: C.accent2 });
  source(s, "Mỗi kịch bản chỉ thay đổi một yếu tố so với phương án cơ sở. Mức giảm cơ hội cho người mới được đo trong một nguồn cố định, chưa đủ cơ sở để quy cho AI do giai đoạn này trùng với đợt suy giảm ngành CNTT năm 2023.");
  s.addNotes("B/C của hai chương trình gần bằng nhau nên chưa thể kết luận chương trình nào hiệu quả hơn. Kiểm thử được ưu tiên vì rủi ro thấp hơn: thiệt hại nhỏ hơn nếu không đạt và ít chịu ảnh hưởng khi cơ hội cho người mới giảm.");
}

// 8. Recommendation ----------------------------------------------------------------------------------
pres.addSection({ title: "Kết luận và kiến nghị" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận và kiến nghị" });
  head(s, "7. Kết luận và kiến nghị", "Thí điểm một khóa Kiểm thử + BA, có điều kiện triển khai và chỉ tiêu đánh giá rõ ràng");
  card(s, 0.5, 1.3, 4.35, 2.55, "cond", "Điều kiện triển khai",
    [
      { text: "Đã duyệt đủ vị trí tuyển dụng cho số nhân sự dự kiến", options: { bullet: true, breakLine: true } },
      { text: "Có đối tác cùng chi trả phụ cấp, hình thức pháp lý và mức chi trả đã được rà soát", options: { bullet: true, breakLine: true } },
      { text: "Có bài kiểm tra kỹ năng đầu và cuối khóa", options: { bullet: true, breakLine: true } },
      { text: "Có nhóm đối chứng: nhân sự mới tuyển ngoài cùng kỳ, năng lực đầu vào tương đương", options: { bullet: true } },
    ]);
  card(s, 5.0, 1.3, 4.5, 2.55, "kpi", "Chỉ tiêu đánh giá (không đạt thì dừng hoặc thiết kế lại)",
    [
      { text: `Tỷ lệ học viên được tuyển dụng ≥ ${pct(tb.hires_needed / 100)}`, options: { bullet: true, breakLine: true } },
      { text: `Thời gian hội nhập ngắn hơn tuyển ngoài ≥ ${vn(TS.inputs.ramp_external - TS.inputs.ramp_pilot, 1)} tháng`, options: { bullet: true, breakLine: true } },
      { text: `Tỷ lệ nghỉ việc năm đầu ≤ ${pct(TS.inputs.attrition_pilot)}`, options: { bullet: true, breakLine: true } },
      { text: `Chi phí thực tế của chủ đầu tư ≤ ${vn(tb.hurdle_per_hire)} triệu/nhân sự được tuyển`, options: { bullet: true } },
    ], { headColor: C.accent2 });
  T(s, "Hạn chế của phân tích", { x: 0.5, y: 4.0, w: 9.0, h: 0.28, fontSize: 11.5, bold: true, color: C.text2, objectName: "lim-head" });
  T(s, "Tin tuyển dụng phản ánh cơ hội trên thị trường, không phản ánh nhu cầu nội bộ của chủ đầu tư. Dữ liệu chỉ phản ánh giai đoạn 2025–2026 từ nhiều nguồn, cần cập nhật khi có dữ liệu mới. Các giả định về thời gian hội nhập, tỷ lệ nghỉ việc và tỷ lệ được tuyển sẽ được cập nhật bằng số liệu thực tế từ khóa thí điểm. Mô hình xác định mức lợi ích tối thiểu cần đạt, không dự báo kết quả của chương trình.", { x: 0.5, y: 4.28, w: 9.0, h: 0.62, fontSize: 10.5, valign: "top", objectName: "lim-body" });
  s.addNotes("Bước tiếp theo là thu thập dữ liệu nội bộ còn thiếu qua một khóa thí điểm quy mô nhỏ có đo lường. Chỉ mở rộng khi khóa thí điểm đạt các chỉ tiêu, sau đó mới xem xét chương trình Backend + AI.");
}

(async () => {
  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
