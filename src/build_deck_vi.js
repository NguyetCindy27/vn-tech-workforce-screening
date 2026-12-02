const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const ROOT = path.resolve(__dirname, "..");
const D = JSON.parse(fs.readFileSync(path.join(ROOT, "results", "deck_data.json"), "utf8"));
const OUT = path.join(ROOT, "deck", "Tech_Investment_Screening_Deck_VI.pptx");
const M = D.metrics;

const THEME = {
  name: "Investment Screening",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "262626", lt1: "FFFFFF", dk2: "1F3864", lt2: "EEF2F8",
    accent1: "2F5597", accent2: "C55A11", accent3: "7F7F7F", accent4: "8FAADC",
    accent5: "D9E1F2", accent6: "548235", hlink: "2F5597", folHlink: "1F3864",
  },
};
const HEX = { navy: "1F3864", blue: "2F5597", orange: "C55A11", grey: "7F7F7F", tint: "EEF2F8", line: "D9D9D9", ink: "262626", green: "548235" };

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "Tran Anh Nguyet";
pres.title = "Sàng lọc đầu tư EdTech và nhân lực công nghệ";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

pres.defineSlideMaster({
  title: "COVER",
  background: { color: HEX.navy },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.35, w: 8.8, h: 1.5, fontFace: "Cambria", fontSize: 34, bold: true, color: C.background1, valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.0, w: 8.8, h: 1.3, fontFace: "Calibri", fontSize: 16, color: C.accent5, valign: "top" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: "FFFFFF" },
  margin: [0.5, 0.5, 0.45, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.28, w: 9.0, h: 0.85, fontFace: "Cambria", fontSize: 24, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { text: { text: "Sàng lọc đầu tư EdTech và nhân lực công nghệ  ·  bài phân tích minh họa của sinh viên", options: { x: 0.5, y: 5.25, w: 7.5, h: 0.25, fontFace: "Calibri", fontSize: 9, color: C.accent3, margin: 0 } } },
  ],
  slideNumber: { x: 9.0, y: 5.25, w: 0.5, h: 0.25, fontFace: "Calibri", fontSize: 9, color: C.accent3, align: "right" },
});

const T = (slide, text, opts) => slide.addText(text, { isTextBox: true, fontFace: "Calibri", color: C.text1, margin: 0, ...opts });
const source = (slide, text) => T(slide, text, { x: 0.5, y: 4.88, w: 9.0, h: 0.32, fontSize: 9, color: C.accent3, valign: "bottom", objectName: "source" });
const vn = (x) => String(x).replace(".", ",");
const fmtM = (v) => (v < 0 ? "(" : "") + vn(Math.abs(v / 1000).toFixed(1)) + (v < 0 ? ")" : "") + " tỷ";
const pct = (v) => Math.round(v * 100) + "%";
const payback = (v) => (typeof v === "string" ? v.replace("yrs", "năm") : v === 0 ? "< 1 năm" : vn(v.toFixed(1)) + " năm");
const S = (model, scen) => D.summary.find((r) => r.model.startsWith(model) && r.scenario === scen);
const MODEL = { A: "B2B Corporate Upskilling", B: "B2C Career Bootcamp", C: "B2B2C Assessment & Micro-learning SaaS" };
const SHORT = { A: "A · Đào tạo doanh nghiệp", B: "B · Bootcamp B2C", C: "C · SaaS đánh giá" };
const SCEN_VI = { Conservative: "Thận trọng", Base: "Cơ sở", Optimistic: "Lạc quan" };

function card(slide, x, y, w, h, name, head, body, opts = {}) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: opts.fill || HEX.tint }, line: { color: opts.fill || HEX.tint }, objectName: name + "-bg" });
  T(slide, head, { x: x + 0.2, y: y + 0.15, w: w - 0.4, h: 0.4, fontSize: 15, bold: true, color: opts.headColor || C.text2, fontFace: "Cambria", objectName: name + "-head" });
  T(slide, body, { x: x + 0.2, y: y + 0.6, w: w - 0.4, h: h - 0.75, fontSize: 14, valign: "top", color: opts.bodyColor || C.text1, objectName: name + "-body", paraSpaceAfter: 4 });
}

function stat(slide, x, y, w, name, big, label, color) {
  T(slide, big, { x, y, w, h: 0.62, fontSize: 30, bold: true, fontFace: "Cambria", color: color || C.accent1, objectName: name + "-num" });
  T(slide, label, { x, y: y + 0.64, w, h: 0.62, fontSize: 12, color: C.text1, valign: "top", objectName: name + "-label" });
}

const s1 = (() => {
  pres.addSection({ title: "Introduction" });
  const s = pres.addSlide({ masterName: "COVER", sectionTitle: "Introduction" });
  s.addText("Sàng lọc đầu tư EdTech và nhân lực công nghệ", { placeholder: "title" });
  s.addText("Mô hình đào tạo nhân lực CNTT nào đáng nhận khoản đầu tư 5 tỷ đồng trong 3 năm? Việt Nam, 2025-2030", { placeholder: "body" });
  T(s, "Trần Ánh Nguyệt  ·  Khoa học Máy tính, Trường Đại học CMC  ·  Tháng 12/2026\nBài sàng lọc của sinh viên: số liệu thị trường có nguồn; giả định mô hình kinh doanh mang tính minh họa", { x: 0.6, y: 4.45, w: 8.8, h: 0.7, fontSize: 12, color: C.accent4, objectName: "byline" });
  s.addNotes("Mục đích: thực hành một bài sàng lọc đầu tư như thực tập sinh chuẩn bị cho quản lý. Đề xuất trước, bằng chứng sau.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Introduction" });
  s.addText("Đề xuất: bắt đầu với đào tạo doanh nghiệp, để nền tảng SaaS cho giai đoạn hai", { placeholder: "title" });
  const a = S("B2B Corporate", "Base"), c = S("B2B2C", "Base");
  const sc = D.score["Weighted score (out of 5)"];
  card(s, 0.5, 1.35, 2.85, 2.05, "demand", "Cầu đến từ doanh nghiệp",
    `Lương ngành công nghệ tăng gấp đôi từ ${M.tech_salary_entry} lên ${M.tech_salary_mid} triệu/tháng sau 2-4 năm, trong khi chỉ ${pct(M.tech_entry_level_share)} tin tuyển dụng công nghệ nhận người mới.`);
  card(s, 3.575, 1.35, 2.85, 2.05, "cash", "Mô hình A tạo ra tiền mặt",
    `Kịch bản cơ sở: hoàn vốn sau ${payback(a.payback)}, ROI tiền mặt ${pct(a.roi_cash)}. Mô hình C cần ${fmtM(c.peak_need)} vốn và chưa hoàn vốn sau 3 năm.`);
  card(s, 6.65, 1.35, 2.85, 2.05, "score", "Điểm số sát nhau",
    `Điểm có trọng số: C ${vn(sc[3].toFixed(1))}, A ${vn(sc[1].toFixed(1))}, B ${vn(sc[2].toFixed(1))} trên 5. C mạnh về biên lợi nhuận và khả năng mở rộng nhưng phụ thuộc vào giá trị thoái vốn.`);
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 3.65, w: 9.0, h: 1.15, rectRadius: 0.08, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: "decision-bg" });
  T(s, [
    { text: "Đề xuất quyết định", options: { bold: true, fontFace: "Cambria", fontSize: 15, color: C.background1, breakLine: true } },
    { text: "Giải ngân 1,5 tỷ đồng để thí điểm mô hình A trong 6 tháng với khách hàng doanh nghiệp. Nếu đạt KPI, xây dựng công cụ đánh giá kỹ năng của mô hình C trên tập học viên của A. Không đầu tư mô hình B.", options: { fontSize: 14, color: C.background1 } },
  ], { x: 0.75, y: 3.75, w: 8.5, h: 0.95, valign: "top", objectName: "decision" });
  s.addNotes("Ba phát hiện ủng hộ quyết định. Điểm số và kết quả dòng tiền lấy từ sheet Scorecard và Scenario_Summary của mô hình Excel.");
})();

(() => {
  pres.addSection({ title: "Evidence" });
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Evidence" });
  s.addText("Thiếu hụt nhân lực CNTT là có thật, nhưng quy mô thị trường EdTech còn nhiều bất định", { placeholder: "title" });
  stat(s, 0.5, 1.4, 2.1, "workforce", "1,2 triệu", "nhân lực CNTT hiện nay; mục tiêu 3 triệu vào 2030");
  stat(s, 2.75, 1.4, 2.1, "gap", "200 nghìn", "thiếu hụt năm 2025: cần 700 nghìn, đào tạo được 500 nghìn", C.accent2);
  stat(s, 5.0, 1.4, 2.1, "edtech", "1,1 tỷ USD", "EdTech Việt Nam 2025; tăng ~12,3%/năm đến 2034 (IMARC)");
  stat(s, 7.25, 1.4, 2.25, "corp", "0,75 tỷ USD", "đào tạo doanh nghiệp 2025; tăng ~8,5%/năm đến 2031 (Ken Research)");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 3.0, w: 9.0, h: 1.65, rectRadius: 0.08, fill: { color: HEX.tint }, line: { color: HEX.tint }, objectName: "caveat-bg" });
  T(s, [
    { text: "Ý nghĩa với việc sàng lọc", options: { bold: true, color: C.text2, breakLine: true, fontFace: "Cambria", fontSize: 15 } },
    { text: "GlobalData ước tính cùng thị trường EdTech ở mức 3,7 tỷ USD, gấp hơn 3 lần IMARC, do định nghĩa khác nhau. Chỉ quy mô thị trường thì chưa đủ để xếp hạng các mô hình, nên slide tiếp theo kiểm chứng nhu cầu bằng dữ liệu tin tuyển dụng.", options: { fontSize: 14 } },
  ], { x: 0.75, y: 3.15, w: 8.5, h: 1.4, valign: "top", objectName: "caveat" });
  source(s, "Nguồn: VnEconomy (7/5/2025, dẫn Bộ KH&CN); IMARC Group – Vietnam EdTech Market; Ken Research – Vietnam Corporate Training Market; GlobalData – Vietnam EdTech Market.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Evidence" });
  s.addText("Tin tuyển dụng: cửa vào ngành công nghệ hẹp, nhưng kinh nghiệm giúp lương tăng gấp đôi", { placeholder: "title" });
  const bands = ["0-1 yr", "2-4 yrs", "5+ yrs"];
  const bandVi = ["0-1 năm", "2-4 năm", "5+ năm"];
  const get = (seg) => bands.map((b) => D.salary.find((r) => r.segment === seg && r.experience_band === b).median_salary_m_vnd);
  s.addChart(pres.charts.BAR, [
    { name: "Vị trí công nghệ", labels: bandVi, values: get("All tech roles") },
    { name: "Toàn thị trường", labels: bandVi, values: get("All postings (market)") },
  ], {
    x: 0.4, y: 1.25, w: 5.4, h: 3.55, barDir: "col", barGapWidthPct: 60, objectName: "salary-chart",
    chartColors: [HEX.blue, HEX.orange], showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 11, dataLabelColor: HEX.ink, dataLabelFontFace: "+mn-lt",
    showLegend: true, legendPos: "t", legendFontSize: 11, legendFontFace: "+mn-lt",
    showTitle: true, title: "Lương trung vị theo kinh nghiệm (triệu đồng/tháng)", titleFontSize: 12, titleColor: HEX.navy, titleFontFace: "+mn-lt",
    catAxisLabelColor: HEX.grey, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true,
    valGridLine: { style: "none" }, catGridLine: { style: "none" },
  });
  stat(s, 6.15, 1.3, 3.35, "share", pct(M.tech_share_of_all), `trong ${M.clean_postings.toLocaleString("vi-VN")} tin là vị trí công nghệ (${M.tech_postings.toLocaleString("vi-VN")} tin)`);
  stat(s, 6.15, 2.5, 3.35, "entry", pct(M.tech_entry_level_share), `tin công nghệ nhận người 0-1 năm kinh nghiệm, so với ${pct(M.market_entry_level_share)} toàn thị trường`, C.accent2);
  stat(s, 6.15, 3.7, 3.35, "skills", `${pct(M.sql_share)} / ${pct(M.cloud_share)}`, "tin công nghệ yêu cầu SQL / điện toán đám mây", C.accent1);
  source(s, `Nguồn: bộ dữ liệu VietJobs (Pham Dinh và cộng sự, LREC 2026), 7-10/2025. ${M.raw_postings.toLocaleString("vi-VN")} tin, đã loại ${M.duplicates_removed.toLocaleString("vi-VN")} tin đăng lại; ${pct(M.negotiable_salary_share)} ghi lương thỏa thuận. Vị trí công nghệ được phân loại theo tên vị trí bằng quy tắc SQL.`);
  s.addNotes("Phân tích trong sql/01-06 và src/run_analysis.py. Lương trung vị không tính tin lương thỏa thuận; khoảng một nửa tin công nghệ không ghi lương, đây là một hạn chế.");
})();

(() => {
  pres.addSection({ title: "Models" });
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Models" });
  s.addText("Ba mô hình khác nhau ở ai trả tiền và điều gì tạo ra rủi ro", { placeholder: "title" });
  const rows = [
    ["", "A · Đào tạo nâng cao cho doanh nghiệp (B2B)", "B · Bootcamp chuyển nghề (B2C)", "C · SaaS đánh giá năng lực và học ngắn (B2B2C)"],
    ["Ai trả tiền", "Doanh nghiệp, theo học viên mỗi khóa", "Học viên, học phí 30-40 triệu", "Trường đại học và doanh nghiệp, theo tài khoản mỗi năm"],
    ["Dữ liệu cho thấy", "Lương tăng gấp đôi theo kinh nghiệm: doanh nghiệp có lợi khi nâng cấp nhân sự trẻ", `Chỉ ${pct(M.tech_entry_level_share)} vị trí công nghệ nhận người mới: cam kết việc làm tốn kém`, "SQL, Python và cloud dẫn đầu nhu cầu: kỹ năng đo lường được"],
    ["Động lực chính", "Tỷ lệ gia hạn và số học viên mỗi khách hàng", "Số học viên và tỷ lệ có việc làm", "Số tổ chức ký hợp đồng và tỷ lệ giữ chân"],
    ["Rủi ro chính", "Chu kỳ bán hàng dài; chi phí giảng viên", "CAC phụ thuộc quảng cáo; hoàn học phí", "Chi phí xây dựng ban đầu; nền tảng quốc tế"],
  ];
  const cell = (t, i, j) => ({ text: t, options: {
    bold: i === 0 || j === 0, color: i === 0 ? HEX.navy : HEX.ink, fill: { color: i === 0 ? "D9E1F2" : j === 0 ? HEX.tint : "FFFFFF" },
    fontSize: i === 0 ? 13 : 12, fontFace: i === 0 ? "Cambria" : "Calibri", valign: "middle" } });
  s.addTable(rows.map((r, i) => r.map((t, j) => cell(t, i, j))), {
    x: 0.5, y: 1.3, w: 9.0, colW: [1.5, 2.5, 2.5, 2.5], rowH: [0.5, 0.6, 0.85, 0.6, 0.6], border: { type: "solid", pt: 0.75, color: HEX.line }, margin: 0.06, objectName: "model-table",
  });
  source(s, "Giá, tỷ lệ giữ chân và tỷ lệ có việc làm là giả định của người lập; xem sheet Assumptions trong EdTech_Investment_Model.xlsx.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Models" });
  s.addText("Kịch bản cơ sở: A có dòng tiền lũy kế dương ở năm 3, C vẫn đang đốt tiền", { placeholder: "title" });
  const labels = ["Năm 1", "Năm 2", "Năm 3"];
  s.addChart(pres.charts.LINE, ["A", "B", "C"].map((m) => ({ name: SHORT[m], labels, values: D.cum[m].Base.map((v) => Math.round(v)) })), {
    x: 0.4, y: 1.25, w: 5.3, h: 3.55, objectName: "cum-chart", chartColors: [HEX.blue, HEX.grey, HEX.orange], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showLegend: true, legendPos: "t", legendFontSize: 11, legendFontFace: "+mn-lt",
    showTitle: true, title: "Dòng tiền thuần lũy kế, kịch bản cơ sở (triệu đồng)", titleFontSize: 12, titleColor: HEX.navy, titleFontFace: "+mn-lt",
    catAxisLabelColor: HEX.grey, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisLabelColor: HEX.grey, valAxisLabelFontSize: 10, valAxisLabelFontFace: "+mn-lt",
    valAxisLabelFormatCode: "#,##0", valGridLine: { color: "E6E6E6", size: 0.5 }, catGridLine: { style: "none" },
  });
  const head = ["Cơ sở", "A", "B", "C"];
  const r = ["A", "B", "C"].map((m) => S(MODEL[m].split(" ")[0] === "B2B2C" ? "B2B2C" : MODEL[m], "Base"));
  const rows = [
    head,
    ["Doanh thu N3", ...r.map((x) => fmtM(x.rev_y3))],
    ["Biên gộp N3", ...r.map((x) => pct(x.gm_y3))],
    ["Vốn cần tối đa", ...r.map((x) => fmtM(x.peak_need))],
    ["Hoàn vốn", ...r.map((x) => payback(x.payback))],
    ["ROI tiền mặt", ...r.map((x) => pct(x.roi_cash))],
  ];
  s.addTable(rows.map((row, i) => row.map((t, j) => ({ text: t, options: {
    bold: i === 0 || j === 0, fontSize: 12, color: i === 0 ? HEX.navy : HEX.ink, align: j === 0 ? "left" : "right",
    fill: { color: i === 0 ? "D9E1F2" : "FFFFFF" }, fontFace: "Calibri" } }))), {
    x: 5.95, y: 1.35, w: 3.55, colW: [1.3, 0.75, 0.75, 0.75], rowH: 0.42, border: { type: "solid", pt: 0.75, color: HEX.line }, margin: 0.05, objectName: "base-table",
  });
  T(s, "ROI tiền mặt = dòng tiền thuần lũy kế 3 năm / khoản đầu tư 5 tỷ, chưa tính giá trị thoái vốn.", { x: 5.95, y: 4.0, w: 3.55, h: 0.6, fontSize: 11, color: C.accent3, valign: "top", objectName: "roi-note" });
  source(s, "Nguồn: sheet Projections và Scenario_Summary, EdTech_Investment_Model.xlsx. Biểu đồ tính bằng triệu đồng; bảng tính bằng tỷ đồng, số âm trong ngoặc.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Models" });
  s.addText("Ở kịch bản thận trọng, không mô hình nào nằm gọn trong khoản đầu tư 5 tỷ", { placeholder: "title" });
  const scen = ["Conservative", "Base", "Optimistic"];
  const rows = [["ROI tiền mặt  ·  hoàn vốn", ...scen.map((x) => SCEN_VI[x])]];
  ["A", "B", "C"].forEach((m) => {
    rows.push([SHORT[m], ...scen.map((sc) => {
      const x = S(m === "C" ? "B2B2C" : MODEL[m], sc);
      return `${pct(x.roi_cash)}  ·  ${payback(x.payback)}` + (x.fits === "Yes" ? "" : "\ncần > 5 tỷ");
    })]);
  });
  s.addTable(rows.map((row, i) => row.map((t, j) => ({ text: t, options: {
    bold: i === 0 || j === 0, fontSize: 13, align: j === 0 ? "left" : "center", valign: "middle", fontFace: i === 0 ? "Cambria" : "Calibri",
    color: i > 0 && j === 1 ? HEX.orange : i === 0 ? HEX.navy : HEX.ink, fill: { color: i === 0 ? "D9E1F2" : j === 0 ? HEX.tint : "FFFFFF" } } }))), {
    x: 0.5, y: 1.3, w: 9.0, colW: [2.4, 2.2, 2.2, 2.2], rowH: [0.5, 0.7, 0.7, 0.7], border: { type: "solid", pt: 0.75, color: HEX.line }, margin: 0.06, objectName: "scenario-table",
  });
  T(s, [
    { text: "Yếu tố quyết định kết quả: ", options: { bold: true, color: C.text2 } },
    { text: "tỷ lệ gia hạn và chi phí giảng viên với A, tỷ lệ có việc làm và chi phí quảng cáo với B, số tổ chức ký hợp đồng với C. A cần ít vốn nhất ở kịch bản cơ sở, nên có thể thí điểm theo giai đoạn để kiểm chứng hai yếu tố chính trước khi giải ngân phần lớn vốn.", options: {} },
  ], { x: 0.5, y: 4.0, w: 9.0, h: 0.85, fontSize: 14, valign: "top", objectName: "scenario-note" });
  source(s, "Các biến của ba kịch bản Thận trọng / Cơ sở / Lạc quan nằm ở sheet Assumptions (ô tô vàng).");
})();

(() => {
  pres.addSection({ title: "Decision" });
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Decision" });
  s.addText("Bảng chấm điểm: C nhỉnh hơn A về chiến lược, A thắng về dòng tiền", { placeholder: "title" });
  const crit = ["Market size & growth", "Margin & recurring cash flow", "Leverage of a tech group's ecosystem", "Price competition & marketing risk", "Scalability"];
  const rows = [["Tiêu chí", "Trọng số", "A", "B", "C"]];
  const critVi = { "Market size & growth": "Quy mô và tăng trưởng thị trường", "Margin & recurring cash flow": "Biên lợi nhuận và dòng tiền lặp lại", "Leverage of a tech group's ecosystem": "Tận dụng hệ sinh thái tập đoàn công nghệ", "Price competition & marketing risk": "Rủi ro cạnh tranh giá và marketing", "Scalability": "Khả năng mở rộng quy mô" };
  crit.forEach((k) => rows.push([critVi[k], pct(D.score[k][0]), ...D.score[k].slice(1).map(String)]));
  const tot = D.score["Weighted score (out of 5)"];
  rows.push(["Điểm có trọng số (trên 5)", "100%", ...tot.slice(1).map((v) => vn(v.toFixed(2)))]);
  s.addTable(rows.map((row, i) => row.map((t, j) => ({ text: t, options: {
    bold: i === 0 || i === rows.length - 1 || j === 0, fontSize: 12, align: j === 0 ? "left" : "center", valign: "middle",
    color: i === 0 ? HEX.navy : HEX.ink, fill: { color: i === 0 ? "D9E1F2" : i === rows.length - 1 ? HEX.tint : "FFFFFF" } } }))), {
    x: 0.5, y: 1.3, w: 5.8, colW: [2.9, 0.8, 0.7, 0.7, 0.7], rowH: 0.42, border: { type: "solid", pt: 0.75, color: HEX.line }, margin: 0.05, objectName: "score-table",
  });
  card(s, 6.55, 1.3, 2.95, 2.95, "read", "Cách đọc",
    "Điểm 1-5 là đánh giá có giải thích trong file Excel; riêng tiêu chí biên lợi nhuận được tính từ mô hình. Chênh lệch 0,2 điểm giữa C và A nhỏ hơn sai số của đánh giá, nên kết quả dòng tiền là yếu tố quyết định.");
  source(s, "Trọng số theo đề bài: thị trường 25%, biên lợi nhuận và dòng tiền lặp lại 25%, hệ sinh thái 20%, rủi ro giá và marketing 15%, khả năng mở rộng 15%.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Decision" });
  s.addText("Rủi ro chính và cách giảm thiểu", { placeholder: "title" });
  const risks = [
    ["Chu kỳ bán hàng B2B dài", "Bắt đầu với các công ty trong chính tập đoàn của nhà đầu tư làm khách hàng nòng cốt; bán trước khóa học rồi mới tuyển giảng viên."],
    ["Chi phí và chất lượng giảng viên", "Kết hợp kỹ sư nội bộ với chuyên gia tự do; giới hạn chi phí giảng dạy ở 50% doanh thu như một KPI thí điểm."],
    ["AI liên tục thay đổi nhu cầu kỹ năng", "Cập nhật học phần mỗi quý bằng cách chạy lại quy trình SQL phân tích tin tuyển dụng trên dữ liệu mới."],
    ["Bằng chứng còn mỏng", "Dữ liệu 4 tháng từ một nguồn; khoảng một nửa tin công nghệ không ghi lương. Phỏng vấn 10 nhà tuyển dụng trước khi giải ngân toàn bộ."],
  ];
  risks.forEach(([h, b], i) => {
    const x = 0.5 + (i % 2) * 4.6, y = 1.3 + Math.floor(i / 2) * 1.75;
    card(s, x, y, 4.4, 1.6, "risk" + i, h, b);
  });
  source(s, "Các biện pháp giảm thiểu là đề xuất cho giai đoạn thí điểm, chưa được kiểm chứng.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Decision" });
  s.addText("Thí điểm 6 tháng: giải ngân 1,5 tỷ, sau đó quyết định phần còn lại", { placeholder: "title" });
  const phases = [
    ["Tháng 1-2", "Ký hợp đồng và thiết kế", "3 khách hàng doanh nghiệp nòng cốt; chương trình Data / Cloud / AI ứng dụng; bài kiểm tra đầu vào"],
    ["Tháng 3-4", "Chạy 2 khóa", "Khoảng 80 học viên; theo dõi tỷ lệ hoàn thành, chi phí mỗi học viên và điểm kiểm tra cuối khóa"],
    ["Tháng 5-6", "Đánh giá và quyết định", "Đàm phán gia hạn; quyết định có giải ngân 3,5 tỷ còn lại và xây dựng công cụ đánh giá của mô hình C hay không"],
  ];
  phases.forEach(([when, what, body], i) => {
    const x = 0.5 + i * 3.075;
    s.addShape(pres.shapes.OVAL, { x, y: 1.35, w: 0.5, h: 0.5, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: "step" + i });
    T(s, String(i + 1), { x, y: 1.35, w: 0.5, h: 0.5, align: "center", valign: "middle", fontSize: 16, bold: true, color: C.background1, objectName: "stepnum" + i });
    T(s, when, { x: x + 0.65, y: 1.35, w: 2.2, h: 0.5, fontSize: 12, color: C.accent3, valign: "middle", objectName: "when" + i });
    T(s, what, { x, y: 1.95, w: 2.85, h: 0.4, fontSize: 15, bold: true, fontFace: "Cambria", color: C.text2, objectName: "what" + i });
    T(s, body, { x, y: 2.4, w: 2.85, h: 1.0, fontSize: 13, valign: "top", objectName: "body" + i });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 3.55, w: 9.0, h: 1.2, rectRadius: 0.08, fill: { color: HEX.tint }, line: { color: HEX.tint }, objectName: "kpi-bg" });
  T(s, [
    { text: "KPI quyết định tiếp tục hay dừng", options: { bold: true, color: C.text2, fontFace: "Cambria", fontSize: 15, breakLine: true } },
    { text: "≥ 3 khách hàng trả phí  ·  giá thực thu ≥ 7 triệu/học viên  ·  chi phí giảng dạy ≤ 50% doanh thu  ·  tỷ lệ hoàn thành ≥ 85%  ·  ít nhất 2/3 khách hàng muốn gia hạn  ·  chi tiêu ≤ 1,5 tỷ", options: { fontSize: 14 } },
  ], { x: 0.75, y: 3.65, w: 8.5, h: 1.0, valign: "top", objectName: "kpis" });
  source(s, "Ngưỡng KPI bằng hoặc sát giả định của kịch bản cơ sở, để thí điểm kiểm chứng kịch bản cơ sở có thực tế không.");
})();

(async () => {
  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log(OUT);
})();
