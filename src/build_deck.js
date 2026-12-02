const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const ROOT = path.resolve(__dirname, "..");
const D = JSON.parse(fs.readFileSync(path.join(ROOT, "results", "deck_data.json"), "utf8"));
const OUT = path.join(ROOT, "deck", "Tech_Investment_Screening_Deck.pptx");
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
pres.title = "Tech Workforce & EdTech Investment Screening";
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
    { text: { text: "Tech Workforce & EdTech Investment Screening  ·  illustrative student analysis", options: { x: 0.5, y: 5.25, w: 7.5, h: 0.25, fontFace: "Calibri", fontSize: 9, color: C.accent3, margin: 0 } } },
  ],
  slideNumber: { x: 9.0, y: 5.25, w: 0.5, h: 0.25, fontFace: "Calibri", fontSize: 9, color: C.accent3, align: "right" },
});

const T = (slide, text, opts) => slide.addText(text, { isTextBox: true, fontFace: "Calibri", color: C.text1, margin: 0, ...opts });
const source = (slide, text) => T(slide, text, { x: 0.5, y: 4.88, w: 9.0, h: 0.32, fontSize: 9, color: C.accent3, valign: "bottom", objectName: "source" });
const fmtM = (v) => (v < 0 ? "(" : "") + Math.abs(v / 1000).toFixed(1) + (v < 0 ? ")" : "") + " bn";
const pct = (v) => Math.round(v * 100) + "%";
const payback = (v) => (typeof v === "string" ? v : v === 0 ? "< 1 yr" : v.toFixed(1) + " yrs");
const S = (model, scen) => D.summary.find((r) => r.model.startsWith(model) && r.scenario === scen);
const MODEL = { A: "B2B Corporate Upskilling", B: "B2C Career Bootcamp", C: "B2B2C Assessment & Micro-learning SaaS" };
const SHORT = { A: "A · B2B upskilling", B: "B · B2C bootcamp", C: "C · Assessment SaaS" };

function card(slide, x, y, w, h, name, head, body, opts = {}) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: opts.fill || HEX.tint }, line: { color: opts.fill || HEX.tint }, objectName: name + "-bg" });
  T(slide, head, { x: x + 0.2, y: y + 0.15, w: w - 0.4, h: 0.4, fontSize: 15, bold: true, color: opts.headColor || C.text2, fontFace: "Cambria", objectName: name + "-head" });
  T(slide, body, { x: x + 0.2, y: y + 0.6, w: w - 0.4, h: h - 0.75, fontSize: 14, valign: "top", color: opts.bodyColor || C.text1, objectName: name + "-body", paraSpaceAfter: 4 });
}

function stat(slide, x, y, w, name, big, label, color) {
  T(slide, big, { x, y, w, h: 0.62, fontSize: 34, bold: true, fontFace: "Cambria", color: color || C.accent1, objectName: name + "-num" });
  T(slide, label, { x, y: y + 0.64, w, h: 0.62, fontSize: 12, color: C.text1, valign: "top", objectName: name + "-label" });
}

const s1 = (() => {
  pres.addSection({ title: "Introduction" });
  const s = pres.addSlide({ masterName: "COVER", sectionTitle: "Introduction" });
  s.addText("Tech Workforce & EdTech Investment Screening", { placeholder: "title" });
  s.addText("Which IT-talent training model deserves a VND 5bn, 3-year ticket? Vietnam, 2025-2030", { placeholder: "body" });
  T(s, "Tran Anh Nguyet  ·  Computer Science, CMC University  ·  December 2026\nStudent screening exercise: market data is sourced; business-model assumptions are illustrative", { x: 0.6, y: 4.45, w: 8.8, h: 0.7, fontSize: 12, color: C.accent4, objectName: "byline" });
  s.addNotes("Purpose: practise an investment screening the way an intern would prepare it for a manager. Recommendation first, then evidence.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Introduction" });
  s.addText("Recommendation: start with B2B upskilling, keep the SaaS platform as phase two", { placeholder: "title" });
  const a = S("B2B Corporate", "Base"), c = S("B2B2C", "Base");
  const sc = D.score["Weighted score (out of 5)"];
  card(s, 0.5, 1.35, 2.85, 2.05, "demand", "Employers pay for skills",
    `Tech pay doubles from ${M.tech_salary_entry} to ${M.tech_salary_mid}m VND/month after 2-4 years, while only ${pct(M.tech_entry_level_share)} of tech postings hire at entry level.`);
  card(s, 3.575, 1.35, 2.85, 2.05, "cash", "Model A returns cash",
    `Base case: payback in ${payback(a.payback)}, cash ROI ${pct(a.roi_cash)}. Model C needs ${fmtM(c.peak_need).replace(" bn", "bn")} of funding and has not paid back by year 3.`);
  card(s, 6.65, 1.35, 2.85, 2.05, "score", "Scorecard is close",
    `Weighted scores: C ${sc[3].toFixed(1)}, A ${sc[1].toFixed(1)}, B ${sc[2].toFixed(1)} out of 5. C wins on margin and scalability but depends on an exit value.`);
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 3.65, w: 9.0, h: 1.15, rectRadius: 0.08, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: "decision-bg" });
  T(s, [
    { text: "Proposed decision", options: { bold: true, fontFace: "Cambria", fontSize: 15, color: C.background1, breakLine: true } },
    { text: "Release VND 1.5bn for a 6-month Model A pilot with corporate clients. If pilot KPIs are met, build Model C's skill assessment on top of A's learners. Pass on Model B.", options: { fontSize: 14, color: C.background1 } },
  ], { x: 0.75, y: 3.75, w: 8.5, h: 0.95, valign: "top", objectName: "decision" });
  s.addNotes("Three findings support the decision. Scores and cash results come from the Scorecard and Scenario_Summary sheets of the Excel model.");
})();

(() => {
  pres.addSection({ title: "Evidence" });
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Evidence" });
  s.addText("Vietnam's IT talent gap is real, but EdTech market sizing is uncertain", { placeholder: "title" });
  stat(s, 0.5, 1.4, 2.1, "workforce", "1.2M", "IT workers today; target of 3M by 2030");
  stat(s, 2.75, 1.4, 2.1, "gap", "200K", "shortfall in 2025: 700K needed vs 500K trained", C.accent2);
  stat(s, 5.0, 1.4, 2.1, "edtech", "$1.1bn", "Vietnam EdTech, 2025; ~12.3% a year to 2034 (IMARC)");
  stat(s, 7.25, 1.4, 2.25, "corp", "$747m", "corporate training, 2025; ~8.5% a year to 2031 (Ken Research)");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 3.0, w: 9.0, h: 1.65, rectRadius: 0.08, fill: { color: HEX.tint }, line: { color: HEX.tint }, objectName: "caveat-bg" });
  T(s, [
    { text: "What this means for screening", options: { bold: true, color: C.text2, breakLine: true, fontFace: "Cambria", fontSize: 15 } },
    { text: "GlobalData sizes the same EdTech market at USD 3.7bn, more than 3x IMARC, because definitions differ. Market size alone cannot rank the models, so the next slide tests demand with job-posting data.", options: { fontSize: 14 } },
  ], { x: 0.75, y: 3.15, w: 8.5, h: 1.4, valign: "top", objectName: "caveat" });
  source(s, "Sources: VnEconomy (7 May 2025, citing MOST); IMARC Group Vietnam EdTech Market; Ken Research Vietnam Corporate Training Market; GlobalData Vietnam EdTech Market.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Evidence" });
  s.addText("Job postings: tech is a narrow door at entry level, but experience doubles pay", { placeholder: "title" });
  const bands = ["0-1 yr", "2-4 yrs", "5+ yrs"];
  const get = (seg) => bands.map((b) => D.salary.find((r) => r.segment === seg && r.experience_band === b).median_salary_m_vnd);
  s.addChart(pres.charts.BAR, [
    { name: "Tech roles", labels: bands, values: get("All tech roles") },
    { name: "All postings", labels: bands, values: get("All postings (market)") },
  ], {
    x: 0.4, y: 1.25, w: 5.4, h: 3.55, barDir: "col", barGapWidthPct: 60, objectName: "salary-chart",
    chartColors: [HEX.blue, HEX.orange], showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 11, dataLabelColor: HEX.ink, dataLabelFontFace: "+mn-lt",
    showLegend: true, legendPos: "t", legendFontSize: 11, legendFontFace: "+mn-lt",
    showTitle: true, title: "Median advertised salary by experience (m VND/month)", titleFontSize: 12, titleColor: HEX.navy, titleFontFace: "+mn-lt",
    catAxisLabelColor: HEX.grey, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true,
    valGridLine: { style: "none" }, catGridLine: { style: "none" },
  });
  stat(s, 6.15, 1.3, 3.35, "share", pct(M.tech_share_of_all), `of ${M.clean_postings.toLocaleString("en-US")} postings are tech roles (${M.tech_postings.toLocaleString("en-US")})`);
  stat(s, 6.15, 2.5, 3.35, "entry", pct(M.tech_entry_level_share), `of tech postings accept 0-1 yr experience, vs ${pct(M.market_entry_level_share)} of all postings`, C.accent2);
  stat(s, 6.15, 3.7, 3.35, "skills", `${pct(M.sql_share)} / ${pct(M.cloud_share)}`, "of tech postings ask for SQL / cloud skills", C.accent1);
  source(s, `Source: VietJobs dataset (Pham Dinh et al., LREC 2026), Jul-Oct 2025. ${M.raw_postings.toLocaleString("en-US")} postings, ${M.duplicates_removed.toLocaleString("en-US")} reposts removed; ${pct(M.negotiable_salary_share)} list salary as negotiable. Tech roles classified by job title with SQL rules.`);
  s.addNotes("Analysis in sql/01-06 and src/run_analysis.py. Salary medians exclude negotiable postings; about half of tech postings do not show a salary, which is a limitation.");
})();

(() => {
  pres.addSection({ title: "Models" });
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Models" });
  s.addText("Three ways to monetise the gap differ in who pays and what drives risk", { placeholder: "title" });
  const rows = [
    ["", "A · B2B corporate upskilling", "B · B2C career bootcamp", "C · Assessment & micro-learning SaaS"],
    ["Who pays", "Employers, per learner in cohorts", "Learners, VND 30-40m tuition", "Universities and firms, per seat per year"],
    ["What the data says", "Pay jumps 2x with experience: employers gain from upskilling juniors", `Only ${pct(M.tech_entry_level_share)} of tech jobs hire at entry level: job guarantees are costly`, "SQL, Python and cloud lead demand: skills can be tested and tracked"],
    ["Main driver", "Client renewals and learners per client", "Enrolments and placement rate", "Institutions signed and seat retention"],
    ["Main risk", "Long sales cycle; trainer cost", "Ad-driven CAC; refunds", "Upfront build; global platforms"],
  ];
  const cell = (t, i, j) => ({ text: t, options: {
    bold: i === 0 || j === 0, color: i === 0 ? HEX.navy : HEX.ink, fill: { color: i === 0 ? "D9E1F2" : j === 0 ? HEX.tint : "FFFFFF" },
    fontSize: i === 0 ? 13 : 12, fontFace: i === 0 ? "Cambria" : "Calibri", valign: "middle" } });
  s.addTable(rows.map((r, i) => r.map((t, j) => cell(t, i, j))), {
    x: 0.5, y: 1.3, w: 9.0, colW: [1.5, 2.5, 2.5, 2.5], rowH: [0.5, 0.6, 0.85, 0.6, 0.6], border: { type: "solid", pt: 0.75, color: HEX.line }, margin: 0.06, objectName: "model-table",
  });
  source(s, "Prices, retention and placement rates are the author's assumptions; see the Assumptions sheet of EdTech_Investment_Model.xlsx.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Models" });
  s.addText("Base case: Model A turns cash-positive in year 3; Model C is still burning cash", { placeholder: "title" });
  const labels = ["Year 1", "Year 2", "Year 3"];
  s.addChart(pres.charts.LINE, ["A", "B", "C"].map((m) => ({ name: SHORT[m], labels, values: D.cum[m].Base.map((v) => Math.round(v)) })), {
    x: 0.4, y: 1.25, w: 5.3, h: 3.55, objectName: "cum-chart", chartColors: [HEX.blue, HEX.grey, HEX.orange], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showLegend: true, legendPos: "t", legendFontSize: 11, legendFontFace: "+mn-lt",
    showTitle: true, title: "Cumulative net cash flow, Base case (m VND)", titleFontSize: 12, titleColor: HEX.navy, titleFontFace: "+mn-lt",
    catAxisLabelColor: HEX.grey, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisLabelColor: HEX.grey, valAxisLabelFontSize: 10, valAxisLabelFontFace: "+mn-lt",
    valAxisLabelFormatCode: "#,##0", valGridLine: { color: "E6E6E6", size: 0.5 }, catGridLine: { style: "none" },
  });
  const head = ["Base case", "A", "B", "C"];
  const r = ["A", "B", "C"].map((m) => S(MODEL[m].split(" ")[0] === "B2B2C" ? "B2B2C" : MODEL[m], "Base"));
  const rows = [
    head,
    ["Revenue Y3", ...r.map((x) => fmtM(x.rev_y3))],
    ["Gross margin Y3", ...r.map((x) => pct(x.gm_y3))],
    ["Peak funding", ...r.map((x) => fmtM(x.peak_need))],
    ["Payback", ...r.map((x) => payback(x.payback))],
    ["Cash ROI", ...r.map((x) => pct(x.roi_cash))],
  ];
  s.addTable(rows.map((row, i) => row.map((t, j) => ({ text: t, options: {
    bold: i === 0 || j === 0, fontSize: 12, color: i === 0 ? HEX.navy : HEX.ink, align: j === 0 ? "left" : "right",
    fill: { color: i === 0 ? "D9E1F2" : "FFFFFF" }, fontFace: "Calibri" } }))), {
    x: 5.95, y: 1.35, w: 3.55, colW: [1.3, 0.75, 0.75, 0.75], rowH: 0.42, border: { type: "solid", pt: 0.75, color: HEX.line }, margin: 0.05, objectName: "base-table",
  });
  T(s, "Cash ROI = 3-year cumulative net cash flow / VND 5bn ticket, before any exit value.", { x: 5.95, y: 4.0, w: 3.55, h: 0.6, fontSize: 11, color: C.accent3, valign: "top", objectName: "roi-note" });
  source(s, "Source: Projections and Scenario_Summary sheets, EdTech_Investment_Model.xlsx. Chart in million VND; table in billion VND, negatives in brackets.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Models" });
  s.addText("No model survives the conservative case inside the VND 5bn ticket", { placeholder: "title" });
  const scen = ["Conservative", "Base", "Optimistic"];
  const rows = [["Cash ROI  ·  payback", ...scen]];
  ["A", "B", "C"].forEach((m) => {
    rows.push([SHORT[m], ...scen.map((sc) => {
      const x = S(m === "C" ? "B2B2C" : MODEL[m], sc);
      return `${pct(x.roi_cash)}  ·  ${payback(x.payback)}` + (x.fits === "Yes" ? "" : "\nneeds > 5bn");
    })]);
  });
  s.addTable(rows.map((row, i) => row.map((t, j) => ({ text: t, options: {
    bold: i === 0 || j === 0, fontSize: 13, align: j === 0 ? "left" : "center", valign: "middle", fontFace: i === 0 ? "Cambria" : "Calibri",
    color: i > 0 && j === 1 ? HEX.orange : i === 0 ? HEX.navy : HEX.ink, fill: { color: i === 0 ? "D9E1F2" : j === 0 ? HEX.tint : "FFFFFF" } } }))), {
    x: 0.5, y: 1.3, w: 9.0, colW: [2.4, 2.2, 2.2, 2.2], rowH: [0.5, 0.7, 0.7, 0.7], border: { type: "solid", pt: 0.75, color: HEX.line }, margin: 0.06, objectName: "scenario-table",
  });
  T(s, [
    { text: "What moves the result: ", options: { bold: true, color: C.text2 } },
    { text: "client retention and trainer cost for A, placement rate and ad cost for B, institutions signed for C. A has the smallest base-case funding need, so a staged pilot can test its two key drivers before most of the ticket is spent.", options: {} },
  ], { x: 0.5, y: 4.0, w: 9.0, h: 0.85, fontSize: 14, valign: "top", objectName: "scenario-note" });
  source(s, "Conservative / Base / Optimistic levers are listed on the Assumptions sheet (yellow cells).");
})();

(() => {
  pres.addSection({ title: "Decision" });
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Decision" });
  s.addText("Weighted scorecard: C edges A on strategy, A wins on cash", { placeholder: "title" });
  const crit = ["Market size & growth", "Margin & recurring cash flow", "Leverage of a tech group's ecosystem", "Price competition & marketing risk", "Scalability"];
  const rows = [["Criterion", "Weight", "A", "B", "C"]];
  crit.forEach((k) => rows.push([k, pct(D.score[k][0]), ...D.score[k].slice(1).map(String)]));
  const tot = D.score["Weighted score (out of 5)"];
  rows.push(["Weighted score (out of 5)", "100%", ...tot.slice(1).map((v) => v.toFixed(2))]);
  s.addTable(rows.map((row, i) => row.map((t, j) => ({ text: t, options: {
    bold: i === 0 || i === rows.length - 1 || j === 0, fontSize: 12, align: j === 0 ? "left" : "center", valign: "middle",
    color: i === 0 ? HEX.navy : HEX.ink, fill: { color: i === 0 ? "D9E1F2" : i === rows.length - 1 ? HEX.tint : "FFFFFF" } } }))), {
    x: 0.5, y: 1.3, w: 5.8, colW: [2.9, 0.8, 0.7, 0.7, 0.7], rowH: 0.42, border: { type: "solid", pt: 0.75, color: HEX.line }, margin: 0.05, objectName: "score-table",
  });
  card(s, 6.55, 1.3, 2.95, 2.95, "read", "How to read it",
    "Scores are 1-5 judgements with a written rationale in the Excel file; margin is scored from the model. The 0.2-point gap between C and A is smaller than the judgement error, so cash results break the tie.");
  source(s, "Weights from the case brief: market 25%, margin & recurring cash 25%, ecosystem 20%, price & marketing risk 15%, scalability 15%.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Decision" });
  s.addText("Key risks and how the plan reduces them", { placeholder: "title" });
  const risks = [
    ["Long B2B sales cycle", "Start with companies inside the investor's own group as anchor clients; pre-sell cohorts before hiring trainers."],
    ["Trainer cost and quality", "Mix in-house engineers with freelance experts; cap delivery cost at 50% of revenue as a pilot KPI."],
    ["AI keeps shifting skill demand", "Refresh modules each quarter by re-running this job-posting SQL pipeline on new data."],
    ["Thin evidence", "4-month snapshot from one dataset; about half of tech postings hide salary. Validate with 10 HR interviews before the full ticket."],
  ];
  risks.forEach(([h, b], i) => {
    const x = 0.5 + (i % 2) * 4.6, y = 1.3 + Math.floor(i / 2) * 1.75;
    card(s, x, y, 4.4, 1.6, "risk" + i, h, b);
  });
  source(s, "Mitigations are proposals for a pilot, not tested results.");
})();

(() => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Decision" });
  s.addText("6-month pilot: release VND 1.5bn, then decide on the rest", { placeholder: "title" });
  const phases = [
    ["Months 1-2", "Sign and design", "3 anchor corporate clients; Data / Cloud / Applied AI curriculum; pre-course skill test"],
    ["Months 3-4", "Run 2 cohorts", "About 80 learners; track completion, cost per learner and post-course test scores"],
    ["Months 5-6", "Review and decide", "Renewal talks; go / no-go on the remaining VND 3.5bn and on building Model C's assessment"],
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
    { text: "Go / no-go KPIs", options: { bold: true, color: C.text2, fontFace: "Cambria", fontSize: 15, breakLine: true } },
    { text: "≥ 3 paying clients  ·  realised price ≥ VND 7m per learner  ·  delivery cost ≤ 50% of revenue  ·  completion ≥ 85%  ·  at least 2 of 3 clients intend to renew  ·  spend ≤ VND 1.5bn", options: { fontSize: 14 } },
  ], { x: 0.75, y: 3.65, w: 8.5, h: 1.0, valign: "top", objectName: "kpis" });
  source(s, "Thresholds sit at or near the Base-case assumptions, so the pilot tests whether the Base case is realistic.");
})();

(async () => {
  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log(OUT);
})();
