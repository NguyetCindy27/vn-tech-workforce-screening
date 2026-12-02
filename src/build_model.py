import json
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
RESULTS = ROOT / "results"
OUT = ROOT / "model" / "EdTech_Investment_Model.xlsx"

FONT = "Arial"
BLUE = Font(name=FONT, size=10, color="0000FF")
BLACK = Font(name=FONT, size=10, color="000000")
GREEN = Font(name=FONT, size=10, color="008000")
BOLD = Font(name=FONT, size=10, bold=True)
TITLE = Font(name=FONT, size=14, bold=True, color="1F3864")
HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
NOTE = Font(name=FONT, size=9, italic=True, color="595959")
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
BAND_FILL = PatternFill("solid", fgColor="DCE3EF")
KEY_FILL = PatternFill("solid", fgColor="FFFF00")
THIN = Side(style="thin", color="BFBFBF")
TOP = Border(top=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

M = '#,##0;(#,##0);"-"'
M1 = '#,##0.0;(#,##0.0);"-"'
P = '0.0%;(0.0%);"-"'
X = '0.0"x"'
N = '#,##0;(#,##0);"-"'
Y = '0.0" yrs"'

SCEN = ["Conservative", "Base", "Optimistic"]
ACOL = {"Conservative": "C", "Base": "D", "Optimistic": "E"}
PCOL = {"Conservative": ["C", "D", "E"], "Base": ["F", "G", "H"], "Optimistic": ["I", "J", "K"]}

SRC_DATA = "VietJobs dataset analysis in this repo (results/*.csv)"
AUTH = "Author assumption for screening; validate with operator interviews and public price lists"

ASSUMPTIONS = [
    ("General", None),
    ("ticket", "Investment ticket", "m VND", [5000, 5000, 5000], "Case brief: VND 5bn over 3 years", True),
    ("opex_growth", "Fixed cost growth per year", "%", [0.10, 0.08, 0.06], "Wage inflation proxy; author assumption", False),
    ("Model A - B2B Corporate Upskilling (Data, Applied AI, Cloud/DevOps)", None),
    ("a_new", "New corporate clients in year 1", "clients", [6, 10, 14], AUTH, True),
    ("a_new_g", "Growth in new clients per year", "%", [0.25, 0.40, 0.55], AUTH, False),
    ("a_ret", "Client retention (renew next year)", "%", [0.65, 0.75, 0.85], AUTH, True),
    ("a_learners", "Learners trained per client per year", "learners", [30, 40, 50], AUTH, False),
    ("a_price", "Price per learner (cohort programme)", "m VND", [6.0, 8.0, 10.0], "Above the USD 122.5 average revenue per paid engagement in the Vietnam corporate training market (Ken Research) because these are multi-week technical cohorts; author assumption", True),
    ("a_cogs", "Delivery cost (trainers, labs, cloud credits)", "% revenue", [0.55, 0.50, 0.45], AUTH, False),
    ("a_cac", "Sales cost per new client (CAC)", "m VND", [45, 35, 28], AUTH, False),
    ("a_fixed", "Fixed costs in year 1 (sales team, office, curriculum upkeep)", "m VND", [1900, 1800, 1700], AUTH, False),
    ("a_build", "Upfront curriculum and lab build (year 1)", "m VND", [900, 800, 700], AUTH, False),
    ("a_mult", "Exit value multiple", "x revenue", [0.8, 1.0, 1.2], "Illustrative; private SEA EdTech deal multiples are rarely disclosed", False),
    ("Model B - B2C Career Bootcamp (3-6 months, job guarantee)", None),
    ("b_learners", "Learners enrolled in year 1", "learners", [80, 120, 170], AUTH, True),
    ("b_g", "Enrolment growth per year", "%", [0.25, 0.40, 0.55], AUTH, False),
    ("b_price", "Tuition per learner", "m VND", [30, 35, 40], AUTH, True),
    ("b_place", "Graduates placed in a job", "%", [0.55, 0.70, 0.80], "Data check: only 29% of tech postings accept 0-1 year of experience (VietJobs analysis); author assumption", True),
    ("b_refund", "Unplaced graduates who claim the refund", "%", [0.60, 0.50, 0.40], AUTH, False),
    ("b_cogs", "Delivery cost (instructors, mentors, campus)", "% gross tuition", [0.42, 0.36, 0.32], AUTH, False),
    ("b_cac", "Marketing cost per enrolled learner (CAC)", "m VND", [7.0, 5.5, 4.5], AUTH, True),
    ("b_fixed", "Fixed costs in year 1 (campus lease, staff)", "m VND", [1600, 1500, 1400], AUTH, False),
    ("b_build", "Upfront campus fit-out and curriculum (year 1)", "m VND", [800, 700, 600], AUTH, False),
    ("b_mult", "Exit value multiple", "x revenue", [0.5, 0.7, 0.9], "Illustrative", False),
    ("Model C - B2B2C Skill Assessment & Micro-learning SaaS", None),
    ("c_new", "New paying institutions in year 1 (universities, companies)", "institutions", [4, 8, 12], AUTH, True),
    ("c_new_g", "Growth in new institutions per year", "%", [0.50, 0.75, 1.00], AUTH, False),
    ("c_ret", "Institution retention", "%", [0.80, 0.88, 0.93], AUTH, True),
    ("c_seats", "Paid seats per institution", "seats", [250, 300, 400], AUTH, False),
    ("c_price", "Subscription price per seat per year", "m VND", [0.30, 0.40, 0.50], AUTH, True),
    ("c_cogs", "Hosting, content licences, support", "% revenue", [0.32, 0.25, 0.20], AUTH, False),
    ("c_cac", "Sales cost per new institution (CAC)", "m VND", [70, 55, 45], AUTH, False),
    ("c_fixed", "Fixed costs in year 1 (product and engineering team)", "m VND", [1800, 1600, 1500], AUTH, False),
    ("c_build", "Upfront platform build (year 1)", "m VND", [2200, 1800, 1500], AUTH, False),
    ("c_mult", "Exit value multiple", "x revenue", [1.5, 2.5, 3.5], "Illustrative; SaaS revenue usually earns a premium over services", False),
]

MODELS = {
    "A": "Model A - B2B Corporate Upskilling",
    "B": "Model B - B2C Career Bootcamp",
    "C": "Model C - B2B2C Assessment & Micro-learning SaaS",
}


def hdr(ws, row, values, start=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=start + i, value=v)
        c.font = HEAD
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def readme(wb, metrics):
    ws = wb.active
    ws.title = "README"
    ws["A1"] = "Tech Workforce & EdTech Investment Screening (Vietnam, 2025-2030)"
    ws["A1"].font = TITLE
    lines = [
        ("Purpose", "Screen three IT-talent training business models for a hypothetical VND 5bn, 3-year investment, as an intern-level exercise."),
        ("Author", "Tran Anh Nguyet - Computer Science student, CMC University"),
        ("Status", "Illustrative screening model. Market figures come from cited sources; business-model drivers are the author's assumptions and must be validated before any real decision."),
        ("Units", "Money in million VND (m VND) unless stated. Years are projection years 1-3 from launch."),
        ("Colour legend", "Blue text = hardcoded input or scenario lever. Black = formula. Green = link to another sheet. Yellow fill = key assumption that moves the result most."),
        ("How to use", "Edit only blue cells on the Assumptions sheet. Projections, Scenario_Summary and Scorecard recalculate. Scenario columns: Conservative, Base, Optimistic."),
        ("Sheets", "Market_SkillGap: job-posting evidence and macro references. Assumptions: all drivers. Projections: 3-year P&L and cash flow per model and scenario. Scenario_Summary: payback, ROI, funding need. Scorecard: weighted investment scorecard."),
        ("Data", f"VietJobs (Pham Dinh et al., LREC 2026): {metrics['raw_postings']:,} postings, Jul-Oct 2025; {metrics['duplicates_removed']:,} reposts removed, leaving {metrics['clean_postings']:,}."),
        ("Payback definition", "Years until cumulative net cash flow (operating cash flow minus upfront build) turns positive, interpolated within the year. '> 3 yrs' means not reached in the projection window."),
        ("ROI definitions", "Cash ROI = cumulative 3-year net cash flow / ticket. ROI incl. exit = (cumulative net cash flow + exit value at end of year 3) / ticket, where exit value = year-3 revenue x an illustrative multiple."),
    ]
    for i, (k, v) in enumerate(lines, start=3):
        ws.cell(row=i, column=1, value=k).font = BOLD
        c = ws.cell(row=i, column=2, value=v)
        c.font = BLACK
        c.alignment = WRAP
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 110


def market(wb, metrics):
    ws = wb.create_sheet("Market_SkillGap")
    ws["A1"] = "Market & Skill Gap evidence"
    ws["A1"].font = TITLE
    ws["A2"] = "Rows 5-17 are outputs of src/run_analysis.py on the VietJobs dataset (hardcoded values, blue). Macro references below cite their sources."
    ws["A2"].font = NOTE

    seg = pd.read_csv(RESULTS / "segment_summary.csv")
    hdr(ws, 4, ["Segment", "Postings", "Share of tech postings", "Share of all postings", "Salary disclosed", "Median salary (m VND/month)", "Open to 0-1 yr experience", "Internship postings"])
    r = 5
    for _, row in seg.iterrows():
        vals = [row.tech_segment, row.postings, row.share_of_tech, row.share_of_all_postings, row.salary_disclosed_share, row.median_salary_m_vnd, row.entry_level_share, row.internship_postings]
        fmts = [None, N, P, P, P, M1, P, N]
        for j, (v, f) in enumerate(zip(vals, fmts), start=1):
            c = ws.cell(row=r, column=j, value=None if pd.isna(v) else v)
            c.font = BOLD if j == 1 else BLUE
            if f:
                c.number_format = f
        r += 1

    r += 1
    gap = pd.read_csv(RESULTS / "salary_gap.csv")
    hdr(ws, r, ["Segment", "Median salary 0-1 yr", "Median salary 2-4 yrs", "Experience premium (formula)"])
    r += 1
    gap_rows = {}
    for _, row in gap.iterrows():
        ws.cell(row=r, column=1, value=row.segment).font = BOLD
        for j, v in ((2, row.entry_median), (3, row.mid_median)):
            c = ws.cell(row=r, column=j, value=v)
            c.font = BLUE
            c.number_format = M1
        c = ws.cell(row=r, column=4, value=f"=IF(B{r}=0,0,C{r}/B{r}-1)")
        c.font = BLACK
        c.number_format = P
        gap_rows[row.segment] = r
        r += 1

    r += 1
    skills = pd.read_csv(RESULTS / "skill_demand.csv")
    hdr(ws, r, ["Skill group (tech postings)", "Postings", "Share of tech postings"])
    r += 1
    for _, row in skills.iterrows():
        ws.cell(row=r, column=1, value=row.skill_group).font = BOLD
        c = ws.cell(row=r, column=2, value=row.postings)
        c.font = BLUE
        c.number_format = N
        c = ws.cell(row=r, column=3, value=row.share_of_tech_postings)
        c.font = BLUE
        c.number_format = P
        r += 1

    r += 1
    hdr(ws, r, ["Macro reference", "Value", "Unit", "Source"])
    r += 1
    macro = [
        ("IT workforce in Vietnam", 1.2, "million workers", "VnEconomy, 7 May 2025, citing Ministry of Science and Technology - https://en.vneconomy.vn/vietnams-it-sector-faces-200-000-personnel-shortage.htm"),
        ("New IT workers needed by 2025", 700, "thousand", "Same article, citing the Vietnam IT Market Report"),
        ("Qualified supply from training institutions", 500, "thousand", "Same article"),
        ("Projected IT workforce by 2030", 3.0, "million workers", "Same article"),
        ("Vietnam EdTech market 2025", 1.1, "USD bn", "IMARC Group, Vietnam EdTech Market - https://imarcgroup.com/vietnam-edtech-market"),
        ("Vietnam EdTech market 2034 (forecast)", 3.2, "USD bn", "IMARC Group"),
        ("Vietnam corporate training market 2025", 747, "USD m", "Ken Research - https://www.kenresearch.com/industry-reports/vietnam-corporate-training-market.md"),
        ("Vietnam corporate training market 2031 (forecast)", 1219, "USD m", "Ken Research"),
        ("Alternative EdTech market estimate 2025", 3.7, "USD bn", "GlobalData - https://www.globaldata.com/store/report/vietnam-edtech-market-analysis/ (wider definition; shows how uncertain sizing is)"),
    ]
    mrow = {}
    for k, v, u, s in macro:
        ws.cell(row=r, column=1, value=k).font = BOLD
        c = ws.cell(row=r, column=2, value=v)
        c.font = BLUE
        c.number_format = '#,##0.0'
        ws.cell(row=r, column=3, value=u).font = BLACK
        c = ws.cell(row=r, column=4, value=s)
        c.font = NOTE
        mrow[k] = r
        r += 1
    calc = [
        ("Implied annual shortfall", f"=B{mrow['New IT workers needed by 2025']}-B{mrow['Qualified supply from training institutions']}", "thousand", '#,##0'),
        ("EdTech CAGR 2025-2034", f"=(B{mrow['Vietnam EdTech market 2034 (forecast)']}/B{mrow['Vietnam EdTech market 2025']})^(1/9)-1", "%", P),
        ("Corporate training CAGR 2025-2031", f"=(B{mrow['Vietnam corporate training market 2031 (forecast)']}/B{mrow['Vietnam corporate training market 2025']})^(1/6)-1", "%", P),
    ]
    for k, f, u, fmt in calc:
        ws.cell(row=r, column=1, value=k).font = BOLD
        c = ws.cell(row=r, column=2, value=f)
        c.font = BLACK
        c.number_format = fmt
        ws.cell(row=r, column=3, value=u).font = BLACK
        r += 1
    ws.column_dimensions["A"].width = 44
    for col in "BCDEFGH":
        ws.column_dimensions[col].width = 16
    ws.column_dimensions["D"].width = 22
    return gap_rows


def assumptions(wb):
    ws = wb.create_sheet("Assumptions")
    ws["A1"] = "Assumptions (edit blue cells only)"
    ws["A1"].font = TITLE
    ws["A2"] = "Money in million VND. Yellow = key drivers tested in the scenarios."
    ws["A2"].font = NOTE
    hdr(ws, 4, ["Driver", "Unit", "Conservative", "Base", "Optimistic", "Source / rationale"])
    rows = {}
    r = 5
    for item in ASSUMPTIONS:
        if item[1] is None:
            c = ws.cell(row=r, column=1, value=item[0])
            c.font = BOLD
            for j in range(1, 7):
                ws.cell(row=r, column=j).fill = BAND_FILL
            r += 1
            continue
        key, label, unit, vals, src, key_driver = item
        ws.cell(row=r, column=1, value=label).font = BLACK
        ws.cell(row=r, column=2, value=unit).font = BLACK
        for j, v in enumerate(vals, start=3):
            c = ws.cell(row=r, column=j, value=v)
            c.font = BLUE
            c.number_format = P if unit.startswith("%") else (M1 if isinstance(v, float) and v < 100 else N)
            if unit == "x revenue":
                c.number_format = X
            if key_driver:
                c.fill = KEY_FILL
        c = ws.cell(row=r, column=6, value=src)
        c.font = NOTE
        c.alignment = WRAP
        rows[key] = r
        r += 1
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 14
    for col in "CDE":
        ws.column_dimensions[col].width = 13
    ws.column_dimensions["F"].width = 70
    return rows


def projections(wb, arow):
    ws = wb.create_sheet("Projections")
    ws["A1"] = "3-year projections by model and scenario (m VND)"
    ws["A1"].font = TITLE
    ws["A2"] = "All cells are formulas linked to the Assumptions sheet."
    ws["A2"].font = NOTE
    out = {}
    r = 4

    def a(key, scen):
        return f"Assumptions!${ACOL[scen]}${arow[key]}"

    specs = {
        "A": [
            ("new", "New clients", "clients", N, lambda s, t, c, p, R: f"={a('a_new', s)}" if t == 0 else f"={p}{R['new']}*(1+{a('a_new_g', s)})"),
            ("active", "Active clients", "clients", M1, lambda s, t, c, p, R: f"={c}{R['new']}" if t == 0 else f"={c}{R['new']}+{p}{R['active']}*{a('a_ret', s)}"),
            ("units", "Learners trained", "learners", N, lambda s, t, c, p, R: f"={c}{R['active']}*{a('a_learners', s)}"),
            ("rev", "Revenue", "m VND", M, lambda s, t, c, p, R: f"={c}{R['units']}*{a('a_price', s)}"),
            ("cogs", "Delivery cost", "m VND", M, lambda s, t, c, p, R: f"=-{c}{R['rev']}*{a('a_cogs', s)}"),
            ("sm", "Sales cost (new clients x CAC)", "m VND", M, lambda s, t, c, p, R: f"=-{c}{R['new']}*{a('a_cac', s)}"),
        ],
        "B": [
            ("units", "Learners enrolled", "learners", N, lambda s, t, c, p, R: f"={a('b_learners', s)}" if t == 0 else f"={p}{R['units']}*(1+{a('b_g', s)})"),
            ("gross", "Gross tuition", "m VND", M, lambda s, t, c, p, R: f"={c}{R['units']}*{a('b_price', s)}"),
            ("refund", "Job-guarantee refunds", "m VND", M, lambda s, t, c, p, R: f"=-{c}{R['gross']}*(1-{a('b_place', s)})*{a('b_refund', s)}"),
            ("rev", "Revenue (net of refunds)", "m VND", M, lambda s, t, c, p, R: f"={c}{R['gross']}+{c}{R['refund']}"),
            ("cogs", "Delivery cost", "m VND", M, lambda s, t, c, p, R: f"=-{c}{R['gross']}*{a('b_cogs', s)}"),
            ("sm", "Marketing cost (learners x CAC)", "m VND", M, lambda s, t, c, p, R: f"=-{c}{R['units']}*{a('b_cac', s)}"),
        ],
        "C": [
            ("new", "New institutions", "institutions", N, lambda s, t, c, p, R: f"={a('c_new', s)}" if t == 0 else f"={p}{R['new']}*(1+{a('c_new_g', s)})"),
            ("active", "Active institutions", "institutions", M1, lambda s, t, c, p, R: f"={c}{R['new']}" if t == 0 else f"={c}{R['new']}+{p}{R['active']}*{a('c_ret', s)}"),
            ("units", "Paid seats", "seats", N, lambda s, t, c, p, R: f"={c}{R['active']}*{a('c_seats', s)}"),
            ("rev", "Revenue (recurring subscriptions)", "m VND", M, lambda s, t, c, p, R: f"={c}{R['units']}*{a('c_price', s)}"),
            ("cogs", "Hosting, content, support", "m VND", M, lambda s, t, c, p, R: f"=-{c}{R['rev']}*{a('c_cogs', s)}"),
            ("sm", "Sales cost (new institutions x CAC)", "m VND", M, lambda s, t, c, p, R: f"=-{c}{R['new']}*{a('c_cac', s)}"),
        ],
    }
    prefix = {"A": "a", "B": "b", "C": "c"}
    common = [
        ("gp", "Gross profit", "m VND", M, lambda s, t, c, p, R, x: f"={c}{R['rev']}+{c}{R['cogs']}"),
        ("gm", "Gross margin", "%", P, lambda s, t, c, p, R, x: f"=IF({c}{R['rev']}=0,0,{c}{R['gp']}/{c}{R['rev']})"),
        ("fixed", "Fixed costs", "m VND", M, lambda s, t, c, p, R, x: f"=-{a(x + '_fixed', s)}*(1+{a('opex_growth', s)})^{t}"),
        ("ebitda", "Operating cash flow (EBITDA proxy)", "m VND", M, lambda s, t, c, p, R, x: f"={c}{R['gp']}+{c}{R['sm']}+{c}{R['fixed']}"),
        ("build", "Upfront build", "m VND", M, lambda s, t, c, p, R, x: f"=-{a(x + '_build', s)}" if t == 0 else "=0"),
        ("ncf", "Net cash flow", "m VND", M, lambda s, t, c, p, R, x: f"={c}{R['ebitda']}+{c}{R['build']}"),
        ("cum", "Cumulative net cash flow", "m VND", M, lambda s, t, c, p, R, x: f"={c}{R['ncf']}" if t == 0 else f"={p}{R['cum']}+{c}{R['ncf']}"),
        ("cash", "Cash left from the ticket", "m VND", M, lambda s, t, c, p, R, x: f"={a('ticket', s)}+{c}{R['cum']}"),
    ]

    for m, title in MODELS.items():
        ws.cell(row=r, column=1, value=title).font = BOLD
        for j in range(1, 12):
            ws.cell(row=r, column=j).fill = BAND_FILL
        r += 1
        hdr(ws, r, ["Line item", "Unit"] + [f"{s[:4]}. Y{y}" if s != "Base" else f"Base Y{y}" for s in SCEN for y in (1, 2, 3)])
        r += 1
        R = {}
        lines = [(k, lab, u, f, (lambda fn: (lambda s, t, c, p, R, x: fn(s, t, c, p, R)))(fn)) for k, lab, u, f, fn in specs[m]] + common
        for k, _, _, _, _ in lines:
            R[k] = r
            r += 1
        for k, lab, unit, fmt, fn in lines:
            row = R[k]
            ws.cell(row=row, column=1, value=lab).font = BOLD if k in ("rev", "ebitda", "ncf", "cum") else BLACK
            ws.cell(row=row, column=2, value=unit).font = BLACK
            for s in SCEN:
                cols = PCOL[s]
                for t, col in enumerate(cols):
                    prev = cols[t - 1] if t else None
                    cell = ws[f"{col}{row}"]
                    cell.value = fn(s, t, col, prev, R, prefix[m])
                    cell.font = GREEN if fn(s, t, col, prev, R, prefix[m]).startswith("=Assumptions") or fn(s, t, col, prev, R, prefix[m]).startswith("=-Assumptions") else BLACK
                    cell.number_format = fmt
                    if k in ("rev", "ebitda", "cum"):
                        cell.border = TOP
        r += 1
        out[m] = R
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 12
    for i in range(3, 12):
        ws.column_dimensions[get_column_letter(i)].width = 11
    ws.freeze_panes = "C4"
    return out


def summary(wb, prow, arow):
    ws = wb.create_sheet("Scenario_Summary")
    ws["A1"] = "Scenario summary: payback, ROI and funding need"
    ws["A1"].font = TITLE
    ws["A2"] = "Payback = years until cumulative net cash flow turns positive. Cash ROI = cumulative net cash flow / ticket. ROI incl. exit adds year-3 revenue x exit multiple."
    ws["A2"].font = NOTE
    hdr(ws, 4, ["Model", "Scenario", "Revenue Y3", "Gross margin Y3", "Operating cash flow Y3", "Cumulative net cash flow (3 yrs)", "Peak funding need", "Fits VND 5bn ticket?", "Payback", "Exit value", "3-year ROI incl. exit", "3-year cash ROI (no exit)"])
    rows = {}
    r = 5
    for m, title in MODELS.items():
        R = prow[m]
        x = {"A": "a", "B": "b", "C": "c"}[m]
        for s in SCEN:
            c1, c2, c3 = PCOL[s]
            q = "Projections!"
            ws.cell(row=r, column=1, value=title.split(" - ")[1]).font = BOLD
            ws.cell(row=r, column=2, value=s).font = BLACK
            f = {
                3: (f"={q}{c3}{R['rev']}", M),
                4: (f"={q}{c3}{R['gm']}", P),
                5: (f"={q}{c3}{R['ebitda']}", M),
                6: (f"={q}{c3}{R['cum']}", M),
                7: (f"=-MIN(0,{q}{c1}{R['cum']},{q}{c2}{R['cum']},{q}{c3}{R['cum']})", M),
                8: (f'=IF(G{r}<=Assumptions!${ACOL[s]}${arow["ticket"]},"Yes","No - needs more capital")', None),
                9: (f'=IF({q}{c1}{R["cum"]}>=0,0,IF({q}{c2}{R["cum"]}>=0,1+(-{q}{c1}{R["cum"]})/{q}{c2}{R["ncf"]},IF({q}{c3}{R["cum"]}>=0,2+(-{q}{c2}{R["cum"]})/{q}{c3}{R["ncf"]},"> 3 yrs")))', Y),
                10: (f"=MAX(0,C{r})*Assumptions!${ACOL[s]}${arow[x + '_mult']}", M),
                11: (f"=(F{r}+J{r})/Assumptions!${ACOL[s]}${arow['ticket']}", P),
                12: (f"=F{r}/Assumptions!${ACOL[s]}${arow['ticket']}", P),
            }
            for col, (formula, fmt) in f.items():
                c = ws.cell(row=r, column=col, value=formula)
                c.font = GREEN if col in (3, 4, 5, 6) else BLACK
                if fmt:
                    c.number_format = fmt
                c.alignment = Alignment(horizontal="right")
            rows[(m, s)] = r
            r += 1
        r += 1
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 14
    for i in range(3, 13):
        ws.column_dimensions[get_column_letter(i)].width = 15
    ws.column_dimensions["H"].width = 22
    ws.row_dimensions[4].height = 42
    return rows


def scorecard(wb, srow, metrics):
    ws = wb.create_sheet("Scorecard")
    ws["A1"] = "Weighted Investment Scorecard (1 = weak, 5 = strong)"
    ws["A1"].font = TITLE
    ws["A2"] = "Scores are blue inputs with a written rationale, except 'Margin & recurring cash flow', which is computed from the Base-case gross margin. Weights must sum to 100%."
    ws["A2"].font = NOTE
    hdr(ws, 4, ["Criterion", "Weight", "Model A score", "Model B score", "Model C score", "Rationale"])
    base = {m: srow[(m, "Base")] for m in "ABC"}
    criteria = [
        ("Market size & growth", 0.25, [4, 3, 3],
         f"A: corporate training ~USD 747m growing ~8.5%/yr; tech pay doubles from 0-1 to 2-4 yrs ({metrics['tech_salary_entry']:.0f} to {metrics['tech_salary_mid']:.0f}m VND), so employers gain from upskilling juniors. B: real demand from career switchers, but only {metrics['tech_entry_level_share']:.0%} of tech postings hire at 0-1 yr. C: EdTech ~USD 1.1bn growing ~12%/yr, but assessment SaaS is a narrow slice of it."),
        ("Margin & recurring cash flow", 0.25, None,
         "Computed: 1 + 4 x (Base gross margin Y3 - 30%) / (80% - 30%), rounded and capped to 1-5. C adds recurring subscriptions; B depends on new enrolments every cohort."),
        ("Leverage of a tech group's ecosystem", 0.20, [5, 2, 4],
         "A: a tech group's own subsidiaries and enterprise clients are ready buyers for Data/Cloud/AI upskilling. B: little synergy beyond brand. C: the group's university and enterprise channels can distribute the platform."),
        ("Price competition & marketing risk", 0.15, [4, 2, 3],
         "Scored so that 5 = lowest risk. B competes on consumer ads and job guarantees with many bootcamps. A sells through relationships. C faces global platforms (Coursera, Udemy Business) on price."),
        ("Scalability", 0.15, [3, 2, 5],
         "A and B scale with trainers and classrooms. C scales with software at high gross margin once the platform is built."),
    ]
    r = 5
    first = r
    for name, w, scores, why in criteria:
        ws.cell(row=r, column=1, value=name).font = BOLD
        c = ws.cell(row=r, column=2, value=w)
        c.font = BLUE
        c.number_format = '0%'
        for j, m in enumerate("ABC", start=3):
            if scores is None:
                c = ws.cell(row=r, column=j, value=f"=MAX(1,MIN(5,ROUND(1+4*(Scenario_Summary!D{base[m]}-0.3)/(0.8-0.3),0)))")
                c.font = GREEN
            else:
                c = ws.cell(row=r, column=j, value=scores[j - 3])
                c.font = BLUE
            c.number_format = '0'
            c.alignment = Alignment(horizontal="center")
        c = ws.cell(row=r, column=6, value=why)
        c.font = NOTE
        c.alignment = WRAP
        ws.row_dimensions[r].height = 64
        r += 1
    last = r - 1
    ws.cell(row=r, column=1, value="Weight check").font = BOLD
    c = ws.cell(row=r, column=2, value=f"=SUM(B{first}:B{last})")
    c.number_format = '0%'
    r += 1
    ws.cell(row=r, column=1, value="Weighted score (out of 5)").font = BOLD
    for j, col in enumerate("CDE", start=3):
        c = ws.cell(row=r, column=j, value=f"=SUMPRODUCT($B${first}:$B${last},{col}{first}:{col}{last})")
        c.font = BOLD
        c.number_format = '0.00'
        c.alignment = Alignment(horizontal="center")
        c.fill = KEY_FILL
    total = r
    r += 1
    ws.cell(row=r, column=1, value="Rank").font = BOLD
    for j, col in enumerate("CDE", start=3):
        c = ws.cell(row=r, column=j, value=f"=RANK({col}{total},$C${total}:$E${total})")
        c.alignment = Alignment(horizontal="center")
    r += 1
    ws.cell(row=r, column=1, value="Base-case cash ROI, no exit (link)").font = BOLD
    for j, m in enumerate("ABC", start=3):
        c = ws.cell(row=r, column=j, value=f"=Scenario_Summary!L{base[m]}")
        c.font = GREEN
        c.number_format = P
        c.alignment = Alignment(horizontal="center")
    r += 1
    ws.cell(row=r, column=1, value="Base-case ROI incl. exit (link)").font = BOLD
    for j, m in enumerate("ABC", start=3):
        c = ws.cell(row=r, column=j, value=f"=Scenario_Summary!K{base[m]}")
        c.font = GREEN
        c.number_format = P
        c.alignment = Alignment(horizontal="center")
    r += 1
    ws.cell(row=r, column=1, value="Base-case payback (link)").font = BOLD
    for j, m in enumerate("ABC", start=3):
        c = ws.cell(row=r, column=j, value=f"=Scenario_Summary!I{base[m]}")
        c.font = GREEN
        c.number_format = Y
        c.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 10
    for col in "CDE":
        ws.column_dimensions[col].width = 15
    ws.column_dimensions["F"].width = 90
    ws["C4"].comment = Comment("Model A - B2B Corporate Upskilling", "Tran Anh Nguyet")
    ws["D4"].comment = Comment("Model B - B2C Career Bootcamp", "Tran Anh Nguyet")
    ws["E4"].comment = Comment("Model C - B2B2C Assessment & Micro-learning SaaS", "Tran Anh Nguyet")


def main():
    metrics = json.loads((RESULTS / "headline_metrics.json").read_text(encoding="utf-8"))
    OUT.parent.mkdir(exist_ok=True)
    wb = Workbook()
    readme(wb, metrics)
    market(wb, metrics)
    arow = assumptions(wb)
    prow = projections(wb, arow)
    srow = summary(wb, prow, arow)
    scorecard(wb, srow, metrics)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
    wb.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
