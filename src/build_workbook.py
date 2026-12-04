"""Build the Excel workbook: Part 1 data and scoring, Part 2 hurdle model with live formulas.

Usage: python src/build_workbook.py  ->  model/VN_Tech_Workforce_Screening_EN.xlsx
Inputs in blue, cross-sheet links in green, formulas in black, key assumptions shaded yellow.
"""
from pathlib import Path

import duckdb
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

from config import CRITERIA, FIT, RUBRIC, WEIGHTS
from xl_layout import polish
from hurdle import INPUTS, SCENARIOS, TRACKS, base, model, tornado

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "model" / "VN_Tech_Workforce_Screening_EN.xlsx"

F = "Arial"
BLUE, GREEN, BLACK, GREY = "0000FF", "008000", "000000", "666666"
HEAD = PatternFill("solid", fgColor="1F3A5F")
SUB = PatternFill("solid", fgColor="E8EEF5")
KEY = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(bottom=thin)


def font(color=BLACK, bold=False, size=10, italic=False):
    return Font(name=F, color=color, bold=bold, size=size, italic=italic)


def title(ws, text, note=None):
    ws["A1"] = text
    ws["A1"].font = font(bold=True, size=14)
    if note:
        ws["A2"] = note
        ws["A2"].font = font(GREY, italic=True)
        ws["A2"].alignment = Alignment(wrap_text=False)


def header(ws, row, labels, col=1):
    for i, h in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=h)
        c.font = font("FFFFFF", bold=True)
        c.fill = HEAD
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 30


def widths(ws, w):
    for i, x in enumerate(w, start=1):
        ws.column_dimensions[L(i)].width = x


def q(sql):
    return duckdb.sql(sql).df()


wb = Workbook()

# ---------------------------------------------------------------- Read me
ws = wb.active
ws.title = "Read me"
title(ws, "Vietnam tech workforce screening — workbook guide")
lines = [
    ("Question", "Which technology skill segments should a hypothetical technology group prioritise for a workforce-development pilot, and what incremental hiring value per hire would be required to justify it?"),
    ("Part 1", "Market screen of 2025-2026 Vietnamese job postings (Tinix Vietnamese Job Descriptions, CC BY-NC 4.0). Sheets: Data quality, Family metrics, Scoring, Robustness, Trend."),
    ("Part 2", "Hurdle model per 100 participants for two tracks. Sheets: Inputs, Engine, Hurdle, Cash flow, Scenarios, Sensitivity, Value check, KPIs."),
    ("Not a forecast", "Part 2 asks how much value each hire must create (the hurdle) and compares it with a value estimate built from inputs that still need validation. It does not predict that the pilot will succeed."),
    ("Units", "Money in million VND (M VND). Shares as fractions shown in %. 'Per hire' = per pilot graduate who fills a junior opening the group would otherwise fill externally."),
    ("Colours", "Blue = input you can change (Inputs sheet). Green = link to another sheet. Black = formula. Yellow fill = key assumption to validate first."),
    ("Input tags", "Data = measured in Part 1; Benchmark = published figure; Assumption = judgement to validate; Design = choice the programme owner controls."),
    ("Company vs programme view", "Company BCR counts only the group's cost. Programme BCR counts every party's cost (e.g. a partner paying part of the allowance). Cost moved to a partner does not disappear."),
    ("Timing", "Measured from programme start: costs at the programme midpoint, benefits 6 months after the programme ends, both discounted at the annual rate in Inputs. The Cash flow sheet applies the same timing to three cohorts run back to back."),
    ("Legal note", "The 3-month base length is modelled as a design constraint for an on-the-job training arrangement (Labour Code 2019, Art. 61: practice periods up to 3 months; trainees who take part in work are paid as agreed). The actual legal classification and pay must be validated before implementation; this workbook is not legal advice."),
    ("Context", "The group is hypothetical. Company-specific parameters are assumptions, tagged in the Inputs sheet so that they can be replaced with internal data."),
]
for i, (k, v) in enumerate(lines, start=4):
    ws.cell(row=i, column=1, value=k).font = font(bold=True)
    c = ws.cell(row=i, column=2, value=v)
    c.font = font()
    c.alignment = Alignment(wrap_text=True, vertical="top")
widths(ws, [24, 110])

# ---------------------------------------------------------------- Data quality
ws = wb.create_sheet("Data quality")
title(ws, "Cleaning steps and checks", "Source: Tinix Vietnamese Job Descriptions (Hugging Face, 2026), 2022-2026 postings")
qual = q(f"SELECT * FROM '{(ROOT / 'data/processed/quality.csv').as_posix()}'")
header(ws, 4, ["Metric", "Value"])
names = {"raw_rows": "Rows in the raw file", "exact_duplicates_removed": "Exact duplicates removed (same title, company, location, description)",
         "reposts_flagged": "Reposts flagged (same company and title in the same year)", "clean_rows": "Rows after cleaning",
         "salary_missing_share": "Salary missing or unparseable (clean rows)", "experience_missing_share": "Experience missing (clean rows)"}
for i, r in enumerate(qual.itertuples(), start=5):
    ws.cell(row=i, column=1, value=names.get(r.metric, r.metric)).font = font()
    c = ws.cell(row=i, column=2, value=float(r.value))
    c.font = font()
    c.number_format = "0.0%" if "share" in r.metric else "#,##0"
r0 = 5 + len(qual) + 1
ws.cell(row=r0, column=1, value="Tech postings by year and source (reposts removed)").font = font(bold=True)
tby = q(f"SELECT * FROM '{(ROOT / 'data/processed/tech_by_year_source.csv').as_posix()}'")
header(ws, r0 + 1, ["Year", "Source (inferred from category taxonomy)", "All postings", "Tech postings"])
for i, r in enumerate(tby.itertuples(), start=r0 + 2):
    for j, v in enumerate([str(r.year), r.source_style, int(r.all_postings), int(r.tech_postings)], start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.font = font()
        if j > 2:
            c.number_format = "#,##0"
r1 = r0 + 3 + len(tby)
aud = q(f"SELECT avg((lower(is_tech_correct::VARCHAR)='true')::INT) t, avg((lower(family_correct::VARCHAR)='true')::INT) f, count(*) n FROM read_csv('{(ROOT / 'results/audit_sample_100.csv').as_posix()}', all_varchar=true)")
ws.cell(row=r1, column=1, value="Manual audit of 100 random postings (before the fixes it led to)").font = font(bold=True)
for k, (lab, val) in enumerate([("Correctly identified as tech", aud.t[0]), ("Assigned to the right family", aud.f[0])], start=1):
    ws.cell(row=r1 + k, column=1, value=lab).font = font()
    c = ws.cell(row=r1 + k, column=2, value=float(val))
    c.font = font()
    c.number_format = "0%"
ws.cell(row=r1 + 3, column=1, value="Errors found (e.g. 'Ba Vì' matched BA, 'Factory' matched CTO, 'Cloud Pot' restaurant matched cloud) were fixed in the SQL rules; see results/audit_sample_100.csv.").font = font(GREY, italic=True)
widths(ws, [62, 40, 14, 14])

# ---------------------------------------------------------------- Family metrics
fam = q(f"SELECT * FROM '{(ROOT / 'results/family_scores.csv').as_posix()}' ORDER BY rank_Base")
n = len(fam)
ws = wb.create_sheet("Family metrics")
title(ws, "Role-family metrics, 2025-2026 postings (reposts removed)", "One family = one training programme. Leadership and unspecified postings are excluded.")
cols = ["Role family", "Postings", "Companies", "Entry share (<=1 yr)", "Salary disclosed", "n salary 2-4 yrs", "Median salary 2-4 yrs (M VND)",
        "n salary <=1 yr", "Median salary <=1 yr (M VND)", "Transferability", "Top skill groups", "Hanoi share",
        "Rubric: assessable", "Rubric: prerequisites", "Rubric: practice cost", "Buildability (1-5)", "Strategic fit", "Fit note"]
header(ws, 4, cols)
FM0 = 5
for i, r in enumerate(fam.itertuples(), start=FM0):
    rub = RUBRIC[r.role_family]
    vals = [r.role_family, int(r.postings), int(r.companies), r.entry_share, r.salary_disclosed, int(r.n_salary_mid), r.median_salary_mid,
            int(r.n_salary_entry), r.median_salary_entry, r.transferability, r.top_skills, r.hanoi_share, rub[0], rub[1], rub[2],
            f"=1+(M{i}+N{i}+O{i})*4/6", FIT[r.role_family][0], FIT[r.role_family][1]]
    for j, v in enumerate(vals, start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.font = font(BLUE if j in (13, 14, 15) else BLACK)
        fmt = {2: "#,##0", 3: "#,##0", 4: "0%", 5: "0%", 6: "#,##0", 7: "0.0", 8: "#,##0", 9: "0.0", 10: "0.0%", 12: "0%", 16: "0.00"}.get(j)
        if fmt:
            c.number_format = fmt
        if j == 6 and v < 20:
            c.fill = PatternFill("solid", fgColor="FCE4D6")
FM1 = FM0 + n - 1
ws.cell(row=FM1 + 2, column=1, value="Orange n = fewer than 20 salaried postings: treat the pay signal as weak. Rubric (blue) is a 0-2 judgement on three questions; buildability = 1 + sum x 4/6.").font = font(GREY, italic=True)
widths(ws, [34, 9, 10, 10, 10, 9, 11, 9, 11, 11, 60, 9, 10, 11, 10, 11, 12, 60])
ws.freeze_panes = "B5"

# ---------------------------------------------------------------- Scoring (live formulas)
ws = wb.create_sheet("Scoring")
title(ws, "Scoring: min-max normalised criteria (0-100) and weighted totals", "Change the blue weights to test your own view; ranks update.")
header(ws, 4, ["Weight set"] + CRITERIA + ["Sum"])
for i, (k, w) in enumerate(WEIGHTS.items(), start=5):
    ws.cell(row=i, column=1, value=k).font = font(bold=True)
    for j, x in enumerate(w, start=2):
        c = ws.cell(row=i, column=j, value=x)
        c.font = font(BLUE)
        c.number_format = "0%"
    ws.cell(row=i, column=7, value=f"=SUM(B{i}:F{i})").number_format = "0%"
W0 = 5
S0 = 13
cols = ["Role family", "Strategic fit"] + [f"{c} (0-100)" for c in CRITERIA] + [f"Total: {k}" for k in WEIGHTS] + [f"Rank: {k}" for k in WEIGHTS]
header(ws, S0 - 1, cols)
src = {  # criterion -> column in Family metrics
    "Demand": ("B", True), "Entry openness": ("D", False), "Pay signal": ("G", False),
    "Transferability": ("J", False), "Buildability": ("P", False)}
fm = "'Family metrics'!"
for i in range(n):
    r, fr = S0 + i, FM0 + i
    ws.cell(row=r, column=1, value=f"={fm}A{fr}").font = font(GREEN)
    ws.cell(row=r, column=2, value=f"={fm}Q{fr}").font = font(GREEN)
    for j, crit in enumerate(CRITERIA, start=3):
        col, log = src[crit]
        rng = f"{fm}${col}${FM0}:${col}${FM1}"
        if log:
            f_ = f"=(LN({fm}{col}{fr})-LN(MIN({rng})))/(LN(MAX({rng}))-LN(MIN({rng})))*100"
        else:
            f_ = f"=({fm}{col}{fr}-MIN({rng}))/(MAX({rng})-MIN({rng}))*100"
        c = ws.cell(row=r, column=j, value=f_)
        c.number_format = "0"
    for k in range(len(WEIGHTS)):
        wr = W0 + k
        c = ws.cell(row=r, column=8 + k, value=f"=SUMPRODUCT(C{r}:G{r},$B${wr}:$F${wr})")
        c.number_format = "0.0"
        tc = L(8 + k)
        c = ws.cell(row=r, column=13 + k, value=f"=RANK({tc}{r},${tc}${S0}:${tc}${S0 + n - 1})")
        c.number_format = "0"
ws.cell(row=S0 + n + 1, column=1, value="Demand uses log(postings) so the largest family does not dominate. Strategic fit is a gate applied after scoring: Non-core families are not candidates even if they rank high.").font = font(GREY, italic=True)
widths(ws, [34, 12] + [11] * 15)
ws.freeze_panes = f"C{S0}"

# ---------------------------------------------------------------- Robustness
rob = q(f"SELECT * FROM '{(ROOT / 'results/rank_robustness.csv').as_posix()}'")
boot = q(f"SELECT * FROM '{(ROOT / 'results/rank_bootstrap.csv').as_posix()}'")
ws = wb.create_sheet("Robustness")
title(ws, "How stable is the Base ranking?", "Each column re-scores the families on a different sample. Bootstrap: 300 resamples of employers (company clusters).")
rc = list(rob.columns)
header(ws, 4, rc + ["Bootstrap p05", "Bootstrap median", "Bootstrap p95", "P(top 3)", "P(top 5)"])
for i, r in enumerate(rob.itertuples(index=False), start=5):
    b = boot[boot.role_family == r[0]].iloc[0]
    vals = list(r) + [b.rank_p05, b.rank_median, b.rank_p95, b.p_top3, b.p_top5]
    for j, v in enumerate(vals, start=1):
        c = ws.cell(row=i, column=j, value=v if j == 1 else float(v))
        c.font = font()
        c.number_format = "0%" if j > len(rc) + 3 else "0"
widths(ws, [34] + [13] * (len(rc) + 4))
ws.freeze_panes = "B5"

# ---------------------------------------------------------------- Trend
ws = wb.create_sheet("Trend")
title(ws, "Trend inside one consistent source (Source D, 2022-2025)", "Only one source is used so that changes in the source mix cannot create a trend.")
pp = (ROOT / "data/processed/postings.parquet").as_posix()
fams = list(RUBRIC)
sh = q(f"""SELECT role_family, year, count(*) n FROM '{pp}' WHERE NOT is_repost AND source_style='Source D (single label)' AND year<=2025
           AND role_family IN ({','.join("'" + f + "'" for f in fams)}) GROUP BY ALL""")
piv = sh.pivot(index="role_family", columns="year", values="n").fillna(0)
years = list(piv.columns)
header(ws, 4, ["Role family"] + [f"{y} postings" for y in years] + [f"{y} share" for y in years])
T0 = 5
for i, (f_, row) in enumerate(piv.sort_values(years[-1], ascending=False).iterrows(), start=T0):
    ws.cell(row=i, column=1, value=f_).font = font()
    for j, y in enumerate(years):
        c = ws.cell(row=i, column=2 + j, value=int(row[y]))
        c.font = font(BLUE)
        cl = L(2 + j)
        c = ws.cell(row=i, column=2 + len(years) + j, value=f"={cl}{i}/SUM({cl}${T0}:{cl}${T0 + len(piv) - 1})")
        c.number_format = "0.0%"
r2 = T0 + len(piv) + 2
ws.cell(row=r2, column=1, value="Entry-level (<=1 yr) share of postings, same source").font = font(bold=True)
es = q(f"""SELECT role_family, year, count(*) n, count(*) FILTER (WHERE exp_years<=1) e FROM '{pp}'
           WHERE NOT is_repost AND exp_years IS NOT NULL AND source_style='Source D (single label)' AND year<=2025
           AND role_family IN ('Backend & full-stack development','Software testing') GROUP BY ALL ORDER BY ALL""")
header(ws, r2 + 1, ["Role family", "Year", "Postings", "Entry-level postings", "Entry share"])
for i, r in enumerate(es.itertuples(), start=r2 + 2):
    for j, v in enumerate([r.role_family, str(r.year), int(r.n), int(r.e)], start=1):
        ws.cell(row=i, column=j, value=v).font = font(BLUE if j > 2 else BLACK)
    ws.cell(row=i, column=5, value=f"=D{i}/C{i}").number_format = "0.0%"
widths(ws, [34] + [12] * 10)

# ---------------------------------------------------------------- Inputs
ws = wb.create_sheet("Inputs")
title(ws, "Part 2 inputs (per 100 participants, M VND)", "Change base values (blue) to test your own view. Low/high feed the Sensitivity sheet.")
header(ws, 4, ["Input", "Unit", "Tag", "Backend low", "Backend base", "Backend high", "Testing low", "Testing base", "Testing high", "Basis / source"])
IN0 = 5
inrow = {}
keyset = {"ramp_pilot", "attrition_pilot", "absorption", "allowance", "completion", "pass_rate", "cph_months"}
for i, (k, (unit, b, t, kind, basis)) in enumerate(INPUTS.items(), start=IN0):
    inrow[k] = i
    ws.cell(row=i, column=1, value=k).font = font(bold=True)
    ws.cell(row=i, column=2, value=unit).font = font()
    ws.cell(row=i, column=3, value=kind).font = font()
    for j, v in enumerate(list(b) + list(t), start=4):
        c = ws.cell(row=i, column=j, value=v)
        c.font = font(BLUE)
        c.number_format = "0%" if unit.startswith("share") or unit == "per year" else "#,##0.0#"
        if k in keyset and j in (5, 8):
            c.fill = KEY
    c = ws.cell(row=i, column=10, value=basis)
    c.font = font()
    c.alignment = Alignment(wrap_text=True, vertical="top")
widths(ws, [20, 24, 11, 9, 9, 9, 9, 9, 9, 100])
for r in range(5, ws.max_row + 1):          # small gap between the last number column and the source text
    ws.cell(row=r, column=10).alignment = Alignment(indent=1)
ws.freeze_panes = "D5"
BASECOL = {0: "E", 1: "H"}
LOWCOL = {0: "D", 1: "G"}
HIGHCOL = {0: "F", 1: "I"}

# ---------------------------------------------------------------- Engine
ws = wb.create_sheet("Engine")
title(ws, "Calculation engine: one row per case", "Every case recomputes the full model. Hurdle, Cash flow, Scenarios and Sensitivity read from here.")
keys = list(INPUTS)
CALC = [
    ("loaded_salary", "{entry_salary}*(1+{on_cost})", "0.00"),
    ("mentor_cost_pm", "{mentor_time}/{mentor_ratio}*{mentor_gross}*(1+{on_cost})", "0.00"),
    ("cost_fixed", "{curriculum}/{cohorts}+{pm_fte}*{pm_gross}*(1+{on_cost})*{months}", "#,##0.0"),
    ("cost_per_participant", "{months}*({allowance}+{mentor_cost_pm}+{tools})", "#,##0.00"),
    ("cost_pv_factor", "1/(1+{discount_rate})^(({months}/2)/12)", "0.000"),
    ("cost_programme", "({cost_fixed}+{participants}*{cost_per_participant})*{cost_pv_factor}", "#,##0"),
    ("cost_partner", "{participants}*{months}*{allowance}*{partner_share}*{cost_pv_factor}", "#,##0"),
    ("cost_company", "{cost_programme}-{cost_partner}", "#,##0"),
    ("conversion", "{completion}*{pass_rate}*{accept_rate}*(1-{junior_shock})", "0.0%"),
    ("hires", "{participants}*{conversion}", "0.0"),
    ("absorbed_hires", "{hires}*{absorption}", "0.0"),
    ("v_recruit", "{cph_months}*{entry_salary}", "0.00"),
    ("v_ramp", "({ramp_external}-{ramp_pilot})*{ramp_gap}*{loaded_salary}", "0.00"),
    ("replacement_cost", "{v_recruit}+{ramp_external}*{ramp_gap}*{loaded_salary}", "0.00"),
    ("v_risk", "({attrition_external}-{attrition_pilot})*{replacement_cost}", "0.00"),
    ("benefit_pv_factor", "1/(1+{discount_rate})^(({months}+6)/12)", "0.000"),
    ("value_per_hire", "({v_recruit}+{v_ramp}+{v_risk})*{benefit_pv_factor}", "0.00"),
    ("hurdle_per_hire", "{cost_company}/{absorbed_hires}", "0.00"),
    ("hurdle_months_salary", "{hurdle_per_hire}/{loaded_salary}", "0.00"),
    ("bcr_company", "{value_per_hire}/{hurdle_per_hire}", "0.00"),
    ("bcr_programme", "{value_per_hire}*{absorbed_hires}/{cost_programme}", "0.00"),
    ("hires_needed", "{cost_company}/{value_per_hire}", "0.0"),
    ("max_allowance", "(({value_per_hire}*{absorbed_hires}/{cost_pv_factor}-{cost_fixed})/{participants}-({cost_per_participant}-{months}*{allowance}))/{months}", "0.00"),
    ("needed_ramp_saving", "({hurdle_per_hire}/{benefit_pv_factor}-{v_recruit}-{v_risk})/({ramp_gap}*{loaded_salary})", "0.00"),
]
allcols = ["case", "track", "label"] + keys + [c[0] for c in CALC]
colof = {name: L(i + 1) for i, name in enumerate(allcols)}
header(ws, 4, allcols)
erow = [5]
cases = {}


def add_case(case, track, label, overrides=None):
    """overrides: name -> 'low' | 'high' | number | ('same', other_input)"""
    r = erow[0]
    erow[0] += 1
    overrides = overrides or {}
    ws.cell(row=r, column=1, value=case).font = font()
    ws.cell(row=r, column=2, value=list(TRACKS)[track]).font = font()
    ws.cell(row=r, column=3, value=label).font = font()
    for k in keys:
        col = colof[k]
        o = overrides.get(k)
        if o is None:
            v, fc = f"=Inputs!${BASECOL[track]}${inrow[k]}", GREEN
        elif o == "low":
            v, fc = f"=Inputs!${LOWCOL[track]}${inrow[k]}", GREEN
        elif o == "high":
            v, fc = f"=Inputs!${HIGHCOL[track]}${inrow[k]}", GREEN
        elif isinstance(o, tuple):
            v, fc = f"={colof[o[1]]}{r}", BLACK
        else:
            v, fc = o, BLUE
        c = ws[f"{col}{r}"]
        c.value = v
        c.font = font(fc)
    for name, expr, fmt in CALC:
        f_ = "=" + expr.format(**{k: f"{colof[k]}{r}" for k in colof})
        c = ws[f"{colof[name]}{r}"]
        c.value = f_
        c.number_format = fmt
    cases[case] = r
    return r


for t in TRACKS.values():
    add_case(f"base_{t}", t, "Base")
SCEN_ID = {}   # short, language-neutral case codes for the scenario rows (KB = kịch bản)
for t in TRACKS.values():
    for s in SCENARIOS:
        if s != "Base":
            SCEN_ID[(t, s)] = f"KB_{len(SCEN_ID) + 1:02d}"
for t in TRACKS.values():
    for s, ov in SCENARIOS.items():
        if s == "Base":
            continue
        o2 = {}
        for k, v in ov.items():
            o2[k] = ("same", "ramp_external") if (k == "ramp_pilot" and v is None) else ("high" if v is None else v)
        add_case(SCEN_ID[(t, s)], t, s, o2)
TOR = {}
for t in TRACKS.values():
    TOR[t] = tornado(t)
    for k, lo, hi, _, _ in TOR[t]:
        add_case(f"sens_{t}_{k}_low", t, f"{k} low", {k: "low"})
        add_case(f"sens_{t}_{k}_high", t, f"{k} high", {k: "high"})
widths(ws, [34, 30, 34] + [11] * (len(allcols) - 3))
ws.freeze_panes = "D5"


def eng(case, name):
    return f"=Engine!{colof[name]}{cases[case]}"


# ---------------------------------------------------------------- Hurdle
ws = wb.create_sheet("Hurdle")
title(ws, "Hurdle per 100 participants (base inputs)", "Hurdle = the value each absorbed hire must create for the company to break even. BCR = value per hire / hurdle.")
header(ws, 4, ["Line", "Backend & full-stack + AI module", "Software testing + BA pathway", "Unit"])
rows = [
    ("Programme cost (all parties, PV)", "cost_programme", "#,##0", "M VND"),
    ("  of which paid by a partner", "cost_partner", "#,##0", "M VND"),
    ("Cost to the group (PV)", "cost_company", "#,##0", "M VND"),
    ("Cost per participant (variable)", "cost_per_participant", "#,##0.0", "M VND"),
    ("Conversion: participant -> hire", "conversion", "0.0%", "share"),
    ("Hires filling planned openings", "absorbed_hires", "0.0", "people"),
    ("HURDLE: value needed per hire", "hurdle_per_hire", "#,##0.0", "M VND"),
    ("  = months of loaded entry salary", "hurdle_months_salary", "0.0", "months"),
    ("Recruiting cost avoided (PV)", None, "#,##0.0", "M VND"),
    ("Ramp-up saved (PV)", None, "#,##0.0", "M VND"),
    ("Early-attrition risk reduced (PV)", None, "#,##0.0", "M VND"),
    ("ESTIMATED VALUE per hire (PV)", "value_per_hire", "#,##0.0", "M VND"),
    ("BCR, company view", "bcr_company", "0.00", "x"),
    ("BCR, programme view", "bcr_programme", "0.00", "x"),
    ("Hires needed to break even", "hires_needed", "0.0", "people / 100"),
    ("Break-even allowance", "max_allowance", "0.00", "M VND / month"),
    ("Ramp-up saving needed for BCR = 1", "needed_ramp_saving", "0.0", "months"),
]
for i, (lab, name, fmt, unit) in enumerate(rows, start=5):
    ws.cell(row=i, column=1, value=lab).font = font(bold=lab.isupper() or lab.startswith(("HURDLE", "ESTIMATED", "BCR")))
    for t in TRACKS.values():
        r = cases[f"base_{t}"]
        if name:
            v = eng(f"base_{t}", name)
        else:
            part = {"Recruiting": "v_recruit", "Ramp-up": "v_ramp", "Early-attrition": "v_risk"}[lab.split()[0]]
            v = f"=Engine!{colof[part]}{r}*Engine!{colof['benefit_pv_factor']}{r}"
        c = ws.cell(row=i, column=2 + t, value=v)
        c.font = font(GREEN)
        c.number_format = fmt
    ws.cell(row=i, column=4, value=unit).font = font(GREY)
widths(ws, [40, 32, 32, 16])

# ---------------------------------------------------------------- Scenarios
ws = wb.create_sheet("Scenarios")
title(ws, "Stress scenarios (one change at a time from base)", "Partner co-funding changes the company view only; the programme view shows the full economic cost.")
header(ws, 4, ["Scenario", "Backend BCR (company)", "Backend BCR (programme)", "Testing BCR (company)", "Testing BCR (programme)", "What changes"])
what = {
    "Base": "All inputs at base",
    "Partner pays half the allowance (company view)": "partner_share = 50%",
    "Only half the hires fill planned openings": "absorption = 50% (no approved openings for the rest)",
    "Entry-level accessibility shock (data, 2022-25)": "conversion cut by the observed fall in entry-level share: backend -40%, testing -11%",
    "Agency hiring is the alternative": "cost per external hire = 2.6 months of salary (agency 20% x 13 months)",
    "Pilot ramp-up no better than external": "ramp_pilot = ramp_external (the training saves no ramp-up time)",
}
for i, s in enumerate(SCENARIOS, start=5):
    ws.cell(row=i, column=1, value=s).font = font(bold=s == "Base")
    for t in TRACKS.values():
        case = f"base_{t}" if s == "Base" else SCEN_ID[(t, s)]
        for j, name in enumerate(["bcr_company", "bcr_programme"]):
            c = ws.cell(row=i, column=2 + 2 * t + j, value=eng(case, name))
            c.font = font(GREEN)
            c.number_format = "0.00"
    ws.cell(row=i, column=6, value=what[s]).font = font(GREY)
widths(ws, [48, 14, 14, 14, 14, 80])

# ---------------------------------------------------------------- Sensitivity
ws = wb.create_sheet("Sensitivity")
title(ws, "One-way sensitivity of company BCR (tornado data)", "Each input moved to its low and high value with all others at base. Sorted by swing at build time; values are live.")
for t, tname in enumerate(TRACKS):
    c0 = 1 + t * 7
    ws.cell(row=4, column=c0, value=tname).font = font(bold=True)
    header(ws, 5, ["Input", "Low", "High", "BCR at low", "BCR at high", "Swing"], col=c0)
    for i, (k, lo, hi, _, _) in enumerate(TOR[t], start=6):
        ws.cell(row=i, column=c0, value=k).font = font()
        ws.cell(row=i, column=c0 + 1, value=f"=Inputs!{LOWCOL[t]}{inrow[k]}").font = font(GREEN)
        ws.cell(row=i, column=c0 + 2, value=f"=Inputs!{HIGHCOL[t]}{inrow[k]}").font = font(GREEN)
        for j, side in enumerate(["low", "high"]):
            c = ws.cell(row=i, column=c0 + 3 + j, value=eng(f"sens_{t}_{k}_{side}", "bcr_company"))
            c.font = font(GREEN)
            c.number_format = "0.00"
        c = ws.cell(row=i, column=c0 + 5, value=f"=ABS({L(c0 + 4)}{i}-{L(c0 + 3)}{i})")
        c.number_format = "0.00"
widths(ws, [20, 9, 9, 10, 10, 9, 3, 20, 9, 9, 10, 10, 9])

# ---------------------------------------------------------------- Value check
ws = wb.create_sheet("Value check")
title(ws, "Worked example: the three value parts do not overlap (backend, base)", "Each part measures a different economic loss avoided for one hire.")
r = cases["base_0"]
E = lambda name: f"Engine!{colof[name]}{r}"
ex = [
    ("Entry salary (gross, M VND/month)", f"={E('entry_salary')}", "Part 1 data: median advertised salary at <=1 year experience"),
    ("Loaded salary (+ employer insurance)", f"={E('loaded_salary')}", "Cost of one month of a new hire to the group"),
    ("1. Recruiting cost avoided", f"={E('v_recruit')}", "External search cost only: ads, agency fee, recruiter time. No productivity in it."),
    ("2. Ramp-up saved", f"={E('v_ramp')}", "(external ramp - pilot ramp) months x 50% productivity gap x loaded salary: salary paid for work not yet done"),
    ("   Replacement cost of one early leaver", f"={E('replacement_cost')}", "A NEW search + a NEW full ramp-up for the replacement hire (not the original hire's)"),
    ("3. Early-attrition risk reduced", f"={E('v_risk')}", "(external attrition - pilot attrition) x replacement cost: expected replacement avoided"),
    ("Sum before discounting", f"=B7+B8+B10", ""),
    ("Benefit discount factor", f"={E('benefit_pv_factor')}", "Benefits 6 months after the programme ends, discounted at the annual rate"),
    ("Value per hire (PV)", f"=B11*B12", "Must equal Engine value_per_hire"),
    ("Check: difference to Engine", f"=B13-{E('value_per_hire')}", "Should be 0"),
    ("Not counted", "", "Salary differences between levels; employer brand; tester-to-BA pathway (reported, not monetised)"),
]
header(ws, 4, ["Line", "Value", "Why it is separate"])
for i, (a, b, c_) in enumerate(ex, start=5):
    ws.cell(row=i, column=1, value=a).font = font(bold=a[0].isdigit() or a.startswith("Value"))
    c = ws.cell(row=i, column=2, value=b)
    c.font = font(GREEN if "Engine" in b else BLACK)
    c.number_format = "0.000" if "factor" in a else "#,##0.00"
    ws.cell(row=i, column=3, value=c_).font = font(GREY)
widths(ws, [42, 12, 110])

# ---------------------------------------------------------------- KPIs
ws = wb.create_sheet("KPIs")
title(ws, "Pilot gates and KPIs", "Mandatory = stop or redesign if missed. Adjustable = levers the owner can tune between cohorts. Thresholds link to the base model (testing track).")
t = 1
kp = [
    ("Mandatory", "Approved junior openings before intake", "Openings approved by hiring managers (role, timing, location) >= expected hires", eng("base_1", "hires"), "0", "Before start"),
    ("Mandatory", "Baseline and exit skill assessment", "Same test before and after the programme, to separate the programme's effect from intake quality", "Done for 100%", None, "Start and end"),
    ("Mandatory", "Matched comparison group", "External freshers hired in the same period for the same roles, with similar intake test scores", "Defined before intake", None, "Before start"),
    ("Mandatory", "Conversion (participant -> hire)", "completion x pass x acceptance; break-even needs at least this", eng("base_1", "hires_needed") + "/100", "0%", "End of programme"),
    ("Mandatory", "Time to independent work", "Months until the new hire handles routine tasks without a mentor; must beat external hires by", f"=Inputs!H{inrow['ramp_external']}-Inputs!H{inrow['ramp_pilot']}", "0.0", "Months 1-6 after hire"),
    ("Mandatory", "First-year attrition of pilot hires", "Must stay at or below", f"=Inputs!H{inrow['attrition_pilot']}", "0%", "12 months after hire"),
    ("Mandatory", "Actual cost to the group per hire", "Must stay at or below the hurdle", eng("base_1", "hurdle_per_hire"), "#,##0.0", "End of programme"),
    ("Adjustable", "Allowance and partner co-funding", "Break-even allowance at base (company view)", eng("base_1", "max_allowance"), "0.00", "Each cohort"),
    ("Adjustable", "Mentor ratio and time share", "Base participants per mentor", f"=Inputs!H{inrow['mentor_ratio']}", "0", "Each cohort"),
    ("Adjustable", "Programme length", "Base months (3-month cap for on-the-job practice to be validated legally)", f"=Inputs!H{inrow['months']}", "0", "Each cohort"),
    ("Adjustable", "Curriculum reuse", "Cohorts over which design cost is spread", f"=Inputs!H{inrow['cohorts']}", "0", "Yearly"),
]
header(ws, 4, ["Type", "KPI / gate", "Definition", "Threshold (testing base)", "When"])
for i, (typ, k, d, v, fmt, when) in enumerate(kp, start=5):
    ws.cell(row=i, column=1, value=typ).font = font(bold=typ == "Mandatory")
    ws.cell(row=i, column=2, value=k).font = font()
    ws.cell(row=i, column=3, value=d).font = font()
    c = ws.cell(row=i, column=4, value=v)
    c.font = font(GREEN if str(v).startswith("=") else BLACK)
    if fmt:
        c.number_format = fmt
    ws.cell(row=i, column=5, value=when).font = font()
widths(ws, [12, 38, 90, 22, 20])

# ---------------------------------------------------------------- Cash flow (three cohorts, live formulas)
ws = wb.create_sheet("Cash flow")
title(ws, "Cash flow of three cohorts run back to back (company view, M VND)",
      "Curriculum design paid at month 0; each cohort's running cost at its midpoint; its benefit 6 months after it ends. Reads every input from Engine.")
CF_CASES = [("base_0", "Backend + AI, base"), (SCEN_ID[(0, "Partner pays half the allowance (company view)")], "Backend + AI, partner pays half the allowance"),
            ("base_1", "Testing + BA, base"), (SCEN_ID[(1, "Partner pays half the allowance (company view)")], "Testing + BA, partner pays half the allowance")]
E = lambda case, name: f"Engine!${colof[name]}${cases[case]}"
NUM = "#,##0;(#,##0);-"
RIGHT = Alignment(horizontal="right")
# summary block: labels in B, one column per case from C
header(ws, 4, ["Indicator"] + [lab for _, lab in CF_CASES], col=2)
SUMROWS = {"npv": 5, "irr": 6, "bcr": 7, "payback": 8}
for key, label in (("npv", "NPV at the discount rate (M VND)"), ("irr", "IRR (% per year)"), ("bcr", "Benefit-cost ratio (PV benefits / PV costs)"), ("payback", "Discounted payback (month)")):
    ws.cell(row=SUMROWS[key], column=2, value=label).font = font(bold=True)
ws.cell(row=9, column=2, value="IRR below the discount rate means the programme does not pay for itself; NPV and the ratio give the same answer.").font = font(GREY, italic=True)
# event table
EV0 = 12
header(ws, EV0 - 1, ["Month", "Item"] + [lab for _, lab in CF_CASES])
m0 = E("base_0", "months")
events = [("=0", "Curriculum design (paid once)", "curr")]
events += [(f"={k}*{m0}+{m0}/2", f"Cohort {k + 1}: running cost", "cost") for k in range(3)]
events += [(f"={k}*{m0}+{m0}+6", f"Cohort {k + 1}: benefit of absorbed hires", "benefit") for k in range(3)]
for i, (mf, item, kind) in enumerate(events):
    r = EV0 + i
    c = ws.cell(row=r, column=1, value=mf); c.number_format = "0.0"; c.font = font(GREEN)
    ws.cell(row=r, column=2, value=item).font = font()
    for j, (case, _) in enumerate(CF_CASES):
        if kind == "curr":
            f_ = f"=-{E(case, 'curriculum')}"
        elif kind == "cost":
            f_ = (f"=-({E(case, 'cost_fixed')}-{E(case, 'curriculum')}/{E(case, 'cohorts')}+{E(case, 'participants')}*{E(case, 'cost_per_participant')}"
                  f"-{E(case, 'participants')}*{E(case, 'months')}*{E(case, 'allowance')}*{E(case, 'partner_share')})")
        else:
            f_ = f"=({E(case, 'v_recruit')}+{E(case, 'v_ramp')}+{E(case, 'v_risk')})*{E(case, 'absorbed_hires')}"
        c = ws.cell(row=r, column=3 + j, value=f_); c.number_format = NUM; c.font = font(GREEN)
EV1 = EV0 + len(events) - 1
# half-month timeline: equal steps are needed for IRR, and they show when the cumulative PV turns positive
TL0 = EV1 + 6
ws.cell(row=TL0 - 3, column=1, value="Half-month timeline (used for IRR and payback)").font = font(bold=True)
header(ws, TL0 - 2, ["", ""])
header(ws, TL0 - 1, ["Month", "Discount factor"])
for j, (_, lab) in enumerate(CF_CASES):
    header(ws, TL0 - 2, [lab, "", ""], col=3 + 3 * j)
    ws.merge_cells(start_row=TL0 - 2, start_column=3 + 3 * j, end_row=TL0 - 2, end_column=5 + 3 * j)
    header(ws, TL0 - 1, ["Flow", "Cumulative PV", "Payback month"], col=3 + 3 * j)
N = 31   # months 0, 0.5, ..., 15
rate = E("base_0", "discount_rate")
for i in range(N):
    r = TL0 + i
    ws.cell(row=r, column=1, value=i * 0.5).number_format = "0.0"
    c = ws.cell(row=r, column=2, value=f"=1/(1+{rate})^(A{r}/12)"); c.number_format = "0.000"
    for j in range(len(CF_CASES)):
        fc, cc, gc = 3 + 3 * j, 4 + 3 * j, 5 + 3 * j
        ev_col = L(3 + j)
        ws.cell(row=r, column=fc, value=f"=SUMIF($A${EV0}:$A${EV1},A{r},{ev_col}${EV0}:{ev_col}${EV1})").number_format = NUM
        prev = f"{L(cc)}{r - 1}" if i else "0"
        ws.cell(row=r, column=cc, value=f"={prev}+{L(fc)}{r}*B{r}").number_format = NUM
        cond = f"AND({L(cc)}{r}>=0,{prev}<0)" if i else f"{L(cc)}{r}>=0"
        ws.cell(row=r, column=gc, value=f'=IF({cond},A{r},"")').number_format = "0.0"
TL1 = TL0 + N - 1
for j in range(len(CF_CASES)):
    col = 3 + j
    fc, cc, gc = L(3 + 3 * j), L(4 + 3 * j), L(5 + 3 * j)
    c = ws.cell(row=SUMROWS["npv"], column=col, value=f"={cc}{TL1}"); c.number_format = NUM
    c = ws.cell(row=SUMROWS["irr"], column=col, value=f'=IFERROR((1+IRR({fc}{TL0}:{fc}{TL1},0.005))^24-1,"n/a")'); c.number_format = "0%"
    c = ws.cell(row=SUMROWS["bcr"], column=col,
                value=f"=SUMPRODUCT(({fc}{TL0}:{fc}{TL1}>0)*{fc}{TL0}:{fc}{TL1}*$B${TL0}:$B${TL1})/-SUMPRODUCT(({fc}{TL0}:{fc}{TL1}<0)*{fc}{TL0}:{fc}{TL1}*$B${TL0}:$B${TL1})")
    c.number_format = "0.00"
    c = ws.cell(row=SUMROWS["payback"], column=col, value=f'=IF(COUNT({gc}{TL0}:{gc}{TL1})=0,"Not reached",MIN({gc}{TL0}:{gc}{TL1}))'); c.number_format = "0.0"
    for k in SUMROWS.values():
        ws.cell(row=k, column=col).alignment = RIGHT
widths(ws, [10, 44] + [18] * 12)
ws.freeze_panes = "C5"

wb.move_sheet("Cash flow", offset=wb.sheetnames.index("Hurdle") + 1 - wb.sheetnames.index("Cash flow"))
for s in wb.worksheets:
    s.sheet_view.showGridLines = False
polish(wb)
OUT.parent.mkdir(exist_ok=True)
wb.save(OUT)
print(OUT, {c: cases[c] for c in ("base_0", "base_1")})
