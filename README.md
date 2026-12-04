# Vietnam Tech Workforce Screening

**Question.** Which technology skill segments should a *hypothetical* technology group prioritise for a workforce-development pilot (for example with a university partner), and how much incremental hiring value per hire would the pilot need to create to justify the investment?

**Answer in one line.** The job-posting data is clear enough to choose segments: **backend & full-stack development (with an AI-application module)** and **software testing (with a pathway to business analysis)**. On the current design, though, neither track clears its hurdle (benefit-cost ratio 0.77 and 0.72; NPV of three cohorts −1.38 and −1.48 bn VND at 10%), and cost rather than market demand is the bottleneck. The recommendation is to collect the group's internal hiring data first, then run a small, measured validation cohort for testing, not a full-scale investment.

Deliverables: [Deck, 13 slides in Vietnamese (PDF)](deck/VN_Tech_Workforce_Screening_Deck.pdf) · Excel workbook with live formulas, in [Vietnamese](model/VN_Tech_Workforce_Screening.xlsx) and [English](model/VN_Tech_Workforce_Screening_EN.xlsx) · SQL and Python pipeline in this repo.

> The group is hypothetical. Company-specific parameters are assumptions, tagged in the workbook's Inputs sheet so that they can be replaced with internal data. The appraisal is at pre-feasibility level. Nothing here is legal advice.

---

## Key findings

| | Backend & full-stack + AI module | Software testing + BA pathway |
|---|---|---|
| Part 1 rank (base weights) | 1 of 18 | 5 of 18 |
| Probability of staying in the top 5 (company-cluster bootstrap) | 100% | 81% |
| Share of postings open to ≤ 1 year of experience | 38% | 46% |
| Cost to the group per 100 participants (PV) | 2.06 bn VND | 1.80 bn VND |
| Hires filling planned openings per 100 participants | 47.6 | 54.2 |
| **Hurdle: value each hire must create** | **43.2 M VND** | **33.2 M VND** |
| Estimated value per hire | 33.3 M VND | 23.9 M VND |
| **Benefit-cost ratio (company view)** | **0.77** | **0.72** |
| NPV of three cohorts at 10% (company view) | −1.38 bn VND | −1.48 bn VND |
| IRR: base / partner pays half the allowance | −27% / 47% | −35% / 51% |
| Break-even monthly allowance | 3.4 M VND | 3.3 M VND |

1. **Backend & full-stack is the most robust segment.** It ranks first under the main sample and stays within the top 4 in every robustness check. It lands in the top 3 in 98% of 300 bootstrap resamples.
2. **"Attractive market" is not the same as "good training investment".**
   - Business analysis has the second-largest posting volume (531) but is hard to teach in a short programme.
   - Data science / ML research pays best (35 M VND median at 2–4 years) but needs long, selective training.
   - Helpdesk is large but outside a tech group's core.
   - All three are excluded from the pilot with stated reasons.
3. **AI-application engineering is "backend plus ML/LLM basics", not simply backend.**
   - AI-application postings ask for Python (71%) and ML/LLM (69%) but rarely SQL (22%).
   - Backend postings ask for SQL (75%) and JavaScript/TypeScript (65%).
   - So AI is taught as a module inside the backend track.
4. **Testing is a natural entry to BA.** Requirements analysis appears in 49% of testing postings and 82% of BA postings; Agile/Jira appears in 42% and 39%.
5. **Design, not demand, decides the outcome.** In the stress scenarios:
   - Co-funding half of the allowance lifts the *company* BCR to 1.21 / 1.22, while the *programme* BCR stays at 0.77 / 0.72. Cost moves to a partner; it does not disappear.
   - With that co-funding, the three-cohort NPV turns positive (0.79 / 0.69 bn VND, IRR 47% / 51%) and the outlay is recovered by month 15.
   - If pilot graduates ramp up no faster than external hires, BCR falls to 0.38 / 0.40.
   - Solving for break-even, pilot graduates would need to reach full productivity within 0.8 / 0.2 months on the base design, which is not realistic. With half the allowance co-funded the limit becomes 2.7 / 2.1 months, above the assumed 2 / 1.5 months.
6. **Why testing first.** The two tracks are close, so this is a risk-adjusted preference, not a claim that testing is more profitable.
   - Testing has a smaller downside (1.80 vs 2.06 bn VND).
   - It had a milder fall in entry-level openings in the data (−11% vs −40% in the entry-level share, 2022–2025).
   - Backend needs fewer hires to break even (62 vs 75 per 100 participants).

## Why train in-house: the supply side

The case for a training programme rests on a supply problem, not only on demand. Recent market reports point to plenty of new entrants but a shortage of people who can work independently on day one:

| Indicator (2025–2026) | Figure | Source |
|---|---|---|
| Employers who say IT hiring is hard because candidates lack advanced skills | 55% (vs 34.3% who blame limited candidate supply) | TopCV, Recruitment Market Report 2025–2026 (3,000+ respondents, Q3 2025) |
| Employers who struggle because they compete with large tech firms for talent | 49.6% | TopCV, 2025–2026 |
| Employers hiring mid-level / senior IT staff | 76.8% / 62.2% | ITviec, IT Salary & Recruitment Market Report 2025–2026 |

These are recruitment-platform surveys, not official statistics, so they set context rather than model inputs. They also cut both ways: demand leaning towards experienced staff is a risk for a programme that trains newcomers, which is why the model includes an entry-level accessibility shock scenario. The external ramp-up assumption (4 months for backend, 3 for testing) uses the commonly cited 3–6 month range for new engineers.

**How the posting data is used.** The investor is hypothetical and has no internal hiring data, so other firms' postings are used for two things only:
1. To choose skill segments with broad demand, so that a graduate who is not hired by the group can still find work elsewhere.
2. To price the alternative of hiring externally (entry salary, cost per hire).

How many people to train is an internal decision. It is the `absorption` input in the model, and the first step of the recommendation is to collect the internal data that sets it.

## Data

**Source.** [Tinix Vietnamese Job Descriptions](https://huggingface.co/datasets/tinixai/vietnamese-job-descriptions) (Hugging Face, 2026, CC BY-NC 4.0): 606,878 postings from 2022 to 2026, with title, company, salary text, experience, category, requirements and description.

The raw parquet file (293 MB) is not committed. Download it and run the pipeline below. The processed, posting-level tech tables are in `data/processed/`.

### Cleaning (the part most of the work went into)

| Step | Rows | Why |
|---|---|---|
| Raw file | 606,878 | |
| Unicode NFC normalisation | — | About 1% of titles were stored in decomposed Unicode, which silently broke Vietnamese keyword matching |
| Exact duplicates removed (same title, company key, location, description hash) | −53,160 | |
| Reposts flagged (same company and title in the same year) | −34,421 | Kept out of the main sample; kept in as a robustness check |
| Clean rows | 519,297 | |
| Tech postings 2025–2026 used for scoring | 5,838 | Title rules plus IT category labels; 18 role families, one family = one training programme |

**The dataset mixes several job sites, and the mix changes by year.** There is no source column. The category label style (comma multi-tag, slash, dash, single label) is used as a proxy for the site.

In 2026 a new site appears whose single labels look almost identical to an older site's (for example "IT phần mềm" vs "IT Phần mềm"). A data-driven rule splits it out: labels used mostly in 2026 belong to the new site. Without that split, Helpdesk appears to "fall" from 22% to 1% of tech postings. Most of that drop is a source artefact: the new site posts almost no Helpdesk jobs. Inside the older source the share still falls, to about 9%, but on only about 180 tech postings in 2026. Trends are therefore measured inside one consistent source only.

**Parsing.**
- Salary becomes a monthly midpoint in million VND:
  - VND ranges, "x–y triệu" and USD at about 26,000 VND are parsed.
  - Weekly, daily, "under X" and negotiable salaries are set to null.
  - Values outside 2–200 M VND are dropped.
- Experience becomes a lower bound in years ("Dưới 1 năm" = 0.5). A check shows intern titles mostly carry 0–1 year and senior titles 3–7 years, so the field is meaningful.
- Skills come from regex rules on the requirements and description text, because there is no skills column.

**Manual audit.** 100 random postings were labelled by hand:
- 96% were correctly identified as tech and 93% were assigned to the right family.
- The errors it found were fixed in the rules, for example "Ba Vì" matching BA, "Factory" matching CTO, and a restaurant called "Cloud Pot" matching cloud.
- See `results/audit_sample_100.csv`.

## Part 1: market screen

Five criteria are min-max normalised to 0–100 and weighted:

| Criterion | Measure | Base weight |
|---|---|---|
| Demand | log(postings), so the largest family does not dominate | 25% |
| Entry openness | Share of postings asking for ≤ 1 year of experience | 25% |
| Pay signal | Median advertised salary at 2–4 years (n shown; n < 20 flagged) | 20% |
| Transferability | How often the family's top-3 skill groups appear in other families' postings | 15% |
| Buildability | 3-question rubric (assessable? prerequisites? practice cost?), 0–2 each, mapped to 1–5 | 15% |

A **strategic-fit gate** (Core / Conditional / Non-core) is applied after scoring.

**Robustness.** The ranking is re-checked in four ways:
- Under 5 weight sets, including one that drops the judgement-based buildability criterion.
- Per year and per source, leave-one-source-out, and with sources weighted equally.
- With reposts kept.
- With a 300-draw bootstrap that resamples employers, so that one big recruiter cannot drive the result.

## Part 2: hurdle model per 100 participants

This is a threshold model, not a forecast. It asks how much incremental value each hire must create for the group to break even, then compares that with an estimate built from inputs that still need validation.

Each input in the workbook is tagged **Data**, **Benchmark**, **Assumption** or **Design**.

```
Cost   = curriculum design / cohorts reused
       + coordinator (FTE × loaded pay × months)
       + participants × months × (allowance + mentor cost by ratio + tools)
Hires  = participants × completion × assessment pass × offer acceptance × (1 − entry-level shock)
         × absorption (share filling openings the group would otherwise fill externally)

Value per hire (vs. normal external hiring, each part counted once)
       = recruiting cost avoided      (external search cost only)
       + ramp-up saved                (months saved × productivity gap × loaded entry salary)
       + early-attrition risk reduced (Δ attrition × cost of replacing a leaver)

Hurdle = company cost / hires        BCR = value per hire / hurdle
```

**Not counted.**
- Salary differences between seniority levels.
- Employer brand and the tester-to-BA pathway. These are reported but not monetised, following the Phillips ROI practice of keeping intangibles separate.

**Timing.** Measured from programme start: costs at the programme midpoint, benefits 6 months after the programme ends, discounted at 10% a year.

**Company vs programme view.** The company BCR counts only the group's cost. The programme BCR counts every party's cost.

| Scenario (one change from base) | Backend company BCR | Backend programme BCR | Testing company BCR | Testing programme BCR |
|---|---|---|---|---|
| Base | 0.77 | 0.77 | 0.72 | 0.72 |
| Partner pays half the allowance | 1.21 | 0.77 | 1.22 | 0.72 |
| Only half the hires fill planned openings | 0.39 | 0.39 | 0.36 | 0.36 |
| Entry-level accessibility shock observed in the data, 2022–25 | 0.46 | 0.46 | 0.64 | 0.64 |
| Agency hiring is the alternative | 1.31 | 1.31 | 1.31 | 1.31 |
| Pilot graduates ramp up no faster than external hires | 0.38 | 0.38 | 0.40 | 0.40 |

**The entry-level accessibility shock** is the relative fall in the share of postings open to ≤ 1 year, measured inside one consistent source.
- Backend: 25.0% → 15.1% (count 80 → 35).
- Testing: 28.6% → 25.4% (count 20 → 15).
- The share is used rather than the count because the source itself shrank by 31%.
- The fall is not attributed to AI, because the period includes the 2023 IT downturn.

**Programme length.** The 3-month base is modelled as a design constraint for training people to work for the group itself (*học nghề, tập nghề để làm việc cho người sử dụng lao động*, Labour Code 2019, Art. 61):
- The employer may not charge tuition, and a training contract is required.
- Practice periods (*tập nghề*) last at most 3 months.
- Trainees who take part in real work are paid as agreed. A zero allowance is therefore not modelled.
- The legal form and pay would be checked by the group's legal team before implementation.

## Cash flow over three cohorts: NPV, IRR and payback

The hurdle model looks at one cohort. The investment is a programme: the curriculum is designed once and reused by three back-to-back cohorts of 3 months each. The **Cash flow** sheet puts the flows on a timeline (company view, M VND):
- Month 0: curriculum design.
- Each cohort's running cost at its midpoint (months 1.5, 4.5 and 7.5), net of any partner share of the allowance.
- Each cohort's benefit 6 months after it ends (months 9, 12 and 15).

| | NPV at 10% | IRR (annual) | Discounted payback |
|---|---|---|---|
| Backend + AI, base | −1.38 bn VND | −27% | Not reached |
| Backend + AI, partner pays half the allowance | +0.79 bn VND | 47% | Month 15 |
| Testing + BA, base | −1.48 bn VND | −35% | Not reached |
| Testing + BA, partner pays half the allowance | +0.69 bn VND | 51% | Month 15 |

NPV, IRR and the benefit-cost ratio give the same verdict in every case. IRR is computed on half-month steps and annualised.

**Discount rate.** 10% a year stands in for the group's required return, because the appraisal takes the investor's point of view rather than society's. The flows last less than 18 months, so the choice matters little: between 6% and 20% the base BCR moves only from 0.79 to 0.73 (backend) and from 0.74 to 0.68 (testing), and never reaches 1.

## Recommendation and KPIs

First, collect the internal data the market screen cannot provide:
- Approved openings by job family for the next 12 months.
- Time to fill a position.
- Actual cost per hire.
- Ramp-up time and first-year attrition of recent junior hires.

Then run one validation cohort for the testing track only if all four conditions hold:
1. Junior openings are approved before intake.
2. The allowance is co-funded.
3. There is a skills assessment at the start and at the end.
4. A matched comparison group of external freshers is hired in the same period.

Stop or redesign if any of these thresholds is missed:
- Conversion from participant to hire below 75%.
- Time to independent work not at least 1.5 months faster than external hires.
- First-year attrition above 15%.
- Actual cost per hire above 33 M VND.

The KPIs sheet in the workbook links every threshold to the model.

## Limitations

- **Postings are not vacancies.** They measure market opportunity, not a specific group's internal hiring need. That is why the first step is to collect internal hiring data, then run a validation cohort.
- **Supply figures are secondary.** Hiring difficulty and demand by level come from recruitment-platform reports (TopCV, ITviec), not official statistics.
- **Time and source mix.** 2025–2026 is a snapshot from mixed sources. The 2026 data covers only part of the year, and only 52% of its tech postings disclose a usable salary.
- **Pre-feasibility level.** The market data is real, but cost and benefit inputs are estimates. A feasibility study would replace them with the group's internal figures and supplier quotes.
- **Key assumptions are not yet measured.** Ramp-up time, attrition and conversion are assumptions until the first cohort measures them.
- **Cost per hire.** The base external cost per hire (1 month of entry salary, for direct hiring without an agency) is a judgement, and it moves the result more than any other input: from 0.5 to 2.6 months the BCR goes from 0.60 to 1.31 for backend and from 0.54 to 1.31 for testing. Published cost-per-hire benchmarks come mostly from the US and do not transfer to Vietnamese junior hiring, so the group's own figure is the first number to collect.
- **Socio-economic benefits are not counted.** Participants who are not hired still leave with skills they can use elsewhere. The appraisal takes the investor's view and does not value this.
- **Selection bias.** Pilot graduates may differ from average external hires. Hence the intake assessment and the matched comparison group.

## Reproduce

```bash
pip install duckdb pandas numpy openpyxl pillow
python src/build_data.py path/to/data.parquet   # SQL pipeline -> data/processed/
python src/analyze.py                           # Part 1 scores, robustness, bootstrap -> results/
python src/hurdle.py                            # Part 2 model in Python (prints base, scenarios, tornado)
python src/build_workbook.py                    # English workbook with live formulas -> model/..._EN.xlsx
python src/workbook_vi.py                        # Vietnamese workbook (main file), same formulas -> model/
python src/export_deck_data.py && node src/build_deck.js   # deck (needs pptxgenjs)
```

```
sql/    01_clean.sql  02_tech_roles.sql  03_role_families.sql  04_skills.sql
src/    build_data.py  analyze.py  config.py (rubric, fit gate, weights)  hurdle.py  build_workbook.py  workbook_vi.py  xl_layout.py  export_deck_data.py  build_deck.js
data/processed/  tech postings and skill flags (derived from the CC BY-NC dataset)
results/         family scores, robustness, bootstrap, trend, audit sample, deck data
model/           Excel workbooks (English, Vietnamese)        deck/  Vietnamese deck (PPTX, PDF)
```

## Sources for benchmarks

- Reasons IT hiring is hard (55% skills shortage, 49.6% competition with large tech firms, 34.3% limited supply), TopCV Recruitment Market Report 2025–2026, as reported by [Tuổi Trẻ, 31 Dec 2025](https://tuoitre.vn/xu-huong-tuyen-dung-2026-uu-tien-hieu-suat-thay-vi-mo-rong-o-at-20251231083721431.htm) (the full report is not public)
- IT hiring concentrated on mid-level (76.8%) and senior (62.2%) roles: [ITviec, IT Salary & Recruitment Market Report 2025–2026](https://itviec.com/report/vietnam-it-salary-and-recruitment-market)
- Graduate readiness (65% of IT graduates need 3–6 months of in-company training), supporting the ramp-up range: [TopDev, Vietnam IT Market Report 2023](https://topdev.vn/TopDev_Vie_VietnamITMarketReport2023_VietnamTechTalentsReport.pdf)
- Recruitment agency fees in Vietnam, typically 15–25% of first-year salary: [9cv9, 2026](https://blog.9cv9.com/how-much-do-recruitment-agencies-charge-in-vietnam-in-2026/)
- Employer mandatory insurance of 21.5% on gross salary: [9cv9 Vietnam talent market briefing, 2026](https://blog.9cv9.com/wp-content/uploads/2026/08/vietnam_infographic.html)
- New engineers take 3–6 months to fully ramp up (also TopDev 2023 for Vietnamese graduates, above): [The Engineering Executive's Primer, ch. 21 (O'Reilly)](https://www.oreilly.com/library/view/the-engineering-executives/9781098149475/ch21.html)
- Vietnam IT annual attrition of 18–24%: [Aniday](https://aniday.com/en/blog/hiring-tech-talent-in-vietnam-salaries-skills-universities-and-strategies-3390)
- Corporate fresher programmes of 1–3 months for developers and testers: [FPT Software recruitment notice](https://www.cit.ctu.edu.vn/doc/fpt-CT.pdf); training allowance up to 8.4 M VND/month: [FPT Software, 2021](https://feee.utc.edu.vn/sites/feee.utc.edu.vn/files/fpt_software_thong_tin_tuyen_dung_2021.pdf)
- Labour Code 2019, Art. 61 (training to work for the employer: no tuition, training contract, practice periods of up to 3 months, pay for work done): [LuatVietnam summary](https://luatvietnam.vn/lao-dong-tien-luong/hoc-nghe-la-gi-tap-nghe-la-gi-562-91856-article.html)
- Fully loaded costs, BCR and ROI, isolating programme effects, intangibles kept separate: [Phillips, ROI Institute / SHRM](https://roiinstitute.net/wp-content/uploads/2023/06/Measuring-the-Impact-and-ROI-of-HR-Projects-and-Programs_Jack-Phillips-1.pdf)
- Cost estimation, NPV, IRR, discounted payback, break-even and sensitivity analysis in project appraisal: Nguyễn Bạch Nguyệt, *Giáo trình Lập dự án đầu tư*, NXB Đại học Kinh tế Quốc dân; Từ Quang Phương, *Giáo trình Quản lý dự án*, NXB Đại học Kinh tế Quốc dân (2014)

Author: Trần Ánh Nguyệt, 06/2026 – 12/2026.
