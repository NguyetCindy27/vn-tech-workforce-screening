# Tech Workforce & EdTech Investment Screening (Vietnam, 2025–2030)

An intern-level investment screening: **which IT-talent training business model deserves a hypothetical VND 5bn, 3-year investment?**
It combines SQL analysis of 48,092 Vietnamese job postings, a 3-year financial model in Excel with three scenarios, and a weighted investment scorecard.

**Deliverables**

| File | What it is |
|---|---|
| [`deck/Tech_Investment_Screening_Deck.pdf`](deck/Tech_Investment_Screening_Deck.pdf) | 10-slide investment deck (also as `.pptx`) |
| [`deck/Tech_Investment_Screening_Deck_VI.pdf`](deck/Tech_Investment_Screening_Deck_VI.pdf) | Vietnamese version of the deck (Bản tiếng Việt) |
| [`model/EdTech_Investment_Model.xlsx`](model/EdTech_Investment_Model.xlsx) | Financial model: market data, assumptions, projections, scenarios, scorecard |
| [`sql/`](sql) | DuckDB SQL: cleaning, tech-role classification, salary, skills, geography |
| [`results/`](results) and [`charts/`](charts) | Query outputs and charts |

> Market figures come from cited sources. Business-model drivers (prices, retention, costs) are the author's assumptions for a screening exercise and are labelled as such in the model.

## The three models

| Model | Who pays | Revenue engine |
|---|---|---|
| **A. B2B corporate upskilling** | Employers | Cohort training in Data, Applied AI and Cloud/DevOps, priced per learner |
| **B. B2C career bootcamp** | Learners | 3–6 month bootcamp with a job guarantee and refunds |
| **C. B2B2C assessment & micro-learning SaaS** | Universities and companies | Annual subscription per seat |

## What the job-posting data shows

Dataset: [VietJobs](https://github.com/VinNLP/VietJobs) (Pham Dinh et al., LREC 2026), postings collected July–October 2025.

- **Data quality first:** 11,507 of 48,092 postings (24%) were reposts of the same title, location and description. Removing them leaves **36,585** postings; **29%** list salary as negotiable.
- **Tech is a small slice:** job-title rules classify **1,104** postings (3.0%) as tech roles. Software engineering accounts for 53% of them, infrastructure/cloud/security 22%, IT business & product 16%, and data & AI 9%. Hanoi holds 59% of tech postings.
- **Entry is narrow:** only **29%** of tech postings accept 0–1 year of experience, against 61% of all postings.
- **Experience doubles pay:** median advertised tech salary rises from **12m to 24m VND/month** between 0–1 and 2–4 years of experience (+100%), against +33% (12m to 16m) across all postings.
- **Skills in demand:** SQL appears in 38% of tech postings, Python 23%, Java 21%, JavaScript/TypeScript 20%, Docker/Kubernetes/CI-CD 14% and cloud 13%.

![Salary by experience](charts/02_salary_by_experience.png)
![Entry-level share](charts/03_entry_level_share.png)

Macro context (cited in the model):
- Vietnam has about 1.2M IT workers and faced a 200K shortfall in 2025: 700K needed against 500K trained (VnEconomy, May 2025).
- IMARC sizes Vietnam EdTech at USD 1.1bn in 2025, growing about 12.3% a year. GlobalData puts it at USD 3.7bn under a wider definition, which shows how uncertain market sizing is.

## Financial model results (Base case, VND m)

| | A. B2B upskilling | B. B2C bootcamp | C. Assessment SaaS |
|---|---:|---:|---:|
| Revenue, year 3 | 11,432 | 6,997 | 5,162 |
| Gross margin, year 3 | 50% | 58% | 75% |
| Peak funding need | 1,350 | 802 | 3,724 |
| Payback | 2.1 yrs | 2.5 yrs | > 3 yrs |
| 3-year cash ROI (no exit) | 52% | 11% | −61% |
| 3-year ROI incl. exit value | 280% | 108% | 197% |

- **Conservative case:** every model needs more than the VND 5bn ticket.
- **Optimistic case:** every model pays back, with C's ROI driven by an assumed 3.5x revenue exit multiple.

**Weighted scorecard** (market 25%, margin & recurring cash 25%, ecosystem leverage 20%, price & marketing risk 15%, scalability 15%):
C scores 4.00, A 3.80 and B 2.50 out of 5.

## Recommendation

1. **Release VND 1.5bn for a 6-month pilot of Model A**, using corporate clients, ideally inside the investor's own group, as anchors.
2. **Go / no-go KPIs for the pilot:** at least 3 paying clients, a realised price of at least VND 7m per learner, delivery cost at most 50% of revenue, and completion of at least 85%.
3. **If the KPIs are met, build Model C's skill assessment on top of A's learners**, which lowers C's sales cost and upfront risk.
4. **Pass on Model B:** with only 29% of tech postings hiring at entry level, job-guarantee refunds and advertising costs make it the weakest on both cash and score.

## Reproduce

```bash
pip install duckdb pandas matplotlib openpyxl
# download VietJobs.csv from https://huggingface.co/datasets/dinhieufam/VietJobs into data/raw/
python src/run_analysis.py data/raw/VietJobs.csv   # SQL pipeline -> results/*.csv, charts/*.png
python src/build_model.py                          # Excel model with live formulas
python src/export_deck_data.py                     # needs the workbook recalculated (open and save in Excel)
node src/build_deck.js                             # needs pptxgenjs
node src/build_deck_vi.js                          # Vietnamese deck
```

The raw CSV (103 MB) is not committed because of GitHub's file size limit.

## Method notes and limitations

- **Tech-role classification** uses keyword rules on job titles (`sql/02_tech_roles.sql`), in both Vietnamese and English. Rules exclude titles that use tech words but are not tech jobs, such as software sales, CNC programming or AI-assisted content roles. Dataset category labels were not reliable enough on their own: 31 "software engineer" postings sit in the construction category.
- **Salary medians** use only postings that state a salary. About half of tech postings do not, so tech salary figures rest on 548 postings.
- **Time window:** the data covers 4 months of 2025 from one dataset. It describes job advertisements, not hires.
- **Business-model drivers** are screening assumptions. Every one sits in its own cell on the `Assumptions` sheet, with a note on its source or rationale.

## Repository structure

```
sql/        01_clean → 06_geography (DuckDB)
src/        run_analysis.py, build_model.py, export_deck_data.py, build_deck.js, build_deck_vi.js
results/    query outputs (CSV, JSON)
charts/     PNG charts
model/      EdTech_Investment_Model.xlsx
deck/       Tech_Investment_Screening_Deck(.pdf/.pptx), _VI version in Vietnamese
data/raw/   VietJobs.csv (not committed)
```

Author: Tran Anh Nguyet · Computer Science, CMC University · [GitHub](https://github.com/TranAnhNguyet1208)
