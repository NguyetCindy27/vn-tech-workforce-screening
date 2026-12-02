import json
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
wb = load_workbook(ROOT / "model" / "EdTech_Investment_Model.xlsx", data_only=True)

summary = []
for row in wb["Scenario_Summary"].iter_rows(min_row=5, values_only=True):
    if row[0]:
        summary.append(dict(zip(["model", "scenario", "rev_y3", "gm_y3", "ocf_y3", "cum_ncf", "peak_need", "fits", "payback", "exit", "roi_exit", "roi_cash"], row)))

cum = {}
ws = wb["Projections"]
model = None
for row in ws.iter_rows(min_row=4, values_only=True):
    if row[0] and str(row[0]).startswith("Model "):
        model = str(row[0])[6]
    if row[0] == "Cumulative net cash flow":
        cum[model] = {"Conservative": list(row[2:5]), "Base": list(row[5:8]), "Optimistic": list(row[8:11])}

score = {}
for row in wb["Scorecard"].iter_rows(min_row=5, max_row=12, max_col=5, values_only=True):
    if row[0]:
        score[row[0]] = list(row[1:5])

out = {
    "metrics": json.loads((ROOT / "results" / "headline_metrics.json").read_text()),
    "summary": summary,
    "cum": cum,
    "score": score,
    "salary": pd.read_csv(ROOT / "results" / "salary_by_experience.csv").to_dict("records"),
    "skills": pd.read_csv(ROOT / "results" / "skill_demand.csv").to_dict("records"),
    "segments": pd.read_csv(ROOT / "results" / "segment_summary.csv").fillna(0).to_dict("records"),
}
(ROOT / "results" / "deck_data.json").write_text(json.dumps(out, indent=2, default=float), encoding="utf-8")
print(json.dumps({k: out[k] for k in ("cum", "score")}, indent=1, default=float))
