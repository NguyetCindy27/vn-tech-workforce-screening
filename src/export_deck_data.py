"""Collect every number the deck shows into results/deck_data.json (single source for the slides)."""
import json
from pathlib import Path

import duckdb

from hurdle import SCENARIOS, TRACKS, base, cashflow, model, scenario, tornado

ROOT = Path(__file__).resolve().parents[1]
pp = (ROOT / "data/processed/postings.parquet").as_posix()
sp = (ROOT / "data/processed/skills.parquet").as_posix()
q = lambda s: duckdb.sql(s).df()

qual = {r.metric: r.value for r in q(f"SELECT * FROM '{(ROOT / 'data/processed/quality.csv').as_posix()}'").itertuples()}
fam = q(f"SELECT * FROM '{(ROOT / 'results/family_scores.csv').as_posix()}' ORDER BY rank_Base")
boot = q(f"SELECT * FROM '{(ROOT / 'results/rank_bootstrap.csv').as_posix()}'").set_index("role_family")
main = f"(SELECT * FROM '{pp}' WHERE year >= 2025 AND NOT is_repost)"
n_tech = int(q(f"SELECT count(*) n FROM {main} WHERE role_family NOT LIKE '%excluded%' AND role_family NOT LIKE '%unspecified%'").n[0])

skill_groups = ["SQL & relational databases", "JavaScript / TypeScript", "Python", "Machine learning", "Docker, Kubernetes & CI/CD",
                "Requirements & modelling", "Agile / Scrum & Jira", "Software testing"]
sh = q(f"""WITH m AS {main}, f AS (SELECT role_family, count(*) n FROM m GROUP BY 1)
           SELECT m.role_family, s.skill_group, count(*)::DOUBLE / any_value(f.n) share
           FROM m JOIN '{sp}' s USING (posting_id) JOIN f USING (role_family)
           WHERE m.role_family IN ('Backend & full-stack development','AI application engineering','Software testing','Business analysis')
           GROUP BY 1, 2""")
overlap = {f: {g: float(sh[(sh.role_family == f) & (sh.skill_group == g)].share.sum()) for g in skill_groups}
           for f in sh.role_family.unique()}

src_d = q(f"""SELECT year, count(*) n, count(*) FILTER (WHERE role_family='Helpdesk & IT support') h FROM '{pp}'
              WHERE NOT is_repost AND source_style LIKE 'Source D%' AND role_family NOT LIKE '%excluded%' GROUP BY 1 ORDER BY 1""")
src_all = q(f"""SELECT year, count(*) n, count(*) FILTER (WHERE role_family='Helpdesk & IT support') h FROM '{pp}'
                WHERE NOT is_repost AND source_style IN ('Source D (single label)','Source E (single label, 2026 style)')
                AND role_family NOT LIKE '%excluded%' GROUP BY 1 ORDER BY 1""")

tsy = q(f"""SELECT source_style, year, count(*) n FROM '{pp}' WHERE NOT is_repost
            AND role_family NOT LIKE '%excluded%' AND role_family NOT LIKE '%unspecified%' GROUP BY 1, 2 ORDER BY 1, 2""")
tech_by_source = {}
for r in tsy.itertuples():
    tech_by_source.setdefault(r.source_style.split(" (")[0].replace("Source ", ""), {})[int(r.year)] = int(r.n)

out = {
    "quality": qual,
    "tech_by_source": tech_by_source,
    "n_tech_main": n_tech,
    "families": [{
        "name": r.role_family, "postings": int(r.postings), "entry": r.entry_share, "pay_mid": r.median_salary_mid,
        "n_pay_mid": int(r.n_salary_mid), "build": r.buildability, "fit": r.fit, "total": r.total_Base, "rank": int(r.rank_Base),
        "ranks": {k: int(getattr(r, f"rank_{k.replace('-', '_').replace(' ', '_')}", 0) or 0) for k in []},
        "p_top3": float(boot.loc[r.role_family, "p_top3"]), "p_top5": float(boot.loc[r.role_family, "p_top5"]),
    } for r in fam.itertuples()],
    "rank_by_weight": {r.role_family: [int(r[i]) for i in range(len(r)) if False] for r in []},
    "overlap": overlap,
    "helpdesk_single_label": {
        "source_d_only": [{"year": int(r.year), "share": r.h / r.n} for r in src_d.itertuples()],
        "d_plus_e": [{"year": int(r.year), "share": r.h / r.n} for r in src_all.itertuples()],
    },
    "tracks": {},
}
for name, t in TRACKS.items():
    out["tracks"][name] = {
        "base": model(base(t)),
        "inputs": base(t),
        "scenarios": {s: {"company": model(scenario(t, s))["bcr"], "programme": model(scenario(t, s))["bcr_program"], "max_ramp": scenario(t, s)["ramp_external"] - model(scenario(t, s))["needed_ramp_saving"]} for s in SCENARIOS},
        "tornado": [{"input": k, "low": lo, "high": hi, "bcr_low": a, "bcr_high": b} for k, lo, hi, a, b in tornado(t)],
        "cashflow": {key: {k: v for k, v in cashflow(scenario(t, sc)).items() if k != "flows"} | {"flows": [list(f) for f in cashflow(scenario(t, sc))["flows"]]}
                     for key, sc in (("base", "Base"), ("partner", "Partner pays half the allowance (company view)"))},
        "rate_sens": [{"rate": r, "bcr": model(base(t) | {"discount_rate": r})["bcr"], "npv3": cashflow(base(t) | {"discount_rate": r})["npv"]} for r in (0.06, 0.08, 0.10, 0.15, 0.20)],
    }
# ranks under each weight set
ws = {}
for r in fam.itertuples(index=False):
    d = r._asdict()
    ws[d["role_family"]] = {k.replace("rank_", ""): int(v) for k, v in d.items() if k.startswith("rank_")}
out["rank_by_weight"] = ws
(ROOT / "results" / "deck_data.json").write_text(json.dumps(out, ensure_ascii=False, indent=1, default=float), encoding="utf-8")
print(json.dumps({k: out[k] for k in ("n_tech_main", "helpdesk_single_label", "overlap")}, ensure_ascii=False, indent=1, default=float))
