"""Part 1: score role families and test how robust the ranking is.

Reads data/processed/{postings,skills}.parquet (from build_data.py) and writes results/*.csv.
"""
from pathlib import Path

import duckdb
import numpy as np
import pandas as pd

from config import CRITERIA, FIT, RUBRIC, WEIGHTS

ROOT = Path(__file__).resolve().parents[1]
RES = ROOT / "results"
FAMILIES = list(RUBRIC)          # the 17 trainable families (leadership and "unspecified" are left out)
MIN_N_PAY = 20                   # below this many salaried mid-level postings the pay signal is flagged


def load():
    d = ROOT / "data" / "processed"
    p = duckdb.sql(f"SELECT * FROM '{(d / 'postings.parquet').as_posix()}' ORDER BY posting_id").df()
    s = duckdb.sql(f"SELECT * FROM '{(d / 'skills.parquet').as_posix()}'").df()
    skills = (s.assign(v=1).pivot_table(index="posting_id", columns="skill_group", values="v", aggfunc="max")
              .reindex(p.posting_id).fillna(0).astype(bool))
    skills.index = p.index
    return p, skills


def wmedian(x, w):
    m = ~np.isnan(x)
    x, w = x[m], w[m]
    if len(x) == 0:
        return np.nan
    o = np.argsort(x)
    c = np.cumsum(w[o])
    return x[o][np.searchsorted(c, c[-1] / 2)]


def metrics(p, skills, weight=None):
    """Family-level metrics. `weight` (one value per posting) lets a check give each source equal weight."""
    p = p[p.role_family.isin(FAMILIES)]
    sk = skills.loc[p.index]
    w = np.ones(len(p)) if weight is None else np.asarray(weight.loc[p.index], dtype=float)
    p = p.assign(w=w)
    rows = {}
    share = {}
    for fam, g in p.groupby("role_family"):
        gw = g.w.to_numpy()
        entry = (g.exp_years <= 1).to_numpy()
        mid = ((g.exp_years > 1) & (g.exp_years <= 4)).to_numpy()
        sal = g.salary_m_vnd.to_numpy(dtype=float)
        share[fam] = (sk.loc[g.index].mul(gw, axis=0).sum() / gw.sum())
        rows[fam] = {
            "postings": len(g),
            "weighted_postings": gw.sum(),
            "companies": g.company_key.nunique(),
            "entry_share": (gw * entry).sum() / gw.sum(),
            "salary_disclosed": (gw * ~np.isnan(sal)).sum() / gw.sum(),
            "n_salary_entry": int((entry & ~np.isnan(sal)).sum()),
            "median_salary_entry": wmedian(np.where(entry, sal, np.nan), gw),
            "n_salary_mid": int((mid & ~np.isnan(sal)).sum()),
            "median_salary_mid": wmedian(np.where(mid, sal, np.nan), gw),
            "hanoi_share": (gw * g.location.str.contains("hà nội", na=False).to_numpy()).sum() / gw.sum(),
        }
    m = pd.DataFrame(rows).T
    # transferability: average share of postings in OTHER families that ask for this family's top-3 skill groups
    pw = pd.Series(p.w.to_numpy(), index=p.index)
    for fam in m.index:
        top = share[fam].sort_values(ascending=False).head(3).index
        other = p.role_family != fam
        ow = pw[other]
        m.loc[fam, "top_skills"] = "; ".join(top)
        m.loc[fam, "transferability"] = np.mean([(sk.loc[other, t] * ow).sum() / ow.sum() for t in top])
    m["buildability"] = [1 + sum(RUBRIC[f][:3]) * 4 / 6 for f in m.index]
    m["fit"] = [FIT[f][0] for f in m.index]
    for c in m.columns:
        if c not in ("top_skills", "fit"):
            m[c] = pd.to_numeric(m[c])
    return m


def minmax(s):
    return (s - s.min()) / (s.max() - s.min()) * 100


def score(m, weights=WEIGHTS):
    norm = pd.DataFrame({
        "Demand": minmax(np.log(m.weighted_postings.astype(float))),
        "Entry openness": minmax(m.entry_share.astype(float)),
        "Pay signal": minmax(m.median_salary_mid.astype(float)),
        "Transferability": minmax(m.transferability.astype(float)),
        "Buildability": minmax(m.buildability.astype(float)),
    })
    out = m.join(norm.add_prefix("score_"))
    for k, w in weights.items():
        out[f"total_{k}"] = norm[CRITERIA].mul(w).sum(axis=1)
        out[f"rank_{k}"] = out[f"total_{k}"].rank(ascending=False, method="min").astype(int)
    return out.sort_values("total_Base", ascending=False)


def base_rank(m):
    return score(m, {"Base": WEIGHTS["Base"]})["rank_Base"]


def main():
    RES.mkdir(exist_ok=True)
    p, skills = load()
    main_p = p[(p.year >= 2025) & ~p.is_repost]

    # 1. main result + weight sensitivity
    base = score(metrics(main_p, skills))
    base.reset_index(names="role_family").to_csv(RES / "family_scores.csv", index=False)

    # 2. alternative samples, each scored with base weights
    checks = {"Main (2025-26, reposts removed)": base["rank_Base"]}
    checks["Reposts kept"] = base_rank(metrics(p[p.year >= 2025], skills))
    checks["2025 only"] = base_rank(metrics(p[(p.year == 2025) & ~p.is_repost], skills))
    checks["2026 only"] = base_rank(metrics(p[(p.year == 2026) & ~p.is_repost], skills))
    src_n = main_p.source_style.value_counts()
    eq_w = main_p.source_style.map(1 / src_n)                     # each source gets equal total weight
    checks["Sources weighted equally"] = base_rank(metrics(main_p, skills, eq_w))
    for src, n in src_n.items():
        if n >= 800:                                               # only sources big enough to score 17 families
            checks[f"Only {src}"] = base_rank(metrics(main_p[main_p.source_style == src], skills))
        loo = main_p[main_p.source_style != src]
        checks[f"Without {src}"] = base_rank(metrics(loo, skills))
    rob = pd.DataFrame(checks).reindex(base.index)
    rob.reset_index(names="role_family").to_csv(RES / "rank_robustness.csv", index=False)

    # 3. bootstrap by company: resample employers, so one big recruiter cannot dominate
    rng = np.random.default_rng(2026)
    companies = main_p.company_key.unique()
    by_co = {c: idx for c, idx in main_p.groupby("company_key").groups.items()}
    ranks = []
    for _ in range(300):
        pick = rng.choice(companies, size=len(companies), replace=True)
        idx = np.concatenate([by_co[c] for c in pick])
        bp = main_p.loc[idx].copy()
        bp.index = pd.RangeIndex(len(bp))
        bs = skills.loc[idx].copy()
        bs.index = bp.index
        ranks.append(base_rank(metrics(bp, bs)))
    R = pd.DataFrame(ranks)
    boot = pd.DataFrame({
        "rank_main": base["rank_Base"],
        "rank_p05": R.quantile(0.05),
        "rank_median": R.median(),
        "rank_p95": R.quantile(0.95),
        "p_top3": (R <= 3).mean(),
        "p_top5": (R <= 5).mean(),
    }).reindex(base.index)
    boot.reset_index(names="role_family").to_csv(RES / "rank_bootstrap.csv", index=False)

    # 4. trend inside one source only (Source D, 2022-2025: same label set every year), so source mix cannot drive it
    d = p[(p.source_style == "Source D (single label)") & (p.year <= 2025) & ~p.is_repost & p.role_family.isin(FAMILIES)]
    trend = pd.crosstab(d.role_family, d.year, normalize="columns")
    trend.to_csv(RES / "trend_source_d_share.csv")
    pd.crosstab(d.role_family, d.year).to_csv(RES / "trend_source_d_counts.csv")

    pd.set_option("display.width", 250)
    cols = ["postings", "companies", "entry_share", "n_salary_mid", "median_salary_mid", "salary_disclosed",
            "transferability", "buildability", "fit"] + [f"rank_{k}" for k in WEIGHTS]
    print(base[cols].round(2).to_string())
    print(rob.to_string())
    print(boot.round(2).to_string())
    print(trend.round(3).to_string())


if __name__ == "__main__":
    main()
