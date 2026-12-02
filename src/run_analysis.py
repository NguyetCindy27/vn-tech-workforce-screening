import json
import sys
from pathlib import Path

import duckdb
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parents[1]
SQL_DIR = ROOT / "sql"
RESULTS = ROOT / "results"
CHARTS = ROOT / "charts"
SQL_FILES = [
    "01_clean.sql",
    "02_tech_roles.sql",
    "03_segments.sql",
    "04_salary_by_experience.sql",
    "05_skills.sql",
    "06_geography.sql",
]
EXPORTS = [
    "quality",
    "segment_summary",
    "salary_by_experience",
    "salary_gap",
    "skill_demand",
    "skill_demand_by_segment",
    "geography",
]
TECH = "#2F5597"
MARKET = "#C55A11"
INK = "#262626"
MUTED = "#595959"
GRID = "#E6E6E6"


def style(ax, title, subtitle=None):
    ax.set_title(title, loc="left", fontsize=13, fontweight="bold", color=INK, pad=22 if subtitle else 10)
    if subtitle:
        ax.text(0, 1.02, subtitle, transform=ax.transAxes, fontsize=9.5, color=MUTED)
    for side in ("top", "right", "left"):
        ax.spines[side].set_visible(False)
    ax.spines["bottom"].set_color(GRID)
    ax.tick_params(colors=MUTED, labelsize=9.5, length=0)


def save(fig, name):
    fig.tight_layout()
    fig.savefig(CHARTS / name, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def chart_segments(con):
    df = con.sql(
        "SELECT tech_segment, postings, share_of_tech FROM segment_summary "
        "WHERE tech_segment NOT LIKE 'All%' ORDER BY postings"
    ).df()
    fig, ax = plt.subplots(figsize=(7.5, 3.4))
    bars = ax.barh(df.tech_segment, df.postings, color=TECH, height=0.55)
    for bar, n, s in zip(bars, df.postings, df.share_of_tech):
        ax.text(bar.get_width() + 8, bar.get_y() + bar.get_height() / 2, f"{n:,}  ({s:.0%})", va="center", fontsize=9.5, color=INK)
    ax.set_xlim(0, df.postings.max() * 1.25)
    ax.xaxis.set_visible(False)
    style(ax, "Tech job postings by segment", "Deduplicated VietJobs postings, Jul-Oct 2025")
    save(fig, "01_tech_segments.png")


def chart_salary(con):
    df = con.sql(
        "SELECT segment, experience_band, median_salary_m_vnd FROM salary_by_experience "
        "WHERE segment IN ('All tech roles', 'All postings (market)') ORDER BY experience_band"
    ).df()
    bands = ["0-1 yr", "2-4 yrs", "5+ yrs"]
    tech = [df[(df.segment == "All tech roles") & (df.experience_band == b)].median_salary_m_vnd.iloc[0] for b in bands]
    market = [df[(df.segment == "All postings (market)") & (df.experience_band == b)].median_salary_m_vnd.iloc[0] for b in bands]
    fig, ax = plt.subplots(figsize=(7.5, 3.6))
    x = range(len(bands))
    w = 0.36
    b1 = ax.bar([i - w / 2 - 0.01 for i in x], tech, w, color=TECH, label="Tech roles")
    b2 = ax.bar([i + w / 2 + 0.01 for i in x], market, w, color=MARKET, label="All postings")
    for bars in (b1, b2):
        for bar in bars:
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.8, f"{bar.get_height():.0f}", ha="center", fontsize=9.5, color=INK)
    ax.set_xticks(list(x), [f"{b} experience" for b in bands])
    ax.yaxis.set_visible(False)
    ax.legend(frameon=False, fontsize=9.5, loc="upper left")
    style(ax, "Median advertised salary (million VND / month)", "Experience doubles tech pay (12 to 24) vs +33% across all jobs")
    save(fig, "02_salary_by_experience.png")


def chart_entry(con):
    df = con.sql(
        "SELECT tech_segment, entry_level_share FROM segment_summary ORDER BY entry_level_share"
    ).df()
    fig, ax = plt.subplots(figsize=(7.5, 3.6))
    colors = [MARKET if s == "All postings (market)" else TECH for s in df.tech_segment]
    bars = ax.barh(df.tech_segment, df.entry_level_share, color=colors, height=0.55)
    for bar, v in zip(bars, df.entry_level_share):
        ax.text(bar.get_width() + 0.01, bar.get_y() + bar.get_height() / 2, f"{v:.0%}", va="center", fontsize=9.5, color=INK)
    ax.set_xlim(0, 0.75)
    ax.xaxis.set_visible(False)
    style(ax, "Share of postings open to 0-1 year of experience", "Fewer than 1 in 3 tech postings hire at entry level")
    save(fig, "03_entry_level_share.png")


def chart_skills(con):
    df = con.sql("SELECT skill_group, share_of_tech_postings FROM skill_demand ORDER BY share_of_tech_postings").df()
    fig, ax = plt.subplots(figsize=(7.5, 4.6))
    bars = ax.barh(df.skill_group, df.share_of_tech_postings, color=TECH, height=0.6)
    for bar, v in zip(bars, df.share_of_tech_postings):
        ax.text(bar.get_width() + 0.005, bar.get_y() + bar.get_height() / 2, f"{v:.0%}", va="center", fontsize=9, color=INK)
    ax.set_xlim(0, df.share_of_tech_postings.max() * 1.18)
    ax.xaxis.set_visible(False)
    style(ax, "Skills named in tech postings", "Share of tech postings listing each skill group")
    save(fig, "04_skill_demand.png")


def headline(con):
    seg = con.sql("SELECT * FROM segment_summary").df().set_index("tech_segment")
    gap = con.sql("SELECT * FROM salary_gap").df().set_index("segment")
    q = con.sql("SELECT * FROM quality").df().set_index("metric").value
    geo = con.sql("SELECT * FROM geography").df().set_index("city")
    skills = con.sql("SELECT * FROM skill_demand").df().set_index("skill_group").share_of_tech_postings
    out = {
        "raw_postings": int(q["raw_rows"]),
        "duplicates_removed": int(q["duplicates_removed"]),
        "clean_postings": int(q["clean_rows"]),
        "negotiable_salary_share": round(float(q["negotiable_salary_share"]), 4),
        "tech_postings": int(seg.loc["All tech roles", "postings"]),
        "tech_share_of_all": float(seg.loc["All tech roles", "share_of_all_postings"]),
        "tech_entry_level_share": float(seg.loc["All tech roles", "entry_level_share"]),
        "market_entry_level_share": float(seg.loc["All postings (market)", "entry_level_share"]),
        "tech_salary_entry": float(gap.loc["All tech roles", "entry_median"]),
        "tech_salary_mid": float(gap.loc["All tech roles", "mid_median"]),
        "market_salary_entry": float(gap.loc["All postings (market)", "entry_median"]),
        "market_salary_mid": float(gap.loc["All postings (market)", "mid_median"]),
        "tech_mid_premium": float(gap.loc["All tech roles", "mid_vs_entry_premium"]),
        "market_mid_premium": float(gap.loc["All postings (market)", "mid_vs_entry_premium"]),
        "data_ai_share_of_tech": float(seg.loc["Data & AI", "share_of_tech"]),
        "hanoi_share_of_tech": float(geo.loc["Hanoi", "share_of_tech"]),
        "sql_share": float(skills["SQL & relational databases"]),
        "cloud_share": float(skills["Cloud (AWS / Azure / GCP)"]),
        "devops_share": float(skills["Docker, Kubernetes & CI/CD"]),
        "tech_internship_postings": int(seg.loc["All tech roles", "internship_postings"]),
    }
    (RESULTS / "headline_metrics.json").write_text(json.dumps(out, indent=2), encoding="utf-8")
    return out


def main():
    csv_path = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "data" / "raw" / "VietJobs.csv"
    RESULTS.mkdir(exist_ok=True)
    CHARTS.mkdir(exist_ok=True)
    con = duckdb.connect()
    for name in SQL_FILES:
        sql = (SQL_DIR / name).read_text(encoding="utf-8").replace("data/raw/VietJobs.csv", csv_path.as_posix())
        con.execute(sql)
    for table in EXPORTS:
        con.sql(f"SELECT * FROM {table}").df().to_csv(RESULTS / f"{table}.csv", index=False)
    chart_segments(con)
    chart_salary(con)
    chart_entry(con)
    chart_skills(con)
    print(json.dumps(headline(con), indent=2))


if __name__ == "__main__":
    main()
