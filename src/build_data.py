"""Run the SQL pipeline on the Tinix parquet file and export posting-level tables.

Usage: python src/build_data.py path/to/data.parquet
Outputs (in data/processed/): postings.parquet, skills.parquet, quality.csv, tech_by_year_source.csv
"""
import sys
import time
from pathlib import Path

import duckdb

ROOT = Path(__file__).resolve().parents[1]
SQL = ["01_clean.sql", "02_tech_roles.sql", "03_role_families.sql", "04_skills.sql"]


def main(parquet):
    out = ROOT / "data" / "processed"
    out.mkdir(parents=True, exist_ok=True)
    con = duckdb.connect()
    con.execute(f"CREATE TABLE raw AS SELECT * FROM read_parquet('{Path(parquet).as_posix()}')")
    for name in SQL:
        t = time.time()
        con.execute((ROOT / "sql" / name).read_text(encoding="utf-8"))
        print(f"{name}: {time.time() - t:.0f}s", flush=True)
    con.execute(f"""COPY (SELECT posting_id, id, year, source_style, company_key, is_repost, tech_segment,
                                 role_family, exp_years, salary_m_vnd, location, job_title
                          FROM role_families) TO '{(out / 'postings.parquet').as_posix()}'""")
    con.execute(f"COPY (SELECT posting_id, skill_group FROM family_skills) TO '{(out / 'skills.parquet').as_posix()}'")
    con.execute(f"COPY quality TO '{(out / 'quality.csv').as_posix()}' (HEADER)")
    con.execute(f"""COPY (SELECT j.year, j.source_style, count(*) AS all_postings,
                                 count(t.id) AS tech_postings
                          FROM jobs j LEFT JOIN tech_jobs t USING (id)
                          WHERE NOT j.is_repost GROUP BY ALL ORDER BY ALL)
                    TO '{(out / 'tech_by_year_source.csv').as_posix()}' (HEADER)""")
    print(con.sql("SELECT * FROM quality"))


if __name__ == "__main__":
    main(sys.argv[1])
