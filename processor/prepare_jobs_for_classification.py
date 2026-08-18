#!/usr/bin/env python3
import os
from typing import Optional

import pandas as pd
from sqlalchemy import create_engine, text
from sqlalchemy.engine import Engine


# ---------------- CONFIG ----------------
DB_URL = os.getenv(
    "DB_URL",
    "postgresql+psycopg2://gyannidhi:GyanNidhi@localhost:5432/gyanjobs"
)

# Excel that will be produced and then used by your existing classifier
OUTPUT_XLSX = os.getenv(
    "CLASSIFIER_INPUT_XLSX",
    "merged_electronics_jobs.xlsx"
)

# Optional: force a specific ingest_run via env
INGEST_RUN_ID = os.getenv("INGEST_RUN_ID")  # UUID string, or None


# ---------------- HELPERS ----------------
def get_engine() -> Engine:
    return create_engine(DB_URL)


def resolve_ingest_run_id(engine: Engine, explicit_run_id: Optional[str]) -> str:
    """
    If explicit_run_id is provided, verify it exists and return it.
    Otherwise, pick the latest ingest_run by created_at (or run_date desc).
    """
    with engine.begin() as conn:
        if explicit_run_id:
            q = text("SELECT run_id FROM ingest_run WHERE run_id = :rid")
            row = conn.execute(q, {"rid": explicit_run_id}).fetchone()
            if not row:
                raise RuntimeError(f"INGEST_RUN_ID={explicit_run_id} not found in ingest_run")
            return str(row[0])

        # Auto-pick the most recent run
        q = text("""
            SELECT run_id
            FROM ingest_run
            ORDER BY created_at DESC, run_date DESC
            LIMIT 1
        """)
        row = conn.execute(q).fetchone()
        if not row:
            raise RuntimeError("No rows in ingest_run; nothing to prepare.")
        return str(row[0])


def fetch_new_staging_jobs(engine: Engine, run_id: str) -> pd.DataFrame:
    """
    Return only those staging_jobs for the given run_id that
    do NOT already exist in job_role (by source_job_url, is_current = true).
    """
    # NOTE:
    # - We join on source_job_url because job_role has a unique index on that.
    # - We filter jr.job_id IS NULL to keep only "new" jobs.
    # - If some jobs have NULL source_job_url, they will all be treated as new.
    query = text("""
        SELECT
            s.staging_id,
            s.source,
            s.source_job_url,
            s.title,
            s.company_name_raw,
            s.location,
            s.posted_date,
            s.perfect_jd,
            s.raw_description,
            s.emails_found,
            s.lat,
            s.lon,
            s.main_job,
            s.sub_job,
            s.experience_level
        FROM staging_jobs s
        LEFT JOIN job_role jr
          ON jr.source_job_url = s.source_job_url
         AND jr.is_current = TRUE
        WHERE s.ingest_run_id = :run_id
          AND jr.job_id IS NULL
    """)

    with engine.begin() as conn:
        rows = conn.execute(query, {"run_id": run_id}).fetchall()

    if not rows:
        return pd.DataFrame()

    df = pd.DataFrame(rows, columns=[
        "staging_id",
        "source",
        "source_job_url",
        "title",
        "company_name_raw",
        "location",
        "posted_date",
        "perfect_jd",
        "raw_description",
        "emails_found",
        "lat",
        "lon",
        "main_job",
        "sub_job",
        "experience_level",
    ])

    return df


def transform_for_classifier(df: pd.DataFrame) -> pd.DataFrame:
    """
    Rename columns so your existing classification script can read the Excel
    without changing its column-detection logic.
    """
    # Your classifier looks for:
    #   title_col    = "title", "job_title", "Job Title", "position"
    #   desc_col     = "perfect_jd", "raw_description", "description", ...
    #   company_col  = "company", "company_name"
    #   location_col = "location", "city"
    #   url_col      = "job_url", "url", "link"
    #
    # So we just make sure the obvious names exist.
    out = df.copy()

    # Company
    if "company_name_raw" in out.columns and "company" not in out.columns:
        out["company"] = out["company_name_raw"]

    # Job URL
    if "source_job_url" in out.columns and "job_url" not in out.columns:
        out["job_url"] = out["source_job_url"]

    # Keep only what classifier cares about + helpful metadata
    keep_cols = [
        "title",
        "company",
        "company_name_raw",
        "location",
        "posted_date",
        "perfect_jd",
        "raw_description",
        "job_url",
        "source",
        "staging_id",
        "main_job",
        "sub_job",
        "lat",
        "lon",
        "experience_level",
        "emails_found",
    ]
    # Filter to cols that actually exist
    keep_cols = [c for c in keep_cols if c in out.columns]

    return out[keep_cols]


def main():
    print(f"[prepare_jobs_for_classification] Using DB: {DB_URL}")
    engine = get_engine()

    run_id = resolve_ingest_run_id(engine, INGEST_RUN_ID)
    print(f"[prepare_jobs_for_classification] Using ingest_run_id: {run_id}")

    df_new = fetch_new_staging_jobs(engine, run_id)

    if df_new.empty:
        print("[prepare_jobs_for_classification] No NEW jobs found for this run.")
        print(f"No Excel written. If your classifier expects a file, it may find 0 rows.")
        return

    df_for_classifier = transform_for_classifier(df_new)
    print(f"[prepare_jobs_for_classification] New jobs to classify: {len(df_for_classifier)}")

    df_for_classifier.to_excel(OUTPUT_XLSX, index=False)
    print(f"[prepare_jobs_for_classification] Wrote Excel for classifier: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
