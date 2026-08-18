#!/usr/bin/env python3
import os
import argparse
from typing import Optional, Dict

import pandas as pd
from sqlalchemy import create_engine, text


def get_first_existing(df: pd.DataFrame, *names: str) -> Optional[str]:
    """Return the first column name that exists in the dataframe, or None."""
    for n in names:
        if n in df.columns:
            return n
    return None


def load_existing_decisions(db_url: str) -> Dict[str, str]:
    """
    Load existing job decisions from job_role.

    Key: normalized source_job_url (strip/lower)
    Value: main_job (the label / decision)
    """
    engine = create_engine(db_url)
    query = text("""
        SELECT source_job_url, main_job
        FROM job_role
        WHERE is_current = TRUE
          AND source_job_url IS NOT NULL
          AND main_job IS NOT NULL
    """)

    mapping: Dict[str, str] = {}
    with engine.begin() as conn:
        for row in conn.execute(query):
            url, main_job = row
            if not url or not main_job:
                continue
            key = str(url).strip().lower()
            mapping[key] = str(main_job)
    return mapping


def main():
    parser = argparse.ArgumentParser(
        description="Pre-fill decisions in Excel using existing job_role rows."
    )
    parser.add_argument(
        "--input",
        required=True,
        help="Input Excel file (freshly fetched jobs).",
    )
    parser.add_argument(
        "--output",
        required=True,
        help="Output Excel file with decisions pre-filled and needs_role_classification flag.",
    )
    parser.add_argument(
        "--db",
        default=os.getenv("DB_URL", "postgresql+psycopg2://gyannidhi:GyanNidhi@localhost:5432/gyanjobs"),
        help="Postgres DB URL (default from DB_URL env).",
    )

    args = parser.parse_args()

    db_url = args.db
    input_xlsx = args.input
    output_xlsx = args.output

    print(f"[prep] Reading Excel from: {input_xlsx}")
    df = pd.read_excel(input_xlsx)

    # Detect URL & main_job columns
    url_col = get_first_existing(df, "job_url", "url", "link", "source_job_url")
    if not url_col:
        raise RuntimeError("Could not find any URL column (job_url/url/link/source_job_url) in Excel.")

    if "main_job" not in df.columns:
        # Create the column if it doesn't exist yet
        df["main_job"] = None

    # Add/ensure flag column
    if "needs_role_classification" not in df.columns:
        df["needs_role_classification"] = 1  # default: needs classification

    print(f"[prep] Connecting to DB: {db_url}")
    mapping = load_existing_decisions(db_url)
    print(f"[prep] Loaded {len(mapping)} existing classified URLs from job_role.")

    # Pre-fill decisions
    reused = 0
    total = len(df)

    for idx, row in df.iterrows():
        url_raw = row.get(url_col, "")
        if not isinstance(url_raw, str):
            url_raw = str(url_raw) if url_raw is not None else ""
        key = url_raw.strip().lower()
        if not key:
            # No URL => cannot match DB; leave for classification
            df.at[idx, "needs_role_classification"] = 1
            continue

        if key in mapping:
            # We already classified this URL in job_role
            existing_label = mapping[key]
            # Only override main_job if it's empty, or if you always want DB truth
            if pd.isna(row.get("main_job")) or not str(row.get("main_job")).strip():
                df.at[idx, "main_job"] = existing_label

            df.at[idx, "needs_role_classification"] = 0
            reused += 1
        else:
            # No prior decision in DB
            df.at[idx, "needs_role_classification"] = 1

    print(f"[prep] Total rows: {total}, reused decisions from DB: {reused}, still to classify: {total - reused}")

    print(f"[prep] Writing updated Excel to: {output_xlsx}")
    df.to_excel(output_xlsx, index=False)
    print("[prep] Done.")


if __name__ == "__main__":
    main()
