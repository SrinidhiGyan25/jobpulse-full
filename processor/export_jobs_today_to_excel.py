#!/usr/bin/env python3
"""
Export all rows from public.jobs_today into an Excel file saved in /data.

Usage:
  1) Using DATABASE_URL:
     export DATABASE_URL="postgresql+psycopg2://user:pass@localhost:5432/gyanjobs"
     python3 export_jobs_today_to_excel.py

  2) Using PG* env vars:
     export PGHOST=localhost PGPORT=5432 PGUSER=gyannidhi PGPASSWORD='...' PGDATABASE=gyanjobs
     python3 export_jobs_today_to_excel.py

Optional:
  OUTDIR=/data OUTNAME=jobs_today_export.xlsx SHEET=jobs_today
"""

import os
import sys
from datetime import datetime, timezone

def require(pkg: str):
    try:
        __import__(pkg)
    except ImportError:
        print(f"Missing dependency: {pkg}. Install with: pip install {pkg}", file=sys.stderr)
        sys.exit(1)

require("pandas")
require("sqlalchemy")
require("openpyxl")

import pandas as pd  # noqa: E402
from sqlalchemy import create_engine, text  # noqa: E402


def build_db_url() -> str:
    # Prefer DATABASE_URL if provided (supports SQLAlchemy URL forms).
    db_url = os.getenv("DATABASE_URL", "").strip()
    if db_url:
        # If user gives plain postgres:// URL, SQLAlchemy can accept postgresql+psycopg2:// too.
        return db_url

    host = os.getenv("PGHOST", "localhost").strip()
    port = os.getenv("PGPORT", "5432").strip()
    user = os.getenv("PGUSER", "").strip()
    pwd = os.getenv("PGPASSWORD", "").strip()
    db = os.getenv("PGDATABASE", "").strip()

    if not (user and db):
        print(
            "ERROR: Set DATABASE_URL or PGUSER + PGDATABASE (and optionally PGPASSWORD/PGHOST/PGPORT).",
            file=sys.stderr,
        )
        sys.exit(2)

    return f"postgresql+psycopg2://{user}:{pwd}@{host}:{port}/{db}"


def main():
    outdir = os.getenv("OUTDIR", "/data").strip() or "/data"
    sheet = os.getenv("SHEET", "jobs_today").strip() or "jobs_today"

    ts = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    default_name = f"jobs_today_{ts}.xlsx"
    outname = os.getenv("OUTNAME", default_name).strip() or default_name

    os.makedirs(outdir, exist_ok=True)
    outpath = os.path.join(outdir, outname)

    db_url = build_db_url()
    engine = create_engine(db_url, pool_pre_ping=True)

    query = text("""
        SELECT
          job_id,
          company_id,
          title,
          source,
          source_job_url,
          source_job_url_norm,
          source_job_url_hash,
          perfect_jd,
          raw_description,
          posted_date,
          main_job,
          sub_job,
          location,
          lat,
          lon,
          last_seen_run,
          created_at,
          updated_at,
          company_name_raw,
          experience_level,
          decision,
          confidence,
          policy_stage,
          none_reason,
          reason
        FROM public.jobs_today
        ORDER BY created_at DESC NULLS LAST, posted_date DESC NULLS LAST;
    """)

    with engine.connect() as conn:
        df = pd.read_sql(query, conn)

    # Write to Excel
    with pd.ExcelWriter(outpath, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet)

        # Nice-to-have: basic formatting (freeze header, autofilter, column widths)
        ws = writer.book[sheet]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        # Set column widths based on header length (capped)
        for col_idx, col_name in enumerate(df.columns, start=1):
            width = min(max(len(str(col_name)) + 2, 12), 45)
            ws.column_dimensions[chr(64 + col_idx) if col_idx <= 26 else ws.cell(row=1, column=col_idx).column_letter].width = width

    print(f"OK: Exported {len(df)} rows to: {outpath}")


if __name__ == "__main__":
    main()
