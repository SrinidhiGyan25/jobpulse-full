#!/usr/bin/env python3
import hashlib
import os
from typing import Optional
from urllib.parse import urlparse, urlunparse, parse_qsl, urlencode, unquote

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


# --- URL normalization helpers (matching excel_to_db_two.py) ---
TRACKING_PARAMS = {
    "utm_source", "utm_medium", "utm_campaign", "utm_term", "utm_content",
    "fbclid", "gclid", "mc_cid", "mc_eid"
}

def sha1_hexdigest(s: str) -> str:
    return hashlib.sha1((s or "").encode("utf-8")).hexdigest()

def normalize_url(url: Optional[str]) -> Optional[str]:
    """Stable offline URL normalization (no network calls). Returns None for empty input."""
    if not url:
        return None
    u = str(url).strip()
    if not u:
        return None
    if "://" not in u:
        u = "http://" + u
    p = urlparse(u)
    scheme = (p.scheme or "http").lower()
    hostname = (p.hostname or "").lower() if p.hostname else ""
    netloc = hostname
    # keep non-default port
    if p.port and not ((p.port == 80 and scheme == "http") or (p.port == 443 and scheme == "https")):
        netloc = f"{hostname}:{p.port}"
    path = p.path or "/"
    # collapse repeated slashes
    while "//" in path:
        path = path.replace("//", "/")
    try:
        path = unquote(path)
    except Exception:
        pass
    # normalize query: drop tracking params and sort the rest
    q = parse_qsl(p.query, keep_blank_values=True)
    q = [(k, v) for (k, v) in q if k not in TRACKING_PARAMS]
    q.sort()
    query = urlencode(q, doseq=True)
    # drop fragment
    normalized = urlunparse((scheme, netloc, path, "", query, ""))
    # strip trailing slash for non-root
    if normalized.endswith("/") and path != "/":
        normalized = normalized[:-1]
    return normalized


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
    do NOT already exist in job_role (by normalized source_job_url_hash, is_current = true).
    Uses same normalization & hashing logic as excel_to_db_two.py for deduplication.
    """
    # Fetch all staging_jobs for this run
    staging_query = text("""
        SELECT
            s.staging_id,
            s.source,
            s.source_job_url,
            s.web_url,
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
        WHERE s.ingest_run_id = :run_id
    """)

    # Fetch all current job_role entries with their URL hashes for deduplication
    job_role_query = text("""
        SELECT source_job_url_hash
        FROM job_role
        WHERE is_current = TRUE
    """)

    with engine.begin() as conn:
        staging_rows = conn.execute(staging_query, {"run_id": run_id}).fetchall()
        job_role_rows = conn.execute(job_role_query).fetchall()

    if not staging_rows:
        return pd.DataFrame()

    # Build set of existing URL hashes for fast lookup
    existing_hashes = {row[0] for row in job_role_rows if row[0]}

    # Create DataFrame from staging rows
    df = pd.DataFrame(staging_rows, columns=[
        "staging_id",
        "source",
        "source_job_url",
        "web_url",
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

    # Compute normalized URL hash for each staging row (same logic as importer)
    def compute_url_hash(row):
        raw_url = row["source_job_url"] or row["web_url"] or None
        norm_url = normalize_url(raw_url) if raw_url else None
        return sha1_hexdigest(norm_url) if norm_url else None

    df["_computed_hash"] = df.apply(compute_url_hash, axis=1)

    # Keep only rows whose hash is NOT in existing job_role
    df_new = df[~df["_computed_hash"].isin(existing_hashes)].copy()
    df_new = df_new.drop(columns=["_computed_hash", "web_url"])  # drop helper columns

    return df_new


def transform_for_classifier(df: pd.DataFrame) -> pd.DataFrame:
    """
    Prepare the DataFrame for the classifier while KEEPING ALL COLUMNS.

    - Adds classifier-friendly alias columns:
        company   <- company_name_raw (if company not already present)
        job_url   <- source_job_url    (if job_url not already present)
    - Returns all original columns plus aliases, with important ones ordered first.
    """
    out = df.copy()

    # --- Add aliases expected by the classifier ---

    # Company
    if "company_name_raw" in out.columns and "company" not in out.columns:
        out["company"] = out["company_name_raw"]

    # Job URL
    if "source_job_url" in out.columns and "job_url" not in out.columns:
        out["job_url"] = out["source_job_url"]

    # --- Column ordering: important ones first, then everything else ---

    preferred_order = [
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

    ordered_cols = []

    # First, add preferred columns that actually exist
    for col in preferred_order:
        if col in out.columns and col not in ordered_cols:
            ordered_cols.append(col)

    # Then, append any remaining columns in their original order
    for col in out.columns:
        if col not in ordered_cols:
            ordered_cols.append(col)

    return out[ordered_cols]


def main():
    print(f"[prepare_jobs_for_classification] Using DB: {DB_URL}")
    engine = get_engine()

    run_id = resolve_ingest_run_id(engine, INGEST_RUN_ID)
    print(f"[prepare_jobs_for_classification] Using ingest_run_id: {run_id}")

    df_new = fetch_new_staging_jobs(engine, run_id)

    if df_new.empty:
        print("[prepare_jobs_for_classification] No NEW jobs found for this run.")
        print("No Excel written. If your classifier expects a file, it may find 0 rows.")
        return

    df_for_classifier = transform_for_classifier(df_new)
    print(f"[prepare_jobs_for_classification] New jobs to classify: {len(df_for_classifier)}")

    df_for_classifier.to_excel(OUTPUT_XLSX, index=False)
    print(f"[prepare_jobs_for_classification] Wrote Excel for classifier: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
