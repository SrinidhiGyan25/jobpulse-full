#!/usr/bin/env python3
"""
preparation_two.py

Use the Excel file as the BUS.

Purpose:
- Load the daily-scraped Excel.
- Normalize job URLs.
- Look up existing classification results in job_role using normalized URL.
- Fill classification columns in the Excel for jobs that are already classified.
- Leave rows without a prior classification empty.
- Write the updated Excel back (by default, IN-PLACE).

Then classification.py runs on this Excel and only classifies rows that still
have no decision, and excel_to_db.py ingests all rows (old + new) into DB.
"""

import os
import re
import zipfile
from pathlib import Path
from typing import List, Optional
from urllib.parse import urlparse, urlunparse, parse_qsl, urlencode, unquote

import pandas as pd
from sqlalchemy import create_engine, MetaData, Table, select
from sqlalchemy.engine import Engine

# ---------------- CONFIG ----------------

DB_URL = os.getenv(
    "DB_URL",
    "postgresql+psycopg2://gyannidhi:GyanNidhi@localhost:5432/gyanjobs"
)

# Excel bus file to read/update
EXCEL_FILE = os.getenv("EXCEL_FILE", "daily_jobs.xlsx")

# If OUTPUT_EXCEL is not set, we overwrite EXCEL_FILE in-place
OUTPUT_EXCEL = os.getenv("OUTPUT_EXCEL", EXCEL_FILE)

# Classification columns we care about
CLS_COLS = ["decision", "confidence", "policy_stage", "none_reason", "reason"]

# ---------------- XLSX Repair / Sanitization ----------------
# These characters can break XLSX XML parsing (openpyxl/pandas)
_ILLEGAL_XML_RE = re.compile(
    r"[\x00-\x08\x0B\x0C\x0E-\x1F]"   # control chars not allowed in XML 1.0
    r"|[\uD800-\uDFFF]"              # surrogate halves
    r"|[\uFFFE\uFFFF]"               # noncharacters
    r"|[\uFDD0-\uFDEF]"              # noncharacters
)


def repair_xlsx_inplace_if_needed(xlsx_path: str) -> str:
    """
    If EXCEL_FILE contains illegal XML chars (common in scraped text),
    openpyxl/pandas may fail with ElementTree.ParseError.
    This repairs the XLSX by stripping illegal chars from xl/*.xml.

    Returns:
      - original path if repair not needed/used
      - repaired path (same dir, *_REPAIRED.xlsx) when repair is created/used
    """
    src = Path(xlsx_path)
    repaired = src.with_name(src.stem + "_REPAIRED" + src.suffix)

    # If a repaired copy already exists, use it.
    if repaired.exists():
        return str(repaired)

    # Build repaired zip by sanitizing xl/*.xml
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(
        repaired, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)

            if item.filename.startswith("xl/") and item.filename.endswith(".xml"):
                try:
                    txt = data.decode("utf-8")
                except UnicodeDecodeError:
                    txt = data.decode("utf-8", errors="ignore")
                txt = _ILLEGAL_XML_RE.sub("", txt)
                data = txt.encode("utf-8")

            zout.writestr(item, data)

    return str(repaired)


def sanitize_df_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """
    Remove illegal control characters that can break XLSX XML.
    Apply to object/text columns only.
    """
    def _clean_val(v):
        if pd.isna(v):
            return v
        return _ILLEGAL_XML_RE.sub("", str(v))

    obj_cols = df.select_dtypes(include=["object", "string"]).columns
    for c in obj_cols:
        df[c] = df[c].map(_clean_val)
    return df


# ---------------- Helpers ----------------

def get_engine() -> Engine:
    return create_engine(DB_URL)


def normalize_url(url: Optional[str]) -> Optional[str]:
    """
    Stable offline URL normalization (same idea as excel_to_db.py).
    This lets us match job_role.source_job_url_norm reliably.
    """
    if not url:
        return None
    u = str(url).strip()
    if not u:
        return None

    # Ensure scheme
    if "://" not in u:
        u = "http://" + u

    p = urlparse(u)
    scheme = (p.scheme or "http").lower()
    hostname = (p.hostname or "").lower() if p.hostname else ""
    netloc = hostname
    if p.port and not ((p.port == 80 and scheme == "http") or (p.port == 443 and scheme == "https")):
        netloc = f"{hostname}:{p.port}"

    path = p.path or "/"
    while "//" in path:
        path = path.replace("//", "/")

    try:
        path = unquote(path)
    except Exception:
        pass

    # Drop tracking query params & sort
    TRACKING_PARAMS = {
        "utm_source", "utm_medium", "utm_campaign", "utm_term", "utm_content",
        "fbclid", "gclid", "mc_cid", "mc_eid"
    }
    q = parse_qsl(p.query, keep_blank_values=True)
    q = [(k, v) for (k, v) in q if k not in TRACKING_PARAMS]
    q.sort()
    query = urlencode(q, doseq=True)

    # Drop fragment
    normalized = urlunparse((scheme, netloc, path, "", query, ""))

    # If not root, strip trailing slash
    if normalized.endswith("/") and path != "/":
        normalized = normalized[:-1]
    return normalized


def detect_col(df: pd.DataFrame, names: List[str]) -> Optional[str]:
    """
    Return first existing column from a list of candidate column names (case-insensitive).
    """
    lower_map = {str(c).strip().lower(): c for c in df.columns}
    for n in names:
        key = n.lower()
        if key in lower_map:
            return lower_map[key]
    return None


def fetch_existing_classifications(engine: Engine, norm_urls: List[str]) -> pd.DataFrame:
    """
    Fetch existing classification data from job_role for the given normalized URLs.
    Returns a DataFrame with at least 'source_job_url_norm' and CLS_COLS (if present).
    """
    if not norm_urls:
        return pd.DataFrame()

    metadata = MetaData()
    job_role = Table("job_role", metadata, autoload_with=engine)

    # Ensure the columns exist in job_role; be defensive so this script
    # still works even if some classification columns are not yet added.
    jr_cols = set(job_role.c.keys())
    select_cols = [job_role.c.source_job_url_norm]
    for c in CLS_COLS:
        if c in jr_cols:
            select_cols.append(job_role.c[c])

    # If we only have URL and nothing else, just return empty (no point)
    if len(select_cols) == 1:
        return pd.DataFrame()

    # Query rows for these URLs
    with engine.begin() as conn:
        q = select(*select_cols).where(job_role.c.source_job_url_norm.in_(norm_urls))
        rows = conn.execute(q).mappings().all()

    if not rows:
        return pd.DataFrame()

    return pd.DataFrame(rows)


# ---------------- Pre-fill Logic (dtype-safe) ----------------

_FAKE_NULLS = {"", "nan", "NaN", "NONE", "None", "null", "NULL"}


def _clean_string_series(s: pd.Series) -> pd.Series:
    """
    Convert to pandas StringDtype, trim, and turn fake null strings into <NA>.
    """
    s = s.astype("string")
    s = s.str.strip()
    s = s.mask(s.isin(list(_FAKE_NULLS)), pd.NA)
    return s


def prefill_from_db(merged: pd.DataFrame) -> pd.DataFrame:
    """
    Fill classification columns from DB only where Excel values are missing.
    Uses combine_first to avoid dtype-breaking .loc assignments.
    """
    for c in CLS_COLS:
        db_col = f"{c}_db"
        if db_col not in merged.columns:
            continue

        if c == "confidence":
            # keep numeric
            merged[c] = pd.to_numeric(merged[c], errors="coerce")
            merged[db_col] = pd.to_numeric(merged[db_col], errors="coerce")
            merged[c] = merged[c].combine_first(merged[db_col])
        else:
            merged[c] = _clean_string_series(merged[c])
            merged[db_col] = _clean_string_series(merged[db_col])
            merged[c] = merged[c].combine_first(merged[db_col])

    return merged


# ---------------- Main ----------------

def main():
    print(f"[prepare] Using DB: {DB_URL}")
    print(f"[prepare] Input Excel: {EXCEL_FILE}")
    print(f"[prepare] Output Excel: {OUTPUT_EXCEL}")

    if not os.path.exists(EXCEL_FILE):
        raise RuntimeError(f"Excel file not found: {EXCEL_FILE}")

    # Load Excel bus (repair if needed)
    try:
        df = pd.read_excel(EXCEL_FILE)
    except Exception as e:
        print(f"[prepare] ERROR reading Excel: {e}")
        print("[prepare] Attempting XLSX repair (strip illegal XML chars) and retry...")
        repaired_path = repair_xlsx_inplace_if_needed(EXCEL_FILE)
        print(f"[prepare] Using repaired Excel: {repaired_path}")
        df = pd.read_excel(repaired_path)

    print(f"[prepare] Rows in Excel: {len(df)}")

    if df.empty:
        print("[prepare] Excel is empty; nothing to do.")
        df = sanitize_df_for_excel(df)
        df.to_excel(OUTPUT_EXCEL, index=False)
        return

    # Detect core columns (job URL, etc.)
    job_url_col = detect_col(df, ["job_url", "source_job_url", "job_url_direct", "url", "link"])
    if job_url_col is None:
        print("[prepare] WARNING: no job_url/source_job_url column found; "
              "cannot pre-fill classifications. Writing passthrough Excel.")
        df = sanitize_df_for_excel(df)
        df.to_excel(OUTPUT_EXCEL, index=False)
        return

    # Ensure classification columns exist (as nullable types)
    # decision/policy_stage/none_reason/reason as strings; confidence numeric
    if "confidence" not in df.columns:
        df["confidence"] = pd.NA
    for c in ["decision", "policy_stage", "none_reason", "reason"]:
        if c not in df.columns:
            df[c] = pd.NA

    # If columns exist, normalize them to safe types
    df["confidence"] = pd.to_numeric(df["confidence"], errors="coerce")
    for c in ["decision", "policy_stage", "none_reason", "reason"]:
        df[c] = _clean_string_series(df[c])

    # Compute normalized URL for each row
    df["_job_url_norm"] = df[job_url_col].apply(normalize_url)
    unique_norms = sorted(set(u for u in df["_job_url_norm"].dropna() if u))

    print(f"[prepare] Unique normalized URLs in Excel: {len(unique_norms)}")

    engine = get_engine()
    df_db = fetch_existing_classifications(engine, unique_norms)

    if df_db.empty:
        print("[prepare] No matching URLs found in job_role; nothing to pre-fill.")
        df = sanitize_df_for_excel(df)
        df.to_excel(OUTPUT_EXCEL, index=False)
        return

    print(f"[prepare] Found {len(df_db)} matching rows in job_role for pre-fill.")

    # Ensure DB frame has all classification columns (may be missing in schema)
    for c in CLS_COLS:
        if c not in df_db.columns:
            df_db[c] = pd.NA

    # Normalize DB dtypes to match our expectations
    df_db["confidence"] = pd.to_numeric(df_db["confidence"], errors="coerce")
    for c in ["decision", "policy_stage", "none_reason", "reason"]:
        df_db[c] = _clean_string_series(df_db[c])

    # Merge Excel rows with DB classifications on normalized URL
    merged = df.merge(
        df_db,
        how="left",
        left_on="_job_url_norm",
        right_on="source_job_url_norm",
        suffixes=("", "_db"),
    )

    # Pre-fill classification columns (dtype-safe)
    merged = prefill_from_db(merged)

    # Drop helper columns
    drop_cols = [col for col in merged.columns if col.endswith("_db")] + ["source_job_url_norm", "_job_url_norm"]
    merged_final = merged.drop(columns=[c for c in drop_cols if c in merged.columns])

    print("[prepare] Classification columns pre-filled from DB where available.")
    print(f"[prepare] Writing updated Excel: {OUTPUT_EXCEL}")

    # Sanitize before writing to avoid creating a broken XLSX
    merged_final = sanitize_df_for_excel(merged_final)
    merged_final.to_excel(OUTPUT_EXCEL, index=False)

    print("[prepare] Done.")


if __name__ == "__main__":
    main()
