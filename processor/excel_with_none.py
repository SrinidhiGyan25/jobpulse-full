#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Robust excel_to_db importer (Mode C: domain-first, then fuzzy auto-assign at SIM_REVIEW_MIN).
- Uses savepoints to avoid a single failure aborting whole run.
- Keeps audit rows for auto-assigned fuzzy matches (status='auto_assigned').
- Defensive about missing columns in reflected tables.
- Adds URL normalization + hashing and ON CONFLICT upsert on source_job_url_hash to prevent duplicates.
- NEW: carries classification columns (decision, confidence, policy_stage, none_reason, reason)
       from Excel -> staging_jobs -> job_role (and jobs_today if columns exist).
"""

import argparse
import hashlib
import json
import os
import sys
from datetime import datetime, timezone
from typing import Optional
from urllib.parse import urlparse, urlunparse, parse_qsl, urlencode, unquote

import pandas as pd
from sqlalchemy import MetaData, Table, create_engine, func, select, text
from sqlalchemy.exc import IntegrityError
import uuid
import traceback

# ---------------- Configurable thresholds ----------------
SIM_AUTO_ASSIGN = 0.90   # very confident -> auto assign
SIM_REVIEW_MIN = 0.40    # Mode C: auto-assign at or above this (with audit)
SIM_REVIEW_MAX = SIM_AUTO_ASSIGN

# ---------------- Helpers ----------------
def is_uuid_like(v):
    try:
        uuid.UUID(str(v))
        return True
    except Exception:
        return False

def make_job_hash(title, company, location, posted_date):
    s = "||".join([str(title or ""), str(company or ""), str(location or ""), str(posted_date or "")]).lower()
    return hashlib.sha1(s.encode("utf-8")).hexdigest()

def extract_domain(url_or_text: Optional[str]) -> Optional[str]:
    if not url_or_text:
        return None
    s = str(url_or_text).strip()
    if s == "":
        return None
    try:
        parsed = urlparse(s if "://" in s else ("http://" + s))
        host = parsed.hostname
        if not host:
            return None
        host = host.lower()
        if host.startswith("www."):
            host = host[4:]
        return host
    except Exception:
        s2 = s.split("/")[0].split(":")[0].lower()
        if s2.startswith("www."):
            s2 = s2[4:]
        return s2 if "." in s2 else None

def safe_print(*args, **kwargs):
    """Always print to stderr for logs to keep stdout clean if needed."""
    print(*args, file=sys.stderr, **kwargs)

# --- URL normalization helpers ---
TRACKING_PARAMS = {
    "utm_source","utm_medium","utm_campaign","utm_term","utm_content",
    "fbclid","gclid","mc_cid","mc_eid"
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

# ---------------- Main importer ----------------
def main(args):
    excel_path = args.excel
    db_url = args.db

    if not os.path.exists(excel_path):
        safe_print("Excel file not found:", excel_path)
        sys.exit(1)

    safe_print("Loading Excel:", excel_path)
    df = pd.read_excel(excel_path)
    safe_print("Rows in Excel:", len(df))

    def col(name):
        for c in df.columns:
            if c and str(c).strip().lower() == name.lower():
                return c
        return None

    # Core columns
    col_title = col("title")
    col_company = col("company")
    col_location = col("location")
    col_job_url = (
    col("job_url") or col("source_job_url") or col("job_url_direct") or
    col("joburl") or col("job url") or col("url") or col("link")
)
    col_web_url = col("web_url") or col("website") or col("company_url")
    col_perfect_jd = col("perfect_jd")
    col_description = col("description")
    col_source = col("source")
    col_created = col("created") or col("posted_date") or col("posted")
    col_experience = col("experience_level")  # ?? experience_level in Excel

    # Classification columns (added by classifier)
    col_decision     = col("decision")
    col_confidence   = col("confidence")
    col_policy_stage = col("policy_stage")
    col_none_reason  = col("none_reason")
    col_reason_txt   = col("reason")

    if not col_perfect_jd:
        safe_print("ERROR: could not find 'perfect_jd' column - aborting.")
        sys.exit(1)

    # Ensure columns exist in df for consistent access
    if col_title is None:
        df["title"] = ""
        col_title = "title"
    if col_company is None:
        df["company"] = ""
        col_company = "company"
    if col_location is None:
        df["location"] = ""
        col_location = "location"
    if col_job_url is None:
        df["job_url"] = ""
        col_job_url = "job_url"
    if col_web_url is None:
        df["web_url"] = ""
        col_web_url = "web_url"
    if col_description is None:
        df["description"] = ""
        col_description = "description"
    if col_source is None:
        df["source"] = ""
        col_source = "source"
    if col_created is None:
        df["created"] = None
        col_created = "created"
    if col_experience is None:
        df["experience_level"] = None
        col_experience = "experience_level"

    # Ensure classification columns exist (even if empty) so r.get(...) is safe
    if col_decision is None:
        df["decision"] = None
        col_decision = "decision"
    if col_confidence is None:
        df["confidence"] = None
        col_confidence = "confidence"
    if col_policy_stage is None:
        df["policy_stage"] = None
        col_policy_stage = "policy_stage"
    if col_none_reason is None:
        df["none_reason"] = None
        col_none_reason = "none_reason"
    if col_reason_txt is None:
        df["reason"] = None
        col_reason_txt = "reason"

    safe_print("Connecting to DB:", db_url)
    engine = create_engine(db_url, pool_size=5, max_overflow=10)
    metadata = MetaData()

    # reflect tables; if any don't exist, reflect will raise; we catch below
    try:
        company        = Table("company", metadata, autoload_with=engine)
        staging_jobs   = Table("staging_jobs", metadata, autoload_with=engine)
        ingest_run     = Table("ingest_run", metadata, autoload_with=engine)
        job_role       = Table("job_role", metadata, autoload_with=engine)
        review_queue   = Table("review_queue", metadata, autoload_with=engine)
        company_contact = Table("company_contact", metadata, autoload_with=engine)
        scrape_queue   = Table("scrape_queue", metadata, autoload_with=engine)
        # reflect jobs_today so we can be defensive about columns
        jobs_today     = Table("jobs_today", metadata, autoload_with=engine)
    except Exception as e:
        safe_print("ERROR: failed to reflect tables from database:", e)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)

    now = datetime.now(timezone.utc)

    # Column sets for defensive behaviour
    staging_cols   = set(staging_jobs.c.keys())
    job_role_cols  = set(job_role.c.keys())
    jobs_today_cols = set(jobs_today.c.keys())
    company_cols   = set(company.c.keys())

    has_cls_job_role = all(c in job_role_cols for c in ["decision", "confidence", "policy_stage", "none_reason", "reason"])
    has_cls_jobs_today = all(c in jobs_today_cols for c in ["decision", "confidence", "policy_stage", "none_reason", "reason"])

    company_has_name_raw = "company_name_raw" in company_cols  # if not, we’ll use canonical_name

    # main transaction (committed at end). Use nested savepoints for fragile ops.
    with engine.begin() as conn:
        # 1) create ingest_run
        try:
            with conn.begin_nested():
                res = conn.execute(ingest_run.insert().values(
                    run_date=now.date(),
                    file_name=os.path.basename(excel_path),
                    source="job_feeds",
                    rows_parsed=len(df),
                    rows_failed=0,
                    notes=None,
                    created_at=now
                ))
                run_id = res.inserted_primary_key[0]
        except Exception as e:
            safe_print("[FATAL] failed to create ingest_run:", e)
            traceback.print_exc(file=sys.stderr)
            # can't proceed safely without run_id
            return

        safe_print("Created ingest_run:", run_id)

        # 2) insert staging rows in bulk
        staging_rows = []
        for _, r in df.iterrows():
            # Skip rows where decision is missing or a null-like string
            _dec = r.get(col_decision)
            if _dec is None or (isinstance(_dec, float) and pd.isna(_dec)) or str(_dec).strip().lower() in ("none", "nan", ""):
                continue

            raw = {}
            for c in df.columns:
                v = r[c]
                if pd.isna(v):
                    v = None
                raw[c] = v

            # Normalize experience_level to int or None
            exp_val = r.get(col_experience)
            if pd.isna(exp_val):
                exp_val = None
            else:
                try:
                    exp_val = int(exp_val)
                except (ValueError, TypeError):
                    exp_val = None

            st = {
                "ingest_run_id": run_id,
                "source": r.get(col_source) or None,
                "source_job_url": r.get(col_job_url) or None,
                "web_url": r.get(col_web_url) or None,
                "title": r.get(col_title) or None,
                "company_name_raw": r.get(col_company) or None,
                "location": r.get(col_location) or None,
                "posted_date": pd.to_datetime(r.get(col_created)).date()
                    if r.get(col_created) is not None and not pd.isna(r.get(col_created)) else None,
                "perfect_jd": r.get(col_perfect_jd) or None,
                "raw_description": r.get(col_description) or None,
                "emails_found": r.get("emails") or r.get("emails_found") or None,
                "lat": r.get("lat") if "lat" in r.index else None,
                "lon": r.get("lon") if "lon" in r.index else None,
                "main_job": r.get("main_job") if "main_job" in r.index else None,
                "sub_job": r.get("sub_job") if "sub_job" in r.index else None,
                "experience_level": exp_val,
                # NEW: classification fields (if columns exist in staging_jobs)
                "decision": r.get(col_decision),
                "confidence": r.get(col_confidence),
                "policy_stage": r.get(col_policy_stage),
                "none_reason": r.get(col_none_reason),
                "reason": r.get(col_reason_txt),
                "raw_row": json.dumps(raw, default=str),
                "created_at": now
            }

            # Filter keys to match actual staging_jobs columns (defensive)
            st_filtered = {k: v for k, v in st.items() if k in staging_cols}
            staging_rows.append(st_filtered)

        safe_print("Inserting staging rows (bulk)...")
        try:
            with conn.begin_nested():
                if staging_rows:
                    conn.execute(staging_jobs.insert(), staging_rows)
            safe_print("Staging insert completed.")
        except Exception as e:
            safe_print("[ERROR] bulk staging insert failed:", e)
            traceback.print_exc(file=sys.stderr)
            # try inserting one-by-one as fallback
            count_ok = 0
            for st in staging_rows:
                try:
                    with conn.begin_nested():
                        conn.execute(staging_jobs.insert(), st)
                    count_ok += 1
                except Exception as e2:
                    safe_print("[WARN] single staging insert failed, skipping row:", e2)
            safe_print(f"Staged fallback inserted rows: {count_ok}")

        # 3) distinct company names
        try:
            distinct_companies_q = select(staging_jobs.c.company_name_raw).where(staging_jobs.c.ingest_run_id == run_id).distinct()
            distinct_result = conn.execute(distinct_companies_q).scalars().all()
            distinct_names = [r for r in distinct_result if r and str(r).strip() != ""]
        except Exception as e:
            safe_print("[FATAL] cannot fetch distinct company names:", e)
            traceback.print_exc(file=sys.stderr)
            distinct_names = []

        safe_print(f"Found {len(distinct_names)} distinct company names in staging to match.")

        # helper: fuzzy search
        def find_best_company(candidate_name: str):
            try:
                q = text("""
                    SELECT company_id, canonical_name,
                           similarity(canonical_name, :cand) AS sim,
                           domain, web_url, current_open_roles_count
                    FROM company
                    WHERE canonical_name % :cand
                    ORDER BY sim DESC
                    LIMIT 5
                """)
                rows = conn.execute(q, {"cand": candidate_name}).mappings().all()
                if not rows:
                    return None
                return {"top": rows[0], "all": rows}
            except Exception as e:
                safe_print(f"[WARN] fuzzy lookup failed for {candidate_name!r}: {e}")
                return None

        company_cache = {}
        domain_cache = {}

        # SAFE domain-first pass
        for cand in distinct_names:
            cand_s = str(cand).strip()
            if cand_s in company_cache:
                continue

            # safe selection of possible URL columns from staging_jobs
            st_cols = set(staging_jobs.c.keys())
            select_args = []
            if "web_url" in st_cols:
                select_args.append(staging_jobs.c.web_url)
            if "source_job_url" in st_cols:
                select_args.append(staging_jobs.c.source_job_url)
            if "job_url" in st_cols:
                select_args.append(staging_jobs.c.job_url)
            if "source_url" in st_cols:
                select_args.append(staging_jobs.c.source_url)

            if not select_args:
                st_rows = []
            else:
                try:
                    st_web_q = select(*select_args).where(
                        staging_jobs.c.ingest_run_id == run_id,
                        staging_jobs.c.company_name_raw == cand_s
                    )
                    st_rows = conn.execute(st_web_q).mappings().all()
                except Exception as e:
                    safe_print(f"[WARN] staging URL selection failed for {cand_s!r}: {e}")
                    st_rows = []

            found_domain = None
            for sr in st_rows:
                maybe = None
                for colname in ["web_url", "source_job_url", "job_url", "source_url"]:
                    if colname in sr and sr.get(colname):
                        maybe = sr.get(colname)
                        break
                if maybe:
                    dom = extract_domain(maybe)
                    if dom:
                        found_domain = dom
                        break

            if found_domain:
                # try exact domain match (savepoint)
                dom_candidate = None
                try:
                    with conn.begin_nested():
                        dom_candidate = conn.execute(
                            select(company.c.company_id).where(func.lower(company.c.domain) == found_domain.lower())
                        ).scalar_one_or_none()
                except Exception as e:
                    safe_print(f"[WARN] domain lookup failed for domain={found_domain!r} cand={cand_s!r}: {e}")
                    dom_candidate = None

                if dom_candidate:
                    company_cache[cand_s] = dom_candidate
                    domain_cache[found_domain] = dom_candidate
                    continue

                # try matching web_url field substring (case-insensitive)
                wr_candidate = None
                try:
                    with conn.begin_nested():
                        if "web_url" in company.c:
                            wr_candidate = conn.execute(
                                select(company.c.company_id).where(company.c.web_url.ilike(f"%{found_domain}%"))
                            ).scalar_one_or_none()
                except Exception as e:
                    safe_print(f"[WARN] web_url lookup failed for domain={found_domain!r} cand={cand_s!r}: {e}")
                    wr_candidate = None

                if wr_candidate:
                    company_cache[cand_s] = wr_candidate
                    domain_cache[found_domain] = wr_candidate
                    continue

            # if not resolved by domain, leave for fuzzy pass below

        # 4) Fuzzy-match & decide: auto-assign or create
        for cand in distinct_names:
            cand_s = str(cand).strip()
            if cand_s in company_cache:
                continue

            best_info = find_best_company(cand_s)
            if best_info is None:
                # create new company (savepoint)
                try:
                    with conn.begin_nested():
                        res = conn.execute(company.insert().values(
                            canonical_name=cand_s,
                            raw_names=json.dumps([cand_s]),
                            domain=None,
                            web_url=None,
                            metadata={},
                            current_open_roles_count=0,
                            status='active',
                            first_seen_at=now,
                            last_seen_at=now,
                            created_at=now,
                            updated_at=now
                        ))
                        new_id = res.inserted_primary_key[0]
                        company_cache[cand_s] = new_id
                except Exception as e:
                    safe_print(f"[WARN] failed to create company for {cand_s!r}: {e}")
                continue

            top = best_info["top"]
            sim = float(top.get("sim") or 0.0)
            top_cid = top.get("company_id")

            if sim >= SIM_AUTO_ASSIGN:
                company_cache[cand_s] = top_cid
                # update raw_names
                try:
                    with conn.begin_nested():
                        conn.execute(text("""
                            UPDATE company
                            SET raw_names = raw_names || :rn,
                                last_seen_at = now(),
                                updated_at = now()
                            WHERE company_id = :cid
                        """), {"rn": json.dumps([cand_s]), "cid": str(top_cid)})
                except Exception:
                    pass
                continue

            if SIM_REVIEW_MIN <= sim < SIM_AUTO_ASSIGN:
                # Mode C: auto-assign but create an audit review row (staging_id filled later)
                company_cache[cand_s] = top_cid
                try:
                    with conn.begin_nested():
                        # insert audit review row without staging_id -> we'll link later
                        conn.execute(review_queue.insert().values(
                            ingest_run_id=run_id,
                            staging_id=None,
                            candidate_company_ids=[top_cid],
                            best_score=sim,
                            status='auto_assigned',
                            created_at=now
                        ))
                    # update raw_names
                    try:
                        with conn.begin_nested():
                            conn.execute(text("""
                                UPDATE company
                                SET raw_names = raw_names || :rn,
                                    last_seen_at = now(),
                                    updated_at = now()
                                WHERE company_id = :cid
                            """), {"rn": json.dumps([cand_s]), "cid": str(top_cid)})
                    except Exception:
                        pass
                except IntegrityError:
                    # ignore duplicate audit row
                    pass
                except Exception as e:
                    safe_print(f"[WARN] failed to insert audit review row for {cand_s!r} -> {top_cid}: {e}")
                continue

            # fallback create new company
            try:
                with conn.begin_nested():
                    res = conn.execute(company.insert().values(
                        canonical_name=cand_s,
                        raw_names=json.dumps([cand_s]),
                        domain=None,
                        web_url=None,
                        metadata={},
                        current_open_roles_count=0,
                        status='active',
                        first_seen_at=now,
                        last_seen_at=now,
                        created_at=now,
                        updated_at=now
                    ))
                    new_id = res.inserted_primary_key[0]
                    company_cache[cand_s] = new_id
            except Exception as e:
                safe_print(f"[WARN] failed to create fallback company for {cand_s!r}: {e}")
                # continue (company might remain unresolved for rows; per-row code will attempt creation)

        safe_print("Company domain-first + fuzzy pass complete.")
        safe_print(f"Auto-created/assigned for {len(company_cache)} company names.")

        # 5) Process staging rows and upsert into job_role
        try:
            st_all = conn.execute(
                select(staging_jobs).where(staging_jobs.c.ingest_run_id == run_id)
            ).mappings().all()
        except Exception as e:
            safe_print("[FATAL] failed to fetch staging rows for upsert:", e)
            traceback.print_exc(file=sys.stderr)
            st_all = []

        safe_print("Processing", len(st_all), "staging rows to upsert job_role...")

        upserted = 0
        for row in st_all:
            try:
                sid = row.get("staging_id")
                title = row.get("title") or ""
                company_raw = row.get("company_name_raw") or ""
                location = row.get("location") or ""
                posted_date = row.get("posted_date")
                source_job_url = row.get("source_job_url") or None
                web_url_val = row.get("web_url") or None
                perfect_jd = row.get("perfect_jd") or None
                raw_desc = row.get("raw_description") or None
                source = row.get("source") or None
                main_job = row.get("main_job") or None
                sub_job = row.get("sub_job") or None
                lat = row.get("lat")
                lon = row.get("lon")

                # experience_level from staging_jobs row
                exp_raw = row.get("experience_level")
                try:
                    experience_level = int(exp_raw) if exp_raw is not None else None
                except (ValueError, TypeError):
                    experience_level = None

                # Classification values from staging_jobs row (may be None)
                decision_val     = row.get("decision")
                confidence_val   = row.get("confidence")
                policy_stage_val = row.get("policy_stage")
                none_reason_val  = row.get("none_reason")
                reason_text_val  = row.get("reason")

                # determine company_id
                company_id = None
                if company_raw and company_raw in company_cache:
                    company_id = company_cache[company_raw]
                else:
                    # try domain from this staging row
                    dom = extract_domain(web_url_val or source_job_url)
                    if dom:
                        try:
                            with conn.begin_nested():
                                dom_match = conn.execute(
                                    select(company.c.company_id).where(func.lower(company.c.domain) == dom.lower())
                                ).scalar_one_or_none()
                                if dom_match:
                                    company_id = dom_match
                                    if company_raw:
                                        company_cache[company_raw] = company_id
                        except Exception as e:
                            safe_print(f"[WARN] per-row domain match failed for dom={dom!r}, cand={company_raw!r}: {e}")
                    if not company_id and company_raw:
                        try:
                            with conn.begin_nested():
                                r2 = conn.execute(
                                    select(company.c.company_id).where(func.lower(company.c.canonical_name) == str(company_raw).lower())
                                ).scalar_one_or_none()
                                if r2:
                                    company_id = r2
                                    company_cache[company_raw] = company_id
                        except Exception as e:
                            safe_print(f"[WARN] exact company name lookup failed for {company_raw!r}: {e}")

                if not company_id:
                    # create fallback company
                    try:
                        with conn.begin_nested():
                            res = conn.execute(company.insert().values(
                                canonical_name=company_raw or "<unknown>",
                                raw_names=json.dumps([company_raw]) if company_raw else json.dumps([]),
                                domain=extract_domain(web_url_val or source_job_url),
                                web_url=web_url_val,
                                metadata={},
                                current_open_roles_count=0,
                                status="active",
                                first_seen_at=now,
                                last_seen_at=now,
                                created_at=now,
                                updated_at=now
                            ))
                            company_id = res.inserted_primary_key[0]
                            if company_raw:
                                company_cache[company_raw] = company_id
                    except Exception as e:
                        safe_print(f"[ERROR] failed to create fallback company for row {sid!r} name={company_raw!r}: {e}")
                        traceback.print_exc(file=sys.stderr)
                        # skip this row
                        continue

                # Link any previously created audit review_queue row (status='auto_assigned') with staging_id if possible
                try:
                    with conn.begin_nested():
                        sel = conn.execute(text("""
                            SELECT ctid FROM review_queue
                            WHERE ingest_run_id = :run_id
                              AND status = 'auto_assigned'
                              AND candidate_company_ids @> ARRAY[:cid]::uuid[]
                              AND staging_id IS NULL
                            LIMIT 1
                        """), {"run_id": run_id, "cid": str(company_id)}).scalar_one_or_none()

                        if sel:
                            conn.execute(
                                text("UPDATE review_queue SET staging_id = :sid WHERE ctid = :ctid"),
                                {"sid": sid, "ctid": sel}
                            )
                except Exception:
                    # Not critical; ignore
                    pass

                # Upsert into job_role - prefer ON CONFLICT by source_job_url_hash
                raw_url = source_job_url or web_url_val or None
                norm_url = normalize_url(raw_url) if raw_url else None
                url_hash = sha1_hexdigest(norm_url) if norm_url else None

                if url_hash:
                    try:
                        with conn.begin_nested():
                            # INSERT with ON CONFLICT on source_job_url_hash
                            # Include classification columns if they exist in job_role
                            if has_cls_job_role:
                                res = conn.execute(text("""
                                    INSERT INTO job_role (
                                        company_id, source_job_url, source_job_url_norm, source_job_url_hash,
                                        source, title, perfect_jd, raw_description,
                                        posted_date, main_job, sub_job, location, lat, lon,
                                        experience_level,
                                        decision, confidence, policy_stage, none_reason, reason,
                                        is_current, last_seen_run, created_at, updated_at
                                    )
                                    VALUES (
                                        :company_id, :source_job_url, :source_job_url_norm, :source_job_url_hash,
                                        :source, :title, :perfect_jd, :raw_description,
                                        :posted_date, :main_job, :sub_job, :location, :lat, :lon,
                                        :experience_level,
                                        :decision, :confidence, :policy_stage, :none_reason, :reason,
                                        true, :run_id, now(), now()
                                    )
                                    ON CONFLICT (source_job_url_hash) DO UPDATE
                                    SET company_id = EXCLUDED.company_id,
                                        source = EXCLUDED.source,
                                        title = EXCLUDED.title,
                                        perfect_jd = EXCLUDED.perfect_jd,
                                        raw_description = EXCLUDED.raw_description,
                                        posted_date = EXCLUDED.posted_date,
                                        main_job = EXCLUDED.main_job,
                                        sub_job = EXCLUDED.sub_job,
                                        location = EXCLUDED.location,
                                        lat = EXCLUDED.lat,
                                        lon = EXCLUDED.lon,
                                        experience_level = EXCLUDED.experience_level,
                                        decision = EXCLUDED.decision,
                                        confidence = EXCLUDED.confidence,
                                        policy_stage = EXCLUDED.policy_stage,
                                        none_reason = EXCLUDED.none_reason,
                                        reason = EXCLUDED.reason,
                                        is_current = true,
                                        last_seen_run = EXCLUDED.last_seen_run,
                                        source_job_url = COALESCE(job_role.source_job_url, EXCLUDED.source_job_url),
                                        source_job_url_norm = COALESCE(job_role.source_job_url_norm, EXCLUDED.source_job_url_norm),
                                        updated_at = now()
                                    RETURNING job_id
                                """), {
                                    "company_id": company_id,
                                    "source_job_url": norm_url,
                                    "source_job_url_norm": norm_url,
                                    "source_job_url_hash": url_hash,
                                    "source": source,
                                    "title": title,
                                    "perfect_jd": perfect_jd,
                                    "raw_description": raw_desc,
                                    "posted_date": posted_date,
                                    "main_job": main_job,
                                    "sub_job": sub_job,
                                    "location": location,
                                    "lat": lat,
                                    "lon": lon,
                                    "experience_level": experience_level,
                                    "decision": decision_val,
                                    "confidence": confidence_val,
                                    "policy_stage": policy_stage_val,
                                    "none_reason": none_reason_val,
                                    "reason": reason_text_val,
                                    "run_id": run_id
                                })
                            else:
                                # Original behaviour, no classification fields
                                res = conn.execute(text("""
                                    INSERT INTO job_role (
                                        company_id, source_job_url, source_job_url_norm, source_job_url_hash,
                                        source, title, perfect_jd, raw_description,
                                        posted_date, main_job, sub_job, location, lat, lon,
                                        experience_level,
                                        is_current, last_seen_run, created_at, updated_at
                                    )
                                    VALUES (
                                        :company_id, :source_job_url, :source_job_url_norm, :source_job_url_hash,
                                        :source, :title, :perfect_jd, :raw_description,
                                        :posted_date, :main_job, :sub_job, :location, :lat, :lon,
                                        :experience_level,
                                        true, :run_id, now(), now()
                                    )
                                    ON CONFLICT (source_job_url_hash) DO UPDATE
                                    SET company_id = EXCLUDED.company_id,
                                        source = EXCLUDED.source,
                                        title = EXCLUDED.title,
                                        perfect_jd = EXCLUDED.perfect_jd,
                                        raw_description = EXCLUDED.raw_description,
                                        posted_date = EXCLUDED.posted_date,
                                        main_job = EXCLUDED.main_job,
                                        sub_job = EXCLUDED.sub_job,
                                        location = EXCLUDED.location,
                                        lat = EXCLUDED.lat,
                                        lon = EXCLUDED.lon,
                                        experience_level = EXCLUDED.experience_level,
                                        is_current = true,
                                        last_seen_run = EXCLUDED.last_seen_run,
                                        source_job_url = COALESCE(job_role.source_job_url, EXCLUDED.source_job_url),
                                        source_job_url_norm = COALESCE(job_role.source_job_url_norm, EXCLUDED.source_job_url_norm),
                                        updated_at = now()
                                    RETURNING job_id
                                """), {
                                    "company_id": company_id,
                                    "source_job_url": norm_url,
                                    "source_job_url_norm": norm_url,
                                    "source_job_url_hash": url_hash,
                                    "source": source,
                                    "title": title,
                                    "perfect_jd": perfect_jd,
                                    "raw_description": raw_desc,
                                    "posted_date": posted_date,
                                    "main_job": main_job,
                                    "sub_job": sub_job,
                                    "location": location,
                                    "lat": lat,
                                    "lon": lon,
                                    "experience_level": experience_level,
                                    "run_id": run_id
                                })
                            try:
                                _ = res.scalar_one()
                                upserted += 1
                            except Exception:
                                upserted += 1
                    except Exception as e:
                        safe_print(f"[WARN] url-hash upsert failed for row {sid!r} url={raw_url!r}: {e}")
                        # fallback: try to find by source_job_url_norm or old logic
                        try:
                            with conn.begin_nested():
                                existing = None
                                if norm_url:
                                    existing = conn.execute(
                                        select(job_role.c.job_id).where(job_role.c.source_job_url_norm == norm_url)
                                    ).scalar_one_or_none()
                                if existing:
                                    if has_cls_job_role:
                                        conn.execute(text("""
                                            UPDATE job_role
                                            SET company_id = :company_id,
                                                source = :source,
                                                title = :title,
                                                perfect_jd = :perfect_jd,
                                                raw_description = :raw_description,
                                                posted_date = :posted_date,
                                                main_job = :main_job,
                                                sub_job = :sub_job,
                                                location = :location,
                                                lat = :lat,
                                                lon = :lon,
                                                experience_level = :experience_level,
                                                decision = :decision,
                                                confidence = :confidence,
                                                policy_stage = :policy_stage,
                                                none_reason = :none_reason,
                                                reason = :reason,
                                                is_current = true,
                                                last_seen_run = :run_id,
                                                updated_at = now()
                                            WHERE job_id = :job_id
                                        """), {
                                            "company_id": company_id,
                                            "source": source,
                                            "title": title,
                                            "perfect_jd": perfect_jd,
                                            "raw_description": raw_desc,
                                            "posted_date": posted_date,
                                            "main_job": main_job,
                                            "sub_job": sub_job,
                                            "location": location,
                                            "lat": lat,
                                            "lon": lon,
                                            "experience_level": experience_level,
                                            "decision": decision_val,
                                            "confidence": confidence_val,
                                            "policy_stage": policy_stage_val,
                                            "none_reason": none_reason_val,
                                            "reason": reason_text_val,
                                            "run_id": run_id,
                                            "job_id": existing
                                        })
                                    else:
                                        conn.execute(text("""
                                            UPDATE job_role
                                            SET company_id = :company_id,
                                                source = :source,
                                                title = :title,
                                                perfect_jd = :perfect_jd,
                                                raw_description = :raw_description,
                                                posted_date = :posted_date,
                                                main_job = :main_job,
                                                sub_job = :sub_job,
                                                location = :location,
                                                lat = :lat,
                                                lon = :lon,
                                                experience_level = :experience_level,
                                                is_current = true,
                                                last_seen_run = :run_id,
                                                updated_at = now()
                                            WHERE job_id = :job_id
                                        """), {
                                            "company_id": company_id,
                                            "source": source,
                                            "title": title,
                                            "perfect_jd": perfect_jd,
                                            "raw_description": raw_desc,
                                            "posted_date": posted_date,
                                            "main_job": main_job,
                                            "sub_job": sub_job,
                                            "location": location,
                                            "lat": lat,
                                            "lon": lon,
                                            "experience_level": experience_level,
                                            "run_id": run_id,
                                            "job_id": existing
                                        })
                                    upserted += 1
                                else:
                                    # final fallback: insert with hash None (should be rare)
                                    if has_cls_job_role:
                                        res2 = conn.execute(text("""
                                            INSERT INTO job_role (
                                                company_id, source_job_url, source_job_url_norm, source_job_url_hash,
                                                source, title, perfect_jd, raw_description,
                                                posted_date, main_job, sub_job, location, lat, lon,
                                                experience_level,
                                                decision, confidence, policy_stage, none_reason, reason,
                                                is_current, last_seen_run, created_at, updated_at
                                            )
                                            VALUES (
                                                :company_id, :source_job_url, :source_job_url_norm, :source_job_url_hash,
                                                :source, :title, :perfect_jd, :raw_description,
                                                :posted_date, :main_job, :sub_job, :location, :lat, :lon,
                                                :experience_level,
                                                :decision, :confidence, :policy_stage, :none_reason, :reason,
                                                true, :run_id, now(), now()
                                            )
                                            RETURNING job_id
                                        """), {
                                            "company_id": company_id,
                                            "source_job_url": norm_url,
                                            "source_job_url_norm": norm_url,
                                            "source_job_url_hash": url_hash,
                                            "source": source,
                                            "title": title,
                                            "perfect_jd": perfect_jd,
                                            "raw_description": raw_desc,
                                            "posted_date": posted_date,
                                            "main_job": main_job,
                                            "sub_job": sub_job,
                                            "location": location,
                                            "lat": lat,
                                            "lon": lon,
                                            "experience_level": experience_level,
                                            "decision": decision_val,
                                            "confidence": confidence_val,
                                            "policy_stage": policy_stage_val,
                                            "none_reason": none_reason_val,
                                            "reason": reason_text_val,
                                            "run_id": run_id
                                        })
                                    else:
                                        res2 = conn.execute(text("""
                                            INSERT INTO job_role (
                                                company_id, source_job_url, source_job_url_norm, source_job_url_hash,
                                                source, title, perfect_jd, raw_description,
                                                posted_date, main_job, sub_job, location, lat, lon,
                                                experience_level,
                                                is_current, last_seen_run, created_at, updated_at
                                            )
                                            VALUES (
                                                :company_id, :source_job_url, :source_job_url_norm, :source_job_url_hash,
                                                :source, :title, :perfect_jd, :raw_description,
                                                :posted_date, :main_job, :sub_job, :location, :lat, :lon,
                                                :experience_level,
                                                true, :run_id, now(), now()
                                            )
                                            RETURNING job_id
                                        """), {
                                            "company_id": company_id,
                                            "source_job_url": norm_url,
                                            "source_job_url_norm": norm_url,
                                            "source_job_url_hash": url_hash,
                                            "source": source,
                                            "title": title,
                                            "perfect_jd": perfect_jd,
                                            "raw_description": raw_desc,
                                            "posted_date": posted_date,
                                            "main_job": main_job,
                                            "sub_job": sub_job,
                                            "location": location,
                                            "lat": lat,
                                            "lon": lon,
                                            "experience_level": experience_level,
                                            "run_id": run_id
                                        })
                                    try:
                                        _ = res2.scalar_one()
                                    except Exception:
                                        pass
                                    upserted += 1
                        except Exception as e2:
                            safe_print(f"[ERROR] fallback upsert/insert failed for row {sid!r}: {e2}")
                            traceback.print_exc(file=sys.stderr)
                            continue
                else:
                    # no URL hash available (rare). fallback to fingerprint upsert
                    fingerprint = make_job_hash(title, company_raw, location, posted_date)
                    try:
                        with conn.begin_nested():
                            if has_cls_job_role:
                                res = conn.execute(text("""
                                    INSERT INTO job_role (
                                        company_id, source, title, perfect_jd, raw_description,
                                        posted_date, main_job, sub_job, location, lat, lon,
                                        experience_level,
                                        decision, confidence, policy_stage, none_reason, reason,
                                        job_fingerprint, is_current, last_seen_run, created_at, updated_at
                                    )
                                    VALUES (
                                        :company_id, :source, :title, :perfect_jd, :raw_description,
                                        :posted_date, :main_job, :sub_job, :location, :lat, :lon,
                                        :experience_level,
                                        :decision, :confidence, :policy_stage, :none_reason, :reason,
                                        :job_fingerprint, true, :run_id, now(), now()
                                    )
                                    ON CONFLICT (job_fingerprint) DO UPDATE
                                    SET company_id = EXCLUDED.company_id,
                                        source = EXCLUDED.source,
                                        title = EXCLUDED.title,
                                        perfect_jd = EXCLUDED.perfect_jd,
                                        raw_description = EXCLUDED.raw_description,
                                        posted_date = EXCLUDED.posted_date,
                                        main_job = EXCLUDED.main_job,
                                        sub_job = EXCLUDED.sub_job,
                                        location = EXCLUDED.location,
                                        lat = EXCLUDED.lat,
                                        lon = EXCLUDED.lon,
                                        experience_level = EXCLUDED.experience_level,
                                        decision = EXCLUDED.decision,
                                        confidence = EXCLUDED.confidence,
                                        policy_stage = EXCLUDED.policy_stage,
                                        none_reason = EXCLUDED.none_reason,
                                        reason = EXCLUDED.reason,
                                        is_current = true,
                                        last_seen_run = EXCLUDED.last_seen_run,
                                        updated_at = now()
                                    RETURNING job_id
                                """), {
                                    "company_id": company_id,
                                    "source": source,
                                    "title": title,
                                    "perfect_jd": perfect_jd,
                                    "raw_description": raw_desc,
                                    "posted_date": posted_date,
                                    "main_job": main_job,
                                    "sub_job": sub_job,
                                    "location": location,
                                    "lat": lat,
                                    "lon": lon,
                                    "experience_level": experience_level,
                                    "decision": decision_val,
                                    "confidence": confidence_val,
                                    "policy_stage": policy_stage_val,
                                    "none_reason": none_reason_val,
                                    "reason": reason_text_val,
                                    "job_fingerprint": fingerprint,
                                    "run_id": run_id
                                })
                            else:
                                res = conn.execute(text("""
                                    INSERT INTO job_role (
                                        company_id, source, title, perfect_jd, raw_description,
                                        posted_date, main_job, sub_job, location, lat, lon,
                                        experience_level,
                                        job_fingerprint, is_current, last_seen_run, created_at, updated_at
                                    )
                                    VALUES (
                                        :company_id, :source, :title, :perfect_jd, :raw_description,
                                        :posted_date, :main_job, :sub_job, :location, :lat, :lon,
                                        :experience_level,
                                        :job_fingerprint, true, :run_id, now(), now()
                                    )
                                    ON CONFLICT (job_fingerprint) DO UPDATE
                                    SET company_id = EXCLUDED.company_id,
                                        source = EXCLUDED.source,
                                        title = EXCLUDED.title,
                                        perfect_jd = EXCLUDED.perfect_jd,
                                        raw_description = EXCLUDED.raw_description,
                                        posted_date = EXCLUDED.posted_date,
                                        main_job = EXCLUDED.main_job,
                                        sub_job = EXCLUDED.sub_job,
                                        location = EXCLUDED.location,
                                        lat = EXCLUDED.lat,
                                        lon = EXCLUDED.lon,
                                        experience_level = EXCLUDED.experience_level,
                                        is_current = true,
                                        last_seen_run = EXCLUDED.last_seen_run,
                                        updated_at = now()
                                    RETURNING job_id
                                """), {
                                    "company_id": company_id,
                                    "source": source,
                                    "title": title,
                                    "perfect_jd": perfect_jd,
                                    "raw_description": raw_desc,
                                    "posted_date": posted_date,
                                    "main_job": main_job,
                                    "sub_job": sub_job,
                                    "location": location,
                                    "lat": lat,
                                    "lon": lon,
                                    "experience_level": experience_level,
                                    "job_fingerprint": fingerprint,
                                    "run_id": run_id
                                })
                            try:
                                _ = res.scalar_one()
                                upserted += 1
                            except Exception:
                                upserted += 1
                    except Exception as e:
                        safe_print(f"[WARN] fingerprint upsert failed for row {sid!r}: {e}")
                        # fallback: simple insert
                        try:
                            with conn.begin_nested():
                                if has_cls_job_role:
                                    conn.execute(text("""
                                        INSERT INTO job_role (
                                            company_id, source, title, perfect_jd, raw_description,
                                            posted_date, main_job, sub_job, location, lat, lon,
                                            experience_level,
                                            decision, confidence, policy_stage, none_reason, reason,
                                            is_current, last_seen_run, created_at, updated_at
                                        )
                                        VALUES (
                                            :company_id, :source, :title, :perfect_jd, :raw_description,
                                            :posted_date, :main_job, :sub_job, :location, :lat, :lon,
                                            :experience_level,
                                            :decision, :confidence, :policy_stage, :none_reason, :reason,
                                            true, :run_id, now(), now()
                                        )
                                    """), {
                                        "company_id": company_id,
                                        "source": source,
                                        "title": title,
                                        "perfect_jd": perfect_jd,
                                        "raw_description": raw_desc,
                                        "posted_date": posted_date,
                                        "main_job": main_job,
                                        "sub_job": sub_job,
                                        "location": location,
                                        "lat": lat,
                                        "lon": lon,
                                        "experience_level": experience_level,
                                        "decision": decision_val,
                                        "confidence": confidence_val,
                                        "policy_stage": policy_stage_val,
                                        "none_reason": none_reason_val,
                                        "reason": reason_text_val,
                                        "run_id": run_id
                                    })
                                else:
                                    conn.execute(text("""
                                        INSERT INTO job_role (
                                            company_id, source, title, perfect_jd, raw_description,
                                            posted_date, main_job, sub_job, location, lat, lon,
                                            experience_level,
                                            is_current, last_seen_run, created_at, updated_at
                                        )
                                        VALUES (
                                            :company_id, :source, :title, :perfect_jd, :raw_description,
                                            :posted_date, :main_job, :sub_job, :location, :lat, :lon,
                                            :experience_level,
                                            true, :run_id, now(), now()
                                        )
                                    """), {
                                        "company_id": company_id,
                                        "source": source,
                                        "title": title,
                                        "perfect_jd": perfect_jd,
                                        "raw_description": raw_desc,
                                        "posted_date": posted_date,
                                        "main_job": main_job,
                                        "sub_job": sub_job,
                                        "location": location,
                                        "lat": lat,
                                        "lon": lon,
                                        "experience_level": experience_level,
                                        "run_id": run_id
                                    })
                                upserted += 1
                        except Exception as e2:
                            safe_print(f"[ERROR] fallback simple insert failed for row {sid!r}: {e2}")
                            traceback.print_exc(file=sys.stderr)
                            continue

            except Exception as e_outer:
                safe_print(f"[ERROR] unexpected failure processing staging row: {e_outer}")
                traceback.print_exc(file=sys.stderr)
                continue

        safe_print("Upserted job_role rows:", upserted)

        # 5b) Refresh jobs_today with rows seen in this run
        try:
            with conn.begin_nested():
                conn.execute(text("TRUNCATE TABLE jobs_today"))

                # Choose correct company name expression (fix for schema differences)
                if company_has_name_raw:
                    comp_name_expr = "c.company_name_raw"
                else:
                    comp_name_expr = "c.canonical_name"

                # Build column lists; include classification if both job_role & jobs_today have it
                base_insert_cols = """
                      job_id, company_id, company_name_raw, title, source,
                      source_job_url, source_job_url_norm, source_job_url_hash,
                      perfect_jd, raw_description, posted_date, main_job, sub_job,
                      location, lat, lon,
                      experience_level,
                """
                base_select_cols = f"""
                      j.job_id,
                      j.company_id,
                      {comp_name_expr} AS company_name_raw,
                      j.title,
                      j.source,
                      j.source_job_url,
                      j.source_job_url_norm,
                      j.source_job_url_hash,
                      j.perfect_jd,
                      j.raw_description,
                      j.posted_date,
                      j.main_job,
                      j.sub_job,
                      j.location,
                      j.lat,
                      j.lon,
                      j.experience_level,
                """

                cls_insert_cols = ""
                cls_select_cols = ""
                if has_cls_job_role and has_cls_jobs_today:
                    cls_insert_cols = """
                      decision, confidence, policy_stage, none_reason, reason,
                    """
                    cls_select_cols = """
                      j.decision,
                      j.confidence,
                      j.policy_stage,
                      j.none_reason,
                      j.reason,
                    """

                final_insert_cols = base_insert_cols + cls_insert_cols + """
                      last_seen_run, created_at, updated_at
                """
                final_select_cols = base_select_cols + cls_select_cols + """
                      j.last_seen_run,
                      j.created_at,
                      j.updated_at
                """

                sql = f"""
                    INSERT INTO jobs_today (
                        {final_insert_cols}
                    )
                    SELECT
                        {final_select_cols}
                    FROM job_role j
                    LEFT JOIN company c ON c.company_id = j.company_id
                    WHERE j.last_seen_run = :run_id
                """

                conn.execute(text(sql), {"run_id": run_id})
            safe_print("jobs_today refreshed for run:", run_id)
        except Exception as e:
            safe_print("[WARN] failed to refresh jobs_today:", e)

        # 6) Mark stale
        try:
            with conn.begin_nested():
                conn.execute(text("""
                    UPDATE job_role
                    SET is_current = false
                    WHERE is_current = true
                      AND (last_seen_run IS NULL OR last_seen_run <> :run_id)
                """), {"run_id": run_id})
            safe_print("Stale marking complete.")
        except Exception as e:
            safe_print(f"[WARN] failed to mark stale job_role rows: {e}")

        # 7) Update company counts
        try:
            with conn.begin_nested():
                conn.execute(text("""
                    WITH counts AS (
                        SELECT company_id, COUNT(*) AS cnt
                        FROM job_role
                        WHERE is_current = true
                        GROUP BY company_id
                    )
                    UPDATE company c
                    SET current_open_roles_count = COALESCE(counts.cnt, 0),
                        last_seen_at = now(),
                        updated_at = now()
                    FROM counts
                    WHERE c.company_id = counts.company_id
                """))
                conn.execute(text("""
                    UPDATE company
                    SET current_open_roles_count = 0, updated_at = now()
                    WHERE company_id NOT IN (
                        SELECT DISTINCT company_id FROM job_role WHERE is_current = true
                    )
                """))
            safe_print("Company counts updated.")
        except Exception as e:
            safe_print(f"[WARN] failed to update company counts: {e}")

        # 8) enqueue scrape tasks for companies without contacts
        try:
            with conn.begin_nested():
                conn.execute(text("""
                    INSERT INTO scrape_queue (company_id, task_type, status, created_at)
                    SELECT c.company_id, 'contact_scrape', 'queued', now()
                    FROM company c
                    LEFT JOIN company_contact cc ON cc.company_id = c.company_id
                    WHERE c.current_open_roles_count > 0
                      AND cc.contact_id IS NULL
                    ON CONFLICT (company_id, task_type) DO NOTHING
                """))
            safe_print("Scrape tasks enqueued.")
        except Exception as e:
            safe_print(f"[WARN] enqueue scrape tasks failed: {e}")

        # 9) counts and final report
        try:
            review_count = conn.execute(
                select(func.count()).select_from(review_queue).where(review_queue.c.ingest_run_id == run_id)
            ).scalar_one()
        except Exception:
            review_count = 0
        try:
            total_companies = conn.execute(select(func.count()).select_from(company)).scalar_one()
        except Exception:
            total_companies = None

        safe_print("Final report:")
        safe_print("  ingest_run:", run_id)
        safe_print("  total staging rows:", len(staging_rows))
        safe_print("  upserted job roles:", upserted)
        safe_print("  total companies in DB:", total_companies)
        safe_print("  review items this run:", review_count)

    engine.dispose()
    safe_print("Done.")

if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--excel", required=True, help="Path to Excel file")
    p.add_argument("--db", required=True, help="SQLAlchemy DB URL")
    args = p.parse_args()
    main(args)
