#!/usr/bin/env python3
"""
enrich_company_urls.py

Fill missing company.domain and company.web_url using DuckDuckGo HTML search fallback.

Usage:
  python enrich_company_urls.py --db "postgresql+psycopg2://importer:password@localhost:5432/gyanjobs"
  python enrich_company_urls.py --db ... --limit 200    # optional limit
"""
import argparse
import time
import random
import logging
import re
from urllib.parse import urlparse, unquote
import requests
from bs4 import BeautifulSoup
from sqlalchemy import create_engine, MetaData, select, text
from sqlalchemy.exc import SQLAlchemyError

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
logger = logging.getLogger("enrich-company-urls")

# Blacklist / aggregator domains to avoid
BLACKLIST_DOMAINS = (
    "duckduckgo.com", "duckduckgo.in", "linkedin.com", "glassdoor.com", "indeed.com",
    "naukri.com", "crunchbase.com", "zoominfo.com", "yellowpages", "facebook.com",
    "twitter.com", "youtube.com", "angel.co", "timesjobs.com", "amazon.com",
)

# user-agent rotation
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_6) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/16.6 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36",
]

DUCK_HTML = "https://html.duckduckgo.com/html/"   # HTML-only DDG endpoint

REQUEST_TIMEOUT = 12
SLEEP_MIN = 1.0
SLEEP_MAX = 2.0
RETRY = 2


def extract_root(url: str) -> str:
    """Return root base like https://example.com (no trailing slash)."""
    try:
        if not url:
            return ""
        p = urlparse(url)
        if not p.scheme:
            p = urlparse("http://" + url)
        host = p.hostname or ""
        scheme = p.scheme or "http"
        if not host:
            return ""
        return f"{scheme}://{host}"
    except Exception:
        return ""


def normalize_host(host: str) -> str:
    if not host:
        return host
    h = host.lower()
    if h.startswith("www."):
        h = h[4:]
    return h


def is_blacklisted_host(host: str) -> bool:
    h = normalize_host(host or "")
    for b in BLACKLIST_DOMAINS:
        if b in h:
            return True
    return False


def duckduckgo_search(query: str, max_results=5, session: requests.Session = None):
    """
    Use DDG HTML endpoint to fetch result anchors. Returns list of root URLs (scheme + netloc).
    """
    s = session or requests.Session()
    headers = {"User-Agent": random.choice(USER_AGENTS)}
    params = {"q": query}
    results = []
    for attempt in range(RETRY):
        try:
            resp = s.post(DUCK_HTML, data=params, headers=headers, timeout=REQUEST_TIMEOUT)
            if resp.status_code != 200:
                logger.warning(f"DDG returned status {resp.status_code} for query {query}")
                time.sleep(1.0)
                continue
            soup = BeautifulSoup(resp.text, "html.parser")
            anchors = soup.find_all("a", href=True)
            seen = set()
            for a in anchors:
                href = a["href"]
                # DuckDuckGo uses uddg= for the real URL in some cases
                candidate = href
                if "uddg=" in href:
                    m = re.search(r"uddg=([^&]+)", href)
                    if m:
                        candidate = unquote(m.group(1))

                if candidate.startswith("javascript:") or candidate.startswith("#"):
                    continue
                try:
                    root = extract_root(candidate)
                    if not root:
                        continue
                    host = urlparse(root).hostname or ""
                    if is_blacklisted_host(host):
                        continue
                    if root not in seen:
                        seen.add(root)
                        results.append(root)
                    if len(results) >= max_results:
                        break
                except Exception:
                    continue
            break  # success
        except Exception as e:
            logger.warning(f"DuckDuckGo search attempt {attempt+1} failed for '{query}': {e}")
            time.sleep(1.0 + random.random())
    return results


def score_candidates(company_name: str, candidates):
    """
    Score candidates: prefer domains containing tokens from company_name, shorter host better, https preferred.
    """
    if not candidates:
        return None
    name_tokens = [t for t in re.sub(r'[^a-z0-9\s]', ' ', (company_name or "").lower()).split() if len(t) >= 3]

    def score(url):
        p = urlparse(url)
        net = normalize_host(p.hostname or "")
        s = 0
        for t in name_tokens:
            if t in net:
                s += 10
        s += max(0, 5 - len(net.split('.')))
        if p.scheme == "https":
            s += 1
        if any(x in net for x in ("linkedin", "glassdoor", "indeed", "naukri", "crunchbase", "amazon", "duckduckgo")):
            s -= 50
        return s

    scored = sorted(candidates, key=lambda u: score(u), reverse=True)
    return scored[0] if scored else None


def validate_candidate(company_name: str, candidate_root: str, session: requests.Session = None):
    """
    Fetch the candidate_root home page and check if company_name tokens appear in <title> or meta description.
    """
    if not candidate_root:
        return False
    s = session or requests.Session()
    headers = {"User-Agent": random.choice(USER_AGENTS)}
    try:
        resp = s.get(candidate_root, headers=headers, timeout=REQUEST_TIMEOUT)
    except Exception as e:
        logger.debug(f"Validation fetch failed for {candidate_root} : {e}")
        return False
    if resp.status_code >= 400:
        logger.debug(f"Validation fetch returned {resp.status_code} for {candidate_root}")
        return False
    try:
        soup = BeautifulSoup(resp.text, "html.parser")
        title = (soup.title.string or "").lower() if soup.title else ""
        meta_desc = ""
        m = soup.find("meta", attrs={"name": "description"}) or soup.find("meta", attrs={"property": "og:description"})
        if m and m.get("content"):
            meta_desc = m.get("content", "").lower()
    except Exception:
        title = ""
        meta_desc = ""
    combined = " ".join([title, meta_desc, resp.text[:3000].lower()])
    tokens = [t for t in re.sub(r'[^a-z0-9\s]', ' ', (company_name or "").lower()).split() if len(t) >= 3]
    matches = sum(1 for t in tokens if t and t in combined)
    if matches >= 1:
        return True
    if (company_name or "").strip().lower() and (company_name.strip().lower() in combined):
        return True
    return False


def update_company_row(engine, metadata, company_table, company_id, root_url):
    """
    Update company table's web_url/domain fields if they exist.
    """
    try:
        with engine.begin() as conn:
            parsed = urlparse(root_url)
            host = parsed.hostname or ""
            domain_val = host.lower() if host else None
            web_url_val = root_url
            upd = {}
            cols = company_table.c.keys()
            if "domain" in cols:
                upd["domain"] = domain_val
            if "web_url" in cols:
                upd["web_url"] = web_url_val
            if "company_url_direct" in cols:
                upd["company_url_direct"] = web_url_val
            if not upd:
                if "metadata" in cols:
                    conn.execute(
                        text(
                            """
                        UPDATE company
                        SET metadata = COALESCE(metadata, '{}'::jsonb) || jsonb_build_object('enriched_url', :web, 'enriched_at', now())
                        WHERE company_id = :cid
                        """
                        ),
                        {"web": web_url_val, "cid": str(company_id)},
                    )
                else:
                    logger.warning(f"No updatable URL column found in company table; cannot update company_id={company_id}")
                    return False
            else:
                stmt = company_table.update().where(company_table.c.company_id == company_id).values(**upd)
                conn.execute(stmt)
            logger.info(f"Updated company {company_id} -> {root_url}")
            return True
    except SQLAlchemyError as e:
        logger.error(f"SQLAlchemy error updating company {company_id}: {e}")
        return False
    except Exception as e:
        logger.error(f"Unexpected error updating company {company_id}: {e}")
        return False


def enrich_missing_urls(db_url: str, limit: int = None, pause=(SLEEP_MIN, SLEEP_MAX)):
    """
    Main routine: selects companies missing domain/web_url and tries to enrich them.
    If `limit` is None, processes all matching companies.
    """
    engine = create_engine(db_url)
    metadata = MetaData()
    try:
        metadata.reflect(bind=engine, only=["company"])
    except Exception as e:
        logger.error(f"Reflect failure: {e}")
        return 0
    if "company" not in metadata.tables:
        logger.error("No 'company' table found in DB. Aborting.")
        return 0
    company_table = metadata.tables["company"]

    # select rows that need enrichment
    sel = select(
        company_table.c.company_id,
        company_table.c.canonical_name,
        company_table.c.domain,
        company_table.c.web_url,
    ).where(
        (company_table.c.domain == None) | (company_table.c.web_url == None) | (company_table.c.web_url == "")
    ).order_by(company_table.c.canonical_name)

    if limit:
        sel = sel.limit(limit)

    updated = 0
    session = requests.Session()

    try:
        with engine.connect() as conn:
            rows = conn.execute(sel).fetchall()
    except Exception as e:
        logger.error(f"Failed to select missing companies: {e}")
        engine.dispose()
        return 0

    logger.info(f"Found {len(rows)} companies missing URL/domain (limit={limit}).")

    for idx, row in enumerate(rows):
        try:
            company_id = row[0]
            canonical_name = row[1] or ""
            existing_domain = row[2] or ""
            existing_web = row[3] or ""
            logger.info(f"({idx+1}/{len(rows)}) Processing company_id={company_id} name='{canonical_name}' existing_web='{existing_web}'")

            candidates = []

            # 1) Try staging_jobs for candidate URLs (best-effort).
            try:
                q = text(
                    """
                    SELECT DISTINCT COALESCE(source_job_url, web_url, job_url) as candidate
                    FROM staging_jobs
                    WHERE ingest_run_id = (SELECT run_id FROM ingest_run ORDER BY created_at DESC LIMIT 1)
                      AND (company_name_raw IS NOT NULL AND lower(company_name_raw) = lower(:cn))
                      AND COALESCE(source_job_url, web_url, job_url) IS NOT NULL
                    LIMIT 5
                """
                )
                with engine.connect() as conn:
                    res = conn.execute(q, {"cn": canonical_name}).fetchall()
                for r in res:
                    cand = r[0]
                    if cand:
                        root = extract_root(cand)
                        if root:
                            host = urlparse(root).hostname or ""
                            if not is_blacklisted_host(host):
                                candidates.append(root)
            except Exception:
                # ignore if staging_jobs not available or query fails
                pass

            # 2) If no staging candidates, use DuckDuckGo search
            if not candidates:
                query = f"{canonical_name} official website"
                ddg_candidates = duckduckgo_search(query, max_results=6, session=session)
                ddg_candidates = [c for c in ddg_candidates if not is_blacklisted_host(urlparse(c).hostname)]
                candidates.extend(ddg_candidates)

            if not candidates:
                logger.info(f"No candidates found for {canonical_name}")
                time.sleep(random.uniform(*pause))
                continue

            best = score_candidates(canonical_name, candidates)
            if not best:
                logger.info(f"No scored best candidate for {canonical_name} among {candidates}")
                time.sleep(random.uniform(*pause))
                continue

            valid = validate_candidate(canonical_name, best, session=session)
            if not valid:
                tried = set([best])
                alternative = None
                for c in candidates:
                    if c in tried:
                        continue
                    if validate_candidate(canonical_name, c, session=session):
                        alternative = c
                        break
                    tried.add(c)
                if alternative:
                    chosen = alternative
                else:
                    logger.info(f"Validation failed for all candidates for {canonical_name}; picking best unvalidated candidate: {best}")
                    chosen = best
            else:
                chosen = best

            parsed_chosen = urlparse(chosen)
            host = normalize_host(parsed_chosen.hostname or "")
            if host in ("duckduckgo.com", "duckduckgo.in"):
                logger.info(f"Skipping candidate which is duckduckgo host for {canonical_name} : {chosen}")
                time.sleep(random.uniform(*pause))
                continue

            ok = update_company_row(engine, metadata, company_table, company_id, chosen)
            if ok:
                updated += 1
            time.sleep(random.uniform(*pause))

        except Exception as e:
            logger.exception(f"Unhandled exception processing company_id={(row[0] if row else None)}: {e}")
            # continue to next company
            continue

    logger.info(f"Enrichment complete. Updated {updated} company rows.")
    engine.dispose()
    return updated


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--db", required=True, help="SQLAlchemy DB URL (e.g. postgresql+psycopg2://user:pw@host:5432/dbname)")
    p.add_argument("--limit", type=int, default=None, help="Optional limit of companies (default: no limit)")
    args = p.parse_args()
    enrich_missing_urls(args.db, limit=args.limit)
