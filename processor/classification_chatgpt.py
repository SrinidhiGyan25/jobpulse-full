#!/usr/bin/env python3
"""
Job→Role classifier for 8 E&E roles (+ NONE).

Inputs:
  - YAML role cards in roles-dir (default: ./courses)
  - Excel/CSV with columns: title, description/JD (auto-detected, can be overridden)

Outputs:
  - Adds columns: decision, confidence, evidence, reason, policy_stage, none_reason, needs_classification
  - Writes <input>_classified.xlsx and an audit CSV

Env:
  - OPENAI_API_KEY must be set.

Deps:
  pip install openai pyyaml pandas numpy tenacity
"""

import os, sys, json, re, time, math, argparse, hashlib
from pathlib import Path
from typing import Dict, Any, List
import yaml
import numpy as np
import pandas as pd
from tenacity import retry, stop_after_attempt, wait_exponential
from openai import OpenAI

# ---------------- CONFIG ----------------
EMBED_MODEL = "text-embedding-3-small"
LLM_MODEL   = "gpt-4o-mini"     # cost-effective; use gpt-5-nano if you want even cheaper
TOP_K       = 3                # shortlist top-k roles for the LLM
TAU         = 0.72             # confidence threshold; below => NONE
DOMAIN_SIM_FLOOR = 0.25        # below => NONE (domain mismatch)
MAX_TEXT_CHARS   = 8000        # sanitize very long job descriptions

# Default folder containing *.yaml role cards (including NONE)
ROLES_DIR   = "courses"
# Disk cache for results (saves money across runs)
CACHE_DIR = os.getenv("CACHE_DIR", "cache_job_role")

# Optional hard veto patterns for titles
TITLE_SOFT_OOS = re.compile(
    r"\b(frontend|backend|full[- ]?stack|android|ios|devops|data\s+engineer|ml\s+engineer|civil|architect|interior)\b",
    re.I
)

client = OpenAI()
# In-memory embedding cache (per run)
EMBED_CACHE: Dict[str, List[float]] = {}

# --------------- Utilities ---------------
DECISION_COL = "decision"
NEEDS_COL = "needs_classification"


def interpret_needs_classification(raw_flag, decision_val) -> bool:
    """
    Decide whether this row still needs classification.

    Rules:
      - If flag is explicitly True/1/yes → classify
      - If flag is explicitly False/0/no → skip
      - If flag is missing/unknown:
          * if decision already present → skip
          * else → classify
    """
    decision_str = (str(decision_val).strip() if decision_val is not None else "")

    # Explicit booleans
    if isinstance(raw_flag, (bool, np.bool_)):
        return bool(raw_flag)

    # Normalize string flag
    if raw_flag is not None and not (isinstance(raw_flag, float) and math.isnan(raw_flag)):
        s = str(raw_flag).strip().lower()
        if s in {"1", "true", "yes", "y"}:
            return True
        if s in {"0", "false", "no", "n"}:
            return False

    # Fallback: no clear flag
    if decision_str:
        # we already have a decision → do NOT classify again
        return False

    # no decision, no clear flag → classify
    return True


def _read_yaml_files(folder: str) -> Dict[str, Dict[str, Any]]:
    roles = {}
    base = Path(folder)
    if not base.is_dir():
        raise RuntimeError(f"Roles directory not found: {folder}")

    for p in base.glob("*.yaml"):
        with open(p, "r", encoding="utf-8") as f:
            data = yaml.safe_load(f) or {}
        rid = data.get("role") or data.get("id") or p.stem
        card = {
            "role": data.get("role", data.get("id", p.stem)),
            "aliases": data.get("aliases", []),
            "must_have": data.get("must_have", []),
            "nice_to_have": data.get("nice_to_have", []),
            "exclude": data.get("exclude", []),
            "disambiguation_notes": data.get("disambiguation_notes", ""),
            "positive_title_patterns": data.get("positive_title_patterns", []),
            "negative_title_patterns": data.get("negative_title_patterns", []),
        }
        roles[card["role"]] = card
    if not roles:
        raise RuntimeError(f"No role YAMLs found in {folder}")
    return roles


def sanitize_text(x: str) -> str:
    if not isinstance(x, str):
        return ""
    x = re.sub(r"\s+", " ", x).strip()
    return x[:MAX_TEXT_CHARS]

from urllib.parse import urlparse, urlunparse, parse_qsl, urlencode, unquote

def normalize_url(url: str) -> str:
    if not url:
        return ""
    u = str(url).strip()
    if not u:
        return ""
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

    TRACKING_PARAMS = {
        "utm_source", "utm_medium", "utm_campaign", "utm_term", "utm_content",
        "fbclid", "gclid", "mc_cid", "mc_eid"
    }
    q = parse_qsl(p.query, keep_blank_values=True)
    q = [(k, v) for (k, v) in q if k not in TRACKING_PARAMS]
    q.sort()
    query = urlencode(q, doseq=True)

    normalized = urlunparse((scheme, netloc, path, "", query, ""))
    if normalized.endswith("/") and path != "/":
        normalized = normalized[:-1]
    return normalized

def cache_path_for(norm_url: str) -> Path:
    h = hashlib.sha256(norm_url.encode("utf-8", errors="ignore")).hexdigest()
    return Path(CACHE_DIR) / f"{h}.json"

def cache_get(norm_url: str) -> Dict[str, Any] | None:
    if not norm_url:
        return None
    p = cache_path_for(norm_url)
    if not p.exists():
        return None
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return None

def cache_put(norm_url: str, payload: Dict[str, Any]) -> None:
    if not norm_url:
        return
    Path(CACHE_DIR).mkdir(parents=True, exist_ok=True)
    p = cache_path_for(norm_url)
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    tmp.replace(p)


# --------------- Embeddings ---------------

@retry(wait=wait_exponential(min=1, max=60), stop=stop_after_attempt(5), reraise=True)
def embed(text: str) -> List[float]:
    text = text or ""
    key = hashlib.sha256(text.encode("utf-8", errors="ignore")).hexdigest()
    if key in EMBED_CACHE:
        return EMBED_CACHE[key]

    resp = client.embeddings.create(model=EMBED_MODEL, input=text)
    vec = resp.data[0].embedding
    EMBED_CACHE[key] = vec
    return vec



def cosine(a: np.ndarray, b: np.ndarray) -> float:
    denom = (np.linalg.norm(a) * np.linalg.norm(b)) + 1e-9
    return float(np.dot(a, b) / denom)


def make_role_blob(card: Dict[str, Any]) -> str:
    return (
        f"{card['role']} | ALIASES: {', '.join(card['aliases'])} | "
        f"MUST: {', '.join(card['must_have'])} | NICE: {', '.join(card['nice_to_have'])} | "
        f"EXCLUDE: {', '.join(card['exclude'])}"
    )


def build_role_index(role_cards: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    index = {}
    for role, card in role_cards.items():
        blob = make_role_blob(card)
        vec = np.array(embed(blob), dtype=np.float32)
        index[role] = {"vec": vec, "blob": blob, "card": card}
    return index


# --------------- Stage 0: Domain Screen ---------------

EE_LEXICON = (
    "electronics, schematic, pcb, gerber, kicad, altium, impedance, emi, emc, oscilloscope, logic analyzer, "
    "spi, i2c, uart, adc, dac, mcu, embedded, enclosure, gd&t, ip67, bom, sourcing, prd, npi, verification, validation"
)


def domain_similarity_vec(job_vec: np.ndarray, lex_vec: np.ndarray) -> float:
    return cosine(job_vec, lex_vec)



# --------------- Stage 1: Shortlist ---------------

def shortlist_roles_vec(job_vec: np.ndarray, role_index: Dict[str, Any], k: int = TOP_K) -> List[str]:
    scores = []
    for role, entry in role_index.items():
        if role.upper() == "NONE":
            continue
        sim = cosine(job_vec, entry["vec"])
        scores.append((role, sim))
    scores.sort(key=lambda x: x[1], reverse=True)
    return [r for r, _ in scores[:k]]



def role_context(role: str, role_index: Dict[str, Any]) -> str:
    c = role_index[role]["card"]
    return (
        f"ROLE: {role}\n"
        f"MUST-HAVE: {', '.join(c['must_have'])}\n"
        f"NICE-TO-HAVE: {', '.join(c['nice_to_have'])}\n"
        f"EXCLUSIONS: {', '.join(c['exclude'])}"
    )


# --------------- Stage 2: LLM Grader ---------------

def build_schema(valid_roles: List[str]) -> Dict[str, Any]:
    return {
        "type": "object",
        "properties": {
            "decision": {"type": "string", "enum": valid_roles + ["NONE"]},
            "confidence": {"type": "number", "minimum": 0, "maximum": 1},
            "evidence": {"type": "array", "items": {"type": "string"}},
            "reason": {"type": "string"},
        },
        "required": ["decision", "confidence"],
    }


@retry(wait=wait_exponential(min=1, max=60), stop=stop_after_attempt(5), reraise=True)
def llm_grade(job_text: str, candidate_roles: List[str], role_index: Dict[str, Any], tau: float = TAU) -> Dict[str, Any]:
    ctx = "\n\n---\n\n".join(role_context(r, role_index) for r in candidate_roles)
    schema = build_schema([r for r in role_index.keys() if r.upper() != "NONE"])

    prompt = f"""You are a strict job-role grader for Electronics & Electrical (E&E) roles.
Choose ONE best-fit role or NONE. Respect EXCLUSIONS even if other signals look strong.
Return a JSON object matching this schema keys: decision (one of {list(role_index.keys()) + ['NONE']}),
confidence (0..1), evidence (array of short phrases), reason (string).

JOB:
{job_text}

CANDIDATE ROLES:
{ctx}

SCORING RUBRIC:
- Start at 0.50 if ≥2 MUST-HAVE indicators match.
- +0.10 per additional MUST (cap +0.20).
- +0.05 per NICE (cap +0.15).
- -0.25 if any EXCLUSION is present.
- Confidence ∈ [0,1]. If < {tau}, set decision=NONE.
Provide 1–3 short evidence phrases copied from the job text where possible.
"""

    res = client.chat.completions.create(
        model=LLM_MODEL,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"},
        temperature=0,
    )
    out = json.loads(res.choices[0].message.content)
    if float(out.get("confidence", 0)) < tau:
        out["decision"] = "NONE"
    out.setdefault("evidence", [])
    out.setdefault("reason", "")
    return out


# --------------- Full classification policy ---------------

def classify_one(job_title: str, job_desc: str, role_index: Dict[str, Any], lex_vec: np.ndarray) -> Dict[str, Any]:
    title = sanitize_text(job_title)
    text  = sanitize_text(f"{job_title}\n\n{job_desc or ''}")
    job_vec = np.array(embed(text), dtype=np.float32)

    # Stage 0: obvious OOS by title
    if TITLE_SOFT_OOS.search(title):
        return {
            "decision": "NONE",
            "confidence": 1.0,
            "evidence": [f"title_match:{TITLE_SOFT_OOS.search(title).group(0)}"],
            "reason": "Title pattern indicates non-E&E software/IT/civil",
            "policy_stage": "stage0_title",
            "none_reason": "title_oos",
        }

    # Stage 0: domain similarity
    dom_sim = domain_similarity_vec(job_vec, lex_vec)
    if dom_sim < DOMAIN_SIM_FLOOR:
        return {
            "decision": "NONE",
            "confidence": 1.0,
            "evidence": [f"domain_sim={dom_sim:.2f} < {DOMAIN_SIM_FLOOR}"],
            "reason": "Domain mismatch vs E&E lexicon",
            "policy_stage": "stage0_domain",
            "none_reason": "domain_mismatch",
        }

    # Stage 1: shortlist top-K
    candidates = shortlist_roles_vec(job_vec, role_index, TOP_K)

    # Stage 2: LLM grader
    out = llm_grade(text, candidates, role_index, TAU)
    if out["decision"] == "NONE":
        out.update({"policy_stage": "stage2_llm_threshold", "none_reason": "low_conf_or_exclusion"})
    else:
        out.update({"policy_stage": "stage2_llm_accept", "none_reason": ""})

    # normalize fields
    out["evidence"] = out.get("evidence", [])[:3]
    out["reason"] = out.get("reason", "")
    return out


# --------------- Batch over a DataFrame ---------------

def classify_dataframe(
    df: pd.DataFrame,
    role_index: Dict[str, Any],
    lex_vec: np.ndarray,
    title_col: str = "title",
    desc_col: str = "perfect_jd",
    p: Path = Path(),
) -> pd.DataFrame:
    """
    Incremental classification over a DataFrame.

    - Preserves ALL rows and ALL existing columns.
    - Only calls GPT for rows that "need classification":
        * needs_classification == True/1/yes
        * OR flag missing AND decision is empty.
    - Rows with an existing decision and no positive flag are left unchanged.
    - Uses disk cache by normalized job URL (if URL column exists) to avoid re-embedding/re-LLM across runs.
    """

    out_df = df.copy()

    # Ensure we have the classification columns; DO NOT wipe existing values
    if DECISION_COL not in out_df.columns:
        out_df[DECISION_COL] = ""

    if "confidence" not in out_df.columns:
        out_df["confidence"] = np.nan

    if "evidence" not in out_df.columns:
        out_df["evidence"] = ""

    if "reason" not in out_df.columns:
        out_df["reason"] = ""

    if "policy_stage" not in out_df.columns:
        out_df["policy_stage"] = ""

    if "none_reason" not in out_df.columns:
        out_df["none_reason"] = ""

    if NEEDS_COL not in out_df.columns:
        out_df[NEEDS_COL] = np.nan  # will be interpreted via helper

    # Try to find a URL column for caching
    url_col = None
    for c in ["job_url", "source_job_url", "job_url_direct", "url", "link"]:
        if c in out_df.columns:
            url_col = c
            break

    # Iterate row-wise and classify only when needed
    for i, row in out_df.iterrows():
        # Should we classify this row?
        raw_flag = row.get(NEEDS_COL)
        need_cls = interpret_needs_classification(
            raw_flag=raw_flag,
            decision_val=row.get(DECISION_COL),
        )

        if not need_cls:
            continue

        title = row.get(title_col, "")
        desc  = row.get(desc_col, "")

        # Cache key
        norm_url = ""
        cached = None

        # Determine if this row is explicitly forced to reclassify
        forced = False
        if isinstance(raw_flag, (bool, np.bool_)):
            forced = bool(raw_flag)
        elif raw_flag is not None and not (isinstance(raw_flag, float) and math.isnan(raw_flag)):
            forced = str(raw_flag).strip().lower() in {"1", "true", "yes", "y"}

        # Use cache only when NOT forced
        if url_col and not forced:
            norm_url = normalize_url(row.get(url_col, ""))
            cached = cache_get(norm_url)

        if cached:
            # Reuse cached classification (no embeddings/GPT)
            res = cached
        else:
            try:
                res = classify_one(title, desc, role_index, lex_vec)
            except Exception as e:
                res = {
                    "decision": "NONE",
                    "confidence": 0.0,
                    "evidence": [],
                    "reason": f"{type(e).__name__}: {e}",
                    "policy_stage": "error",
                    "none_reason": "exception",
                }

            # Save cache (if URL available)
            if url_col:
                if not norm_url:
                    norm_url = normalize_url(row.get(url_col, ""))
                if norm_url:
                    cache_put(norm_url, res)

        # Write back only this row’s classification fields
        out_df.at[i, DECISION_COL]   = res.get("decision", "")
        out_df.at[i, "confidence"]   = res.get("confidence", np.nan)
        out_df.at[i, "evidence"]     = ", ".join(res.get("evidence", []))
        out_df.at[i, "reason"]       = res.get("reason", "")
        out_df.at[i, "policy_stage"] = res.get("policy_stage", "")
        out_df.at[i, "none_reason"]  = res.get("none_reason", "")
        out_df.at[i, NEEDS_COL]      = False  # classified now

        # mild pacing
        if i % 20 == 0 and i > 0:
            time.sleep(1.0)

    return out_df


# --------------- CLI ---------------

def parse_args():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True, help="Path to .xlsx or .csv file")
    ap.add_argument("--output", default="", help="Output .xlsx path. If omitted, overwrite input (Excel bus).")
    ap.add_argument("--title-col", default="title", help="Column for job title (auto-detected if missing)")
    # prep.xlsx has perfect_jd and raw_description; we default to perfect_jd
    ap.add_argument(
        "--desc-col",
        default="perfect_jd",
        help="Column for job description/JD (auto-detected if missing)",
    )
    ap.add_argument(
        "--roles-dir",
        default=ROLES_DIR,
        help=f"Folder with role YAMLs (incl. NONE) [default: {ROLES_DIR}]",
    )
    return ap.parse_args()


def load_table(path: str) -> pd.DataFrame:
    p = Path(path)
    if p.suffix.lower() in [".xlsx", ".xls"]:
        return pd.read_excel(p)
    elif p.suffix.lower() == ".csv":
        return pd.read_csv(p)
    else:
        raise ValueError("Input must be .xlsx or .csv")


def resolve_column(df: pd.DataFrame, preferred: str, candidates: List[str], kind: str) -> str:
    """
    Choose an appropriate column for title/description.

    Order:
      1. If preferred exists, use it.
      2. Else use the first candidate that exists.
      3. Else raise a clear error.
    """
    if preferred in df.columns:
        return preferred

    for c in candidates:
        if c in df.columns:
            print(f"[classifier] {kind} column '{preferred}' not found; using '{c}' instead.")
            return c

    raise ValueError(f"No suitable {kind} column found. Tried: { [preferred] + candidates }.\nAvailable columns: {list(df.columns)}")


def main():
    args = parse_args()

    if not os.getenv("OPENAI_API_KEY"):
        raise RuntimeError("OPENAI_API_KEY is not set in the environment.")

    roles = _read_yaml_files(args.roles_dir)
    role_index = build_role_index(roles)
    df = load_table(args.input)
    lex_vec = np.array(embed(EE_LEXICON), dtype=np.float32)

    if df.empty:
        print("[classifier] Input table is empty; writing passthrough outputs.")
        p = Path(args.input)
        df.to_excel(p.with_name(p.stem + "_classified.xlsx"), index=False)
        df.to_csv(p.with_name(p.stem + "_audit.csv"), index=False)
        return

    # Resolve columns based on actual DataFrame
    title_col = resolve_column(
        df,
        preferred=args.title_col,
        candidates=["title", "job_title", "Job Title", "position"],
        kind="title",
    )

    desc_col = resolve_column(
        df,
        preferred=args.desc_col,
        candidates=["perfect_jd", "raw_description", "description", "jd", "job_description"],
        kind="description/JD",
    )

    p = Path(args.input)
    out_df = classify_dataframe(df, role_index, lex_vec, title_col, desc_col, p)

    # Output Excel: default overwrite input (bus) unless --output provided
    out_xlsx = Path(args.output) if args.output.strip() else p

    # Audit CSV stays alongside the output excel (or input if overwriting)
    audit_base = out_xlsx
    out_csv = audit_base.with_name(audit_base.stem + "_audit.csv")

    out_df.to_excel(out_xlsx, index=False)
    out_df.to_csv(out_csv, index=False)
    print(f"✅ Wrote {out_xlsx} and {out_csv}")



if __name__ == "__main__":
    main()
