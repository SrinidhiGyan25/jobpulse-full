#!/usr/bin/env python3
"""
classification_chatgpt_two.py

Job?Role classifier for 8 E&E roles (+ NONE).

Inputs:
  - YAML role cards in roles-dir (default: ./courses)
  - Excel/CSV with columns: title, description/JD (auto-detected, can be overridden)

Outputs:
  - Adds/updates columns:
      decision, confidence, evidence, reason, policy_stage, none_reason, needs_classification
  - Writes output .xlsx and an audit CSV

Env:
  - OPENAI_API_KEY must be set.

Deps:
  pip install openai pyyaml pandas numpy tenacity
"""

import os, sys, json, re, time, math, argparse, hashlib
from pathlib import Path
from typing import Dict, Any, List, Optional, Tuple
from urllib.parse import urlparse, urlunparse, parse_qsl, urlencode, unquote

import yaml
import numpy as np
import pandas as pd
from tenacity import retry, stop_after_attempt, wait_exponential
from openai import OpenAI

# ---------------- XML sanitization (XLSX safety) ----------------
_ILLEGAL_XML_RE = re.compile(
    r"[\x00-\x08\x0B\x0C\x0E-\x1F]"
    r"|[\uD800-\uDFFF]"
    r"|[\uFFFE\uFFFF]"
    r"|[\uFDD0-\uFDEF]"
)

def sanitize_df_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """Remove illegal XML control characters that can corrupt XLSX files."""
    def _clean_val(v):
        if pd.isna(v):
            return v
        return _ILLEGAL_XML_RE.sub("", str(v))

    obj_cols = df.select_dtypes(include=["object", "string"]).columns
    for c in obj_cols:
        df[c] = df[c].map(_clean_val)
    return df

# ---------------- CONFIG ----------------
EMBED_MODEL = os.getenv("EMBED_MODEL", "text-embedding-3-small")
LLM_MODEL   = os.getenv("LLM_MODEL", "gpt-4o-mini")
TOP_K       = int(os.getenv("TOP_K", "3"))
TAU         = float(os.getenv("TAU", "0.60"))
DOMAIN_SIM_FLOOR = float(os.getenv("DOMAIN_SIM_FLOOR", "0.25"))
MAX_TEXT_CHARS   = int(os.getenv("MAX_TEXT_CHARS", "8000"))

ROLES_DIR = str(Path(__file__).resolve().parent / "courses")
CACHE_DIR = os.getenv("CACHE_DIR", str(Path(__file__).resolve().parent / "cache_job_role"))

# Optional hard veto patterns for titles (soft out-of-scope)
TITLE_SOFT_OOS = re.compile(
    r"\b(frontend|backend|full[- ]?stack|android|ios|devops|data\s+engineer|ml\s+engineer|"
    r"civil|architect|interior|accountant|sales|marketing|hr|recruiter)\b",
    re.I
)
# Sparse JD handling
SPARSE_JD_MIN_CHARS = int(os.getenv("SPARSE_JD_MIN_CHARS", "220"))

TITLE_ROLE_RULES = [
    # Firmware / Embedded
    (
        re.compile(r"\b(embedded\s+developer|embedded\s+software|firmware|embedded\s+systems?|mcu|microcontroller)\b", re.I),
        "firmware-developer",
        0.78,
        "title_firmware_embedded",
    ),

    # Embedded Hardware - ambiguous but relevant
    (
        re.compile(r"\bembedded\s+hardware\s+engineer\b", re.I),
        "firmware-developer",
        0.72,
        "title_embedded_hardware",
    ),

    # PCB / Hardware design
    (
        re.compile(r"\b(pcb|layout|schematic|circuit\s+board)\b", re.I),
        "pcb-designer",
        0.78,
        "title_pcb",
    ),

    # Hardware / Electronics design
    (
        re.compile(r"\b(hardware\s+design|hardware\s+engineer|electronics\s+engineer|electronic\s+engineer)\b", re.I),
        "electronics-engineer",
        0.72,
        "title_hardware_electronics",
    ),

    # Test / Validation
    (
        re.compile(r"\b(test\s+engineer|validation|verification|dv|hardware\s+test|electronics\s+test)\b", re.I),
        "validation-test-engineer",
        0.76,
        "title_validation_test",
    ),

    # Power electronics
    (
        re.compile(r"\b(power\s+electronics|smps|inverter|converter|motor\s+drive|bldc|bms|battery)\b", re.I),
        "power-electronics-engineer",
        0.78,
        "title_power_electronics",
    ),
]
DECISION_COL = "decision"
NEEDS_COL    = "needs_classification"

# E&E lexicon for domain similarity screening
EE_LEXICON = (
    "electronics, schematic, pcb, gerber, kicad, altium, cadence, allegro, impedance, emi, emc, "
    "oscilloscope, logic analyzer, spi, i2c, uart, adc, dac, mcu, embedded, firmware, "
    "enclosure, gd&t, ip67, bom, sourcing, prd, npi, verification, validation, "
    "power supply, inverter, motor drive, bldc, buck, boost, mosfet, igbt, "
    "battery management, bms, smps, layout, signal integrity, power integrity"
)

# ---------------- Debug helper ----------------
DEBUG = False

def dbg(*args):
    if DEBUG:
        print("[debug]", *args)

def debug_df_dtypes(df: pd.DataFrame, label: str):
    if not DEBUG:
        return
    print(f"\n[debug] ---- {label} ----")
    cols = ["decision","confidence","matched_role","evidence","reason","policy_stage","none_reason","needs_classification"]
    for c in cols:
        if c in df.columns:
            print(f"[debug] dtype {c}: {df[c].dtype}")
            # show a couple values
            try:
                sample = df[c].head(3).tolist()
            except Exception:
                sample = ["<unreadable>"]
            print(f"[debug] sample {c}: {sample}")
        else:
            print(f"[debug] missing col: {c}")
    print("[debug] ---------------\n")

# ---------------- OpenAI client ----------------
client = OpenAI()
EMBED_CACHE: Dict[str, List[float]] = {}  # in-memory per run

# ---------------- URL normalization (for cache key) ----------------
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

# ---------------- Disk cache ----------------
def cache_path_for(norm_url: str) -> Path:
    h = hashlib.sha256(norm_url.encode("utf-8", errors="ignore")).hexdigest()
    return Path(CACHE_DIR) / f"{h}.json"

def cache_get(norm_url: str) -> Optional[Dict[str, Any]]:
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

# ---------------- YAML roles ----------------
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

# ---------------- Text sanitization ----------------
def sanitize_text(x: Any) -> str:
    if not isinstance(x, str):
        x = "" if x is None else str(x)
    x = re.sub(r"\s+", " ", x).strip()
    return x[:MAX_TEXT_CHARS]
def is_sparse_jd(job_desc: str) -> bool:
    """
    Detect scraped/thin JDs like:
    'Embedded Hardware Engineer at Company 1 recruiter Posted by... Apply now'

    These should not be rejected just because MUST-HAVE keywords are missing.
    """
    desc = sanitize_text(job_desc or "")
    if len(desc) < SPARSE_JD_MIN_CHARS:
        return True

    junk_markers = [
        "apply now",
        "posted by",
        "recruiter",
        "agency job",
        "via",
    ]
    marker_count = sum(1 for m in junk_markers if m in desc.lower())

    # If text is short-ish and mostly listing metadata, treat as sparse.
    if len(desc) < 450 and marker_count >= 2:
        return True

    return False


def title_rule_classify(job_title: str, role_index: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """
    Title-first classifier for sparse job rows.

    Only returns roles that exist in role_index.
    If the mapped role YAML is missing, it skips that rule.
    """
    title = sanitize_text(job_title)

    for pattern, role, conf, reason_code in TITLE_ROLE_RULES:
        m = pattern.search(title)
        if not m:
            continue

        if role not in role_index:
            dbg(f"title rule matched {role}, but role not found in YAML; skipping")
            continue

        return {
            "decision": role,
            "confidence": conf,
            "evidence": [f"title_match:{m.group(0)}"],
            "reason": "Sparse JD, but job title strongly indicates this E&E role.",
            "policy_stage": "stage1_sparse_title_accept",
            "none_reason": "",
        }

    return None
# ---------------- Embeddings ----------------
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
    index: Dict[str, Any] = {}
    for role, card in role_cards.items():
        blob = make_role_blob(card)
        vec = np.array(embed(blob), dtype=np.float32)
        index[role] = {"vec": vec, "blob": blob, "card": card}
    return index

# ---------------- Stage 0: Domain screen ----------------
def domain_similarity_vec(job_vec: np.ndarray, lex_vec: np.ndarray) -> float:
    return cosine(job_vec, lex_vec)

# ---------------- Stage 1: Shortlist ----------------
def shortlist_roles_vec(job_vec: np.ndarray, role_index: Dict[str, Any], k: int = TOP_K) -> List[str]:
    scores: List[Tuple[str, float]] = []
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
        f"EXCLUSIONS: {', '.join(c['exclude'])}\n"
        f"NOTES: {c.get('disambiguation_notes','')}"
    )

# ---------------- Stage 2: LLM grader ----------------
@retry(wait=wait_exponential(min=1, max=60), stop=stop_after_attempt(5), reraise=True)
def llm_grade(job_text: str, candidate_roles: List[str], role_index: Dict[str, Any], tau: float = TAU) -> Dict[str, Any]:
    ctx = "\n\n---\n\n".join(role_context(r, role_index) for r in candidate_roles)

    prompt = f"""You are a strict job-role grader for Electronics & Electrical (E&E) roles.
Choose ONE best-fit role or NONE. Respect EXCLUSIONS even if other signals look strong.
Return JSON with keys:
- decision (string)
- confidence (number 0..1)
- evidence (array of short phrases)
- reason (string)

JOB:
{job_text}

CANDIDATE ROLES:
{ctx}

SCORING RUBRIC:
- Start at 0.50 if =2 MUST-HAVE indicators match.
- +0.10 per additional MUST (cap +0.20).
- +0.05 per NICE (cap +0.15).
- -0.25 if any EXCLUSION is present.
- If confidence < {tau}, decision must be NONE.
Provide 1–3 short evidence phrases copied from the job text where possible.
"""

    res = client.chat.completions.create(
        model=LLM_MODEL,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"},
        temperature=0,
    )
    out = json.loads(res.choices[0].message.content)

    # normalize + enforce threshold
    conf = float(out.get("confidence", 0) or 0)
    decision = str(out.get("decision", "NONE") or "NONE").strip()
    if conf < tau:
        decision = "NONE"

    out2 = {
        "decision": decision,
        "confidence": conf,
        "evidence": out.get("evidence", []) or [],
        "reason": str(out.get("reason", "") or ""),
    }
    return out2

# ---------------- Full policy classify one ----------------
def classify_one(job_title: str, job_desc: str, role_index: Dict[str, Any], lex_vec: np.ndarray) -> Dict[str, Any]:
    title = sanitize_text(job_title)
    desc = sanitize_text(job_desc or "")
    text  = sanitize_text(f"{job_title}\n\n{job_desc or ''}")

    # stage0: clear non-E&E title reject
    m = TITLE_SOFT_OOS.search(title)
    if m:
        return {
            "decision": "NONE",
            "confidence": 1.0,
            "evidence": [f"title_match:{m.group(0)}"],
            "reason": "Title pattern indicates non-E&E role",
            "policy_stage": "stage0_title",
            "none_reason": "title_oos",
        }

    # stage1: sparse JD title-based accept
    # This fixes Cutshort-style rows where description has only title/company/recruiter/apply text.
    if is_sparse_jd(desc):
        title_res = title_rule_classify(title, role_index)
        if title_res:
            return title_res

    # embedding only after sparse title fallback
    job_vec = np.array(embed(text), dtype=np.float32)

    # stage0: domain similarity
    dom_sim = domain_similarity_vec(job_vec, lex_vec)

    # For sparse JDs, do not reject too aggressively by domain similarity.
    # Short scraped titles often have weak embeddings.
    if dom_sim < DOMAIN_SIM_FLOOR:
        if is_sparse_jd(desc):
            return {
                "decision": "NONE",
                "confidence": 0.65,
                "evidence": [f"domain_sim={dom_sim:.2f} < {DOMAIN_SIM_FLOOR}"],
                "reason": "Sparse JD and title did not match any known E&E title rule.",
                "policy_stage": "stage0_sparse_no_title_match",
                "none_reason": "sparse_unknown_title",
            }

        return {
            "decision": "NONE",
            "confidence": 1.0,
            "evidence": [f"domain_sim={dom_sim:.2f} < {DOMAIN_SIM_FLOOR}"],
            "reason": "Domain mismatch vs E&E lexicon",
            "policy_stage": "stage0_domain",
            "none_reason": "domain_mismatch",
        }

    # stage2: shortlist
    candidates = shortlist_roles_vec(job_vec, role_index, TOP_K)
    dbg("shortlist", candidates)

    # If JD is sparse and no title rule matched, avoid strict LLM over-rejection.
    # Still let LLM try, but allow lower confidence only when it chooses a real role.
    out = llm_grade(text, candidates, role_index, TAU)

    if out["decision"] == "NONE":
        out.update({
            "policy_stage": "stage2_llm_threshold",
            "none_reason": "low_conf_or_exclusion",
        })
    else:
        out.update({
            "policy_stage": "stage2_llm_accept",
            "none_reason": "",
        })

    out["evidence"] = (out.get("evidence") or [])[:3]
    out["reason"] = out.get("reason", "")
    return out
# ---------------- Needs-classification logic ----------------
def interpret_needs_classification(raw_flag, decision_val, row=None) -> bool:
    """
    Decide whether this row still needs classification / completion.

    Priority:
      1) If needs_classification explicitly True/1/yes -> classify (force)
      2) If explicitly False/0/no -> skip
      3) If flag missing:
          - classify if decision is empty
          - OR classify if decision exists but any required outputs are missing
            (confidence/evidence/reason/policy_stage/none_reason)
    """

    # ---- Explicit flag handling ----
    if isinstance(raw_flag, (bool, np.bool_)):
        return bool(raw_flag)

    if raw_flag is not None and not (isinstance(raw_flag, float) and math.isnan(raw_flag)):
        s = str(raw_flag).strip().lower()
        if s in {"1", "true", "yes", "y"}:
            return True
        if s in {"0", "false", "no", "n"}:
            return False

    # ---- Normalize decision ----
    decision_str = ""
    if decision_val is not None and not (isinstance(decision_val, float) and math.isnan(decision_val)):
        decision_str = str(decision_val).strip()

    # If no decision -> must classify
    if not decision_str:
        return True

    # If decision exists, classify only if any outputs are missing
    if row is not None:
        conf = row.get("confidence", float("nan"))
        conf_missing = (conf is None) or (isinstance(conf, float) and math.isnan(conf))

        def _missing_text(v):
            if v is None:
                return True
            if isinstance(v, float) and math.isnan(v):
                return True
            t = str(v).strip()
            return (t == "") or (t.lower() in {"nan", "none", "null"})

        evidence_missing = _missing_text(row.get("evidence"))
        reason_missing   = _missing_text(row.get("reason"))
        stage_missing    = _missing_text(row.get("policy_stage"))
        none_missing     = _missing_text(row.get("none_reason"))

        if conf_missing or evidence_missing or reason_missing or stage_missing or none_missing:
            return True

    return False


def is_forced_flag(raw_flag) -> bool:
    if isinstance(raw_flag, (bool, np.bool_)):
        return bool(raw_flag)
    if raw_flag is None:
        return False
    if isinstance(raw_flag, float) and math.isnan(raw_flag):
        return False
    return str(raw_flag).strip().lower() in {"1", "true", "yes", "y"}

# ---------------- Column resolution ----------------
def resolve_column(df: pd.DataFrame, preferred: str, candidates: List[str], kind: str) -> str:
    if preferred in df.columns:
        return preferred
    for c in candidates:
        if c in df.columns:
            print(f"[classifier] {kind} column '{preferred}' not found; using '{c}' instead.")
            return c
    raise ValueError(
        f"No suitable {kind} column found. Tried: { [preferred] + candidates }.\n"
        f"Available columns: {list(df.columns)}"
    )

# ---------------- CRITICAL FIX: dtype-safe init ----------------
TEXT_CLS_COLS = ["decision", "matched_role", "evidence", "reason", "policy_stage", "none_reason"]
NUM_CLS_COLS  = ["confidence"]

def ensure_classification_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Make sure classification columns exist AND have stable dtypes:
      - text cols -> pandas StringDtype ("string")
      - confidence -> float (numeric)
      - needs_classification -> object/boolean-like (we keep as object to accept 0/1/yes/no)
    This prevents pandas LossySetitemError when writing strings into float columns.
    """
    out = df.copy()

    # Create missing columns
    if DECISION_COL not in out.columns:
        out[DECISION_COL] = pd.NA
    if "confidence" not in out.columns:
        out["confidence"] = np.nan
    if "matched_role" not in out.columns:
        out["matched_role"] = pd.NA
    if "evidence" not in out.columns:
        out["evidence"] = pd.NA
    if "reason" not in out.columns:
        out["reason"] = pd.NA
    if "policy_stage" not in out.columns:
        out["policy_stage"] = pd.NA
    if "none_reason" not in out.columns:
        out["none_reason"] = pd.NA
    if NEEDS_COL not in out.columns:
        out[NEEDS_COL] = np.nan  # unknown -> interpreted later

    # Force dtypes (THIS is the key fix)
    for c in TEXT_CLS_COLS:
        if c in out.columns:
            out[c] = out[c].astype("string")

    if "confidence" in out.columns:
        out["confidence"] = pd.to_numeric(out["confidence"], errors="coerce")

    # needs_classification: leave as-is, but normalize obvious blanks to NaN for cleaner logic
    # (do not cast to bool; we accept strings like "yes"/"no")
    def _norm_flag(v):
        if v is None:
            return np.nan
        if isinstance(v, float) and math.isnan(v):
            return np.nan
        s = str(v).strip()
        if s == "" or s.lower() in {"nan", "none", "null"}:
            return np.nan
        return v
    out[NEEDS_COL] = out[NEEDS_COL].map(_norm_flag)
    out[NEEDS_COL] = out[NEEDS_COL].astype("object")

    return out

# ---------------- Classification over DataFrame ----------------
def classify_dataframe(
    df: pd.DataFrame,
    role_index: Dict[str, Any],
    lex_vec: np.ndarray,
    title_col: str = "title",
    desc_col: str = "perfect_jd",
) -> pd.DataFrame:
    """
    Incremental classification:
      - Only classify rows when interpret_needs_classification() says True
      - Uses disk cache by normalized job URL (if URL column exists) when NOT forced
      - Writes results back safely (no dtype crashes)
    """
    out_df = ensure_classification_columns(df)
    debug_df_dtypes(out_df, "after ensure_classification_columns()")

    # Find URL column for caching (optional)
    url_col = None
    for c in ["job_url", "source_job_url", "job_url_direct", "url", "link"]:
        if c in out_df.columns:
            url_col = c
            break
    dbg("url_col", url_col)

    total = len(out_df)
    classified_count = 0
    skipped_count = 0

    for i in range(total):
        row = out_df.iloc[i]

        raw_flag = row.get(NEEDS_COL)
        decision_val = row.get(DECISION_COL)
        need_cls = interpret_needs_classification(raw_flag=raw_flag, decision_val=decision_val, row=row)

        if not need_cls:
            skipped_count += 1
            continue

        forced = is_forced_flag(raw_flag)

        title = row.get(title_col, "")
        desc  = row.get(desc_col, "")

        # Cache key
        norm_url = ""
        cached = None
        if url_col and not forced:
            norm_url = normalize_url(row.get(url_col, ""))
            cached = cache_get(norm_url)

        if cached:
            res = cached
            dbg(f"row {i}: cache hit")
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

            if url_col:
                if not norm_url:
                    norm_url = normalize_url(row.get(url_col, ""))
                if norm_url:
                    cache_put(norm_url, res)

        # ---- SAFE write-back ----
        # IMPORTANT: all text cols are already "string" dtype, so assigning str is safe.
        evidence_list = res.get("evidence", []) or []
        evidence_str = ", ".join([str(x) for x in evidence_list][:3])

        decision_value = str(res.get("decision", "") or "")

        out_df.loc[out_df.index[i], DECISION_COL]   = decision_value
        out_df.loc[out_df.index[i], "confidence"]   = float(res.get("confidence", np.nan) or 0.0)
        out_df.loc[out_df.index[i], "matched_role"] = "" if decision_value == "NONE" else decision_value
        out_df.loc[out_df.index[i], "evidence"]     = evidence_str
        out_df.loc[out_df.index[i], "reason"]       = str(res.get("reason", "") or "")
        out_df.loc[out_df.index[i], "policy_stage"] = str(res.get("policy_stage", "") or "")
        out_df.loc[out_df.index[i], "none_reason"]  = str(res.get("none_reason", "") or "")
        out_df.loc[out_df.index[i], NEEDS_COL]      = 0  # classified now

        classified_count += 1

        if DEBUG and (classified_count <= 3):
            dbg("writeback sample", {
                "decision": out_df.loc[out_df.index[i], "decision"],
                "confidence": out_df.loc[out_df.index[i], "confidence"],
                "evidence": out_df.loc[out_df.index[i], "evidence"],
            })

        # pacing
        if classified_count % 20 == 0:
            dbg(f"progress: classified={classified_count} skipped={skipped_count} total={total}")
            time.sleep(0.5)

    print(f"[classifier] Done. classified={classified_count}, skipped={skipped_count}, total={total}")
    debug_df_dtypes(out_df, "end of classify_dataframe()")
    return out_df

# ---------------- IO ----------------
def load_table(path: str) -> pd.DataFrame:
    p = Path(path)
    if p.suffix.lower() in [".xlsx", ".xls"]:
        return pd.read_excel(p)
    if p.suffix.lower() == ".csv":
        return pd.read_csv(p)
    raise ValueError("Input must be .xlsx or .csv")

# ---------------- CLI ----------------
def parse_args():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True, help="Path to .xlsx or .csv file")
    ap.add_argument("--output", default="", help="Output .xlsx path. If omitted, overwrite input (Excel bus).")
    ap.add_argument("--title-col", default="title", help="Column for job title (auto-detected if missing)")
    ap.add_argument("--desc-col", default="perfect_jd", help="Column for job description/JD (auto-detected if missing)")
    ap.add_argument("--roles-dir", default=ROLES_DIR, help=f"Folder with role YAMLs (incl. NONE) [default: {ROLES_DIR}]")
    ap.add_argument("--debug", action="store_true", help="Enable debug prints (dtypes, samples, progress)")
    return ap.parse_args()

def main():
    global DEBUG
    args = parse_args()
    DEBUG = bool(args.debug)

    if not os.getenv("OPENAI_API_KEY"):
        raise RuntimeError("OPENAI_API_KEY is not set in the environment.")

    print(f"[classifier] input={args.input}")
    print(f"[classifier] roles_dir={args.roles_dir}")
    print(f"[classifier] model(llm)={LLM_MODEL} model(embed)={EMBED_MODEL} TOP_K={TOP_K} TAU={TAU} DOMAIN_SIM_FLOOR={DOMAIN_SIM_FLOOR}")
    if DEBUG:
        print("[classifier] DEBUG enabled")

    roles = _read_yaml_files(args.roles_dir)
    role_index = build_role_index(roles)
    df = load_table(args.input)

    dbg("loaded rows", len(df))
    if df.empty:
        print("[classifier] Input table is empty; writing passthrough outputs.")
        p = Path(args.input)
        out_xlsx = Path(args.output) if args.output.strip() else p
        out_csv = out_xlsx.with_name(out_xlsx.stem + "_audit.csv")
        df = sanitize_df_for_excel(df)
        df.to_excel(out_xlsx, index=False)
        df.to_csv(out_csv, index=False)
        print(f"? Wrote {out_xlsx} and {out_csv}")
        return

    # Resolve columns
    title_col = resolve_column(
        df,
        preferred=args.title_col,
        candidates=["title", "job_title", "Job Title", "position", "role"],
        kind="title",
    )
    desc_col = resolve_column(
        df,
        preferred=args.desc_col,
        candidates=["perfect_jd", "raw_description", "description", "jd", "job_description", "details"],
        kind="description/JD",
    )

    dbg("title_col", title_col, "desc_col", desc_col)

    # Build lex vec once
    lex_vec = np.array(embed(EE_LEXICON), dtype=np.float32)

    out_df = classify_dataframe(df, role_index, lex_vec, title_col, desc_col)

    # Output paths
    p_in = Path(args.input)
    out_xlsx = Path(args.output) if args.output.strip() else p_in
    out_csv = out_xlsx.with_name(out_xlsx.stem + "_audit.csv")

    # Sanitize and write
    out_df = sanitize_df_for_excel(out_df)
    out_df.to_excel(out_xlsx, index=False)
    out_df.to_csv(out_csv, index=False)

    print(f"? Wrote {out_xlsx} and {out_csv}")

if __name__ == "__main__":
    main()
