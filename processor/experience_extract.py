#!/usr/bin/env python3
import argparse
import re
import pandas as pd
import time
import json
import os
from openai import OpenAI

# ------------------------------
# CONFIG
# ------------------------------
MODEL = "gpt-5.1"
BATCH_SIZE = 20
MAX_RETRIES = 3

# ------------------------------
# API KEY CHECK
# ------------------------------
print("🔍 Checking API key...")
if os.getenv("OPENAI_API_KEY"):
    print("✅ API key loaded successfully.\n")
else:
    print("❌ ERROR: OPENAI_API_KEY not found in environment variables.")
    print("Please set it before running.\n")
    exit(1)

client = OpenAI()


# ------------------------------
# Helpers
# ------------------------------
def parse_experience_range(val: str):
    """Parse something like '3-5 years', '5+ years' → 3 or 5 (min)."""
    if not isinstance(val, str) or val.strip() == "":
        return None

    nums = list(map(int, re.findall(r"\d+", val)))
    return min(nums) if nums else None


def guess_experience_from_title(title: str):
    if not isinstance(title, str):
        return None

    t = title.lower()

    if "principal" in t:
        return 10
    if "director" in t or "head" in t or "vp" in t:
        return 12
    if "lead" in t:
        return 8
    if "manager" in t:
        return 8
    if "senior" in t or "sr." in t:
        return 5

    return None


def safe_str(val):
    """Return val if it's a string, else empty string."""
    return val if isinstance(val, str) else ""


# ------------------------------
# LLM BATCH CALL
# ------------------------------
def build_multi_job_prompt(rows):
    text = (
        "Extract minimum years of required experience for each job.\n"
        "Rules:\n"
        "- Return ONLY a JSON array of numbers or null values.\n"
        "- For ranges like '3-5 years', return the lower number.\n"
        "- If fresher / trainee / entry-level → return 0.\n"
        "- If unclear or missing → return null.\n"
        "- MUST return the same number of items as the jobs provided.\n\n"
        "Jobs:\n"
    )

    for i, r in enumerate(rows, start=1):
        title = safe_str(r.get("title", ""))
        jd = safe_str(r.get("perfect_jd", ""))
        text += f"{i}.\nTitle: {title}\nDescription: {jd}\n\n"

    text += f"Return ONLY a JSON array with exactly {len(rows)} items."
    return text


def _normalize_llm_array(raw: str, expected_len: int):
    """
    Try to parse the LLM output as JSON list and normalize:
    - If not list or parse fails → raise ValueError.
    - Coerce non-int entries to None.
    - Truncate or pad to expected_len.
    """
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as e:
        # Try to extract JSON array if model sometimes wraps in extra text
        m = re.search(r"\[.*\]", raw, re.DOTALL)
        if not m:
            raise ValueError(f"JSON parse error and no array found: {e}")
        data = json.loads(m.group(0))

    if not isinstance(data, list):
        raise ValueError("LLM output is not a list")

    cleaned = [x if isinstance(x, int) else None for x in data]

    # Adjust length robustly
    if len(cleaned) < expected_len:
        cleaned.extend([None] * (expected_len - len(cleaned)))
    elif len(cleaned) > expected_len:
        cleaned = cleaned[:expected_len]

    return cleaned


def call_llm_batch(rows):
    """
    Call LLM and always return a list of length == len(rows).
    On repeated failure, return all-None list.
    """
    expected_len = len(rows)
    prompt = build_multi_job_prompt(rows)

    for attempt in range(MAX_RETRIES):
        try:
            response = client.chat.completions.create(
                model=MODEL,
                messages=[{"role": "user", "content": prompt}],
            )
            raw = (response.choices[0].message.content or "").strip()

            cleaned = _normalize_llm_array(raw, expected_len)
            return cleaned

        except Exception as e:
            print(f"⚠️  LLM error on attempt {attempt+1}: {e}")
            time.sleep(1)

    print("❌ LLM completely failed for this batch. Returning nulls.\n")
    return [None] * expected_len


# ------------------------------
# MAIN PROCESSING
# ------------------------------
def process_file(file_path, guess_mode=False):
    print(f"📄 Loading Excel: {file_path}")
    df = pd.read_excel(file_path)
    print("✅ Excel loaded successfully.\n")

    if "experience_level" not in df.columns:
        df["experience_level"] = None

    # Stats
    stats = {
        "total": len(df),
        "from_range": 0,
        "from_llm": 0,
        "from_guess": 0,
        "missing": 0,
    }

    # If experience_range column is missing, we just skip that part
    has_experience_range = "experience_range" in df.columns

    print("🔍 Scanning rows for experience_range and LLM requirement...")

    for idx, row in df.iterrows():
        # Skip if already filled
        if pd.notna(row.get("experience_level")) and row.get("experience_level") != "LLM_NEEDED":
            continue

        # A. From experience_range column, if present
        exp_range = None
        if has_experience_range:
            exp_range = parse_experience_range(row.get("experience_range"))

        if exp_range is not None:
            df.at[idx, "experience_level"] = exp_range
            stats["from_range"] += 1
            print(f"[Row {idx}] Found experience_range → {exp_range}")
            continue

        # Mark for LLM
        df.at[idx, "experience_level"] = "LLM_NEEDED"

    print("\n⚙️ Starting LLM batch processing...\n")

    llm_idx_list = df.index[df["experience_level"] == "LLM_NEEDED"].tolist()

    for start in range(0, len(llm_idx_list), BATCH_SIZE):
        batch_idx = llm_idx_list[start : start + BATCH_SIZE]

        print(
            f"➡️ Processing batch {start // BATCH_SIZE + 1} containing {len(batch_idx)} jobs"
        )

        batch_rows = []
        for r in batch_idx:
            batch_rows.append(
                {
                    "title": df.at[r, "title"] if "title" in df.columns else "",
                    "perfect_jd": df.at[r, "perfect_jd"] if "perfect_jd" in df.columns else "",
                }
            )

        llm_results = call_llm_batch(batch_rows)

        # At this point, len(llm_results) is guaranteed == len(batch_idx)
        for offset, row_i in enumerate(batch_idx):
            val = llm_results[offset]

            if val is not None:
                df.at[row_i, "experience_level"] = val
                stats["from_llm"] += 1
                print(f"[Row {row_i}] LLM extracted → {val}")
                continue

            # Guess mode
            if guess_mode:
                guessed = guess_experience_from_title(
                    df.at[row_i, "title"] if "title" in df.columns else ""
                )
                df.at[row_i, "experience_level"] = guessed
                stats["from_guess"] += 1
                print(f"[Row {row_i}] Guess-mode applied → {guessed}")
            else:
                df.at[row_i, "experience_level"] = None
                stats["missing"] += 1
                print(f"[Row {row_i}] No experience found → None")

        print("✔️ Batch completed.\n")

    # Final summary
    print("\n==================== SUMMARY ====================")
    print(f"Total rows processed: {stats['total']}")
    print(f"From experience_range: {stats['from_range']}")
    print(f"From LLM extraction:   {stats['from_llm']}")
    print(f"From guessing:         {stats['from_guess']}")
    print(f"Missing / None:        {stats['missing']}")
    print("=================================================\n")

    # Save back
    df.to_excel(file_path, index=False)
    print(f"💾 Updated Excel saved back to: {file_path}\n")


# ------------------------------
# CLI
# ------------------------------
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Experience Extractor")
    parser.add_argument("--file", required=True, help="Excel file path")
    parser.add_argument(
        "--guess", action="store_true", help="Enable heuristic guessing"
    )

    args = parser.parse_args()
    process_file(args.file, guess_mode=args.guess)
