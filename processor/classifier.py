#!/usr/bin/env python3
"""
preprocess_excel.py

CLI wrapper adapted from your Colab notebook.
Saves filtered output and an audit file. Robust to missing /data by allowing
--output and --audit-dir to control where files are written.

Usage:
    python3 preprocess_excel.py --input /path/to/input.xlsx --output /path/to/filtered.xlsx
    python3 preprocess_excel.py            # will detect newest .xlsx in /data (if present)
"""
from pathlib import Path
from datetime import datetime
import argparse
import sys
import re
import joblib
import pandas as pd

# ----------------------------
# Heuristics and helper funcs
# ----------------------------
priority_keep_phrases = [
    "domain expert","v&v engineer","v & v engineer","v and v engineer","v&v","vnv","verification engineer",
    "product designer","product development engineer","procurement specialist","procurement","procure",
    "buyer","buyer – electronics","buyer electronics","mechanical designer","pcb","pcb design engineer",
    "pcb layout engineer","pcb designer","product manager (techno","product manager techno","product manager techno-managerial",
    "electronic product integration engineer","product integration engineer","integration engineer","integration technician",
    "firmware developer","firmware engineer","embedded developer","embedded systems engineer","embedded engineer",
    "hardware integration engineer","hardware design","bms","voltage","electrical"
]

civil_interior_exclude_kw = [
    "interior designer","interior design","civil engineer","structural engineer","construction engineer",
    "architectural engineer","bim engineer","revit","autocad civil","quantity surveyor","estimation engineer",
    "planning engineer","site supervisor","building design","land surveyor","surveying","architecture firm",
    "architect","landscape architect","facade","consultant", "interiordesign"
]

software_kw = [
    "software","software engineer","software developer","developer","programmer","application developer",
    "backend developer","frontend developer","fullstack","java developer","python developer","c developer",
    "c++ developer","react developer","node developer","django","flask","fastapi","android developer","ios developer",
    "data scientist","machine learning","ml engineer","devops","kubernetes","docker","qa engineer","test automation",
    "selenium","pytest"
]

electronics_non_software_kw = [
    "electronics engineer","electrical engineer","embedded","pcb","pcb design","circuit design","analog design",
    "digital design","power electronics","vlsi","asic","fpga","hardware engineer","embedded engineer","testing engineer",
    "validation engineer","instrumentation engineer","lab technician","r&d", "cabling systems"
]

def build_text(df: pd.DataFrame) -> pd.DataFrame:
    if 'perfect_jd' in df.columns and df['perfect_jd'].notna().sum() > 0:
        df['text'] = df['title'].astype(str).fillna('') + " " + df['perfect_jd'].astype(str).fillna('')
    elif 'description' in df.columns and df['description'].notna().sum() > 0:
        df['text'] = df['title'].astype(str).fillna('') + " " + df['description'].astype(str).fillna('')
    else:
        text_cols = df.select_dtypes(include='object').columns.tolist()
        # join object columns to make a fallback text
        if text_cols:
            df['text'] = df[text_cols].astype(str).agg(' '.join, axis=1)
        else:
            df['text'] = df['title'].astype(str)
    return df

def phrase_matches(text, phrases):
    t = " " + (text or "") + " "
    matched = []
    for ph in phrases:
        phs = ph.strip().lower()
        if phs and (" " + phs + " ") in t:
            matched.append(phs)
    return list(set(matched))

def weighted_score(text, phrases):
    matches = phrase_matches(text, phrases)
    score = sum((2 if len(m.split())>1 else 1) for m in matches)
    return score, matches

def has_priority_keep(title, text):
    combined = (title or "") + " " + (text or "")
    for p in priority_keep_phrases:
        if p in combined:
            if "product manager" in p:
                return any(dk in (text or "") for dk in ["electronics","embedded","hardware","pcb","power"])
            return True
    return False

def heuristic_restructured(row, soft_thresh=2, non_thresh=2, margin=1):
    title, text = row.get('title_l',''), row.get('text_l','')
    combined = title + " " + text

    civ_score, civ_matches = weighted_score(combined, civil_interior_exclude_kw)
    if civ_score >= 1:
        return 'software_exclude_civil_interior', 1.0, civ_matches

    if has_priority_keep(title, text):
        return 'non_software_priority_keep', 0.0, ['PRIORITY_KEEP']

    s_score, s_matches = weighted_score(combined, software_kw)
    n_score, n_matches = weighted_score(combined, electronics_non_software_kw)
    if s_score + n_score == 0:
        return 'unknown', 0.0, []

    p_soft_like = s_score / (s_score + n_score)
    if (s_score >= soft_thresh) and (s_score - n_score >= margin):
        return 'software', p_soft_like, s_matches
    if (n_score >= non_thresh) and (n_score - s_score >= margin):
        return 'non_software', p_soft_like, n_matches

    return 'unknown', p_soft_like, list(set(s_matches + n_matches))

# ----------------------------
# Main pipeline
# ----------------------------
def run_preprocess(in_path: Path, out_path: Path | None, audit_dir: Path | None = None, model_dir: Path | None = None):
    print(f"[{datetime.now().isoformat()}] Reading input: {in_path}")
    df = pd.read_excel(in_path)

    if 'title' not in df.columns:
        raise SystemExit("ERROR: Input excel must contain a 'title' column.")

    df = build_text(df)
    df['title_l'] = df['title'].astype(str).str.lower()
    df['text_l'] = df['text'].astype(str).str.lower()

    # Heuristic weak labels
    decisions = df.apply(lambda r: heuristic_restructured(r), axis=1)
    df['weak_label'] = decisions.apply(lambda x: x[0])
    df['soft_like_prob'] = decisions.apply(lambda x: x[1])
    df['matches'] = decisions.apply(lambda x: x[2])

    print(f"[{datetime.now().isoformat()}] Weak labels computed. Unknowns: {(df['weak_label']=='unknown').sum()}")

    # Training subset (if enough rows)
    train_df = df[df['weak_label'].isin(['software','non_software','software_exclude_civil_interior'])].copy()
    try:
        train_df = train_df[~train_df['title_l'].str.contains("|".join([re.escape(p) for p in priority_keep_phrases]), case=False, na=False)]
    except Exception:
        # defensive in case title_l has NaNs or unexpected types
        pass

    train_df['label'] = train_df['weak_label'].map({
        'software': 1,
        'software_exclude_civil_interior': 1,
        'non_software': 0
    })

    print(f"[{datetime.now().isoformat()}] Training rows: {train_df.shape[0]}")

    clf = None
    embedder = None
    if train_df.shape[0] >= 50:
        try:
            from sentence_transformers import SentenceTransformer
            from sklearn.linear_model import LogisticRegression

            MODEL = "all-MiniLM-L6-v2"
            print(f"[{datetime.now().isoformat()}] Loading embedder model: {MODEL}")
            embedder = SentenceTransformer(MODEL)
            texts = train_df['text'].astype(str).tolist()
            X = embedder.encode(texts, show_progress_bar=True, batch_size=64)
            clf = LogisticRegression(max_iter=1000, n_jobs=-1)
            y = train_df['label'].values
            print(f"[{datetime.now().isoformat()}] Training classifier...")
            clf.fit(X, y)
            joblib.dump(clf, "fast_job_classifier_lr.joblib")
            print(f"[{datetime.now().isoformat()}] Saved classifier fast_job_classifier_lr.joblib")
        except Exception as e:
            print(f"[{datetime.now().isoformat()}] WARNING: training skipped due to error: {e}")

    # Inference or fallback to heuristics
    if clf is not None and embedder is not None:
        print(f"[{datetime.now().isoformat()}] Running inference with trained classifier...")
        full_texts = df['text'].astype(str).tolist()
        full_emb = embedder.encode(full_texts, show_progress_bar=True, batch_size=64)
        probs = clf.predict_proba(full_emb)[:, 1]
        df['prob_software'] = probs
        df['predicted'] = pd.Series((probs >= 0.5).astype(int)).map({1: 'software', 0: 'non_software'})
    else:
        print(f"[{datetime.now().isoformat()}] Classifier not available; falling back to heuristic labels")
        df['predicted'] = df['weak_label'].map(lambda x: 'non_software' if str(x).startswith('non_') else ('software' if str(x).startswith('software') else 'unknown'))
        df['prob_software'] = df['soft_like_prob']

    # Post-process overrides
    escaped_pr = [re.escape(p) for p in priority_keep_phrases if p and isinstance(p, str)]
    if escaped_pr:
        priority_pattern = r'(?:' + r'|'.join(escaped_pr) + r')'
        mask_title = df['title'].astype(str).str.contains(priority_pattern, case=False, regex=True, na=False)
        mask_text  = df['text'].astype(str).str.contains(priority_pattern, case=False, regex=True, na=False)
        mask_priority = mask_title | mask_text
        df.loc[mask_priority, 'predicted'] = 'non_software'
        df.loc[mask_priority, 'prob_software'] = 0.0

    escaped_civ = [re.escape(p) for p in civil_interior_exclude_kw if p and isinstance(p, str)]
    if escaped_civ:
        civ_pattern = r'(?:' + r'|'.join(escaped_civ) + r')'
        mask_civ_title = df['title'].astype(str).str.contains(civ_pattern, case=False, regex=True, na=False)
        mask_civ_text  = df['text'].astype(str).str.contains(civ_pattern, case=False, regex=True, na=False)
        mask_civ = mask_civ_title | mask_civ_text
        df.loc[mask_civ, 'predicted'] = 'software'
        df.loc[mask_civ, 'prob_software'] = 1.0

    # Final kept selection
    SOFT_THRESH = 0.5
    kept = df[df['prob_software'] < SOFT_THRESH].copy()

    # Try to read original column ordering if possible
    try:
        orig_cols = pd.read_excel(in_path).columns.tolist()
    except Exception:
        orig_cols = df.columns.tolist()

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')

    # Determine output filtered path
    if out_path is None:
        out_filtered = Path(f"/data/filtered_non_software_{timestamp}.xlsx")
    else:
        out_filtered = Path(out_path)

    # Ensure parent of out_filtered exists if possible
    try:
        if out_filtered.parent != Path('.') and not out_filtered.parent.exists():
            out_filtered.parent.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        print(f"[{datetime.now().isoformat()}] WARNING: could not create output dir {out_filtered.parent}: {e}")

    # Determine audit file location:
    # Priority: --audit-dir (if provided and creatable) -> out_filtered.parent (if exists) -> cwd
    audit_file = None
    if audit_dir:
        try:
            ad = Path(audit_dir)
            if not ad.exists():
                ad.mkdir(parents=True, exist_ok=True)
            audit_file = ad / f"all_with_preds_fast_{timestamp}.xlsx"
        except Exception as e:
            print(f"[{datetime.now().isoformat()}] WARNING: cannot use --audit-dir {audit_dir}: {e}")
            audit_file = None

    if audit_file is None:
        if out_filtered.parent.exists():
            audit_file = out_filtered.parent / f"all_with_preds_fast_{timestamp}.xlsx"
        else:
            try:
                # try /data if it exists and is writable
                p = Path("/data")
                if p.exists() and p.is_dir() and os_access_writable(p):
                    audit_file = p / f"all_with_preds_fast_{timestamp}.xlsx"
                else:
                    raise Exception("'/data' not suitable")
            except Exception:
                # final fallback to current working directory
                audit_file = Path.cwd() / f"all_with_preds_fast_{timestamp}.xlsx"

    print(f"[{datetime.now().isoformat()}] Saving filtered (kept) file to: {out_filtered}")
    try:
        kept.loc[:, [c for c in orig_cols if c in kept.columns]].to_excel(out_filtered, index=False)
    except Exception as e:
        print(f"[{datetime.now().isoformat()}] ERROR: failed to save filtered output to {out_filtered}: {e}")
        raise

    print(f"[{datetime.now().isoformat()}] Saving audit file to: {audit_file}")
    try:
        df.to_excel(audit_file, index=False)
    except Exception as e:
        print(f"[{datetime.now().isoformat()}] ERROR: failed to save audit file to {audit_file}: {e}")
        raise

    print(f"[{datetime.now().isoformat()}] Done. Kept {kept.shape[0]} rows out of {df.shape[0]}")
    return out_filtered, audit_file

# small helper used above to test /data writability without importing os at top-level in many places
def os_access_writable(p: Path):
    try:
        test = p / f".writetest_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        with open(test, "w") as fh:
            fh.write("x")
        test.unlink()
        return True
    except Exception:
        return False

# ----------------------------
# CLI glue
# ----------------------------
def parse_args():
    p = argparse.ArgumentParser(description="Preprocess job excel: weak-label + (optional) classifier -> filtered_non_software output")
    p.add_argument("--input", "-i", help="Input Excel file (xlsx). If omitted, script will look for newest .xlsx in /data", default="")
    p.add_argument("--output", "-o", help="Output filtered Excel path. Default: /data/filtered_non_software_<ts>.xlsx", default="")
    p.add_argument("--audit-dir", help="Optional directory to place audit file (all_with_preds_fast_<ts>.xlsx). If omitted, script uses --output dir or current dir.", default="")
    return p.parse_args()

def detect_newest_in_dir(d: Path):
    files = sorted(d.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    return files[0] if files else None

def main():
    args = parse_args()
    in_path = Path(args.input) if args.input else detect_newest_in_dir(Path("/data"))  # will be None if /data missing or empty
    if in_path is None or not in_path.exists():
        print("ERROR: No input Excel file found. Provide --input or place a .xlsx into /data", file=sys.stderr)
        sys.exit(2)

    out_path = Path(args.output) if args.output else None
    audit_dir = Path(args.audit_dir) if args.audit_dir else None

    try:
        out_file, audit_file = run_preprocess(in_path, out_path, audit_dir)
    except Exception as e:
        print(f"FATAL: preprocessing failed: {e}", file=sys.stderr)
        sys.exit(3)

    print(f"SUCCESS: produced {out_file} and {audit_file}")
    sys.exit(0)

if __name__ == "__main__":
    main()
