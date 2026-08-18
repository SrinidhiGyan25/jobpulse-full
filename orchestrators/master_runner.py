import os
import sys
import glob
import shutil
import subprocess
from pathlib import Path
from datetime import datetime
import pandas as pd

# =========================================================
# CONFIG
# =========================================================

BASE_DIR = Path("/srv/gyan-pipeline")
ORCH_DIR = BASE_DIR / "orchestrators"
DATA_DIR = BASE_DIR / "data"
MASTER_DIR = DATA_DIR / "master"
MASTER_DIR.mkdir(parents=True, exist_ok=True)

PYTHON_BIN = sys.executable

# Which days each orchestrator should run
ORCH_CONFIG = {
    "orch1": {
        "runner": ORCH_DIR / "run_orch1.py",
        "schedule": "daily",
        "latest_output": DATA_DIR / "orch1" / "final" / "latest.xlsx",
        "dated_prefix": "orch1",
    },
    "orch2": {
        "runner": ORCH_DIR / "run_orch2.py",
        "schedule": ["monday", "wednesday", "friday"],
        "latest_output": DATA_DIR / "orch2" / "final" / "latest.xlsx",
        "dated_prefix": "orch2",
    },
    "orch3": {
        "runner": ORCH_DIR / "run_orch3.py",
        "schedule": ["tuesday", "saturday"],
        "latest_output": DATA_DIR / "orch3" / "final" / "latest.xlsx",
        "dated_prefix": "orch3",
    },
}

DEDUP_COLUMNS = ["job_url direct", "job_url_direct", "job_url"]


# =========================================================
# HELPERS
# =========================================================

def ts():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def today_str():
    return datetime.now().strftime("%Y-%m-%d")


def now_compact():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def weekday_name():
    return datetime.now().strftime("%A").lower()


def print_status(msg: str):
    print(f"[{ts()}] {msg}", flush=True)


def should_run_today(schedule):
    if schedule == "daily":
        return True
    if isinstance(schedule, list):
        return weekday_name() in [d.lower() for d in schedule]
    return False


def run_orchestrator(runner_path: Path, orch_name: str):
    if not runner_path.exists():
        raise FileNotFoundError(f"{orch_name} runner not found: {runner_path}")

    print_status(f"Running {orch_name} using {runner_path.name}")
    result = subprocess.run([PYTHON_BIN, str(runner_path)])

    if result.returncode != 0:
        raise RuntimeError(f"{orch_name} failed")

    print_status(f"{orch_name} completed successfully")


def get_dated_output_path(latest_output: Path, prefix: str):
    return latest_output.parent / f"{prefix}_{today_str()}.xlsx"


def save_today_copy_from_latest(latest_output: Path, prefix: str):
    if not latest_output.exists():
        raise FileNotFoundError(f"Latest output not found: {latest_output}")

    dated_output = get_dated_output_path(latest_output, prefix)
    shutil.copy2(latest_output, dated_output)
    return dated_output


def pick_output_for_today(orch_name: str, config: dict):
    runner = config["runner"]
    schedule = config["schedule"]
    latest_output = config["latest_output"]
    prefix = config["dated_prefix"]

    run_today = should_run_today(schedule)

    if run_today:
        print_status(f"{orch_name} is scheduled to run today")
        try:
            run_orchestrator(runner, orch_name)

            # After successful orchestrator run, dated output should already exist
            dated_output = get_dated_output_path(latest_output, prefix)
            if not dated_output.exists():
                raise FileNotFoundError(
                    f"Expected dated output not found after run: {dated_output}"
                )

            print_status(f"{orch_name} fresh output selected: {dated_output}")
            return dated_output, "fresh"

        except Exception as e:
            print_status(f"{orch_name} failed today: {e}")
            if latest_output.exists():
                dated_output = save_today_copy_from_latest(latest_output, prefix)
                print_status(f"{orch_name} fallback output selected: {dated_output}")
                return dated_output, "fallback_after_failure"
            raise RuntimeError(
                f"{orch_name} failed and no previous latest output exists"
            )
    else:
        print_status(f"{orch_name} is not scheduled today, using latest previous output")
        if latest_output.exists():
            dated_output = save_today_copy_from_latest(latest_output, prefix)
            print_status(f"{orch_name} carried-forward output selected: {dated_output}")
            return dated_output, "carried_forward"
        raise FileNotFoundError(
            f"{orch_name} not scheduled today and no latest output exists"
        )


def normalize_columns(df: pd.DataFrame):
    df.columns = [str(c).strip() for c in df.columns]
    return df


def deduplicate_df(df: pd.DataFrame):
    for col in DEDUP_COLUMNS:
        if col in df.columns:
            series = df[col].fillna("").astype(str).str.strip()
            non_empty_mask = series != ""
            if non_empty_mask.any():
                non_empty = df[non_empty_mask].drop_duplicates(subset=[col], keep="first")
                empty = df[~non_empty_mask]
                df = pd.concat([non_empty, empty], ignore_index=True)
    return df


def merge_master(outputs: list):
    dfs = []

    for orch_name, file_path, source_mode in outputs:
        if not file_path.exists():
            print_status(f"Skipping missing file for {orch_name}: {file_path}")
            continue

        try:
            df = pd.read_excel(file_path)
            df = normalize_columns(df)
            df["orch_name"] = orch_name
            df["orch_output_mode"] = source_mode
            df["orch_file"] = file_path.name
            dfs.append(df)
            print_status(f"Loaded {orch_name}: {file_path.name} ({len(df)} rows)")
        except Exception as e:
            print_status(f"Failed reading {file_path}: {e}")

    if not dfs:
        raise RuntimeError("No valid orchestrator outputs available for master merge")

    merged = pd.concat(dfs, ignore_index=True)
    before = len(merged)
    merged = deduplicate_df(merged)
    after = len(merged)

    dated_master = MASTER_DIR / f"master_final_{today_str()}.xlsx"
    latest_master = MASTER_DIR / "latest.xlsx"

    merged.to_excel(dated_master, index=False)
    shutil.copy2(dated_master, latest_master)

    print_status(f"Master rows before dedup: {before}")
    print_status(f"Master rows after dedup: {after}")
    print_status(f"Master output saved: {dated_master}")
    print_status(f"Master latest updated: {latest_master}")

    return dated_master, latest_master


def publish_to_processor_input(master_latest: Path):
    # Remove older orchestrator handoff files so processor picks the correct newest file
    for f in glob.glob(str(DATA_DIR / "orchestrator_master_*.xlsx")):
        try:
            os.remove(f)
        except Exception:
            pass

    target = DATA_DIR / f"orchestrator_master_{now_compact()}.xlsx"
    shutil.copy2(master_latest, target)
    print_status(f"Copied master output to processor input path: {target}")
    return target


# =========================================================
# MAIN
# =========================================================

def main():
    print_status("MASTER RUNNER STARTED")
    print_status(f"Today is {weekday_name()}")

    selected_outputs = []

    for orch_name, config in ORCH_CONFIG.items():
        try:
            out_file, mode = pick_output_for_today(orch_name, config)
            selected_outputs.append((orch_name, out_file, mode))
        except Exception as e:
            print_status(f"{orch_name} could not provide output: {e}")

    if not selected_outputs:
        raise RuntimeError("No orchestrator outputs available today")

    _, latest_master = merge_master(selected_outputs)
    publish_to_processor_input(latest_master)

    print_status("MASTER RUNNER COMPLETED SUCCESSFULLY")


if __name__ == "__main__":
    main()
