import subprocess
import time
import os
import sys
import shutil
from datetime import datetime

BASE_DIR = "/srv/gyan-pipeline/scrapers"
LOG_DIR = "/srv/gyan-pipeline/logs/orch1"
FINAL_DIR = "/srv/gyan-pipeline/data/orch1/final"
PYTHON_BIN = sys.executable

os.makedirs(LOG_DIR, exist_ok=True)
os.makedirs(FINAL_DIR, exist_ok=True)


def run_script(script_name):
    log_file_path = os.path.join(LOG_DIR, f"{script_name}.log")
    log_file = open(log_file_path, "w")
    process = subprocess.Popen(
        [PYTHON_BIN, script_name],
        cwd=BASE_DIR,
        stdout=log_file,
        stderr=log_file
    )
    return process, script_name, log_file


def run_script_blocking(script_name):
    print(f"Running {script_name}...")
    result = subprocess.run(
        [PYTHON_BIN, script_name],
        cwd=BASE_DIR
    )
    if result.returncode != 0:
        raise Exception(f"{script_name} failed")
    print(f"{script_name} completed")


# ================================
# ORCH1 START
# ================================

print("🚀 ORCH1 STARTED")

# -------------------------------
# PHASE 1: CORE
# -------------------------------
run_script_blocking("jobs.py")

# -------------------------------
# PHASE 2: PARALLEL
# -------------------------------
parallel_scripts = [
    "prior0.py",
    "prior0_gov_jobs.py",
    "scrape_batchA_top2job.py",
    "scrape_batchB_top2jobs.py",
    "scrape_batchC_top2jobs.py",
    "scrape_prior1.py",
    "cutshort_scraper.py"
]

processes = []
for script in parallel_scripts:
    processes.append(run_script(script))

# wait for all and check failures
for p, script_name, log_file in processes:
    rc = p.wait()
    log_file.close()
    if rc != 0:
        raise Exception(f"{script_name} failed")

print("✅ Phase 2 completed")

# -------------------------------
# PHASE 3: HEAVY PLAYWRIGHT
# -------------------------------
run_script_blocking("prior5_scraper.py")

# -------------------------------
# PHASE 4: MERGE
# -------------------------------
run_script_blocking("excelmerge1.py")

# -------------------------------
# PHASE 5: SAVE DATED + LATEST
# -------------------------------
today = datetime.now().strftime("%Y-%m-%d")

source_file = os.path.join(FINAL_DIR, "final_jobs.xlsx")
dated_file = os.path.join(FINAL_DIR, f"orch1_{today}.xlsx")
latest_file = os.path.join(FINAL_DIR, "latest.xlsx")

if not os.path.exists(source_file):
    raise Exception(f"Merged output not found: {source_file}")

shutil.copy2(source_file, dated_file)
shutil.copy2(source_file, latest_file)

print(f"Saved dated output: {dated_file}")
print(f"Updated latest output: {latest_file}")

print("🎯 ORCH1 COMPLETED SUCCESSFULLY")

import pandas as pd
BASE_DIR = "/srv/gyan-pipeline/scrapers"
OUTPUT_DIR = "/srv/gyan-pipeline/data/orch1/final"

os.makedirs(OUTPUT_DIR, exist_ok=True)

files = [
   "prior0jobs.xlsx",
   "prior0_gov_jobs.xlsx",
   "top2jobs_batchA.xlsx",
   "top2jobs_batchB.xlsx",
   "top2jobs_batchC.xlsx",
   "prior1jobs.xlsx",
   "cutshortjobs.xlsx",
]

dfs = []

for f in files:
   path = os.path.join(BASE_DIR, f)
   if os.path.exists(path):
       try:
           df = pd.read_excel(path)
           dfs.append(df)
           print(f"Loaded {f} -> {len(df)} rows")
       except Exception as e:
           print(f"Error reading {f}: {e}")

if not dfs:
   raise Exception("No data to merge in ORCH1")

merged = pd.concat(dfs, ignore_index=True)

final_file = os.path.join(OUTPUT_DIR, "final_jobs.xlsx")
merged.to_excel(final_file, index=False)

today = datetime.now().strftime("%Y-%m-%d")
dated_file = os.path.join(OUTPUT_DIR, f"orch1_{today}.xlsx")
latest_file = os.path.join(OUTPUT_DIR, "latest.xlsx")

merged.to_excel(dated_file, index=False)
merged.to_excel(latest_file, index=False)

print(f"ORCH1 FINAL FILE CREATED: {dated_file}")

