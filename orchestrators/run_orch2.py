import subprocess
import time
import os
import sys
import shutil
from datetime import datetime

BASE_DIR = "/srv/gyan-pipeline/scrapers"
LOG_DIR = "/srv/gyan-pipeline/logs/orch2"
FINAL_DIR = "/srv/gyan-pipeline/data/orch2/final"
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
# ORCH2 START
# ================================

print("🚀 ORCH2 STARTED")

# -------------------------------
# PHASE 1: HEAVY SCRIPT
# -------------------------------
run_script_blocking("naukri_jobpulse_no_token.py")

# -------------------------------
# PHASE 2: PARALLEL
# -------------------------------
parallel_scripts = [
    "top3_scrapingjobs.py",
    "scrape_prior3_jobs.py",
    "prior2_scrape.py",
    "prior4_scrape.py"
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
# PHASE 3: MERGE
# -------------------------------
run_script_blocking("excelmerge2.py")

# -------------------------------
# PHASE 4: SAVE DATED + LATEST
# -------------------------------
today = datetime.now().strftime("%Y-%m-%d")

source_file = os.path.join(FINAL_DIR, "final_jobs.xlsx")
dated_file = os.path.join(FINAL_DIR, f"orch2_{today}.xlsx")
latest_file = os.path.join(FINAL_DIR, "latest.xlsx")

if not os.path.exists(source_file):
    raise Exception(f"Merged output not found: {source_file}")

shutil.copy2(source_file, dated_file)
shutil.copy2(source_file, latest_file)

print(f"Saved dated output: {dated_file}")
print(f"Updated latest output: {latest_file}")

print("🎯 ORCH2 COMPLETED SUCCESSFULLY")