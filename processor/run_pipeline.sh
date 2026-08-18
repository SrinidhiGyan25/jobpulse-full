#!/usr/bin/env bash
# /srv/gyan-pipeline/run_pipeline.sh
# Orchestrator: Excel -> DB ingest -> enrich URLs -> scrape emails
# Stops on first failure. Logs to /var/log/gyan-pipeline/

set -euo pipefail

LOCKFILE="/var/lock/gyan-pipeline.lock"
PIPELINE_DIR="/srv/gyan-pipeline"
VENV_DIR="${PIPELINE_DIR}/venv"
LOG_DIR="/var/log/gyan-pipeline"
mkdir -p "${LOG_DIR}"
LOGFILE="${LOG_DIR}/pipeline-$(date +%F).log"

# --- Edit these to match your environment/files (kept sensible defaults) ---
DB_URL="postgresql+psycopg2://gyannidhi:GyanNidhi2025@localhost:5432/gyanjobs"
EXCEL_FILE="${PIPELINE_DIR}/job-pulse-keerthi/outputs/jobpulse_all_jobs.xlsx"

# Script filenames (must exist under PIPELINE_DIR)
STEP1_SCRIPT="${PIPELINE_DIR}/excel_to_db.py"
STEP2_SCRIPT="${PIPELINE_DIR}/enrich_company_urls.py"
STEP3_SCRIPT="${PIPELINE_DIR}/fixed_scraper.py"

# Script args as arrays (safe quoting)
STEP1_ARGS=(--excel "${EXCEL_FILE}" --db "${DB_URL}")
STEP2_ARGS=(--db "${DB_URL}" )
STEP3_ARGS=(--db "${DB_URL}" --workers "3")
# -------------------------------------------------------------------------

SLEEP_BETWEEN=4

# non-blocking flock to avoid overlapping runs
exec 9>"${LOCKFILE}"
if ! flock -n 9 ; then
  echo "[$(date +'%F %T')] Pipeline already running; exiting." | tee -a "${LOGFILE}"
  exit 0
fi

# small helper to safely join and shell-quote args
join_args() {
  local _out=""
  for a in "$@"; do
    _out="${_out} $(printf '%q' "$a")"
  done
  # trim leading space
  printf '%s' "${_out# }"
}

# check required files exist (fail fast)
if [[ ! -f "${STEP1_SCRIPT}" ]]; then
  echo "[$(date +'%F %T')] ERROR: missing script: ${STEP1_SCRIPT}" | tee -a "${LOGFILE}"
  exit 1
fi
if [[ ! -f "${STEP2_SCRIPT}" ]]; then
  echo "[$(date +'%F %T')] ERROR: missing script: ${STEP2_SCRIPT}" | tee -a "${LOGFILE}"
  exit 1
fi
if [[ ! -f "${STEP3_SCRIPT}" ]]; then
  echo "[$(date +'%F %T')] ERROR: missing script: ${STEP3_SCRIPT}" | tee -a "${LOGFILE}"
  exit 1
fi
if [[ ! -f "${EXCEL_FILE}" ]]; then
  echo "[$(date +'%F %T')] ERROR: missing excel file: ${EXCEL_FILE}" | tee -a "${LOGFILE}"
  exit 1
fi

echo "[$(date +'%F %T')] PIPELINE START" | tee -a "${LOGFILE}"
cd "${PIPELINE_DIR}"

run_cmd() {
  local name="$1"
  local cmd_str="$2"
  echo "[$(date +'%F %T')] START: ${name}" | tee -a "${LOGFILE}"
  echo "cmd: ${cmd_str}" >> "${LOGFILE}"
  if [[ -d "${VENV_DIR}" && -f "${VENV_DIR}/bin/activate" ]]; then
    /bin/bash -lc "source '${VENV_DIR}/bin/activate' && ${cmd_str}" 2>&1 | tee -a "${LOGFILE}"
  else
    /bin/bash -lc "${cmd_str}" 2>&1 | tee -a "${LOGFILE}"
  fi
  local rc=${PIPESTATUS[0]:-0}
  if [[ ${rc} -ne 0 ]]; then
    echo "[$(date +'%F %T')] ERROR: ${name} failed (exit ${rc})" | tee -a "${LOGFILE}"
    return ${rc}
  fi
  echo "[$(date +'%F %T')] DONE: ${name}" | tee -a "${LOGFILE}"
  sleep ${SLEEP_BETWEEN}
  return 0
}

# Build safely quoted command strings (order: Excel -> enrich -> scraper)
CMD1="python $(join_args "${STEP1_SCRIPT}" "${STEP1_ARGS[@]}")"
CMD2="python $(join_args "${STEP2_SCRIPT}" "${STEP2_ARGS[@]}")"
CMD3="python $(join_args "${STEP3_SCRIPT}" "${STEP3_ARGS[@]}")"

# Run steps (stop on first failure)
run_cmd "Excel -> DB ingest (step1)"         "${CMD1}"
run_cmd "Enrich Company URLs (step2)"        "${CMD2}"
run_cmd "Email scraping (step3)"             "${CMD3}"

echo "[$(date +'%F %T')] PIPELINE FINISHED SUCCESSFULLY" | tee -a "${LOGFILE}"

# release flock by exiting (fd 9 closed)
exit 0
