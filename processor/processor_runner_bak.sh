#!/usr/bin/env bash
set -euo pipefail

LOGDIR="${LOGDIR:-/data}"
mkdir -p "$LOGDIR"
LOG="$LOGDIR/processor-$(date +%F).log"

# Read env vars (passed by run_pipeline.sh)
DB_URL="${DB_URL:-postgresql+psycopg2://gyannidhi:GyanNidhi@localhost:5432/gyanjobs}"
IN_DIR="${IN_DIR:-/data}"
EXCEL_FILE="${EXCEL_FILE:-}"

# If EXCEL_FILE not provided, detect newest .xlsx in IN_DIR
if [[ -z "$EXCEL_FILE" ]]; then
  newest="$(ls -t ${IN_DIR}/*.xlsx 2>/dev/null | head -n1 || true)"
  if [[ -n "$newest" ]]; then
    EXCEL_FILE="$newest"
  else
    echo "[$(date +'%F %T')] ERROR: No Excel file found in ${IN_DIR}" | tee -a "$LOG"
    exit 2
  fi
fi


# Replace EXCEL_FILE with the new filtered file
EXCEL_FILE="${IN_DIR}/merged_electronics_jobs.xlsx"

echo "[$(date +'%F %T')] Filtered file ready: ${EXCEL_FILE}" | tee -a "$LOG"

echo "[$(date +'%F %T')] Processor start. IN_DIR=${IN_DIR}, EXCEL_FILE=${EXCEL_FILE}" | tee -a "$LOG"
echo "[$(date +'%F %T')] Preprocess: running classification/filter script" | tee -a "$LOG"

CLASSIFY_PY="${CLASSIFY_PY:-/app/classification.py}"

EXCEL_DIR="$(dirname "$EXCEL_FILE")"
EXCEL_BASE="$(basename "$EXCEL_FILE")"
TS="$(date +%Y%m%d_%H%M%S)"

# temp filtered file (hidden) in same dir to allow atomic replace later
TEMP_FILTER="$EXCEL_DIR/.${EXCEL_BASE}.filtered.${TS}.xlsx"
BACKUP_FILE="$EXCEL_DIR/.${EXCEL_BASE}.bak.${TS}.xlsx"

run_classification() {
  local outfile="$1"
  # use python3 if your container uses that; adjust as needed
  python "$CLASSIFY_PY" --input "${EXCEL_FILE}" --output "${outfile}" 2>&1
}

echo "[$(date +'%F %T')] Attempt 1: running classification (normal env)" | tee -a "$LOG"
if run_classification "$TEMP_FILTER" | tee -a "$LOG"; then
  if [[ -s "$TEMP_FILTER" ]]; then
    echo "[$(date +'%F %T')] Classification produced temp filtered file: $TEMP_FILTER" | tee -a "$LOG"
    # backup original
    if cp "${EXCEL_FILE}" "${BACKUP_FILE}" 2>>"$LOG"; then
      echo "[$(date +'%F %T')] Backed up original to: $BACKUP_FILE" | tee -a "$LOG"
    else
      echo "[$(date +'%F %T')] WARNING: failed to backup original ${EXCEL_FILE} -> continuing (no backup)" | tee -a "$LOG"
    fi

    # atomically replace original with filtered file (same fs)
    if mv -f "${TEMP_FILTER}" "${EXCEL_FILE}" 2>>"$LOG"; then
      echo "[$(date +'%F %T')] Replaced original file with filtered file: ${EXCEL_FILE}" | tee -a "$LOG"
    else
      echo "[$(date +'%F %T')] ERROR: failed to move filtered file into place; restoring backup if present" | tee -a "$LOG"
      if [[ -f "${BACKUP_FILE}" ]]; then
        cp "${BACKUP_FILE}" "${EXCEL_FILE}" 2>>"$LOG" || true
      fi
    fi
  else
    echo "[$(date +'%F %T')] Classification produced no rows (temp file empty or missing): $TEMP_FILTER" | tee -a "$LOG"
    [[ -f "$TEMP_FILTER" ]] && rm -f "$TEMP_FILTER"
  fi
else
  echo "[$(date +'%F %T')] Classification attempt failed; inspecting for HF auth error..." | tee -a "$LOG"
  if tail -n 200 "$LOG" | grep -Ei "unauthoriz|invalid credentials|401" >/dev/null 2>&1; then
    echo "[$(date +'%F %T')] Detected Hugging Face auth error. Retrying classification after unsetting HF env vars." | tee -a "$LOG"
    unset HF_TOKEN HUGGINGFACE_HUB_TOKEN HUGGING_FACE_HUB_TOKEN
    if run_classification "$TEMP_FILTER" | tee -a "$LOG"; then
      if [[ -s "$TEMP_FILTER" ]]; then
        echo "[$(date +'%F %T')] Anonymous classification produced temp filtered file: $TEMP_FILTER" | tee -a "$LOG"
        if cp "${EXCEL_FILE}" "${BACKUP_FILE}" 2>>"$LOG"; then
          echo "[$(date +'%F %T')] Backed up original to: $BACKUP_FILE" | tee -a "$LOG"
        fi
        if mv -f "${TEMP_FILTER}" "${EXCEL_FILE}" 2>>"$LOG"; then
          echo "[$(date +'%F %T')] Replaced original file with filtered file: ${EXCEL_FILE}" | tee -a "$LOG"
        else
          echo "[$(date +'%F %T')] ERROR: failed to move filtered file into place after anonymous retry" | tee -a "$LOG"
        fi
      else
        echo "[$(date +'%F %T')] Anonymous classification run succeeded but temp filtered missing/empty." | tee -a "$LOG"
        [[ -f "$TEMP_FILTER" ]] && rm -f "$TEMP_FILTER"
      fi
    else
      echo "[$(date +'%F %T')] Anonymous classification retry failed. Continuing with original EXCEL_FILE." | tee -a "$LOG"
    fi
  else
    echo "[$(date +'%F %T')] Classification failed for another reason. Continuing with original EXCEL_FILE." | tee -a "$LOG"
  fi
fi

echo "[$(date +'%F %T')] Using EXCEL_FILE=${EXCEL_FILE}" | tee -a "$LOG"
CLEAN_PY="/app/clean_locations.py"
LOC_COL="location"

if [[ -f "$CLEAN_PY" ]]; then
  echo "[$(date +'%F %T')] Running location cleaner on ${EXCEL_FILE}" | tee -a "$LOG"
  python3 "$CLEAN_PY" --input "${EXCEL_FILE}" --loc-col "${LOC_COL}" --inplace 2>&1 | tee -a "$LOG"
  echo "[$(date +'%F %T')] Location cleaning completed." | tee -a "$LOG"
else
  echo "[$(date +'%F %T')] WARNING: ${CLEAN_PY} not found; skipping location cleaning." | tee -a "$LOG"
fi
EXPERIENCE_PY="${EXPERIENCE_PY:-/app/experience_extract.py}"

if [[ -f "$EXCEL_FILE" ]]; then
  if [[ -f "$EXPERIENCE_PY" ]]; then
    echo "[$(date +'%F %T')] Running experience extraction on: ${EXCEL_FILE}" | tee -a "$LOG"
    python3 /app/experience_extract.py --file "${EXCEL_FILE}" --guess 2>&1 | tee -a "$LOG"
    echo "[$(date +'%F %T')] Experience extraction completed." | tee -a "$LOG"
  else
    echo "[$(date +'%F %T')] WARNING: ${EXPERIENCE_PY} not found; skipping experience extraction." | tee -a "$LOG"
  fi
else
  echo "[$(date +'%F %T')] WARNING: ${EXCEL_FILE} not found; skipping experience extraction." | tee -a "$LOG"
fi
# Step 1: Excel -> DB
echo "[$(date +'%F %T')] Step1: excel_to_db.py --excel ${EXCEL_FILE} --db ${DB_URL}" | tee -a "$LOG"
python /app/excel_to_db.py --excel "${EXCEL_FILE}" --db "${DB_URL}" 2>&1 | tee -a "$LOG"

# Step 2: Enrich company URLs
echo "[$(date +'%F %T')] Step2: enrich_company_urls.py --db ${DB_URL}" | tee -a "$LOG"
python /app/enrich_company_urls.py --db "${DB_URL}" 2>&1 | tee -a "$LOG"

# Step 3: Email scraping / fixed_scraper
echo "[$(date +'%F %T')] Step3: fixed_scraper.py --db ${DB_URL} --workers 3" | tee -a "$LOG"
python /app/fixed_scraper.py --db "${DB_URL}" --workers 3 2>&1 | tee -a "$LOG"

#echo "sending mails"
#python /app/mailer.py --db "${DB_URL}"

echo "[$(date +'%F %T')] Processor finished successfully" | tee -a "$LOG"
exit 0

