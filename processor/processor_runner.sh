#!/usr/bin/env bash
set -euo pipefail

LOGDIR="${LOGDIR:-/data}"
mkdir -p "$LOGDIR"
LOG="$LOGDIR/processor-$(date +%F).log"

# Read env vars (passed by run_pipeline.sh)
DB_URL="${DB_URL:-postgresql+psycopg2://gyannidhi:GyanNidhi@localhost:5432/gyanjobs}"

# Default input dir to /srv/gyan-pipeline/data as requested
IN_DIR="${IN_DIR:-/srv/gyan-pipeline/data}"

EXCEL_FILE="${EXCEL_FILE:-}"

# If EXCEL_FILE not provided, detect newest .xlsx in IN_DIR
if [[ -z "$EXCEL_FILE" ]]; then
  newest="$(ls -t "${IN_DIR}"/*.xlsx 2>/dev/null | head -n1 || true)"
  if [[ -n "$newest" ]]; then
    EXCEL_FILE="$newest"
  else
    echo "[$(date +'%F %T')] ERROR: No Excel file found in ${IN_DIR}" | tee -a "$LOG"
    exit 2
  fi
fi

echo "[$(date +'%F %T')] Using latest Excel file: ${EXCEL_FILE}" | tee -a "$LOG"
echo "[$(date +'%F %T')] Processor start. IN_DIR=${IN_DIR}, EXCEL_FILE=${EXCEL_FILE}" | tee -a "$LOG"

EXCEL_DIR="$(dirname "$EXCEL_FILE")"
EXCEL_BASE="$(basename "$EXCEL_FILE")"
TS="$(date +%Y%m%d_%H%M%S)"

# temp file (hidden) in same dir to allow atomic replace later
TEMP_FILTER="$EXCEL_DIR/.${EXCEL_BASE}.classified.${TS}.xlsx"
BACKUP_FILE="$EXCEL_DIR/.${EXCEL_BASE}.bak.${TS}.xlsx"

# ----------------------------
# Step 0: Preparation
# ----------------------------
PREP_PY="${PREP_PY:-/app/preparation_two.py}"

if [[ -f "$PREP_PY" ]]; then
  echo "[$(date +'%F %T')] Preprocess: running preparation.py on ${EXCEL_FILE}" | tee -a "$LOG"

  # preparation.py takes inputs via env vars (EXCEL_FILE / OUTPUT_EXCEL / DB_URL)
  EXCEL_FILE="${EXCEL_FILE}" OUTPUT_EXCEL="${EXCEL_FILE}" DB_URL="${DB_URL}" \
    python3 "$PREP_PY" 2>&1 | tee -a "$LOG"

  echo "[$(date +'%F %T')] Preparation completed." | tee -a "$LOG"
else
  echo "[$(date +'%F %T')] WARNING: ${PREP_PY} not found; skipping preparation step." | tee -a "$LOG"
fi


# ----------------------------
# Step 1: Classification (ChatGPT first, fallback to HF if needed)
# ----------------------------
CLASSIFY_CHATGPT_PY="${CLASSIFY_CHATGPT_PY:-/app/classification_chatgpt_three.py}"
CLASSIFY_HF_PY="${CLASSIFY_HF_PY:-/app/classification_hf.py}"

run_classification_chatgpt() {
  local outfile="$1"
  python3 "$CLASSIFY_CHATGPT_PY" --input "${EXCEL_FILE}" --output "${outfile}" 2>&1
}

run_classification_hf() {
  local outfile="$1"
  python3 "$CLASSIFY_HF_PY" --input "${EXCEL_FILE}" --output "${outfile}" 2>&1
}

echo "[$(date +'%F %T')] Preprocess: running classification_chatgpt.py" | tee -a "$LOG"

if [[ -f "$CLASSIFY_CHATGPT_PY" ]]; then
  echo "[$(date +'%F %T')] Attempt 1: classification_chatgpt.py" | tee -a "$LOG"
  if run_classification_chatgpt "$TEMP_FILTER" | tee -a "$LOG"; then
    if [[ -s "$TEMP_FILTER" ]]; then
      echo "[$(date +'%F %T')] Classification produced temp file: $TEMP_FILTER" | tee -a "$LOG"
      # backup original
      if cp "${EXCEL_FILE}" "${BACKUP_FILE}" 2>>"$LOG"; then
        echo "[$(date +'%F %T')] Backed up original to: $BACKUP_FILE" | tee -a "$LOG"
      else
        echo "[$(date +'%F %T')] WARNING: failed to backup original ${EXCEL_FILE} -> continuing (no backup)" | tee -a "$LOG"
      fi

      # atomically replace original with classified file (same fs)
      if mv -f "${TEMP_FILTER}" "${EXCEL_FILE}" 2>>"$LOG"; then
        echo "[$(date +'%F %T')] Replaced original file with classified file: ${EXCEL_FILE}" | tee -a "$LOG"
      else
        echo "[$(date +'%F %T')] ERROR: failed to move classified file into place; restoring backup if present" | tee -a "$LOG"
        if [[ -f "${BACKUP_FILE}" ]]; then
          cp "${BACKUP_FILE}" "${EXCEL_FILE}" 2>>"$LOG" || true
        fi
      fi
    else
      echo "[$(date +'%F %T')] classification_chatgpt.py produced no rows (temp file empty or missing): $TEMP_FILTER" | tee -a "$LOG"
      [[ -f "$TEMP_FILTER" ]] && rm -f "$TEMP_FILTER"
    fi
  else
    echo "[$(date +'%F %T')] classification_chatgpt.py failed." | tee -a "$LOG"

    # Fallback to HF if available
    if [[ -f "$CLASSIFY_HF_PY" ]]; then
      echo "[$(date +'%F %T')] Falling back to classification_hf.py" | tee -a "$LOG"

      # Optional: if you want to avoid HF auth issues automatically
      if tail -n 200 "$LOG" | grep -Ei "unauthoriz|invalid credentials|401" >/dev/null 2>&1; then
        echo "[$(date +'%F %T')] Detected potential auth issue; unsetting HF env vars before HF fallback." | tee -a "$LOG"
        unset HF_TOKEN HUGGINGFACE_HUB_TOKEN HUGGING_FACE_HUB_TOKEN
      fi

      if run_classification_hf "$TEMP_FILTER" | tee -a "$LOG"; then
        if [[ -s "$TEMP_FILTER" ]]; then
          echo "[$(date +'%F %T')] HF fallback produced temp file: $TEMP_FILTER" | tee -a "$LOG"
          if cp "${EXCEL_FILE}" "${BACKUP_FILE}" 2>>"$LOG"; then
            echo "[$(date +'%F %T')] Backed up original to: $BACKUP_FILE" | tee -a "$LOG"
          fi
          if mv -f "${TEMP_FILTER}" "${EXCEL_FILE}" 2>>"$LOG"; then
            echo "[$(date +'%F %T')] Replaced original file with HF-classified file: ${EXCEL_FILE}" | tee -a "$LOG"
          else
            echo "[$(date +'%F %T')] ERROR: failed to move HF-classified file into place." | tee -a "$LOG"
          fi
        else
          echo "[$(date +'%F %T')] HF fallback succeeded but temp file missing/empty." | tee -a "$LOG"
          [[ -f "$TEMP_FILTER" ]] && rm -f "$TEMP_FILTER"
        fi
      else
        echo "[$(date +'%F %T')] HF fallback failed. Continuing with original EXCEL_FILE." | tee -a "$LOG"
      fi
    else
      echo "[$(date +'%F %T')] WARNING: ${CLASSIFY_HF_PY} not found; skipping HF fallback." | tee -a "$LOG"
    fi
  fi
else
  echo "[$(date +'%F %T')] WARNING: ${CLASSIFY_CHATGPT_PY} not found; skipping classification step." | tee -a "$LOG"
fi

echo "[$(date +'%F %T')] Using EXCEL_FILE=${EXCEL_FILE}" | tee -a "$LOG"

# ----------------------------
# Step 2: Location cleaning (unchanged)
# ----------------------------
CLEAN_PY="/app/clean_locations.py"
LOC_COL="location"

if [[ -f "$CLEAN_PY" ]]; then
  echo "[$(date +'%F %T')] Running location cleaner on ${EXCEL_FILE}" | tee -a "$LOG"
  python3 "$CLEAN_PY" --input "${EXCEL_FILE}" --loc-col "${LOC_COL}" --inplace 2>&1 | tee -a "$LOG"
  echo "[$(date +'%F %T')] Location cleaning completed." | tee -a "$LOG"
else
  echo "[$(date +'%F %T')] WARNING: ${CLEAN_PY} not found; skipping location cleaning." | tee -a "$LOG"
fi

# ----------------------------
# Step 3: Experience extraction (unchanged)
# ----------------------------
EXPERIENCE_PY="${EXPERIENCE_PY:-/app/experience_extract.py}"

if [[ -f "$EXCEL_FILE" ]]; then
  if [[ -f "$EXPERIENCE_PY" ]]; then
    echo "[$(date +'%F %T')] Running experience extraction on: ${EXCEL_FILE}" | tee -a "$LOG"
    python3 "$EXPERIENCE_PY" --file "${EXCEL_FILE}" --guess 2>&1 | tee -a "$LOG"
    echo "[$(date +'%F %T')] Experience extraction completed." | tee -a "$LOG"
  else
    echo "[$(date +'%F %T')] WARNING: ${EXPERIENCE_PY} not found; skipping experience extraction." | tee -a "$LOG"
  fi
else
  echo "[$(date +'%F %T')] WARNING: ${EXCEL_FILE} not found; skipping experience extraction." | tee -a "$LOG"
fi

# ----------------------------
# Step 4: Excel -> DB (switch to excel_to_db_two.py)
# ----------------------------
EXCEL_TO_DB_PY="${EXCEL_TO_DB_PY:-/app/excel_to_db_two.py}"
echo "[$(date +'%F %T')] Step1: excel_to_db_three.py --excel ${EXCEL_FILE} --db ${DB_URL}" | tee -a "$LOG"
python3 "$EXCEL_TO_DB_PY" --excel "${EXCEL_FILE}" --db "${DB_URL}" 2>&1 | tee -a "$LOG"

# Step 5: Enrich company URLs (unchanged)
echo "[$(date +'%F %T')] Step2: enrich_company_urls.py --db ${DB_URL}" | tee -a "$LOG"
python3 /app/enrich_company_urls.py --db "${DB_URL}" 2>&1 | tee -a "$LOG"

# Step 6: Email scraping / fixed_scraper (unchanged)
echo "[$(date +'%F %T')] Step3: fixed_scraper.py --db ${DB_URL} --workers 3" | tee -a "$LOG"
python3 /app/fixed_scraper.py --db "${DB_URL}" --workers 3 2>&1 | tee -a "$LOG"

#echo "sending mails"
#python3 /app/mailer.py --db "${DB_URL}"

echo "[$(date +'%F %T')] Processor finished successfully" | tee -a "$LOG"
exit 0
