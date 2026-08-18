#!/usr/bin/env bash
set -euo pipefail

# ----- cron-safe PATH -----
export PATH=/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin

PROJECT_DIR="/srv/gyan-pipeline"
DATA_DIR="$PROJECT_DIR/data"
LOG_DIR="$PROJECT_DIR/logs"
LOCKFILE="$PROJECT_DIR/.pipeline.lock"
STAMP="$(date +%F_%H%M%S)"
PIPELINE_LOG="$LOG_DIR/pipeline-$STAMP.log"

mkdir -p "$LOG_DIR" "$DATA_DIR"
cd "$PROJECT_DIR"

# detect docker compose command (plugin vs legacy)
if command -v docker >/dev/null 2>&1 && docker compose version >/dev/null 2>&1; then
  DCMD="docker compose"
elif command -v docker-compose >/dev/null 2>&1; then
  DCMD="docker-compose"
else
  echo "[ERROR] docker compose not found" | tee -a "$PIPELINE_LOG"
  exit 99
fi

# prevent overlapping runs
exec 9>"$LOCKFILE"
if ! flock -n 9; then
  echo "Another pipeline run is in progress; exiting." | tee -a "$PIPELINE_LOG"
  exit 0
fi

{
  echo "==== RUN PIPELINE START: $(date '+%Y-%m-%d %H:%M:%S') ===="

  # 1) Fetch (host venv script with patched jobspy)
  echo "-> Running Jobspy fetcher script..."
  if ./jobspy-fetcher/run_jobspy.sh; then
    echo "Jobspy fetcher finished at $(date '+%Y-%m-%d %H:%M:%S')"
  else
    echo "Jobspy fetcher FAILED; aborting."
    exit 1
  fi

  # sanity check: did we get at least one Excel?
  newest="$(ls -t ${DATA_DIR}/*.xlsx 2>/dev/null | head -n1 || true)"
  if [[ -z "$newest" ]]; then
    echo "ERROR: No Excel files found in $DATA_DIR after fetcher. Aborting."
    exit 2
  else
    echo "Newest Excel: $newest"
  fi

  # 2) Process (container, reads from /data, writes logs inside /data)
  echo "-> Running processor container..."
  # optional: build image if Dockerfile changed
  $DCMD build processor >/dev/null 2>&1 || true
  if $DCMD -f docker-compose.yml run --rm processor; then
    echo "Processor finished at $(date '+%Y-%m-%d %H:%M:%S')"
  else
    echo "Processor FAILED; aborting."
    exit 3
  fi

  echo "==== RUN PIPELINE END: $(date '+%Y-%m-%d %H:%M:%S') ===="
} | tee -a "$PIPELINE_LOG"
