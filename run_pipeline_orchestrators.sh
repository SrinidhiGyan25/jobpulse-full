#!/usr/bin/env bash
set -euo pipefail

export PATH=/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin

PROJECT_DIR="/srv/gyan-pipeline"
DATA_DIR="$PROJECT_DIR/data"
LOG_DIR="$PROJECT_DIR/logs"
LOCKFILE="$PROJECT_DIR/.pipeline.lock"
STAMP="$(date +%F_%H%M%S)"
PIPELINE_LOG="$LOG_DIR/pipeline-orch-$STAMP.log"
VENV_PY="$PROJECT_DIR/gni_env/bin/python"
MASTER_RUNNER="$PROJECT_DIR/orchestrators/master_runner.py"

mkdir -p "$LOG_DIR" "$DATA_DIR"
cd "$PROJECT_DIR"

if command -v docker >/dev/null 2>&1 && docker compose version >/dev/null 2>&1; then
  DCMD="docker compose"
elif command -v docker-compose >/dev/null 2>&1; then
  DCMD="docker-compose"
else
  echo "[ERROR] docker compose not found" | tee -a "$PIPELINE_LOG"
  exit 99
fi

exec 9>"$LOCKFILE"
if ! flock -n 9; then
  echo "Another pipeline run is in progress; exiting." | tee -a "$PIPELINE_LOG"
  exit 0
fi

{
  echo "==== RUN ORCHESTRATOR PIPELINE START: $(date '+%Y-%m-%d %H:%M:%S') ===="

  echo "-> Running master orchestrator..."
  if xvfb-run -a "$VENV_PY" "$MASTER_RUNNER"; then
    echo "Master runner finished at $(date '+%Y-%m-%d %H:%M:%S')"
  else
    echo "Master runner FAILED; aborting."
    exit 1
  fi

  newest="$(ls -t ${DATA_DIR}/*.xlsx 2>/dev/null | head -n1 || true)"
  if [[ -z "$newest" ]]; then
    echo "ERROR: No Excel files found in $DATA_DIR after master runner. Aborting."
    exit 2
  else
    echo "Newest Excel for processor: $newest"
  fi

  echo "-> Running processor container..."
  $DCMD build processor >/dev/null 2>&1 || true
  if $DCMD -f docker-compose.yml run --rm processor; then
    echo "Processor finished at $(date '+%Y-%m-%d %H:%M:%S')"
  else
    echo "Processor FAILED; aborting."
    exit 3
  fi

  echo "==== RUN ORCHESTRATOR PIPELINE END: $(date '+%Y-%m-%d %H:%M:%S') ===="
} | tee -a "$PIPELINE_LOG"

