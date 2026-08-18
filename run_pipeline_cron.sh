#!/usr/bin/env bash
set -euo pipefail
cd /srv/gyan-pipeline || exit 1

# Save environment for debugging (one-time)
env > /srv/gyan-pipeline/cron_env.txt

# Activate venv if needed (uncomment and edit)
# source /srv/gyan-pipeline/venv/bin/activate

# All stdout/stderr to a log
exec >> /srv/gyan-pipeline/pipeline.log 2>&1

date +"[START] %F %T"
# run the real script
/srv/gyan-pipeline/run_pipeline.sh
date +"[END] %F %T"
