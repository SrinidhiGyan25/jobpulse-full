#!/bin/bash
set -e
cd /srv/gyan-pipeline

docker compose up --build --remove-orphans jobpulse_scraper
docker compose up --build --remove-orphans processor
