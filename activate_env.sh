#!/usr/bin/env bash

PROJECT_DIR="/srv/gyan-pipeline"
VENV_PATH="$PROJECT_DIR/gni_env"

echo "Activating virtual environment..."

if [ ! -d "$VENV_PATH" ]; then
  echo "ERROR: Virtual environment not found at $VENV_PATH"
  exit 1
fi

source "$VENV_PATH/bin/activate"

echo "Environment activated."
echo "Python path: $(which python)"
