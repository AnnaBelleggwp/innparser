#!/usr/bin/env bash
set -euo pipefail

# Go to repo root
cd "$(dirname "$0")/.."

# Create venv
if [ ! -d .venv ]; then
  python3 -m venv .venv
fi
source .venv/bin/activate

# Install deps
pip install -r scripts/requirements.txt

# Install browser
python -m playwright install chromium

# Ensure inns.txt exists
if [ ! -f scripts/inns.txt ]; then
  echo "7700000000" > scripts/inns.txt
fi

# Run
python scripts/rusprofile_scraper.py --inn-file scripts/inns.txt --output rusprofile.xlsx

echo "Готово. Файл: $(pwd)/rusprofile.xlsx"
