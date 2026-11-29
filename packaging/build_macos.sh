#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")/.."
source .venv/bin/activate

pyinstaller \
  --noconfirm \
  --windowed \
  --name "MSME Business Tracker" \
  --hidden-import openpyxl \
  --hidden-import fpdf \
  --hidden-import platformdirs \
  app/main.py

echo "Built macOS app at dist/MSME Business Tracker.app"
