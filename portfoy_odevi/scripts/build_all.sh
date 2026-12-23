#!/bin/bash
# Rebuilds the workbook, the chart images and the slides (Term_Paper_Slides.pptx). Usage: scripts/build_all.sh
set -e
cd "$(dirname "$0")/.."; T=$(mktemp -d)
python3 scripts/excel_build.py
soffice --headless --calc --convert-to xlsx --outdir "$T" Portfolio_Term_Paper.xlsx >/dev/null 2>&1
python3 scripts/add_cached_values.py Portfolio_Term_Paper.xlsx "$T/Portfolio_Term_Paper.xlsx"
python3 scripts/beta_png.py
python3 scripts/pies_png.py
python3 scripts/more_charts_png.py
python3 scripts/new_deck.py
echo done
