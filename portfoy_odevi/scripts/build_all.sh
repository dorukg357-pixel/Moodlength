#!/bin/bash
# Rebuilds the workbook, the deck and the PDF after a price update. Usage: scripts/build_all.sh
set -e
cd "$(dirname "$0")/.."; T=$(mktemp -d)
python3 scripts/excel_build.py
soffice --headless --calc --convert-to xlsx --outdir "$T" Portfolio_Term_Paper.xlsx >/dev/null 2>&1
python3 scripts/add_cached_values.py Portfolio_Term_Paper.xlsx "$T/Portfolio_Term_Paper.xlsx"
python3 scripts/beta_png.py
python3 scripts/pies_png.py
python3 scripts/more_charts_png.py
[ -f scripts/deck.js ] && python3 scripts/deck_data.py && node scripts/deck.js && soffice --headless --convert-to pdf Portfolio_Term_Paper.pptx >/dev/null 2>&1
python3 scripts/speech_pdf.py
echo done
