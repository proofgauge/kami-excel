#!/usr/bin/env bash
# Regenerate demo/ (developer helper; needs LibreOffice + poppler for the PNG screenshots).
[ -x "$(dirname "$0")/../.venv/bin/kami" ] && PATH="$(cd "$(dirname "$0")/.." && pwd)/.venv/bin:$PATH"
command -v kami >/dev/null || { echo "kami not found: pip install -e . first" >&2; exit 1; }
set -euo pipefail
cd "$(dirname "$0")/.."
rm -rf demo && mkdir -p demo/terminal demo/screenshots
kami demo --out demo > /dev/null
kami diagnose demo/kami_demo.xlsx --max 3 > demo/terminal/diagnose.txt
kami fix demo/kami_demo.xlsx -o demo/fixed > demo/terminal/fix.txt
kami score demo/kami_demo.xlsx --after demo/fixed/kami_demo_tidy.xlsx > demo/terminal/score.txt
kami explain demo/kami_demo.xlsx > demo/terminal/explain.txt
if command -v soffice >/dev/null; then
  tmp=$(mktemp -d)
  soffice --headless --convert-to pdf --outdir "$tmp" demo/kami_demo.xlsx demo/fixed/kami_demo_tidy.xlsx > /dev/null 2>&1
  pdftoppm -png -r 110 -f 1 -l 1 "$tmp/kami_demo.pdf" demo/screenshots/before
  pdftoppm -png -r 110 -f 1 -l 1 "$tmp/kami_demo_tidy.pdf" demo/screenshots/after
  python scripts/render_text_png.py demo/terminal/score.txt demo/screenshots/score.png
fi
# the same file with the proposals applied too (--variants all)
kami score demo/kami_demo.xlsx --compare --variants all > demo/terminal/score-variants-all.txt
