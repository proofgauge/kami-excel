#!/usr/bin/env bash
# macOS: double-click (after `chmod +x kami-gui.command` once) or run in Terminal. Creates .venv on first run.
cd "$(dirname "$0")"
if [ ! -x .venv/bin/python ]; then
  python3 -m venv .venv && .venv/bin/python -m pip install -q --upgrade pip && .venv/bin/python -m pip install -q .
fi
exec .venv/bin/python -m kami_excel gui
