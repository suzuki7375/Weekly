#!/bin/bash
set -e
cd "$(dirname "$0")"
if [ ! -x .venv/bin/python ]; then python3 -m venv .venv; fi
if [ ! -f .venv/ready51 ]; then
  .venv/bin/python -m pip install -r knowledge.txt
  touch .venv/ready51
fi
if [ ! -f .venv/ocr51 ]; then
  .venv/bin/python -m pip install -r ocr.txt && touch .venv/ocr51 || echo "Optional OCR unavailable"
fi
exec .venv/bin/python knowledge.py
