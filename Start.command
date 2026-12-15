#!/bin/bash
set -e
cd "$(dirname "$0")"
if [ ! -x .venv/bin/python ]; then python3 -m venv .venv; fi
if [ ! -f .venv/ready50 ]; then
  .venv/bin/python -m pip install -r knowledge.txt
  touch .venv/ready50
fi
exec .venv/bin/python knowledge.py
