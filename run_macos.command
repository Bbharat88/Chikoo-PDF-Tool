#!/bin/bash
# Run Chikoo PDF Tool from source on a Mac without building (double-click this file).
cd "$(dirname "$0")"
[ -d .venv ] || python3 -m venv .venv
source .venv/bin/activate
python -m pip install -q -r requirements.txt
python chikoo_pdf_tool.py "$@"
