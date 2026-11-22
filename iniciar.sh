#!/usr/bin/env bash
cd "$(dirname "$0")"
python3 -m pip install --quiet -r requirements.txt
python3 scripts/actualizar.py && (open index.html 2>/dev/null || xdg-open index.html)
python3 scripts/actualizar.py --auto
