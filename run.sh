#!/usr/bin/env bash
# One-click run (macOS / Linux): creates the environment on first use, then updates the catalogue.
set -euo pipefail
cd "$(dirname "$0")"
if [ ! -x .venv/bin/python ]; then
  python3 -m venv .venv
  .venv/bin/pip install -q -r requirements.txt
fi
.venv/bin/python -m catalog_updater "$@"
