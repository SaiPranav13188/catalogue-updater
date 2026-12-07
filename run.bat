@echo off
REM One-click run (Windows): creates the environment on first use, then updates the catalogue.
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  python -m venv .venv
  .venv\Scripts\pip install -q -r requirements.txt
)
.venv\Scripts\python -m catalog_updater %*
