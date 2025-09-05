@echo off
setlocal ENABLEDELAYEDEXPANSION

rem Go to repo root
cd /d %~dp0\..

rem Create venv
if not exist .venv ( python -m venv .venv )
call .venv\Scripts\activate

rem Install deps
pip install -r scripts\requirements.txt

rem Install browser
python -m playwright install chromium

rem Ensure inns.txt exists
if not exist scripts\inns.txt ( echo 7700000000> scripts\inns.txt )

rem Run
python scripts\rusprofile_scraper.py --inn-file scripts\inns.txt --output rusprofile.xlsx

echo Готово. Файл: %cd%\rusprofile.xlsx
endlocal
