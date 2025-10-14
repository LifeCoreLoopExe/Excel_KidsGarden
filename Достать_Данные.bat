@echo off
cd /d "%~dp0"

python scripts\collect_all_days.py
python scripts\create_summary_sheet.py  
python scripts\apply_fixes.py

del "output\*.bak.*.xlsx"

echo Done - check output folder
pause