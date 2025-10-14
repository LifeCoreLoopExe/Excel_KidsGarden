@echo off
cd /d "%~dp0"

python scripts\convert_xls_to_xlsx.py

echo Done - converted files in output folder
pause