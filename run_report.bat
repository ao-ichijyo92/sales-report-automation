@echo off
rem ASCII only. Drag and drop a sales CSV onto this file, or edit the path below.
cd /d "%~dp0"
if "%~1"=="" (
  python sales_report.py sample_sales.csv
) else (
  python sales_report.py "%~1"
)
pause
