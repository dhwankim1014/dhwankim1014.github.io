@echo off
chcp 65001 > nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
python maildesk\pilot\pilot_report.py
echo.
echo 결과 파일: pilot_data\report.md
pause
