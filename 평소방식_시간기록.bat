@echo off
chcp 65001 > nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
echo 평소 방식(기준 기간) 처리 시간 기록 화면을 엽니다.
python maildesk\pilot\run_today.py --baseline
pause
