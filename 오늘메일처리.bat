@echo off
chcp 65001 > nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
echo Maildesk: 오늘 메일 처리를 시작합니다. 클래식 Outlook이 켜져 있어야 합니다.
python maildesk\pilot\run_today.py --serve
pause
