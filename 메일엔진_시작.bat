@echo off
chcp 65001 > nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
echo Maildesk 엔진을 시작합니다. 클래식 Outlook이 켜져 있어야 합니다.
echo 이 창을 닫으면 자동 처리가 멈춥니다. (최소화해 두세요)
python maildesk\engine\engine.py
pause
