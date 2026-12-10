@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
python common_login.py --set-login
echo.
python common_login.py --show
pause
