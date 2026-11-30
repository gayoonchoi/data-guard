@echo off
chcp 65001 >nul
cd /d "%~dp0"
python "ChatGPT_보완후_자료수집.py" --zip-only
echo.
echo ZIP was not uploaded automatically.
pause
