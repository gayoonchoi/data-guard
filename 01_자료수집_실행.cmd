@echo off
chcp 65001 >nul
cd /d "%~dp0"
python "ChatGPT_보완후_자료수집.py"
echo.
echo Finished. Check the output folder before sharing files.
pause
