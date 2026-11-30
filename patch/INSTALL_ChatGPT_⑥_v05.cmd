@echo off
chcp 65001 >nul
cd /d "%~dp0"
python "%~dp0install_chatgpt_v05.py" %*
if errorlevel 1 (
  echo.
  echo [ERROR] 설치 실패. 위 메시지를 확인해 주세요.
)
echo.
pause
