@echo off
chcp 65001 >nul
cd /d "%~dp0"
python install_materials_tab_v02.py
if errorlevel 1 (
  echo.
  echo [ERROR] Installation stopped. Check the message above.
  pause
  exit /b 1
)
echo.
echo [OK] Restart your DataGuard Gradio app to see the new button.
pause
