@echo off
chcp 65001 >nul
cd /d "%~dp0"
python install_materials_v04.py
if errorlevel 1 (
  echo.
  echo Installation failed. Review the error above.
)
echo.
pause
