@echo off
setlocal EnableExtensions
cd /d "%~dp0"

where git >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Git is not installed or not on PATH.
  exit /b 1
)
if not exist ".git" (
  echo [ERROR] This folder is not a Git repository. Run from your existing data-guard-agent folder.
  exit /b 1
)

git remote get-url origin
if errorlevel 1 (
  echo [ERROR] GitHub origin is missing. Verify the repository URL before upload.
  exit /b 1
)

echo.
echo [INFO] Stage README, ignore rules, Python source and gitkeep only.
git add -- README.md .gitignore
git add -- "*.py"
git add -- "*.gitkeep"
if errorlevel 1 (
  echo [ERROR] Staging failed.
  exit /b 1
)

echo.
echo ========== STAGED FILES ==========
git -c core.quotepath=false diff --cached --name-status
echo ==================================
echo.
echo IMPORTANT: Check ALL staged files and Python source for company data,
echo local paths, account details, API keys, secrets and customer rule content.
echo .gitignore does not remove previously tracked files.
echo.
set /p CONFIRM=Type UPLOAD only after reviewing the staged file list: 
if /I not "%CONFIRM%"=="UPLOAD" (
  echo [CANCELLED] No commit or push performed.
  exit /b 1
)

git diff --cached --check
if errorlevel 1 (
  echo [ERROR] Git diff checks failed. No commit performed.
  exit /b 1
)

git commit -m "docs: document DataGuard Agent five-step PoC"
if errorlevel 1 (
  echo [ERROR] No commit created. Check git status.
  exit /b 1
)

git push -u origin main
if errorlevel 1 (
  echo [ERROR] Push failed. Check origin and remote changes; do not force push.
  exit /b 1
)
echo [SUCCESS] Push finished.
endlocal
