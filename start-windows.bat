@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -3 -c "import sys; sys.exit(sys.version_info < (3,9))" >nul 2>&1
if not errorlevel 1 (
  py -3 grader.py %*
  if errorlevel 1 pause
  exit /b
)
python -c "import sys; sys.exit(sys.version_info < (3,9))" >nul 2>&1
if not errorlevel 1 (
  python grader.py %*
  if errorlevel 1 pause
  exit /b
)
echo Python 3.9以上が必要です。https://www.python.org/downloads/ からインストールしてください。
pause
