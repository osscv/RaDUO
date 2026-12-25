@echo off
rem Double-click to start RaDUO. The first start installs two small packages.
cd /d "%~dp0"
set "PY="
py -3 -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>nul && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>nul && set "PY=python"
if not defined PY (
    echo RaDUO needs Python 3.10 or newer: https://www.python.org/downloads/
    echo Tick "Add python.exe to PATH" while installing, then start this file again.
    pause
    exit /b 1
)
if not exist ".venv\Scripts\python.exe" (
    echo First start: setting up...
    %PY% -m venv .venv || goto failed
)
if not exist ".venv\raduo-ready" (
    ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt || goto failed
    echo ok> ".venv\raduo-ready"
)
".venv\Scripts\python.exe" radio_dataset.py %*
if errorlevel 1 goto failed
exit /b 0

:failed
echo.
echo RaDUO could not start. The message above says why.
pause
exit /b 1
