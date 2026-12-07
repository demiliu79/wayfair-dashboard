@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==============================================
echo   Wayfair Dashboard - automatic update
echo ==============================================
py -3.12 update_dashboard.py
if errorlevel 1 echo Update check did not complete; starting the local version.
py -3.12 -m pip install --disable-pip-version-check -r requirements.txt
if errorlevel 1 (
  echo Dependency installation failed. Check Python 3.12 and your network.
  pause
  exit /b 1
)
echo.
echo Opening dashboard at http://127.0.0.1:8766/
py -3.12 dashboard_server.py
if errorlevel 1 pause
