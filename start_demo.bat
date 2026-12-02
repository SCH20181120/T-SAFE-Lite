@echo off
rem T-SAFE demo screen for the presentation video (demo\app_demo.py, port 8502).
rem The main screen is unchanged: use start.bat (app.py, port 8501).
cd /d "%~dp0demo"
set "PY=%~dp0.venv-repair\Scripts\python.exe"
if not exist "%PY%" set "PY=%~dp0.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
start "" powershell -NoProfile -WindowStyle Hidden -Command "Start-Sleep -Seconds 5; Start-Process 'http://127.0.0.1:8502'"
"%PY%" -m streamlit run "%~dp0demo\app_demo.py"
if errorlevel 1 pause
