@echo off
rem T-SAFE Lite main screen (app.py, port 8501).
rem Python: .venv-repair, then .venv, then python installed on this PC.
cd /d "%~dp0"
set "PY=%~dp0.venv-repair\Scripts\python.exe"
if not exist "%PY%" set "PY=%~dp0.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" -m streamlit run "%~dp0app.py"
if errorlevel 1 pause
