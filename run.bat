@echo off
REM Double-click this file to start the production dashboard.
REM It opens http://localhost:8501 in your browser. Close this window to stop the app.
cd /d "%~dp0"
title Production Dashboard
".venv\Scripts\streamlit.exe" run app.py --browser.gatherUsageStats false
pause
