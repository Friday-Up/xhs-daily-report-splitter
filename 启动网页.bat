@echo off
chcp 65001 >nul
cd /d "%~dp0"
set STREAMLIT_TELEMETRY_EMAIL=
set STREAMLIT_BROWSER_GATHER_USAGE_STATS=false
streamlit run app.py
pause
