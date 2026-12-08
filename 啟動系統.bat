@echo off
cd /d "%~dp0"
python -m streamlit run app.py --server.headless false --browser.gatherUsageStats false
pause