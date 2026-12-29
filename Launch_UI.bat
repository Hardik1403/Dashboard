@echo off
cd /d "%~dp0"
echo Starting Universal Excel Auto-Dashboard UI...
python -m streamlit run app.py
pause
