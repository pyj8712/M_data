@echo off
chcp 65001 >nul
echo 앱을 시작합니다...
python -m streamlit run "%~dp0app.py"
pause
