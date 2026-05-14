@echo off
chcp 65001 > nul
echo 서버를 시작합니다...
echo 서버를 종료하려면 이 창을 닫거나 Ctrl+C 를 누르세요.
echo.
start "" python app.py
timeout /t 2 /nobreak > nul
start "" http://localhost:5000

