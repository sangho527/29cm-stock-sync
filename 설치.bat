@echo off
chcp 65001 > nul
cd /d "%~dp0"
python -m pip install --upgrade playwright xlwings
echo.
echo 설치 완료. 아무 키나 누르세요.
pause > nul
