@echo off
chcp 65001 > nul
cd /d "%~dp0"
set "START="
set /p START=시작할 엑셀 행 번호를 입력하세요 (그냥 Enter = 2행부터): 
if "%START%"=="" set START=2
python stock_sync.py --start %START%
echo.
pause
