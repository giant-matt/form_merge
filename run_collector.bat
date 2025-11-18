@echo off
chcp 65001 > nul
echo ======================================
echo 현장실습 공모전 신청서 자동 수집 시스템
echo ======================================
echo.

cd /d "%~dp0"

echo 가상환경 활성화 중...
call venv\Scripts\activate.bat

echo.
echo 프로그램 실행 중...
echo.

venv\Scripts\python.exe main.py

echo.
echo ======================================
echo 프로그램 종료
echo ======================================
pause
