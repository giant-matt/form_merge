@echo off
chcp 65001 > nul
echo ============================================================
echo 📧 이메일 템플릿 자동 생성
echo ============================================================
echo.
echo 취합 Excel에서 접수 완료/서류 미비 명단을 읽어서
echo 각 학생별 HTML 이메일 템플릿을 자동으로 생성합니다.
echo.
echo ============================================================
echo.

venv\Scripts\python.exe generate_email_list.py

echo.
echo ============================================================
echo ✅ 완료!
echo ============================================================
echo.
echo 브라우저로 자동 열기 중...
echo.

REM 브라우저로 자동 열기
start email_summary.html

timeout /t 2 /nobreak > nul

pause
