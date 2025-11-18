@echo off
echo ============================================================
echo HTML 이메일 템플릿 생성
echo ============================================================
echo.

venv\Scripts\python.exe email_templates.py

echo.
echo 생성 완료!
echo preview_success_email.html과 preview_incomplete_email.html을 브라우저로 여세요.
echo.
pause
