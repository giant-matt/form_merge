@echo off
chcp 65001 >nul
echo ======================================================================
echo 공모전 신청서 자동 수집 - 스케줄러 설정
echo ======================================================================
echo.
echo 이 스크립트는 Windows 작업 스케줄러에 20분마다 자동 실행되는 작업을 등록합니다.
echo.
pause

REM 현재 스크립트 경로
set SCRIPT_DIR=%~dp0
set BAT_FILE=%SCRIPT_DIR%메일수집_자동실행.bat

echo.
echo [1단계] 작업 스케줄러에 작업 등록 중...
echo.

REM 기존 작업 삭제 (있을 경우)
schtasks /Delete /TN "공모전신청서자동수집" /F >nul 2>&1

REM 새 작업 생성: 20분마다 반복 실행
schtasks /Create /TN "공모전신청서자동수집" /TR "%BAT_FILE%" /SC MINUTE /MO 20 /RU "%USERNAME%" /RL HIGHEST /F

if %ERRORLEVEL% EQU 0 (
    echo.
    echo ======================================================================
    echo ✓ 스케줄러 등록 완료!
    echo ======================================================================
    echo.
    echo [등록 정보]
    echo - 작업 이름: 공모전신청서자동수집
    echo - 실행 주기: 20분마다
    echo - 실행 파일: %BAT_FILE%
    echo - 사용자: %USERNAME%
    echo.
    echo [확인 방법]
    echo 1. Windows 검색에서 "작업 스케줄러" 실행
    echo 2. "작업 스케줄러 라이브러리"에서 "공모전신청서자동수집" 작업 확인
    echo.
    echo [작업 제거 방법]
    echo - remove_scheduler.bat 파일을 실행하세요
    echo.
    echo ======================================================================
) else (
    echo.
    echo ✗ 오류: 스케줄러 등록에 실패했습니다.
    echo.
    echo 관리자 권한으로 다시 실행해주세요.
    echo (우클릭 → "관리자 권한으로 실행")
    echo.
)

pause
