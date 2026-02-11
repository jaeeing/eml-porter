@echo off
chcp 65001 >nul
echo ============================================
echo   EMLporter v2.0
echo   EML → Outlook PST 마이그레이션 도구
echo ============================================
echo.

REM Python 확인
python --version >nul 2>&1
if errorlevel 1 (
    echo [오류] Python이 설치되어 있지 않습니다.
    echo Python 3.8 이상을 설치하세요: https://www.python.org/downloads/
    echo 설치 시 "Add Python to PATH" 반드시 체크!
    echo.
    pause
    exit /b 1
)

REM 패키지 자동 설치
echo [확인] 필수 패키지 확인 중...

python -c "import customtkinter" >nul 2>&1
if errorlevel 1 (
    echo [설치] customtkinter 설치 중...
    pip install customtkinter
)

python -c "import win32com.client" >nul 2>&1
if errorlevel 1 (
    echo [설치] pywin32 설치 중...
    pip install pywin32
)

echo [완료] 패키지 준비 완료
echo.
echo [실행] EMLporter를 시작합니다...
echo.
start /B pythonw "%~dp0EMLporter.py" 2>nul || python "%~dp0EMLporter.py"
