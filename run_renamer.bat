@echo off
echo ========================================
echo    이미지 파일 일괄 리네임 도구
echo ========================================
echo.

REM Python이 설치되어 있는지 확인
python --version >nul 2>&1
if errorlevel 1 (
    echo [오류] Python이 설치되어 있지 않습니다.
    echo Python 3.7 이상을 설치해주세요.
    echo https://www.python.org/downloads/
    pause
    exit /b 1
)

REM 필요한 모듈이 설치되어 있는지 확인
python -c "import tkinter" >nul 2>&1
if errorlevel 1 (
    echo [오류] tkinter 모듈을 찾을 수 없습니다.
    echo Python 재설치 시 "Add Python to PATH" 옵션을 체크해주세요.
    pause
    exit /b 1
)

echo Python 환경 확인 완료!
echo 프로그램을 시작합니다...
echo.

REM 프로그램 실행
python rename_mock_exam_gui.py

REM 프로그램 종료 후 대기
echo.
echo 프로그램이 종료되었습니다.
pause


