@echo off
echo ========================================
echo Markdown to PowerPoint 변환 도구
echo ========================================
echo.

REM 필요한 패키지 설치 확인
echo [1/3] 필요한 패키지 확인 중...
pip show python-pptx >nul 2>&1
if errorlevel 1 (
    echo python-pptx 패키지를 설치합니다...
    pip install python-pptx
)

pip show markdown >nul 2>&1
if errorlevel 1 (
    echo markdown 패키지를 설치합니다...
    pip install markdown
)

echo.
echo [2/3] FEATURES.md 파일을 PowerPoint로 변환 중...
python md_to_ppt.py FEATURES.md FEATURES.pptx

echo.
echo [3/3] 완료!
echo.
echo 생성된 파일: FEATURES.pptx
echo.
pause
