@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo  ============================================
echo   핑거 Level-Up 프로토타입 실행
echo  ============================================
echo.
echo   브라우저가 자동으로 열립니다.
echo   이 창을 닫으면 서버가 종료됩니다.
echo.
start "" http://localhost:8931/index.html
python -m http.server 8931 2>nul
if errorlevel 1 (
  echo   [안내] 서버가 이미 실행 중이거나 python이 없습니다.
  echo   브라우저 창이 열렸다면 그대로 사용하시면 됩니다.
  pause
)
