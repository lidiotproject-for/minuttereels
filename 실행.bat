@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  echo [처음 실행] 설치를 먼저 진행합니다...
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\install.ps1"
  if errorlevel 1 (
    pause
    exit /b 1
  )
)
if not exist data\templates (
  echo data\templates 폴더에 브랜드 양식을 넣어 주세요. 설치가이드 참고
  pause
  exit /b 1
)
echo 잠시 후 브라우저에서 http://localhost:8501 이 열립니다. 끝내려면 이 창을 닫으세요.
start "" cmd /c "timeout /t 5 >nul & start http://localhost:8501"
.venv\Scripts\python -m streamlit run app.py --server.headless true --browser.gatherUsageStats false
pause
