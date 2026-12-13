@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist .venv (
  echo [처음 실행] 프로그램 설치 중...
  set "PY="
  py -3.13 --version >nul 2>&1 && set "PY=py -3.13"
  if not defined PY py -3 --version >nul 2>&1 && set "PY=py -3"
  if not defined PY python --version >nul 2>&1 && set "PY=python"
  if not defined PY (
    echo Python 이 없습니다. 터미널에서  winget install -e --id Python.Python.3.13  실행 후 다시 시도하세요.
    pause
    exit /b 1
  )
  call %%PY%% -m venv .venv || (pause & exit /b 1)
  .venv\Scripts\python -m pip install --upgrade pip
  .venv\Scripts\python -m pip install -r requirements.txt || (pause & exit /b 1)
)
if not exist data\templates (
  echo data\templates 폴더에 브랜드 양식을 넣어 주세요. README.md 참고
  pause
  exit /b 1
)
echo 잠시 후 브라우저에서 http://localhost:8501 이 열립니다. 끝내려면 이 창을 닫으세요.
start "" cmd /c "timeout /t 5 >nul & start http://localhost:8501"
.venv\Scripts\python -m streamlit run app.py --server.headless true --browser.gatherUsageStats false
pause
