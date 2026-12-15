# 원가계산서 자동 작성 — 실행 (실행.bat 이 호출)
param([switch]$NoUpdate)
$Root = Split-Path -Parent $PSScriptRoot
Set-Location $Root
$ps = Join-Path $PSHOME 'powershell.exe'
if (-not (Test-Path $ps)) { $ps = 'powershell' }

$ver = '?'
if (Test-Path 'VERSION') { $ver = (Get-Content 'VERSION' -Raw).Trim() }
Write-Host "원가계산서 자동 작성 v$ver" -ForegroundColor Green

# 1. 업데이트 확인 (인터넷이 안 되면 건너뜀)
if (-not $NoUpdate) {
    & $ps -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'update.ps1')
    if ($LASTEXITCODE -eq 10) {
        # 새 실행 스크립트로 다시 시작
        & $ps -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'run.ps1') -NoUpdate
        exit $LASTEXITCODE
    }
}

# 2. 설치가 안 돼 있으면 설치
$py = Join-Path $Root '.venv\Scripts\python.exe'
if (-not (Test-Path $py)) {
    Write-Host '[처음 실행] 설치를 먼저 진행합니다...'
    & $ps -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'install.ps1')
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $py)) { exit 1 }
}

# 3. 부품 목록(requirements.txt)이 바뀌었으면 부품 업데이트
$stamp = Join-Path $Root '.venv\requirements.sha256'
$hash = (Get-FileHash 'requirements.txt' -Algorithm SHA256).Hash
$old = ''
if (Test-Path $stamp) { $old = (Get-Content $stamp -Raw).Trim() }
if ($old -ne $hash) {
    Write-Host '필요한 부품을 업데이트합니다 (1~3분)...'
    & $py -m pip install -r requirements.txt -q --disable-pip-version-check
    if ($LASTEXITCODE -eq 0) { Set-Content -Path $stamp -Value $hash -Encoding ASCII }
    else { Write-Host '부품 업데이트 실패 — 인터넷 연결을 확인하세요. 지금 상태로 실행합니다.' -ForegroundColor Yellow }
}

if (-not (Test-Path 'data\templates')) {
    Write-Host 'data\templates 폴더에 브랜드 양식을 넣어 주세요 (설치가이드 참고).' -ForegroundColor Red
    exit 1
}

# 4. 실행
Write-Host '잠시 후 브라우저에서 http://localhost:8501 이 열립니다. 끝내려면 이 창을 닫으세요.'
Start-Process -WindowStyle Hidden -FilePath 'cmd.exe' -ArgumentList '/c timeout /t 5 >nul & start http://localhost:8501'
& $py -m streamlit run app.py --server.headless true --browser.gatherUsageStats false
