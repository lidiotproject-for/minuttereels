# 원가계산서 자동 작성 — 설치 스크립트 (설치.bat 이 실행)
# 1) Python 3.13 확인/설치  2) LibreOffice (선택)  3) 프로그램 부품 설치  4) 바탕화면 바로가기
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
Set-Location $Root

function Say($msg, $color = 'White') { Write-Host $msg -ForegroundColor $color }
function Step($n, $msg) { Write-Host ''; Write-Host "[$n/4] $msg" -ForegroundColor Cyan }

function Test-Py([string]$exe, [string[]]$pre) {
    try {
        $out = & $exe @pre --version 2>&1
        return ($LASTEXITCODE -eq 0 -and "$out" -match 'Python 3\.(11|12|13|14)\.')
    } catch { return $false }
}

function Find-Python {
    $cands = @(
        @{ exe = 'py'; pre = @('-3.13') },
        @{ exe = 'py'; pre = @('-3') },
        @{ exe = 'python'; pre = @() },
        @{ exe = (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python313\python.exe'); pre = @() },
        @{ exe = (Join-Path $env:LOCALAPPDATA 'Programs\Python\Launcher\py.exe'); pre = @('-3.13') }
    )
    foreach ($c in $cands) {
        if (Test-Py $c.exe $c.pre) { return $c }
    }
    return $null
}

Say '=============================================' Green
Say '  원가계산서 자동 작성 프로그램 설치' Green
Say '=============================================' Green
Say "설치 위치: $Root"

# ---------------------------------------------------------------- 1. Python
Step 1 'Python 확인'
$py = Find-Python
if ($null -eq $py) {
    Say 'Python 이 없습니다. 자동으로 설치합니다 (Python 3.13, 몇 분 걸립니다)...' Yellow
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        winget install -e --id Python.Python.3.13 --scope user --silent --accept-package-agreements --accept-source-agreements
        $py = Find-Python
    }
    if ($null -eq $py) {
        Say 'Python 자동 설치에 실패했습니다.' Red
        Say 'https://www.python.org/downloads/ 에서 Python 3.13 을 받아 설치하세요.' Red
        Say '설치 첫 화면에서 "Add python.exe to PATH" 를 꼭 체크한 뒤, 설치.bat 을 다시 실행하세요.' Red
        Start-Process 'https://www.python.org/downloads/'
        exit 1
    }
}
$ver = & $py.exe @($py.pre) --version 2>&1
Say "확인됨: $ver" Green

# ---------------------------------------------------------------- 2. LibreOffice
Step 2 'LibreOffice 확인 (계산값 저장용, 선택)'
$lo = @("$env:ProgramFiles\LibreOffice\program\soffice.exe", "${env:ProgramFiles(x86)}\LibreOffice\program\soffice.exe") |
      Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
if ($lo) {
    Say "확인됨: $lo" Green
} else {
    Say 'LibreOffice 가 없습니다. 없어도 원가계산서는 만들어지지만,' Yellow
    Say '엑셀을 열기 전 미리보기(메신저·탐색기)에서 계산값이 빈칸으로 보일 수 있습니다.' Yellow
    $ans = Read-Host '지금 설치할까요? (Y/N, 약 350MB, 관리자 확인창이 뜰 수 있음)'
    if ($ans -match '^[Yy]') {
        if (Get-Command winget -ErrorAction SilentlyContinue) {
            winget install -e --id TheDocumentFoundation.LibreOffice --silent --accept-package-agreements --accept-source-agreements
        } else {
            Say 'winget 이 없어 자동 설치를 못 합니다. https://www.libreoffice.org 에서 받아 설치하세요.' Yellow
        }
    } else {
        Say '건너뜀 (나중에 설치.bat 을 다시 실행하면 설치할 수 있습니다)'
    }
}

# ---------------------------------------------------------------- 3. 프로그램 부품
Step 3 '프로그램 부품 설치 (처음 한 번, 2~5분)'
if (-not (Test-Path '.venv\Scripts\python.exe')) {
    & $py.exe @($py.pre) -m venv .venv
    if ($LASTEXITCODE -ne 0) { Say '가상환경(.venv) 만들기 실패' Red; exit 1 }
}
& '.venv\Scripts\python.exe' -m pip install --upgrade pip --disable-pip-version-check -q
& '.venv\Scripts\python.exe' -m pip install -r requirements.txt --disable-pip-version-check -q
if ($LASTEXITCODE -ne 0) {
    Say '부품 설치 실패 — 인터넷 연결을 확인하고 설치.bat 을 다시 실행하세요.' Red
    exit 1
}
Set-Content -Path '.venv\requirements.sha256' -Value (Get-FileHash 'requirements.txt' -Algorithm SHA256).Hash -Encoding ASCII
Say '완료' Green

if (-not (Test-Path 'data\templates')) {
    Say ''
    Say '주의: data\templates 폴더가 없습니다. 브랜드 양식을 넣어야 프로그램이 동작합니다 (설치가이드 참고).' Yellow
}

# ---------------------------------------------------------------- 4. 바로가기
Step 4 '바탕화면 바로가기 만들기'
try {
    $desk = [Environment]::GetFolderPath('Desktop')
    $ws = New-Object -ComObject WScript.Shell
    $lnk = $ws.CreateShortcut((Join-Path $desk '원가계산서 자동작성.lnk'))
    $lnk.TargetPath = Join-Path $Root '실행.bat'
    $lnk.WorkingDirectory = $Root
    $lnk.IconLocation = "$env:SystemRoot\System32\shell32.dll,70"
    $lnk.Save()
    Say "바탕화면에 '원가계산서 자동작성' 아이콘을 만들었습니다." Green
} catch {
    Say '바로가기를 만들지 못했습니다 (실행.bat 을 직접 더블클릭해도 됩니다).' Yellow
}

Say ''
Say '=============================================' Green
Say '  설치 끝! 바탕화면 아이콘(또는 실행.bat)으로 시작하세요.' Green
Say '=============================================' Green
exit 0
