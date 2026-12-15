# 원가계산서 자동 작성 — 자동 업데이트 (run.ps1 이 실행할 때마다 호출)
# GitHub 의 VERSION 이 지금보다 높을 때만 프로그램 파일을 바꾼다. data·output·.venv 는 건드리지 않음.
# 종료 코드: 0 = 그대로, 10 = 업데이트함
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
Set-Location $Root
$Repo = 'lidiotproject-for/minuttereels'
$Branch = 'claude/brand-cost-sheet-automation-vf4car'
$Items = @('app.py', 'costsheet', 'scripts', 'requirements.txt', 'VERSION', 'README.md', '설치.bat')

try {
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
    $local = '0.0.0'
    if (Test-Path 'VERSION') { $local = (Get-Content 'VERSION' -Raw).Trim() }
    $resp = Invoke-WebRequest -UseBasicParsing -TimeoutSec 8 "https://raw.githubusercontent.com/$Repo/refs/heads/$Branch/VERSION"
    $remote = $resp.Content
    if ($remote -is [byte[]]) { $remote = [Text.Encoding]::UTF8.GetString($remote) }
    $remote = "$remote".Trim()
    if ([version]$remote -le [version]$local) {
        Write-Host "최신 버전입니다 (v$local)"
        exit 0
    }
    Write-Host "새 버전 v$remote 이 있습니다 (지금 v$local). 업데이트 중..." -ForegroundColor Cyan

    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('costsheet_update_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp | Out-Null
    $zip = Join-Path $tmp 'update.zip'
    Invoke-WebRequest -UseBasicParsing -TimeoutSec 120 "https://codeload.github.com/$Repo/zip/refs/heads/$Branch" -OutFile $zip
    Expand-Archive -Path $zip -DestinationPath $tmp
    $src = (Get-ChildItem -Path $tmp -Directory | Select-Object -First 1).FullName
    foreach ($need in @('app.py', 'VERSION', 'requirements.txt', 'costsheet')) {
        if (-not (Test-Path (Join-Path $src $need))) { throw "받은 파일에 $need 이 없습니다" }
    }
    $got = (Get-Content (Join-Path $src 'VERSION') -Raw).Trim()
    if ($got -ne $remote) { throw "받은 버전($got)이 예상($remote)과 다릅니다" }

    # 지금 버전 백업 (_backup\v지금버전) — 문제가 생기면 되돌릴 수 있게
    $bk = Join-Path $Root (Join-Path '_backup' "v$local")
    New-Item -ItemType Directory -Force -Path $bk | Out-Null
    foreach ($i in $Items) {
        if (Test-Path $i) { Copy-Item -Path $i -Destination $bk -Recurse -Force }
    }
    # 새 파일로 바꾸기 (폴더는 안의 파일을 덮어씀)
    foreach ($i in $Items) {
        $s = Join-Path $src $i
        if (-not (Test-Path $s)) { continue }
        if (Test-Path $s -PathType Container) {
            New-Item -ItemType Directory -Force -Path (Join-Path $Root $i) | Out-Null
            Copy-Item -Path (Join-Path $s '*') -Destination (Join-Path $Root $i) -Recurse -Force
        } else {
            Copy-Item -Path $s -Destination (Join-Path $Root $i) -Force
        }
    }
    Remove-Item -Path $tmp -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "업데이트 완료: v$remote (이전 버전은 _backup 폴더에 보관)" -ForegroundColor Green
    exit 10
} catch {
    Write-Host "업데이트 확인을 건너뜁니다: $($_.Exception.Message)" -ForegroundColor Yellow
    Write-Host '지금 버전으로 실행합니다.'
    exit 0
}
