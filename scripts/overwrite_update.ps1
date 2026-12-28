# 원가계산서 프로그램 — 다른 PC(다른 계정)에 깔린 폴더에 최신 내용 덮어쓰기
# 덮어쓰기_업데이트.bat 이 실행. 순서: 폴더 찾기 → 백업 → 프로그램 최신으로 → 회사 자료 넣기 → 부품 확인 → 점검 → 완료
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
$Repo = 'lidiotproject-for/minuttereels'
$Branch = 'claude/brand-cost-sheet-automation-vf4car'
$Code = @('app.py', 'costsheet', 'scripts', 'tests', '.claude', 'requirements.txt', 'VERSION', 'README.md',
          'CLAUDE.md', '이어서_작업하기.md', '설치.bat', 'Claude로_이어서_작업.bat')
function Step($n, $t) { Write-Host ''; Write-Host "[$n/7] $t" -ForegroundColor Cyan }
function Ok($t) { Write-Host "   OK  $t" -ForegroundColor Green }
function Warn($t) { Write-Host "   !!  $t" -ForegroundColor Yellow }
function IsApp($p) { $p -and (Test-Path (Join-Path $p 'app.py')) -and (Test-Path (Join-Path $p 'costsheet')) }

try {
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
    Write-Host '=============================================' -ForegroundColor Cyan
    Write-Host ' 원가계산서 프로그램 - 최신 내용 덮어쓰기' -ForegroundColor Cyan
    Write-Host '=============================================' -ForegroundColor Cyan

    # 1. 프로그램 폴더 찾기 (app.py + costsheet 가 있는 폴더)
    Step 1 '프로그램 폴더 찾는 중'
    $Root = $null
    foreach ($c in @($Here, (Split-Path -Parent $Here))) { if (IsApp $c) { $Root = $c; break } }
    if (-not $Root) {
        $bases = @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('MyDocuments'),
                   (Join-Path $env:USERPROFILE 'Downloads'), $env:USERPROFILE) | Where-Object { $_ -and (Test-Path $_) }
        $found = @()
        foreach ($b in $bases) {
            $found += Get-ChildItem -Path $b -Filter 'app.py' -File -Recurse -Depth 4 -ErrorAction SilentlyContinue |
                Where-Object { Test-Path (Join-Path $_.DirectoryName 'costsheet\generator.py') } |
                ForEach-Object { $_.DirectoryName }
        }
        $found = @($found | Where-Object { $_ -notmatch '\\_backup\\' } | Select-Object -Unique)
        if ($found.Count -eq 1) { $Root = $found[0] }
        elseif ($found.Count -gt 1) {
            Write-Host '   프로그램 폴더가 여러 개 있습니다:'
            for ($i = 0; $i -lt $found.Count; $i++) { Write-Host "     $($i + 1). $($found[$i])" }
            $k = Read-Host '   덮어쓸 폴더 번호를 입력하세요'
            $Root = $found[[int]$k - 1]
        }
    }
    if (-not (IsApp $Root)) {
        $Root = (Read-Host '   프로그램 폴더를 못 찾았습니다. 폴더 주소를 붙여 넣으세요').Trim('"', ' ')
        if (-not (IsApp $Root)) { throw "그 폴더에 프로그램(app.py)이 없습니다: $Root" }
    }
    Set-Location $Root
    $old = '0.0.0'
    if (Test-Path 'VERSION') { $old = (Get-Content 'VERSION' -Raw).Trim() }
    Ok "$Root  (지금 v$old)"

    # 2. 백업
    Step 2 '지금 상태 백업 (_backup 폴더)'
    $bk = Join-Path $Root ('_backup\before_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
    New-Item -ItemType Directory -Force -Path $bk | Out-Null
    foreach ($i in $Code) { if (Test-Path $i) { Copy-Item -Path $i -Destination $bk -Recurse -Force } }
    if (Test-Path 'data\학습자료') { Copy-Item 'data\학습자료' (Join-Path $bk 'data_학습자료') -Recurse -Force }
    foreach ($f in @('data\중국업체.txt', 'data\간소화_빼는말.txt')) { if (Test-Path $f) { Copy-Item $f $bk -Force } }
    Ok $bk

    # 3. 프로그램 파일 최신으로 (git 폴더면 git, 아니면 GitHub zip)
    Step 3 '프로그램 최신 버전으로 바꾸는 중'
    $done = $false
    $git = Get-Command git -ErrorAction SilentlyContinue
    if ($git -and (Test-Path '.git')) {
        $ErrorActionPreference = 'Continue'
        git stash push --include-untracked -m 'before-overwrite' 2>&1 | Out-Null
        git fetch origin $Branch 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) {
            git checkout -B $Branch FETCH_HEAD 2>&1 | Out-Null
            if ($LASTEXITCODE -eq 0) { $done = $true; Ok 'git 으로 받음 (그 PC 에서 고친 코드는 git stash 에 보관)' }
        }
        $ErrorActionPreference = 'Stop'
        if (-not $done) { Warn 'git 으로 못 받음 → GitHub zip 으로 받습니다' }
    }
    if (-not $done) {
        $tmp = Join-Path ([IO.Path]::GetTempPath()) ('costsheet_' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $tmp | Out-Null
        $zip = Join-Path $tmp 'u.zip'
        Invoke-WebRequest -UseBasicParsing -TimeoutSec 180 "https://codeload.github.com/$Repo/zip/refs/heads/$Branch" -OutFile $zip
        Expand-Archive -Path $zip -DestinationPath $tmp
        $src = (Get-ChildItem -Path $tmp -Directory | Select-Object -First 1).FullName
        if (-not (Test-Path (Join-Path $src 'costsheet\generator.py'))) { throw '받은 파일이 이상합니다 (costsheet 없음)' }
        foreach ($i in $Code) {
            $s = Join-Path $src $i
            if (-not (Test-Path $s)) { continue }
            if (Test-Path $s -PathType Container) {
                New-Item -ItemType Directory -Force -Path (Join-Path $Root $i) | Out-Null
                Copy-Item -Path (Join-Path $s '*') -Destination (Join-Path $Root $i) -Recurse -Force
            } else { Copy-Item -Path $s -Destination (Join-Path $Root $i) -Force }
        }
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
        Ok 'GitHub 에서 받음'
    }
    $new = (Get-Content 'VERSION' -Raw).Trim()
    Ok "v$old -> v$new"

    # 4. 회사 자료 (이 묶음 안의 data 폴더)
    Step 4 '회사 자료 넣는 중 (학습자료, 자재집계표 양식, 업체 목록)'
    $pd = Join-Path $Here 'data'
    if (Test-Path $pd) {
        New-Item -ItemType Directory -Force -Path 'data\학습자료', 'data\samples', 'data\templates' | Out-Null
        Copy-Item (Join-Path $pd '학습자료\*') 'data\학습자료' -Recurse -Force
        Copy-Item (Join-Path $pd 'samples\*') 'data\samples' -Recurse -Force
        Ok '학습자료, 자재집계표 양식 덮어씀'
        # 업체 목록, 빼는 말: 그 PC 에서 적은 줄은 두고 없는 줄만 더함
        foreach ($n in @('중국업체.txt', '간소화_빼는말.txt')) {
            $s = Join-Path $pd $n
            $d = Join-Path 'data' $n
            if (-not (Test-Path $s)) { continue }
            $have = @()
            if (Test-Path $d) { $have = @(Get-Content $d -Encoding UTF8 | ForEach-Object { $_.Trim() }) }
            $add = @(Get-Content $s -Encoding UTF8 | ForEach-Object { $_.Trim() } | Where-Object { $_ -and ($have -notcontains $_) })
            if ($add.Count) { Add-Content -Path $d -Value $add -Encoding UTF8 }
            Ok "$n (+$($add.Count)줄)"
        }
        # 브랜드 양식, 단가표: 없는 것만 넣음 (그 PC 에서 고친 것 보호)
        $nt = 0
        foreach ($f in @(Get-ChildItem (Join-Path $pd 'templates') -File -ErrorAction SilentlyContinue)) {
            $d = Join-Path 'data\templates' $f.Name
            if (-not (Test-Path $d)) { Copy-Item $f.FullName $d; $nt++ }
        }
        $s = Join-Path $pd '원부자재단가표.xlsx'
        if ((Test-Path $s) -and -not (Test-Path 'data\원부자재단가표.xlsx')) { Copy-Item $s 'data\원부자재단가표.xlsx'; $nt++ }
        Ok "없던 양식/단가표 $nt개 추가"
    } else { Warn '묶음에 data 폴더가 없어 건너뜀' }
    $pr = Join-Path $Here '보고자료'
    if (Test-Path $pr) {
        New-Item -ItemType Directory -Force -Path 'output' | Out-Null
        Copy-Item (Join-Path $pr '*') 'output' -Force
        Ok '보고서, 순서표 -> output 폴더'
    }

    # 5. 부품 (파이썬 패키지)
    Step 5 '부품 확인'
    $py = Join-Path $Root '.venv\Scripts\python.exe'
    if (-not (Test-Path $py)) {
        $sys = Get-Command python -ErrorAction SilentlyContinue
        if (-not $sys) { throw '파이썬이 없습니다. 먼저 설치.bat 을 실행한 뒤 다시 해 주세요.' }
        & $sys.Source -m venv .venv
    }
    $ErrorActionPreference = 'Continue'
    & $py -m pip install -q --disable-pip-version-check -r requirements.txt pytest
    $pipOk = ($LASTEXITCODE -eq 0)
    $ErrorActionPreference = 'Stop'
    if (-not $pipOk) { throw '부품 설치 실패 (인터넷 연결 확인 후 다시 실행)' }
    Ok '부품 준비됨'

    # 6. 점검 (16개 브랜드 생성 테스트)
    Step 6 '점검 중 (1~2분)'
    $ErrorActionPreference = 'Continue'
    & $py -m pytest tests -q -p no:cacheprovider 2>&1 | Select-Object -Last 3 | ForEach-Object { Write-Host "   $_" }
    $testOk = ($LASTEXITCODE -eq 0)
    $ErrorActionPreference = 'Stop'
    $chk = '정상'
    if ($testOk) { Ok '점검 통과' } else { $chk = '확인필요'; Warn '점검에서 문제가 나왔습니다. 이 창을 Claude 에게 보여주세요.' }

    # 7. 완료
    Step 7 '완료'
    Set-Content -Path (Join-Path $Root '덮어쓰기_완료.txt') -Encoding UTF8 -Value @(
        "완료: $(Get-Date -Format 'yyyy-MM-dd HH:mm')", "버전: v$old -> v$new", "점검: $chk", "백업: $bk")
    Write-Host ''
    Write-Host '=============================================' -ForegroundColor Green
    Write-Host "  완료!  v$new  (점검: $chk)" -ForegroundColor Green
    Write-Host "  폴더: $Root" -ForegroundColor Green
    Write-Host "  되돌리기용 백업: $bk" -ForegroundColor Green
    Write-Host '  이제 바탕화면 [작지생성] 또는 실행.bat 으로 쓰면 됩니다.' -ForegroundColor Green
    Write-Host '  Claude 로 이어서 하려면 Claude로_이어서_작업.bat' -ForegroundColor Green
    Write-Host '=============================================' -ForegroundColor Green
} catch {
    Write-Host ''
    Write-Host "멈췄습니다: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host '이 창을 사진 찍어 Claude 에게 보여주세요. _backup 폴더에 이전 상태가 있습니다.' -ForegroundColor Yellow
    exit 1
}
