# 바탕화면 바로가기 '작지생성' 만들기 (있으면 덮어씀). 예전 이름의 아이콘은 지운다.
param([switch]$Quiet)
$Root = Split-Path -Parent $PSScriptRoot
$Name = '작지생성'
$Old = @('원가계산서 자동작성')
try {
    $desk = [Environment]::GetFolderPath('Desktop')
    $path = Join-Path $desk "$Name.lnk"
    $target = Join-Path $Root '실행.bat'
    $ws = New-Object -ComObject WScript.Shell
    $need = $true
    if ($Quiet -and (Test-Path $path)) {
        # 이미 이 폴더를 가리키고 있으면 그대로 둔다
        if ($ws.CreateShortcut($path).TargetPath -eq $target) { $need = $false }
    }
    if ($need) {
        $lnk = $ws.CreateShortcut($path)
        $lnk.TargetPath = $target
        $lnk.WorkingDirectory = $Root
        $lnk.IconLocation = "$env:SystemRoot\System32\shell32.dll,70"
        $lnk.Save()
        Write-Host "바탕화면에 '$Name' 아이콘을 만들었습니다." -ForegroundColor Green
    }
    foreach ($o in $Old) {
        $op = Join-Path $desk "$o.lnk"
        if (Test-Path $op) { Remove-Item $op -Force; Write-Host "예전 아이콘 '$o' 은 지웠습니다." }
    }
    exit 0
} catch {
    if (-not $Quiet) { Write-Host '바로가기를 만들지 못했습니다 (실행.bat 을 직접 더블클릭해도 됩니다).' -ForegroundColor Yellow }
    exit 1
}
