# Creates (or removes) the desktop shortcut "점심 입고현황.lnk" that starts run_lunch.cmd in this folder.
#   powershell -ExecutionPolicy Bypass -File make_shortcut.ps1            create / refresh (running it again just overwrites the same file)
#   powershell -ExecutionPolicy Bypass -File make_shortcut.ps1 -Remove    delete it
#   -DesktopDir <folder>  put it somewhere else (tests). Icon: default. No arguments, so the PC is locked at the end of the run.
param([switch]$Remove, [string]$DesktopDir = '')
$ErrorActionPreference = 'Stop'
if (-not $DesktopDir) { $DesktopDir = [Environment]::GetFolderPath('Desktop') }
$name = '점심 입고현황.lnk'
$path = Join-Path $DesktopDir $name
if ($Remove) {
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force; Write-Host "바로가기를 지웠습니다: $path" }
    else { Write-Host "지울 바로가기가 없습니다: $path" }
    return
}
$target = Join-Path $PSScriptRoot 'run_lunch.cmd'
if (-not (Test-Path -LiteralPath $target)) { throw "run_lunch.cmd를 찾지 못했습니다: $target" }
if (-not (Test-Path -LiteralPath $DesktopDir)) { throw "바탕화면 폴더를 찾지 못했습니다: $DesktopDir" }
$existed = Test-Path -LiteralPath $path
$lnk = (New-Object -ComObject WScript.Shell).CreateShortcut($path)
$lnk.TargetPath = $target
$lnk.WorkingDirectory = $PSScriptRoot
$lnk.Description = '점심 입고현황: K-System 조회 후 보고서를 만들고 Slack 게시를 요청한 뒤 PC를 잠급니다'
$lnk.Save()
Write-Host ("바로가기를 {0}: {1}" -f $(if ($existed) { '갱신했습니다' } else { '만들었습니다' }), $path)
Write-Host "대상: $target"
Write-Host "작업 폴더: $PSScriptRoot"
