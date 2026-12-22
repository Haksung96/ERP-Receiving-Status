# Tests for the front-window safety: diagnostics dump, grace re-check, re-activation, waiting for the query to finish.
# K-System is not clicked or typed into. The dump test only READS the current windows.
#   powershell -ExecutionPolicy Bypass -File test_front.ps1
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\ksys.psm1') -Force -DisableNameChecking
$script:fail = 0; $script:pass = 0
function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Host "  ok   $Name" } else { $script:fail++; Write-Host "  FAIL $Name" -ForegroundColor Red }
}
function Throws([scriptblock]$Block, [string]$Like) {
    try { & $Block | Out-Null } catch { return ($_.Exception.Message -like $Like) }
    return $false
}

Write-Host '[1] 앞 창 확인(Invoke-FrontCheck): 잠깐 비는 순간은 기다리고, 끝까지 아니면 기록 후 중단'
$script:n = 0; $script:failed = 0
$onFail = { $script:failed++ }
Invoke-FrontCheck -IsFront { $true } -OnFail $onFail -GraceMs 50 -PollMs 5
Check '이미 앞이면 바로 통과, 기록 안 함' ($script:failed -eq 0)
$script:n = 0
Invoke-FrontCheck -IsFront { $script:n++; $script:n -ge 4 } -OnFail $onFail -GraceMs 500 -PollMs 5
Check '앞 창이 3번째 확인까지 비어 있다가 돌아오면 통과(전환 순간 허용)' ($script:n -eq 4 -and $script:failed -eq 0)
Check '끝까지 앞이 아니면 중단 + front_dump 안내' (Throws { Invoke-FrontCheck -IsFront { $false } -OnFail $onFail -GraceMs 30 -PollMs 5 } '*맨 앞 창이 아니어서 중단*front_dump.txt*')
Check '실패 기록(OnFail)은 한 번만' ($script:failed -eq 1)
Check '기록 단계가 오류를 내도 중단 메시지는 그대로' (Throws { Invoke-FrontCheck -IsFront { $false } -OnFail { throw 'boom' } -GraceMs 10 -PollMs 5 } '*맨 앞 창이 아니어서 중단*')

Write-Host '[2] 클릭 직전 재활성화(Enable-KsysForeground)'
$script:acts = 0; $script:front = $false; $script:failed = 0
$isFront = { $script:front }
$act = { param($e) $script:acts++; $script:front = $true }
$top = { param($e) 'TOP' }
Enable-KsysForeground 'x' -IsFront $isFront -Activate $act -GetTop $top -GraceMs 20 -OnFail $onFail
Check '앞이 아니면 K-System 창을 활성화하고 통과' ($script:acts -eq 1 -and $script:failed -eq 0)
$script:acts = 0; $script:front = $true
Enable-KsysForeground 'x' -IsFront $isFront -Activate $act -GetTop $top -GraceMs 20 -OnFail $onFail
Check '이미 K-System이 앞이면 활성화하지 않음' ($script:acts -eq 0)
$script:acts = 0; $script:front = $false; $script:failed = 0
$actNo = { param($e) $script:acts++ }
Check '활성화해도 앞이 안 되면 3번 시도 후 중단' ((Throws { Enable-KsysForeground 'x' -IsFront $isFront -Activate $actNo -GetTop $top -GraceMs 20 -OnFail $onFail } '*맨 앞 창이 아니어서 중단*') -and $script:acts -eq 3 -and $script:failed -eq 1)

Write-Host '[3] 조회 끝 대기(Wait-KsysQueryDone)'
function Wait-Q($extra, $prog, $hash, $msg = { $false }, $max = 2) {
    Wait-KsysQueryDone -MaxSec $max -PollMs 1 -StableCount 3 -ExtraWindows $extra -ProgressVisible $prog -GridHash $hash -MessageUp $msg
}
$script:h = 0
$r = Wait-Q { @() } { $false } { 'same' }
Check '창·로딩 없고 화면이 안 변하면 Stable' ($r.Done -and $r.Reason -eq 'Stable')
$script:h = 0
$r = Wait-Q { @() } { $false } { $script:h++; if ($script:h -lt 5) { "frame$($script:h)" } else { 'final' } }
Check '화면이 바뀌는 동안은 기다리고 멈추면 Stable' ($r.Reason -eq 'Stable' -and $script:h -ge 7)
$script:e = 0
$r = Wait-Q { $script:e++; if ($script:e -lt 6) { @([pscustomobject]@{ Title = '조회 중' }) } else { @() } } { $false } { 'same' }
Check '새 창(진행)이 떠 있는 동안은 끝난 게 아님' ($r.Reason -eq 'Stable' -and $script:e -ge 8)
$script:p = 0
$r = Wait-Q { @() } { $script:p++; $script:p -lt 4 } { 'same' }
Check '로딩바가 보이는 동안은 끝난 게 아님' ($r.Reason -eq 'Stable' -and $script:p -ge 6)
$r = Wait-Q { @() } { $false } { 'same' } { $true }
Check '메시지창이 떠 있으면 바로 Message로 돌려줌(호출자가 처리)' ($r.Reason -eq 'Message')
$r = Wait-Q { @([pscustomobject]@{ Title = '무한' }) } { $false } { 'same' } { $false } 0
Check '끝나지 않으면 Timeout(Done=false)' ((-not $r.Done) -and $r.Reason -eq 'Timeout')

Write-Host '[4] 진단 파일(Write-FrontDump): 현재 창 목록을 읽기만 함'
$path = Join-Path ([IO.Path]::GetTempPath()) ('front_' + [guid]::NewGuid().ToString('N') + '.txt')
Write-FrontDump $path
$txt = if (Test-Path $path) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) } else { '' }
Check '실제 앞 창(제목·클래스·프로세스·좌표) 줄이 있다' ($txt -match 'foreground: hwnd=\d+ proc=.* class=.* title=.* rect=')
Check '보이는 최상위 창 목록(앞에서부터)이 있다' ($txt -match '--- visible top-level windows' -and ($txt -split "`n").Count -gt 5)
Check '호출 경로가 적힌다' ($txt -match 'called from:')
Remove-Item $path -ErrorAction SilentlyContinue
$parsed = & (Get-Module ksys) { ConvertFrom-WinLine '123|0|MyClass|a/b|10,20,110,220' @{} }
Check '창 줄 해석: 핸들·클래스·제목·좌표' ($parsed.Hwnd -eq 123 -and $parsed.Class -eq 'MyClass' -and $parsed.Title -eq 'a/b' -and $parsed.R -eq 110 -and $parsed.B -eq 220)
$zero = & (Get-Module ksys) { ConvertFrom-WinLine '0||||' @{} }
Check '앞 창이 없을 때(0)도 해석됨' ($zero.Hwnd -eq 0 -and $zero.Class -eq '')

Write-Host '[5] 코드 배치'
$exp = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'export_po_items.ps1')
$iBase = $exp.IndexOf('$baseWin'); $iQuery = $exp.IndexOf("Invoke-ById `$form 'Query'"); $iWait = $exp.IndexOf('Wait-KsysQueryDone'); $iEnable = $exp.IndexOf('Enable-KsysForeground $form'); $iGrid = $exp.IndexOf('Invoke-GridExportMenu')
Check 'export: 조회 전에 기준 창 목록 -> 조회 -> 끝 대기 순서' ($iBase -gt 0 -and $iBase -lt $iQuery -and $iQuery -lt $iWait)
Check 'export: 그리드를 누르기 전에 K-System 재활성화' ($iWait -lt $iEnable -and $iEnable -lt $iGrid)
$mod = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\ksys.psm1')
Check 'Assert-KsysFront는 여전히 앞 창이 아니면 throw(안전장치 유지)' ($mod -match 'function Assert-KsysFront[\s\S]{0,200}Invoke-FrontCheck' -and $mod -match "throw 'K-System이 맨 앞 창이 아니어서 중단합니다")

Write-Host ("`n통과 {0}, 실패 {1}" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
