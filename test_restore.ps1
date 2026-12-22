# Tests for the "restore the K-System window before typing" step and the field-focus fallback.
# K-System is NOT touched: every window/focus step is replaced by a fake.
#   powershell -ExecutionPolicy Bypass -File test_restore.ps1
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\ksys.psm1') -Force
$script:fail = 0; $script:pass = 0
function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Host "  ok   $Name" } else { $script:fail++; Write-Host "  FAIL $Name" -ForegroundColor Red }
}
function Throws([scriptblock]$Block, [string]$Like) {
    try { & $Block | Out-Null } catch { return ($_.Exception.Message -like $Like) }
    return $false
}

# Fake window: starts minimized (or not); Restore un-minimizes it; layout is ready after N polls.
function New-Win([bool]$Iconic, [int]$LayoutAfterPolls = 0, [bool]$Restorable = $true, [bool]$CanFront = $true) {
    $script:s = @{ iconic = $Iconic; polls = 0; layoutAfter = $LayoutAfterPolls; restorable = $Restorable; canFront = $CanFront; front = $false; log = New-Object System.Collections.Generic.List[string] }
}
$isIconic = { $script:s.iconic }
$restore = { $script:s.log.Add('restore'); if ($script:s.restorable) { $script:s.iconic = $false } }
$foreground = { $script:s.log.Add('foreground'); if ($script:s.canFront -and -not $script:s.iconic) { $script:s.front = $true } }
$isFront = { $script:s.front }
$isLaidOut = { $script:s.polls++; $script:s.polls -gt $script:s.layoutAfter }
function Go { Invoke-KsysRestore -IsIconic $isIconic -Restore $restore -Foreground $foreground -IsFront $isFront -IsLaidOut $isLaidOut -TimeoutSec 2 -SettleMs 1 -PollMs 1 }

Write-Host '[1] 최소화된 창'
New-Win $true 3
$r = Go
Check '복원했다고 true' ($r -eq $true)
Check '복원 -> 앞으로 순서' (($script:s.log -join ',') -eq 'restore,foreground')
Check '화면이 펼쳐질 때까지(3번 확인 후) 기다렸다' ($script:s.polls -ge 4)

Write-Host '[2] 이미 정상인 창'
New-Win $false
$r = Go
Check '복원하지 않고 false' ($r -eq $false -and -not ($script:s.log -contains 'restore'))
Check '그래도 앞으로 가져온다' ($script:s.log -contains 'foreground')

Write-Host '[3] 실패 경로: 입력 전에 멈춘다'
New-Win $true 0 $false
Check '복원이 안 되면 오류' (Throws { Go } '*복원되지 않습니다*')
New-Win $false 0 $true $false
Check '앞으로 못 오면 오류' (Throws { Go } '*맨 앞 창이 되지 않아*')
New-Win $false 9999
Check '화면이 안 펼쳐지면 오류' (Throws { Go } '*펼쳐지지 않아*')

Write-Host '[4] 포커스 대체 수단 (Enter-KsysField)'
$script:calls = New-Object System.Collections.Generic.List[string]
$ok = { $script:calls.Add('focus') }
$bad = { $script:calls.Add('focus'); throw '대상 요소가 포커스를 받을 수 없습니다' }
$n = 0; $flaky = { $script:n++; $script:calls.Add('focus'); if ($script:n -lt 3) { throw 'x' } }
$clickYes = { $script:calls.Add('click'); $true }
$clickNo = { $script:calls.Add('click'); $false }
$clickBoom = { $script:calls.Add('click'); throw 'x' }
$script:calls.Clear(); Check 'SetFocus 성공 -> SetFocus' ((Enter-KsysField -TryFocus $ok -TryClick $clickYes -DelayMs 1) -eq 'SetFocus' -and -not ($script:calls -contains 'click'))
$script:calls.Clear(); $script:n = 0
Check '두 번 실패 후 세 번째 성공 -> SetFocus(클릭 안 함)' ((Enter-KsysField -TryFocus $flaky -TryClick $clickYes -DelayMs 1) -eq 'SetFocus' -and -not ($script:calls -contains 'click'))
$script:calls.Clear()
Check 'SetFocus 계속 실패 + 클릭 성공 -> Click' ((Enter-KsysField -TryFocus $bad -TryClick $clickYes -DelayMs 1) -eq 'Click' -and @($script:calls -match 'focus').Count -eq 3)
$script:calls.Clear(); Check '클릭도 포커스를 못 주면 None' ((Enter-KsysField -TryFocus $bad -TryClick $clickNo -DelayMs 1) -eq 'None')
Check '클릭이 예외여도 None(중단 아님)' ((Enter-KsysField -TryFocus $bad -TryClick $clickBoom -DelayMs 1) -eq 'None')

Write-Host '[5] 코드 배치'
$mod = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\ksys.psm1')
$sf = $mod.Substring($mod.IndexOf('function Set-FieldText('), 1300)
Check 'Set-FieldText: 입력 전에 창 복원 호출' ($sf.IndexOf('Initialize-KsysWindow') -gt 0 -and $sf.IndexOf('Initialize-KsysWindow') -lt $sf.IndexOf('SetValue'))
$script:did = New-Object System.Collections.Generic.List[string]
$set = { param($v) $script:did.Add("set:$v") }
$m = Invoke-FieldCommit -Id 'x' -Enter { 'SetFocus' } -SetValue $set -Text 'new' -Old 'old' -Commit { $script:did.Add('TAB') }
Check '포커스 -> 값 -> TAB 순서' ($m -eq 'SetFocus' -and ($script:did -join ',') -eq 'set:new,TAB')
$script:did.Clear(); $err = ''
try { Invoke-FieldCommit -Id 'x' -Enter { 'None' } -SetValue $set -Text 'new' -Old 'old' -Commit { $script:did.Add('TAB') } } catch { $err = $_.Exception.Message }
Check '포커스를 못 주면(None) 아무것도 넣지 않고 실패' ($err -like "*'x'*포커스*중단*" -and $script:did.Count -eq 0)
$script:did.Clear(); $err = ''
try { Invoke-FieldCommit -Id 'x' -Enter { 'Click' } -SetValue $set -Text 'new' -Old 'old' -Commit { throw 'not front' } } catch { $err = $_.Exception.Message }
Check 'TAB을 못 보내면 이전 값을 되돌리고 실패(다음 실행이 확정 안 된 값을 믿지 않게)' ($err -eq 'not front' -and ($script:did -join ',') -eq 'set:new,set:old')
$exp = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'export_po_items.ps1')
Check 'export: 첫 Set-FieldText 전에 Initialize-KsysWindow' ($exp.IndexOf('Initialize-KsysWindow $form') -gt 0 -and $exp.IndexOf('Initialize-KsysWindow $form') -lt $exp.IndexOf("Set-FieldText `$form 'datPODateFr'"))

Write-Host ("`n통과 {0}, 실패 {1}" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
