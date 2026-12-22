# Tests for the "open the screen automatically" step. K-System is NOT touched: the tree lookups are replaced by fakes.
#   powershell -ExecutionPolicy Bypass -File test_open_screen.ps1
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

# Fakes record every step in $script:log; the form "appears" after the n-th activation.
function New-Fakes([int]$AppearsAfter, [bool]$MenuExists = $true, [bool]$OpenAtStart = $false) {
    $script:log = New-Object System.Collections.Generic.List[string]
    $script:acts = 0; $script:threshold = $AppearsAfter; $script:open0 = $OpenAtStart; $script:menu = $MenuExists
}
$findForm = { param($id) $script:log.Add('findForm')
    if ($script:open0 -or ($script:threshold -gt 0 -and $script:acts -ge $script:threshold)) { return 'FORM' } else { return $null } }
$findMenu = { param($t) $script:log.Add("findMenu:$t"); if ($script:menu) { return 'ITEM' } else { return $null } }
$activate = { param($i, $d) $script:acts++; $script:log.Add("activate:$($d.ToString())") }
function Run([switch]$Dbl) {
    Open-KsysScreen 'F' '메뉴이름' -AllowDoubleClick:$Dbl -WaitSec 0 -FindForm $findForm -FindMenu $findMenu -Activate $activate
}

Write-Host '[1] 이미 열린 화면: 메뉴를 건드리지 않는다'
New-Fakes 0 $true $true
$r = Run
Check '폼을 돌려준다' ($r -eq 'FORM')
Check '메뉴 조회·실행 없음' (-not ($script:log -match 'findMenu|activate'))

Write-Host '[2] 닫힌 화면: Enter 한 번으로 열림'
New-Fakes 1
$r = Run
Check '폼을 돌려준다' ($r -eq 'FORM')
Check 'Enter 방식(False)으로 한 번만 실행' (@($script:log -match 'activate').Count -eq 1 -and ($script:log -contains 'activate:False'))
Check '메뉴 이름을 그대로 찾는다' ($script:log -contains 'findMenu:메뉴이름')

Write-Host '[2b] SkipEnter: Enter를 건너뛰고 바로 더블클릭'
New-Fakes 1
$r = Open-KsysScreen 'F' '메뉴이름' -AllowDoubleClick -SkipEnter -WaitSec 0 -FindForm $findForm -FindMenu $findMenu -Activate $activate
Check '더블클릭(True) 한 번만, Enter(False) 없음' ($r -eq 'FORM' -and (($script:log -match 'activate') -join ',') -eq 'activate:True')
New-Fakes 99
Check '더블클릭 뒤에도 안 열리면 오류' (Throws { Open-KsysScreen 'F' '메뉴이름' -AllowDoubleClick -SkipEnter -WaitSec 0 -FindForm $findForm -FindMenu $findMenu -Activate $activate } '*열지 못했습니다*')

Write-Host '[3] Enter로 안 열리고 더블클릭 미허용: 더블클릭하지 않고 안내하며 중단'
New-Fakes 2
Check '안내문에 -MenuDoubleClick 포함' (Throws { Run } '*-MenuDoubleClick*')
Check '더블클릭(True) 실행 없음' (-not ($script:log -contains 'activate:True'))

Write-Host '[4] Enter로 안 열리고 더블클릭 허용: 더블클릭 후 열림'
New-Fakes 2
$r = Run -Dbl
Check '폼을 돌려준다' ($r -eq 'FORM')
Check 'Enter 다음에 더블클릭 순서' (($script:log -match 'activate') -join ',' -eq 'activate:False,activate:True')

Write-Host '[5] 더블클릭까지 해도 안 열림: 오류'
New-Fakes 99
Check '열지 못했다고 중단' (Throws { Run -Dbl } "*열지 못했습니다*")

Write-Host '[6] 메뉴 항목이 없음: 아무것도 실행하지 않고 오류'
New-Fakes 1 $false
Check '메뉴를 못 찾았다고 중단' (Throws { Run } '*찾지 못했습니다*')
Check '실행 없음' (-not ($script:log -match 'activate'))

Write-Host '[7] export_po_items.ps1 구조'
$ps1 = Join-Path $PSScriptRoot 'export_po_items.ps1'
$errs = $null; $ast = [System.Management.Automation.Language.Parser]::ParseFile($ps1, [ref]$null, [ref]$errs)
Check '문법 오류 없음' ($errs.Count -eq 0)
$cmd = Get-Command $ps1
$sets = $cmd.ParameterSets
$run = $sets | Where-Object Name -eq 'Run'; $open = $sets | Where-Object Name -eq 'Open'
Check '기본은 Run 세트' ($run.IsDefault)
Check 'Run 세트: From/To 필수, CheckOnly·NoExport 있음, OpenOnly 없음' (
    ($run.Parameters | Where-Object Name -eq 'From').IsMandatory -and ($run.Parameters | Where-Object Name -eq 'To').IsMandatory -and
    ($run.Parameters.Name -contains 'CheckOnly') -and ($run.Parameters.Name -contains 'NoExport') -and -not ($run.Parameters.Name -contains 'OpenOnly'))
Check 'Open 세트: OpenOnly 필수, From/To 선택, CheckOnly 없음' (
    ($open.Parameters | Where-Object Name -eq 'OpenOnly').IsMandatory -and -not ($open.Parameters | Where-Object Name -eq 'From').IsMandatory -and
    -not ($open.Parameters.Name -contains 'CheckOnly'))
$src = Get-Content -Raw -Encoding UTF8 $ps1
Check '-CheckOnly는 Get-KsysForm(열지 않음)만 쓴다' ($src -match 'if \(\$CheckOnly\) \{ \$form = Get-KsysForm \$FORM_ID \}')
$mod = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\ksys.psm1')
$openCode = $mod.Substring($mod.IndexOf('function Find-KsysMenuItem'), $mod.IndexOf('function Find-ById') - $mod.IndexOf('function Find-KsysMenuItem'))
Check '열기 코드는 구매납품·저장·전표·삭제 컨트롤을 참조하지 않는다' (-not ($openCode -match 'JumpOutDelv|구매납품|Invoke-ById|btnSave|전표|삭제'))

Write-Host ("`n통과 {0}, 실패 {1}" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
