# Tests for the run_lunch.ps1 safety pieces found in the review of 2026-12-22. K-System is NOT touched, the PC is NOT locked
# and the real webhook URL is NOT read: the whole flow runs in a temp copy with a fake export script and a local server.
#   powershell -ExecutionPolicy Bypass -File test_run_flow.ps1
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\ksys.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'rpa\lunch.psm1') -Force
$script:fail = 0; $script:pass = 0
function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Host "  ok   $Name" } else { $script:fail++; Write-Host "  FAIL $Name" -ForegroundColor Red }
}
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('flowtest_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $tmp | Out-Null
$utf8 = New-Object Text.UTF8Encoding $true

Write-Host '[1] 네이티브 명령: 종료 코드로만 판단'
$py = Join-Path $tmp 'w.py'
[IO.File]::WriteAllText($py, "import sys, warnings`nwarnings.warn('경고 한 줄')`nprint('결과')`nprint('둘째 오류 줄', file=sys.stderr)`nsys.exit(int(sys.argv[1]))`n", (New-Object Text.UTF8Encoding $false))
$r = Invoke-Native 'py' @('-3', $py, '0')
Check 'stderr가 있어도 종료 코드 0이면 예외 없이 성공' ($r.Code -eq 0 -and ($r.Out -join '') -eq '결과')
Check 'stderr 전체를 줄마다 돌려줌(한글 유지)' (($r.Err -join "`n") -match '경고 한 줄' -and ($r.Err -join "`n") -match '둘째 오류 줄')
Check '종료 코드가 0이 아니면 그대로 알림' ((Invoke-Native 'py' @('-3', $py, '3')).Code -eq 3)
Check '호출한 쪽의 ErrorActionPreference는 그대로' ($ErrorActionPreference -eq 'Stop')

Write-Host '[2] 중복 실행 잠금'
$name = 'Local\ErpLunchTest_' + [guid]::NewGuid().ToString('N')
$try = "Import-Module '$(Join-Path $PSScriptRoot 'rpa\lunch.psm1')'; if (Enter-LunchMutex '$name') { 'GOT' } else { 'BUSY' }"
$enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($try))
$m = Enter-LunchMutex $name
Check '첫 실행은 잠금을 얻음' ($null -ne $m)
Check '두 번째 실행(다른 프로세스)은 얻지 못함' ((& powershell.exe -NoProfile -ExecutionPolicy Bypass -EncodedCommand $enc) -contains 'BUSY')
$m.ReleaseMutex(); $m.Dispose()
Check '끝나면 다시 얻을 수 있음' ((& powershell.exe -NoProfile -ExecutionPolicy Bypass -EncodedCommand $enc) -contains 'GOT')

Write-Host '[3] 확인 버튼은 혼자 보일 때만'
$b = { param($c, $v = $true) [pscustomobject]@{ Caption = $c; Visible = $v } }
Check '[확인] 하나 + 숨은 아니오: 누름' ((Get-SoleConfirmIndex @((& $b '아니오' $false), (& $b '확인'))) -eq 1)
Check '[확인]+[취소]: 누르지 않음' ((Get-SoleConfirmIndex @((& $b '확인'), (& $b '취소'))) -eq -1)
Check '[확인]+[아니오]: 누르지 않음' ((Get-SoleConfirmIndex @((& $b '확인'), (& $b '아니오'))) -eq -1)
Check '이름 없는 버튼이 하나 더 보여도 누르지 않음' ((Get-SoleConfirmIndex @((& $b '확인'), (& $b ''))) -eq -1)
Check '[예] 하나, 보이는 버튼 없음, 버튼 0개: 누르지 않음' ((Get-SoleConfirmIndex @(& $b '예')) -eq -1 -and (Get-SoleConfirmIndex @(& $b '확인' $false)) -eq -1 -and (Get-SoleConfirmIndex @()) -eq -1)

Write-Host '[4] 오래된 파일 정리'
$root = Join-Path $tmp 'clean'
$now = [datetime]'2026-12-22 12:00'
function Put([string]$Rel, [int]$AgeDays, [switch]$Dir) {
    $p = Join-Path $root $Rel
    New-Item -ItemType Directory -Force (Split-Path $p -Parent) | Out-Null
    if ($Dir) { New-Item -ItemType Directory -Force $p | Out-Null; [IO.File]::WriteAllText((Join-Path $p 'x.xlsx'), 'x') } else { [IO.File]::WriteAllText($p, 'x') }
    (Get-Item -LiteralPath $p).LastWriteTime = $now.AddDays(-$AgeDays)
}
$goneExp = '출력\export_menu_1.png', '출력\front_dump.txt', '출력\점심_입고현황_20261101_1200.xlsx', '출력\점심_입고현황_20261101_1200_슬랙용.txt', '출력\logs\lunch_20261101_120000.log', 'input\Excel_20261101120000.xlsx'
Put '출력\export_menu_1.png' 8; Put '출력\front_dump.txt' 8; Put '출력\export_dump.txt' 6
Put '출력\점심_입고현황_20261101_1200.xlsx' 31; Put '출력\점심_입고현황_20261101_1200_슬랙용.txt' 31; Put '출력\점심_입고현황_20261201_1200.xlsx' 29
Put '출력\logs\lunch_20261101_120000.log' 31; Put '출력\last_run.log' 90; Put '출력\내 메모.txt' 90
Put 'input\Excel_20261101120000.xlsx' 31; Put 'input\lunch_20261101_120000' 31 -Dir; Put 'input\lunch_20261201_120000' 5 -Dir; Put 'input\보관' 90 -Dir
Put 'state\last_state.json' 400; Put 'state\backup\last_state_20250101_120000.json' 400; Put 'webhook_url.txt' 400
$d = Remove-LunchOldFiles $root $now
Check '7일 지난 사진·덤프, 30일 지난 보고서·로그·내보낸 엑셀 삭제' (-not ($goneExp | Where-Object { Test-Path -LiteralPath (Join-Path $root $_) }) -and -not (Test-Path (Join-Path $root 'input\lunch_20261101_120000')))
Check '기한 전 파일, 모르는 이름, last_run.log는 유지' (-not ('출력\export_dump.txt', '출력\점심_입고현황_20261201_1200.xlsx', '출력\last_run.log', '출력\내 메모.txt', 'input\lunch_20261201_120000\x.xlsx', 'input\보관\x.xlsx' | Where-Object { -not (Test-Path -LiteralPath (Join-Path $root $_)) }))
Check 'state와 backup, 설정 파일은 절대 지우지 않음' (-not ('state\last_state.json', 'state\backup\last_state_20250101_120000.json', 'webhook_url.txt' | Where-Object { -not (Test-Path (Join-Path $root $_)) }))
Check '지운 이름을 돌려줌' ($d.Count -eq 7)

Write-Host '[5] 남은 pending 경고'
$st = Join-Path $tmp 'st'; New-Item -ItemType Directory $st | Out-Null
Check '없으면 경고 없음' ((Get-PendingWarning $st) -eq '')
[IO.File]::WriteAllText((Join-Path $st 'last_state.json'), '{"run_at": "2026-12-22 12:30:00", "items": {}}')
[IO.File]::WriteAllText((Join-Path $st 'pending_state.json'), '{"stamp": "S1", "run_at": "2026-12-21 12:30:00", "items": {}}')
$wtext = Get-PendingWarning $st
Check '마지막 확정보다 오래된 pending: 경고에 stamp와 사유' ($wtext -match 'S1' -and $wtext -match '오래된 상태')
[IO.File]::WriteAllText((Join-Path $st 'pending_state.json'), '{"stamp": "S2", "run_at": "2026-12-23 12:30:00", "items": {}}')
Check '확정되지 않은 최근 pending도 경고' ((Get-PendingWarning $st) -match 'S2' -and (Get-PendingWarning $st) -notmatch '오래된 상태')

Write-Host '[6] 실패 본문에는 고정 문구만'
foreach ($s in 'export', 'report', 'webhook') {
    $o = New-LunchFailBody $s 'ST' | ConvertFrom-Json
    Check "단계 $s" ($o.source -eq 'lunch' -and $o.status -eq 'fail' -and $o.stage -eq $s -and $o.stamp -eq 'ST' -and $o.message -match '실패' -and @($o.PSObject.Properties).Count -eq 5)
}

Write-Host '[7] 전체 흐름 (임시 복사본, 가짜 내보내기, 로컬 서버)'
$proj = Join-Path $tmp 'proj'
New-Item -ItemType Directory (Join-Path $proj 'rpa') | Out-Null
foreach ($f in 'run_lunch.ps1', 'lunch_report.py', 'receipt_status.py', 'state_store.py', 'rpa\lunch.psm1') { Copy-Item (Join-Path $PSScriptRoot $f) (Join-Path $proj $f) }
[IO.File]::WriteAllText((Join-Path $proj 'lunch_notice.ps1'), 'param([string]$Kind, [int]$WillLock) [IO.File]::AppendAllText((Join-Path $PSScriptRoot ''notice.txt''), "$Kind;")', $utf8)
[IO.File]::WriteAllText((Join-Path $proj 'mk.py'), @'
import sys
from openpyxl import Workbook
wb = Workbook(); ws = wb.active
ws.append("발주일 납품예정일 납품일 입고진행상태 발주번호 프로젝트번호 발주품번 발주품명 중단 발주수량 납품수량 미납수량".split())
ws.append([sys.argv[2], "2099-01-01", "", "미입고", "PO1", "P-1", "N1", "SECRETITEM", "FALSE", 10, 0, 10])
wb.save(sys.argv[1])
'@, (New-Object Text.UTF8Encoding $false))
# fake export: MODE file says what happens; the 발주일 written is the requested start date
[IO.File]::WriteAllText((Join-Path $proj 'export_po_items.ps1'), @'
param([string]$From, [string]$To, [string]$Emp, [string]$PjtNo, [string]$OutDir, [switch]$NoMenuDoubleClick)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutDir | Out-Null
Write-Host '조회 대기: Stable (가짜)'
$mode = Get-Content (Join-Path $PSScriptRoot 'MODE')
if ($mode -eq 'slow') { Start-Sleep -Seconds 6 }
if ($mode -eq 'fail') { throw 'SECRETITEM 화면 오류' }
$d = if ($mode -eq 'range') { '2001-01-01' } else { $From }
& py -3 (Join-Path $PSScriptRoot 'mk.py') (Join-Path $OutDir 'Excel_1.xlsx') $d
'@, $utf8)
$listener = $null
foreach ($n in 1..20) {
    $port = Get-Random -Minimum 20000 -Maximum 60000
    $l = New-Object System.Net.HttpListener
    $l.Prefixes.Add("http://127.0.0.1:$port/")
    try { $l.Start(); $listener = $l; break } catch { $l.Close() }
}
$got = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
$ctl = [hashtable]::Synchronized(@{ Status = 200 })
$ps = [powershell]::Create()
[void]$ps.AddScript({ param($l, $got, $ctl)
    while ($l.IsListening) {
        try { $c = $l.GetContext() } catch { break }
        [void]$got.Add((New-Object IO.StreamReader($c.Request.InputStream, [Text.Encoding]::UTF8)).ReadToEnd())
        $c.Response.StatusCode = $ctl.Status; $c.Response.Close()
    } }).AddArgument($listener).AddArgument($got).AddArgument($ctl)
[void]$ps.BeginInvoke()
[IO.File]::WriteAllText((Join-Path $proj 'webhook_url.txt'), "http://127.0.0.1:$port/hook/SECRETTOKEN`r`n", $utf8)
# the copy gets its own mutex name so that a real run on this PC is neither blocked nor blocking
$lm = Join-Path $proj 'rpa\lunch.psm1'
[IO.File]::WriteAllText($lm, [IO.File]::ReadAllText($lm).Replace('Local\ErpLunchReceiptRun', $name), $utf8)
function RunFlow([string]$Mode, [string[]]$More = @()) {
    [IO.File]::WriteAllText((Join-Path $proj 'MODE'), $Mode)
    $got.Clear()
    $script:o = (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $proj 'run_lunch.ps1') -NoLock @More) -join "`n"
    $script:rc = $LASTEXITCODE
    $script:lg = [IO.File]::ReadAllText((Join-Path $proj '출력\last_run.log'), [Text.Encoding]::UTF8)
}
RunFlow 'ok'
$j = if ($got.Count) { $got[0] | ConvertFrom-Json }
Check '성공: 코드 0, status=ok 한 번' ($rc -eq 0 -and $got.Count -eq 1 -and $j.status -eq 'ok')
Check '성공: 파일 이름과 웹훅의 stamp가 같음' ($j.stamp -match '^\d{8}_\d{6}$' -and (Test-Path (Join-Path $proj "출력\점심_입고현황_$($j.stamp).xlsx")) -and (Test-Path (Join-Path $proj "출력\logs\lunch_$($j.stamp).log")))
Check '내보내기 화면 출력이 로그에 남음' ($lg -match '조회 대기: Stable \(가짜\)')
RunFlow 'ok'
$j2 = $got[0] | ConvertFrom-Json
$pend = Join-Path $proj 'state\pending_state.json'
Check '두 번째 실행의 pending stamp = 웹훅 stamp' ((Read-StateField $pend 'stamp') -eq $j2.stamp -and $j2.stamp -ne $j.stamp)
Check '날짜별 로그가 실행마다 쌓임' (@(Get-ChildItem (Join-Path $proj '출력\logs')).Count -eq 2)
$c = Invoke-Native 'py' @('-3', (Join-Path $proj 'lunch_report.py'), '--commit-state', '--stamp', $j.stamp)
Check '게시한 것과 다른 stamp로는 확정되지 않음' ($c.Code -eq 2 -and (Test-Path $pend))
RunFlow 'fail'
$j = $got[0] | ConvertFrom-Json
Check '내보내기 실패: 코드 1, fail/export, 업무 자료 없음' ($rc -eq 1 -and $got.Count -eq 1 -and $j.status -eq 'fail' -and $j.stage -eq 'export' -and $got[0] -notmatch 'SECRETITEM')
Check '실패 원인은 PC 로그에만, 주소는 어디에도 없음' ($lg -match 'SECRETITEM 화면 오류' -and "$lg$o" -notmatch 'SECRETTOKEN')
Check '지난 pending이 남아 있다고 경고' ($lg -match '확정되지 않은 채' -and $lg -match $j2.stamp)
RunFlow 'range'
$j = $got[0] | ConvertFrom-Json
Check '조회 범위 밖 결과: fail/report, 파이썬 오류가 로그에' ($rc -eq 1 -and $j.stage -eq 'report' -and $lg -match '밖인 행이 1개')
$ctl.Status = 500
RunFlow 'ok'
Check '웹훅 실패: 코드 1, 마지막에 fail/webhook을 시도하고 보고서는 남음' ($rc -eq 1 -and (($got[$got.Count - 1] | ConvertFrom-Json).stage) -eq 'webhook' -and $lg -match '게시 요청이 실패')
$ctl.Status = 200
RunFlow 'fail' @('-NoWebhook')
Check '-NoWebhook이면 실패도 보내지 않음' ($rc -eq 1 -and $got.Count -eq 0)
# -Post with a fake orca first in PATH (the place is a fake too)
$bin = Join-Path $tmp 'bin'; New-Item -ItemType Directory $bin | Out-Null
[IO.File]::WriteAllText((Join-Path $bin 'orca.cmd'), "@echo off`r`necho %1 %2 >> `"%~dp0calls.txt`"`r`necho warn 1>&2`r`nexit /b 0`r`n", [Text.Encoding]::ASCII)
[IO.File]::WriteAllText((Join-Path $proj 'slack_channel.txt'), 'slack:TFAKE:CFAKE', $utf8)
$path = $env:PATH; $env:PATH = "$bin;$path"
if ((Get-Command orca).Source -eq (Join-Path $bin 'orca.cmd')) {
    RunFlow 'ok' @('-Post')
    $lastStamp = Read-StateField (Join-Path $proj 'state\last_state.json') 'stamp'
    Check '-Post: 글·첨부 뒤 그 실행의 stamp로 확정, 웹훅 없음' ($rc -eq 0 -and $got.Count -eq 0 -and -not (Test-Path $pend) -and $lg -match "logs|$lastStamp" -and (Test-Path (Join-Path $proj "출력\logs\lunch_$lastStamp.log")) -and @(Get-Content (Join-Path $bin 'calls.txt')).Count -eq 2)
} else { Check '가짜 orca가 PATH 맨 앞에 있어야 함' $false }
$env:PATH = $path
[IO.File]::WriteAllText((Join-Path $proj 'MODE'), 'slow'); $got.Clear()
$first = Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$(Join-Path $proj 'run_lunch.ps1')`"", '-NoLock'
$null = $first.Handle
Start-Sleep -Seconds 4
$o = (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $proj 'run_lunch.ps1') -NoLock) -join ' '
Check '실행 중에 또 누르면 코드 2로 바로 끝나고 웹훅도 없음' ($LASTEXITCODE -eq 2 -and $o -match '이미 실행 중' -and $got.Count -eq 0)
[void]$first.WaitForExit(60000)
Check '먼저 시작한 실행은 정상으로 끝남' ($first.ExitCode -eq 0 -and $got.Count -eq 1)
Start-Sleep -Milliseconds 1500
Check '이미 실행 중 알림' ([IO.File]::ReadAllText((Join-Path $proj 'notice.txt')) -match 'busy;')
$listener.Stop(); $listener.Close(); $ps.Dispose()

Write-Host '[8] 소스 규칙'
$exp = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'export_po_items.ps1')
Check '조회 Timeout은 실패' ($exp -match "Reason -eq 'Timeout'\) \{ throw")
Check '메뉴 사진은 성공하면 지움(두 저장 경로 모두)' ([regex]::Matches($exp, '& \$dropShots').Count -eq 2)
$ks = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\ksys.psm1')
Check '쓰지 않는 누르기 함수가 없음' ($ks -notmatch 'Resolve-NoSavePrompt|Invoke-ButtonByText|Set-ComboItem|Get-CellTextByClick')
Check 'dump_ui.ps1은 같은 폴더의 rpa를 읽음' ((Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'dump_ui.ps1')) -match "Join-Path \`$PSScriptRoot 'rpa\\ksys\.psm1'")
foreach ($f in Get-ChildItem $PSScriptRoot, (Join-Path $PSScriptRoot 'rpa') -File | Where-Object { $_.Extension -in '.ps1', '.psm1' }) {
    $errs = $null; [void][System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$errs)
    $raw = [IO.File]::ReadAllBytes($f.FullName)
    if ($errs.Count -or $raw[0] -ne 0xEF -or $raw[1] -ne 0xBB) { Check "$($f.Name): 문법과 UTF-8 BOM" $false }
}
$cs = [IO.File]::ReadAllBytes((Join-Path $PSScriptRoot 'commit_state.cmd'))
Check 'commit_state.cmd: ASCII, stamp를 넘김' (-not ($cs | Where-Object { $_ -gt 127 }) -and [Text.Encoding]::ASCII.GetString($cs) -match '--commit-state --stamp %\*')

Remove-Item -Recurse -Force $tmp
Write-Host ("`n통과 {0}, 실패 {1}" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
exit 0
