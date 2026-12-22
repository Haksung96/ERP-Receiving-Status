# Tests for the lunch runner pieces. K-System is NOT touched and the PC is NEVER locked (Notify/Lock are replaced).
#   powershell -ExecutionPolicy Bypass -File test_lunch.ps1
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\lunch.psm1') -Force
$script:fail = 0; $script:pass = 0
function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Host "  ok   $Name" } else { $script:fail++; Write-Host "  FAIL $Name" -ForegroundColor Red }
}
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('lunchtest_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $tmp | Out-Null

Write-Host '[1] projects.txt 읽기'
$f = Join-Path $tmp 'projects.txt'
[IO.File]::WriteAllText($f, "# 제목`r`n`r`n  P-1  `r`nP-2 # 설명`r`n   `r`n# P-3`r`nP-1`r`n`tP-4`r`n", (New-Object Text.UTF8Encoding $true))
$p = Read-ProjectList $f
Check '빈 줄·주석 무시, 중복 한 번, 공백 제거' (($p -join ',') -eq 'P-1,P-2,P-4')
[IO.File]::WriteAllText($f, "# 전부 주석`r`n`r`n", (New-Object Text.UTF8Encoding $true))
Check '비어 있으면 0개' (@(Read-ProjectList $f).Count -eq 0)
$threw = $false; try { Read-ProjectList (Join-Path $tmp 'none.txt') | Out-Null } catch { $threw = $true }
Check '파일이 없으면 오류' $threw

Write-Host '[1b] 프로젝트 필터 없음 / 기본 시작일'
Check '파일이 없으면 빈 목록(필터 없음), 오류 아님' (@(Get-LunchProjects (Join-Path $tmp 'none.txt')).Count -eq 0)
Check '주석만 있으면 빈 목록' (@(Get-LunchProjects $f).Count -eq 0)
[IO.File]::WriteAllText($f, "P-7`r`n", (New-Object Text.UTF8Encoding $true))
Check '번호가 있으면 그대로' ((@(Get-LunchProjects $f) -join ',') -eq 'P-7')
Check '기본 시작일: 작년 1월 1일과 18개월 전 중 이른 날(해가 바뀌어도 전년도 미결 유지)' ((Get-LunchDefaultFrom ([datetime]'2026-12-22')) -eq '2025-01-01' -and
    (Get-LunchDefaultFrom ([datetime]'2027-01-02')) -eq '2025-07-02' -and (Get-LunchDefaultFrom ([datetime]'2027-08-05')) -eq '2026-01-01')
$sf = Join-Path $tmp 'last_state.json'
$putState = { param($d) [IO.File]::WriteAllText($sf, "{`"version`": 2, `"oldest_open_po_date`": `"$d`", `"items`": {`"a`": {`"oldest_open_po_date`": `"2001-01-01`"}}}", (New-Object Text.UTF8Encoding $false)) }
& $putState '2024-03-10'
Check '더 오래된 미결 발주가 있으면 그 7일 전부터' ((Get-LunchDefaultFrom ([datetime]'2026-12-22') $sf) -eq '2024-03-03')
& $putState '2026-11-24'
Check '미결 발주가 최근이면 기본 범위 유지' ((Get-LunchDefaultFrom ([datetime]'2026-12-22') $sf) -eq '2025-01-01')
$same = $true
foreach ($bad in '', 'abc', '2026-02-30', '1026-01-01') { & $putState $bad; $same = $same -and ((Get-LunchDefaultFrom ([datetime]'2026-12-22') $sf) -eq '2025-01-01') }
Check '상태의 날짜가 비었거나 이상하면 무시' ($same -and (Get-LunchDefaultFrom ([datetime]'2026-12-22') (Join-Path $tmp 'nofile.json')) -eq '2025-01-01')

Write-Host '[2] 실행 흐름: 잠금과 로그'
$script:events = New-Object System.Collections.Generic.List[string]
$notify = { param($k, $w) $script:events.Add("notify:${k}:${w}") }
$lock = { $script:events.Add('LOCK') }
function Flow([scriptblock]$Steps, [switch]$NoLock) {
    $script:events.Clear()
    $log = Join-Path $tmp 'sub\last_run.log'
    if (Test-Path $log) { Remove-Item $log }
    $script:ok = Invoke-LunchFlow -Steps $Steps -LogPath $log -NoLock:$NoLock -LockDelaySec 0 -Notify $notify -Lock $lock
    $script:logText = if (Test-Path $log) { [IO.File]::ReadAllText($log, [Text.Encoding]::UTF8) } else { '' }
}
Flow { param($l) $l.Add('작업 완료') }
Check '성공: true' ($script:ok -eq $true)
Check '성공: 시작·끝 알림 후 잠금 (순서)' (($script:events -join ',') -eq 'notify:start:True,notify:end:True,LOCK')
Check '성공: 로그에 내용과 성공 표시' ($script:logText -match '작업 완료' -and $script:logText -match '끝 \(성공\)')
Flow { param($l) $l.Add('작업 완료') } -NoLock
Check '-NoLock 성공: 잠금 안 함' ($script:ok -eq $true -and -not ($script:events -contains 'LOCK'))
Check '-NoLock: 알림은 잠금 안 함을 알림' ($script:events -contains 'notify:end:False')
Flow { param($l) $l.Add('1단계'); throw '조회 후 K-System 메시지가 떴습니다' }
Check '실패: false' ($script:ok -eq $false)
Check '실패: 오류가 로그에 기록되고 그 뒤에 잠금' ($script:logText -match '실패: 조회 후 K-System 메시지' -and $script:logText -match '1단계' -and
    ($script:events -join ',') -eq 'notify:start:True,notify:fail:True,LOCK')
Flow { throw '실패' } -NoLock
Check '-NoLock 실패: 로그만 쓰고 잠금 안 함' ($script:ok -eq $false -and -not ($script:events -contains 'LOCK') -and $script:logText -match '끝 \(실패\)')
$script:events.Clear()
$script:ok = Invoke-LunchFlow -Steps { param($l) } -LogPath (Join-Path $tmp 'l2.log') -LockDelaySec 0 -Notify { throw '토스트 실패' } -Lock $lock
Check '알림이 실패해도 작업과 잠금은 진행' ($script:ok -eq $true -and ($script:events -contains 'LOCK'))

Write-Host '[3] 파일 규칙'
$cmdBytes = [IO.File]::ReadAllBytes((Join-Path $PSScriptRoot 'run_lunch.cmd'))
Check 'run_lunch.cmd는 ASCII만' (-not ($cmdBytes | Where-Object { $_ -gt 127 }))
$cmdText = [Text.Encoding]::ASCII.GetString($cmdBytes)
Check 'run_lunch.cmd: CRLF, @echo off 다음 줄 chcp 949' ($cmdText -match "^@echo off\r\nchcp 949 > nul\r\n" -and -not ($cmdText -match "[^\r]\n"))
Check 'run_lunch.cmd가 run_lunch.ps1과 인자(%*)를 넘긴다' ($cmdText -match 'run_lunch\.ps1" %\*')
foreach ($n in 'run_lunch.ps1', 'lunch_notice.ps1', 'rpa\lunch.psm1', 'test_lunch.ps1') {
    $b = [IO.File]::ReadAllBytes((Join-Path $PSScriptRoot $n))
    Check "$n : UTF-8 BOM" ($b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)
    $errs = $null; [void][System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot $n), [ref]$null, [ref]$errs)
    Check "$n : 문법 오류 없음" ($errs.Count -eq 0)
}
$run = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'run_lunch.ps1')
Check 'NoLock이 Invoke-LunchFlow에 전달된다' ($run -match 'Invoke-LunchFlow -NoLock:\$NoLock')
$code = ($run -split "`n" | Where-Object { $_.TrimStart() -notlike '#*' }) -join "`n"
Check 'run_lunch.ps1은 K-System 쓰기 컨트롤을 직접 다루지 않는다(주석 제외)' (-not ($code -match 'JumpOutDelv|구매납품|btnSave|삭제|전표|Invoke-ById'))
Check '발주담당자 기본값 이학성' ($run -match "\`$Emp = '이학성'")
Check '잠금 명령은 LockWorkStation 하나' ((Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\lunch.psm1')) -match 'rundll32\.exe user32\.dll,LockWorkStation')

Write-Host '[3] Slack 게시 명령 만들기 (가짜 orca, 실제 게시 없음)'
$pf = Join-Path $tmp 'slack_channel.txt'
[IO.File]::WriteAllText($pf, "# 주석`r`n`r`nslack:T0CVA2SERRN:C0CU9EW4VK5  # 채널`r`n", (New-Object Text.UTF8Encoding $true))
Check '채널 ref는 주석·빈 줄을 건너뛰고 읽음' ((Read-SlackPlace $pf) -eq 'slack:T0CVA2SERRN:C0CU9EW4VK5')
$real = Read-SlackPlace (Join-Path $PSScriptRoot 'slack_channel.txt')
Check '실제 slack_channel.txt의 ref' ($real -eq 'slack:T0CVA2SERRN:C0CU9EW4VK5')
$threw = $false; try { Read-SlackPlace (Join-Path $tmp 'nope.txt') | Out-Null } catch { $threw = $true }
Check '설정 파일이 없으면 오류' $threw
[IO.File]::WriteAllText($pf, "# 없음`r`n", (New-Object Text.UTF8Encoding $true))
$threw = $false; try { Read-SlackPlace $pf | Out-Null } catch { $threw = $true }
Check 'ref가 비어 있으면 오류' $threw
[IO.File]::WriteAllText($pf, "아무말`r`n", (New-Object Text.UTF8Encoding $true))
$threw = $false; try { Read-SlackPlace $pf | Out-Null } catch { $threw = $true }
Check '형식이 이상하면 오류' $threw

$script:calls = New-Object System.Collections.Generic.List[string]
$script:codes = @{}
$runner = { param($CliArgs) $script:calls.Add(($CliArgs -join ' ')); $k = $CliArgs[1]; $c = if ($script:codes.ContainsKey($k)) { $script:codes[$k] } else { 0 }
    [pscustomobject]@{ Code = $c; Output = "out-$k" } }
$script:committed = 0
$commit = { $script:committed++ }
$place = 'slack:T0CVA2SERRN:C0CU9EW4VK5'
$r = Invoke-LunchSlackPost -Place $place -TextFiles @('C:\o\a_1of2.txt', 'C:\o\a_2of2.txt') -Xlsx 'C:\o\a.xlsx' -Runner $runner -Commit $commit
Check '글마다 slack post --text-file, 마지막에 slack attach --file' (($script:calls -join '|') -eq ("slack post $place --text-file C:\o\a_1of2.txt|slack post $place --text-file C:\o\a_2of2.txt|slack attach $place --file C:\o\a.xlsx --text 입고현황 상세(품목별) 엑셀"))
Check '모두 성공하면 확정 실행' ($r.Posted -and $r.Committed -and $script:committed -eq 1)

$script:calls.Clear(); $script:committed = 0; $script:codes = @{ post = 1 }
$r = Invoke-LunchSlackPost -Place $place -TextFiles @('a.txt', 'b.txt') -Xlsx 'a.xlsx' -Runner $runner -Commit $commit
Check '글 게시가 실패하면 첨부·확정 없이 멈춤' (-not $r.Posted -and $script:calls.Count -eq 1 -and $script:committed -eq 0 -and $r.Message -like '*post(a.txt)*실패*확정하지 않았습니다*')

$script:calls.Clear(); $script:codes = @{ attach = 1 }
$r = Invoke-LunchSlackPost -Place $place -TextFiles @('a.txt') -Xlsx 'a.xlsx' -Runner $runner -Commit $commit
Check '첨부가 실패하면 확정하지 않음' (-not $r.Posted -and $script:committed -eq 0 -and $script:calls.Count -eq 2 -and $r.Message -like '*attach(a.xlsx)*')

$r = Invoke-LunchSlackPost -Place $place -TextFiles @() -Xlsx 'a.xlsx' -Runner $runner -Commit $commit
Check '글 파일이 없으면 아무것도 게시하지 않음' (-not $r.Posted -and $script:committed -eq 0)

$src = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'run_lunch.ps1')
Check 'run_lunch: -Post 기본 꺼짐, 채널 설정은 K-System 작업 전에 읽음' ($src -match '\[switch\]\$Post' -and $src.IndexOf('Read-SlackPlace') -lt $src.IndexOf('& $export'))
Check 'run_lunch: 확정은 Invoke-LunchSlackPost -Commit 안에서만' ($src -match 'Invoke-LunchSlackPost[^\n]*-Commit \$commit' -and ([regex]::Matches($src, '--commit-state')).Count -ge 1)

Remove-Item -Recurse -Force $tmp
Write-Host ("`n통과 {0}, 실패 {1}" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
