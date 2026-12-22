# Tests for the webhook trigger and make_shortcut.ps1. The real webhook URL is never read or called:
# a local HttpListener on 127.0.0.1 and mocked senders are used. Nothing is posted anywhere.
#   powershell -ExecutionPolicy Bypass -File test_webhook.ps1
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\lunch.psm1') -Force
$script:fail = 0; $script:pass = 0
function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Host "  ok   $Name" } else { $script:fail++; Write-Host "  FAIL $Name" -ForegroundColor Red }
}
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('whtest_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $tmp | Out-Null
$utf8 = New-Object Text.UTF8Encoding $true
$SECRET = 'https://example.invalid/hooks/SECRETTOKEN123'

Write-Host '[1] webhook_url.txt 읽기'
$f = Join-Path $tmp 'webhook_url.txt'
Check '파일이 없으면 $null' ($null -eq (Read-WebhookUrl (Join-Path $tmp 'none.txt')))
[IO.File]::WriteAllText($f, "# 주석`r`n`r\n", $utf8)
Check '주석만 있으면 $null' ($null -eq (Read-WebhookUrl $f))
[IO.File]::WriteAllText($f, "# 비밀`r`n  $SECRET  `r`n", $utf8)
Check '주석·공백을 건너뛰고 주소를 읽음' ((Read-WebhookUrl $f) -eq $SECRET)
[IO.File]::WriteAllText($f, "그냥 글자`r`n", $utf8)
Check 'http(s) 주소가 아니면 $null' ($null -eq (Read-WebhookUrl $f))

Write-Host '[2] 본문(JSON)'
$j = New-LunchWebhookBody @('C:\o\점심_입고현황_20261222_1230_슬랙용.txt') 'C:\o\점심_입고현황_20261222_1230.xlsx'
$o = $j | ConvertFrom-Json
Check '본문: source, stamp, files' ($o.source -eq 'lunch' -and $o.status -eq 'ok' -and $o.stamp -eq '20261222_1230' -and $o.files.Count -eq 2 -and $o.files[0] -eq '점심_입고현황_20261222_1230_슬랙용.txt' -and $o.files[1] -eq '점심_입고현황_20261222_1230.xlsx')
Check '본문에 경로가 없고 한 줄' ($j -notmatch 'C:' -and $j -notmatch "`n")
$j2 = New-LunchWebhookBody @('a_1of2.txt', 'a_2of2.txt') 'x.xlsx'
Check '나뉜 글이면 파일 이름이 모두 들어감' ((($j2 | ConvertFrom-Json).files).Count -eq 3)

Write-Host '[3] 보내기: 재시도, 비밀 가리기 (가짜 전송기)'
$script:n = 0; $script:seen = @()
$sender = { param($u, $b, $t) $script:n++; $script:seen += "$t"; if ($script:n -lt 3) { throw "연결 실패: $u" } else { 200 } }
$pause = { param($ms) }
$r = Send-LunchWebhook -Url $SECRET -Json $j -Sender $sender -Pause $pause
Check '두 번 실패 뒤 3번째 시도에서 성공(재시도 2번)' ($r.Ok -and $r.Tries -eq 3 -and $script:n -eq 3)
Check '제한 시간 20초를 전송기에 넘김' (($script:seen | Select-Object -Unique) -eq '20')
$script:n = 0
$r = Send-LunchWebhook -Url $SECRET -Json $j -Sender { param($u, $b, $t) $script:n++; throw "원격 서버 오류 $u" } -Pause $pause
Check '계속 실패하면 3번만 시도하고 실패 보고' (-not $r.Ok -and $script:n -eq 3)
Check '실패 메시지에 주소가 없음(webhook://...로 가림)' ($r.Message -notmatch 'SECRETTOKEN' -and $r.Message -match 'webhook://\.\.\.')
$r = Send-LunchWebhook -Url $SECRET -Json $j -Sender { param($u, $b, $t) 500 } -Pause $pause
Check '2xx가 아닌 응답은 실패' (-not $r.Ok -and $r.Message -match 'HTTP 500')
$r = Send-LunchWebhook -Url $SECRET -Json $j -Sender { param($u, $b, $t) 204 } -Pause $pause
Check '204도 성공' ($r.Ok -and $r.Tries -eq 1)

Write-Host '[4] 로컬 HTTP 서버로 실제 POST (Invoke-WebRequest)'
$port = 0
$listener = $null
foreach ($try in 1..20) {
    $port = Get-Random -Minimum 20000 -Maximum 60000
    $l = New-Object System.Net.HttpListener
    $l.Prefixes.Add("http://127.0.0.1:$port/")
    try { $l.Start(); $listener = $l; break } catch { $l.Close() }
}
if (-not $listener) { Write-Host '  (로컬 서버를 열 수 없어 건너뜀)'; $listener = $null }
else {
    $ps = [powershell]::Create()
    [void]$ps.AddScript({
        param($l, $n)
        $got = @()
        for ($i = 1; $i -le $n; $i++) {
            $c = $l.GetContext()
            $sr = New-Object IO.StreamReader($c.Request.InputStream, [Text.Encoding]::UTF8)
            $got += [pscustomobject]@{ Method = $c.Request.HttpMethod; Type = $c.Request.ContentType; Body = $sr.ReadToEnd() }
            $c.Response.StatusCode = $(if ($i -eq 1) { 500 } else { 200 })
            $c.Response.Close()
        }
        $got
    }).AddArgument($listener).AddArgument(2)
    $async = $ps.BeginInvoke()
    $url = "http://127.0.0.1:$port/hook/SECRETTOKEN123"
    $r = Send-LunchWebhook -Url $url -Json $j -RetryWaitMs 50
    $got = $ps.EndInvoke($async)
    $listener.Stop(); $listener.Close(); $ps.Dispose()
    Check '첫 응답 500이면 다시 보내 2번째에 성공' ($r.Ok -and $r.Tries -eq 2)
    Check 'POST, application/json, UTF-8 본문이 그대로 도착' (@($got).Count -eq 2 -and $got[1].Method -eq 'POST' -and $got[1].Type -like 'application/json*' -and $got[1].Body -eq $j)
    Check '한글 파일 이름이 깨지지 않고 도착' ((($got[1].Body | ConvertFrom-Json).files[0]) -eq '점심_입고현황_20261222_1230_슬랙용.txt')
    Check '성공 메시지에 주소 없음' ($r.Message -notmatch 'SECRETTOKEN')
}

Write-Host '[5] Invoke-LunchWebhook: 로그에 주소가 없고 절대 예외를 던지지 않음'
$log = New-Object System.Collections.Generic.List[string]
$res = Invoke-LunchWebhook -UrlFile (Join-Path $tmp 'none.txt') -TextFiles @('a.txt') -Xlsx 'a.xlsx' -Log $log
Check '파일이 없으면 건너뛰고 한국어로 안내' ($res.Skipped -and -not $res.Ok -and $log[0] -like '*webhook_url.txt가 없거나 비어 있어 Slack 게시를 자동으로 시작하지 않습니다*')
[IO.File]::WriteAllText($f, "$SECRET`r`n", $utf8)
$log.Clear()
$res = Invoke-LunchWebhook -UrlFile $f -TextFiles @('a.txt') -Xlsx '점심_입고현황_S.xlsx' -Log $log -Sender { param($u, $b, $t) 200 } -Pause $pause
Check '성공은 로그에 남고 주소는 가려짐' ($res.Ok -and $log.Count -eq 1 -and $log[0] -match 'webhook://\.\.\.' -and $log[0] -notmatch 'SECRETTOKEN' -and $log[0] -notmatch 'example.invalid')
$log.Clear()
$res = Invoke-LunchWebhook -UrlFile $f -TextFiles @('a.txt') -Xlsx 'a.xlsx' -Log $log -Sender { param($u, $b, $t) throw "boom $u" } -Pause $pause
Check '실패해도 예외 없이 로그만 남기고 주소는 가려짐' (-not $res.Ok -and -not $res.Skipped -and $log.Count -eq 1 -and $log[0] -like '*실패*' -and ($log -join '') -notmatch 'SECRETTOKEN')

Write-Host '[6] run_lunch.ps1 순서와 비밀 보호'
$src = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'run_lunch.ps1')
$iReport = $src.IndexOf("'--manifest'"); $iHook = $src.IndexOf('Invoke-LunchWebhook')
Check '웹훅 호출은 보고서 생성 뒤(실패한 실행에서는 도달하지 않음)' ($iReport -gt 0 -and $iHook -gt $iReport)
Check '웹훅은 Steps 안(끝 알림·잠금보다 앞): Invoke-LunchFlow가 잠금을 맡음' ($src.IndexOf('Invoke-LunchFlow') -lt $iHook)
Check '-Post 기본 꺼짐 유지, -NoWebhook 있음' ($src -match '\[switch\]\$Post' -and $src -match '\[switch\]\$NoWebhook')
Check '주소 변수를 출력하거나 로그에 쓰지 않음' ($src -notmatch '\$url|Write-Host[^\n]*\$wh\.Url')
$mod = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\lunch.psm1')
Check '모듈의 로그 문장은 $url을 직접 쓰지 않음' (-not ($mod -match '\$Log\.Add\([^\n]*\$url'))
$gi = Get-Content -Raw (Join-Path $PSScriptRoot '.gitignore')
Check '.gitignore에 webhook_url.txt' ($gi -match '(?m)^webhook_url\.txt$')
# a failing webhook must not stop the lock: Invoke-LunchFlow still locks when Steps log the failure instead of throwing
$events = New-Object System.Collections.Generic.List[string]
$okFlow = Invoke-LunchFlow -LogPath (Join-Path $tmp 'last_run.log') -LockDelaySec 0 -Notify { param($k, $w) $events.Add("notify:$k") } -Lock { $events.Add('LOCK') } -Steps {
    param($Log)
    [void](Invoke-LunchWebhook -UrlFile $f -TextFiles @('a.txt') -Xlsx 'a.xlsx' -Log $Log -Sender { param($u, $b, $t) throw 'down' } -Pause { param($ms) })
}
Check '웹훅이 실패해도 성공 흐름: 끝 알림 뒤 잠금' ($okFlow -and ($events -join ',') -eq 'notify:start,notify:end,LOCK')
$logText = Get-Content -Raw -Encoding UTF8 (Join-Path $tmp 'last_run.log')
Check 'last_run.log에 실패 기록, 주소 없음' ($logText -match 'Slack 게시 요청 실패\(webhook://\.\.\.\)' -and $logText -notmatch 'SECRETTOKEN')
$events.Clear()
$okFlow = Invoke-LunchFlow -LogPath (Join-Path $tmp 'last_run2.log') -LockDelaySec 0 -Notify { param($k, $w) $events.Add("notify:$k") } -Lock { $events.Add('LOCK') } -Steps {
    param($Log)
    throw 'report failed'
}
Check '보고서 단계가 실패하면 웹훅 코드에 닿지 않고 실패 알림 뒤 잠금' (-not $okFlow -and ($events -join ',') -eq 'notify:start,notify:fail,LOCK')

Write-Host '[7] make_shortcut.ps1'
$desk = Join-Path $tmp 'desk'
New-Item -ItemType Directory $desk | Out-Null
$ms = Join-Path $PSScriptRoot 'make_shortcut.ps1'
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $ms -DesktopDir $desk | Out-Null
$lnkPath = Join-Path $desk '점심 입고현황.lnk'
Check '바로가기가 만들어짐' (Test-Path -LiteralPath $lnkPath)
$sc = (New-Object -ComObject WScript.Shell).CreateShortcut($lnkPath)
Check '대상은 run_lunch.cmd, 작업 폴더는 이 프로젝트 폴더' ($sc.TargetPath -eq (Join-Path $PSScriptRoot 'run_lunch.cmd') -and $sc.WorkingDirectory -eq $PSScriptRoot)
Check '인자 없음, 아이콘은 기본' ($sc.Arguments -eq '' -and ($sc.IconLocation -eq ',0' -or $sc.IconLocation -like '*run_lunch.cmd*' -or $sc.IconLocation -eq ''))
$out2 = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $ms -DesktopDir $desk
Check '두 번 실행해도 하나만 있고 "갱신"으로 알림' (@(Get-ChildItem $desk -Filter *.lnk).Count -eq 1 -and ($out2 -join ' ') -match '갱신')
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $ms -DesktopDir $desk -Remove | Out-Null
Check '-Remove로 지움' (-not (Test-Path -LiteralPath $lnkPath))
$out3 = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $ms -DesktopDir $desk -Remove
Check '없을 때 -Remove는 오류 없이 안내' (($out3 -join ' ') -match '지울 바로가기가 없습니다' -and $LASTEXITCODE -eq 0)

Remove-Item -Recurse -Force $tmp
Write-Host ("`n통과 {0}, 실패 {1}" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
