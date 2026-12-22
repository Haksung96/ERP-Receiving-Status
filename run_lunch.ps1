# One-click lunch runner: for every 프로젝트번호 in projects.txt, run the read-only K-System export
# (발주담당자 = 이학성), then merge everything into one Slack-safe xlsx + text in 출력\.
# K-System is only navigated (menu/tab), filtered, queried (조회) and exported (Excel). Nothing is saved,
# slipped, delivered (구매납품) or deleted. The report is posted by the Slack bot that webhook_url.txt wakes up.
#
#   -FullList          Slack text with the per-PO list (default: only what changed and what is urgent)
#   -ExcludeSuspended  drop 중단 (suspended) orders from the report (default: included, marked 중단)
#   -NoLock            do not lock the PC at the end (use this for tests and first runs)
#   -NoMenuDoubleClick passed on to export_po_items.ps1 (open the screen with Enter only; the default is a double click on the menu item)
#   projects.txt empty or missing = no project filter (all orders of the 발주담당자).
#   After the Slack post succeeded: py -3 lunch_report.py --commit-state --stamp <stamp>  (or commit_state.cmd <stamp>) - until then new-receipt state stays pending.
#   -Post              after the report: orca slack post / attach to the place in slack_channel.txt; the state is committed only if both succeed.
#                      orca slack works only from a bot's chat or automation run; from a plain shell it fails and nothing is committed. Default: off.
#   No AI step is involved anywhere in this script (PowerShell + Python only).
#   webhook_url.txt    (SECRET, one line) = Orca webhook that wakes the Slack bot. After the report files are written the URL is POSTed once
#                      (20 s timeout, 2 retries); the URL is never printed or logged. Missing/empty file = no trigger. JSON: status "ok" + stamp +
#                      file names, or on a failed run status "fail" + stamp + stage (export|report|webhook) + a fixed text without any data. Skipped with -Post (already posted) and with -NoWebhook.
# On success and on failure the PC is locked (unless -NoLock); the result or the error is in 출력\logs\lunch_<stamp>.log
# (출력\last_run.log = copy of the latest). A second run started meanwhile exits at once (named mutex) without locking the PC.
param(
    [switch]$NoLock,
    [string]$ProjectsFile = '',
    [string]$Emp = '이학성',
    [ValidatePattern('^(\d{4}-\d{2}-\d{2})?$')][string]$From = '',   # default: Get-LunchDefaultFrom (18 months or more, back to the oldest open order)
    [ValidatePattern('^(\d{4}-\d{2}-\d{2})?$')][string]$To = '',     # default: today
    [switch]$NoMenuDoubleClick,
    [switch]$Post,                 # post text parts + xlsx to Slack via the orca CLI, then commit the new-receipt state (bot chat / automation only)
    [string]$SlackChannelFile = '',
    [switch]$FullList,             # Slack text lists every open PO (default: only what changed and what is urgent)
    [switch]$ExcludeSuspended,     # leave 중단 orders out of every count and list (default: included and marked)
    [switch]$NoWebhook             # do not trigger the Slack bot through webhook_url.txt
)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\lunch.psm1') -Force
if (-not $ProjectsFile) { $ProjectsFile = Join-Path $PSScriptRoot 'projects.txt' }
if (-not $SlackChannelFile) { $SlackChannelFile = Join-Path $PSScriptRoot 'slack_channel.txt' }
$webhookFile = Join-Path $PSScriptRoot 'webhook_url.txt'
$outDir = Join-Path $PSScriptRoot '출력'
$export = Join-Path $PSScriptRoot 'export_po_items.ps1'

$stateDir = Join-Path $PSScriptRoot 'state'
$ctx = @{ Stage = 'export'; Stamp = (Get-Date -Format 'yyyyMMdd_HHmmss') }   # one stamp for the files, the state and the webhook

$mutex = Enter-LunchMutex
if (-not $mutex) {
    Show-LunchNotice 'busy' $false
    Write-Host '점심 입고현황이 이미 실행 중입니다. 이번 실행은 아무것도 하지 않고 끝냅니다.'
    exit 2
}

$onFail = {
    param($Log)
    if ($Post) { $Log.Add('실패 알림: -Post 실행이라 웹훅을 부르지 않습니다') }
    elseif ($NoWebhook) { $Log.Add('실패 알림: -NoWebhook이라 부르지 않습니다') }
    else { Send-LunchFail -UrlFile $webhookFile -Stage $ctx.Stage -Stamp $ctx.Stamp -Log $Log }
}

try {
$ok = Invoke-LunchFlow -NoLock:$NoLock -LogPath (Join-Path $outDir 'last_run.log') -HistoryPath (Join-Path $outDir "logs\lunch_$($ctx.Stamp).log") -OnFail $onFail -Steps {
    param($Log)
    $warn = Get-PendingWarning $stateDir
    if ($warn) { $Log.Add($warn); Write-Host $warn; Show-LunchNotice 'pending' $false }
    $old = Remove-LunchOldFiles $PSScriptRoot
    if ($old.Count) { $Log.Add("오래된 파일 $($old.Count)개를 지웠습니다(화면 사진·덤프 7일, 내보낸 엑셀·보고서·로그 30일): $($old -join ', ')") }
    $slackPlace = if ($Post) { Read-SlackPlace $SlackChannelFile } else { '' }   # fail early, before K-System is touched
    $today = Get-Date
    $toDate = if ($To) { $To } else { $today.ToString('yyyy-MM-dd') }
    $fromDate = if ($From) { $From } else { Get-LunchDefaultFrom $today (Join-Path $stateDir 'last_state.json') }
    $projects = @(Get-LunchProjects $ProjectsFile)
    $targets = if ($projects.Count -eq 0) { @('') } else { $projects }   # '' = no project filter
    if ($projects.Count -eq 0) { $Log.Add("발주담당자 $Emp / 발주일 $fromDate ~ $toDate / 프로젝트 필터 없음(전체)") }
    else { $Log.Add("발주담당자 $Emp / 발주일 $fromDate ~ $toDate / 프로젝트 $($projects.Count)개: $($projects -join ', ')") }

    $runDir = Join-Path $PSScriptRoot "input\lunch_$($ctx.Stamp)"
    $items = @()
    for ($i = 0; $i -lt $targets.Count; $i++) {
        $p = $targets[$i]
        $label = if ($p) { $p } else { '전체' }
        $dir = Join-Path $runDir ('{0:00}' -f ($i + 1))
        Write-Host ("[{0}/{1}] 프로젝트 {2} 내보내는 중" -f ($i + 1), $targets.Count, $label)
        # everything the export prints goes to the screen and to the log
        & $export -From $fromDate -To $toDate -Emp $Emp -PjtNo $p -OutDir $dir -NoMenuDoubleClick:$NoMenuDoubleClick *>&1 |
            ForEach-Object { Write-Host "$_"; $Log.Add("    $_") }
        $file = Get-ChildItem -LiteralPath $dir -Filter *.xlsx -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 1
        if (-not $file) { throw "프로젝트 $label : 내보낸 xlsx가 $dir 에 없습니다" }
        $Log.Add("프로젝트 $label -> $($file.FullName)")
        $items += [ordered]@{ project = $p; xlsx = $file.FullName }
    }

    $ctx.Stage = 'report'
    $manifest = Join-Path $runDir 'manifest.json'
    $json = [ordered]@{ emp = $Emp; from = $fromDate; to = $toDate; projects = @($projects); exclude_suspended = [bool]$ExcludeSuspended; full_list = [bool]$FullList; items = $items } | ConvertTo-Json -Depth 4
    [System.IO.File]::WriteAllText($manifest, $json, (New-Object System.Text.UTF8Encoding $true))

    $report = Join-Path $PSScriptRoot 'lunch_report.py'
    $res = Invoke-Native 'py' @('-3', $report, '--manifest', $manifest, '--out-dir', $outDir, '--state-dir', $stateDir, '--stamp', $ctx.Stamp)
    $out = $res.Out
    foreach ($l in $res.Err) { $Log.Add("    [python] $l") }
    if ($res.Code -ne 0) { throw "요약 만들기 실패(코드 $($res.Code)): $($res.Err -join ' / ')" }
    foreach ($l in $out) { if ($l -match '^(엑셀|슬랙용 글|검증):' -or $l -match '^검증:') { $Log.Add($l) } }
    Write-Host ($out -join "`n")
    $texts = @($out | Where-Object { $_ -match '^슬랙용 글: ' } | ForEach-Object { $_ -replace '^슬랙용 글: ', '' } | Sort-Object)
    $xl = @($out | Where-Object { $_ -match '^엑셀: ' } | ForEach-Object { $_ -replace '^엑셀: ', '' })
    if ($texts.Count -eq 0 -or $xl.Count -eq 0) { throw "보고서 파일 경로를 출력에서 찾지 못했습니다" }
    if ($Post) {
        $commit = {
            $c = Invoke-Native 'py' @('-3', $report, '--commit-state', '--stamp', $ctx.Stamp, '--state-dir', $stateDir)
            if ($c.Code -ne 0) { throw "상태 확정 실패: $($c.Err -join ' / ')" }
        }
        $res = Invoke-LunchSlackPost -Place $slackPlace -TextFiles $texts -Xlsx $xl[0] -Commit $commit
        $Log.Add($res.Message)
        Write-Host $res.Message
        if (-not $res.Posted) { $ctx.Stage = 'webhook'; throw 'Slack 게시에 실패했습니다' }
    } else {
        Write-Host "※ Slack에 올린 뒤 성공했을 때만 commit_state.cmd $($ctx.Stamp) (= py -3 lunch_report.py --commit-state --stamp $($ctx.Stamp))를 실행하세요. 그전에는 새입고 기준이 확정되지 않아 다음 실행에도 같은 새입고가 다시 나옵니다. (자동 게시: run_lunch.cmd -Post, 봇 채팅·자동화 안에서만 동작)"
    }
    # report files exist -> trigger the Slack bot (a failed call makes the run a failure: notice, exit code 1; the lock still follows)
    if ($Post) { $Log.Add('webhook: -Post로 이미 올렸으므로 호출하지 않습니다') }
    elseif ($NoWebhook) { $Log.Add('webhook: -NoWebhook이라 호출하지 않습니다') }
    else {
        $wh = Invoke-LunchWebhook -UrlFile $webhookFile -TextFiles $texts -Xlsx $xl[0] -Log $Log
        if ($wh.Skipped) { Write-Host 'webhook_url.txt가 없거나 비어 있어 Slack 게시를 자동으로 시작하지 않았습니다.' }
        elseif ($wh.Ok) { Write-Host 'Slack 게시 요청을 보냈습니다(webhook://...).' }
        else { $ctx.Stage = 'webhook'; throw 'Slack 게시 요청이 실패했습니다(webhook://...). 보고서 파일은 출력 폴더에 있습니다' }
    }
}
} finally { $mutex.ReleaseMutex(); $mutex.Dispose() }
exit $(if ($ok) { 0 } else { 1 })
