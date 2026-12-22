# Helpers for the one-click lunch runner (run_lunch.ps1). No K-System access in here.
Set-StrictMode -Version 3

# projects.txt: one 프로젝트번호 per line. Blank lines and lines starting with '#' are ignored,
# and so is a trailing ' # comment'. Repeated numbers are kept once (first position wins).
function Read-ProjectList([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { throw "프로젝트 목록 파일이 없습니다: $Path" }
    $seen = New-Object System.Collections.Generic.HashSet[string]
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($raw in [System.IO.File]::ReadAllLines($Path, [System.Text.Encoding]::UTF8)) {
        $line = ($raw -replace '^﻿', '' -replace '\s+#.*$', '').Trim()
        if ($line -eq '' -or $line.StartsWith('#')) { continue }
        if ($seen.Add($line)) { $list.Add($line) }
    }
    return $list.ToArray()
}

# Missing file or no numbers in it = no project filter: the caller runs ONE export for all orders of the 발주담당자.
function Get-LunchProjects([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return @() }
    return @(Read-ProjectList $Path)
}

# Default query start: the earliest of (today - 18 months), January 1st of last year and (oldest open 발주일 in the
# committed state - 7 days), so open orders of earlier years never drop out of the report at the turn of the year.
function Get-LunchDefaultFrom([datetime]$Today, [string]$StateFile = '') {
    $c = @($Today.Date.AddMonths(-18), (New-Object datetime ($Today.Year - 1), 1, 1))
    $oldest = Read-StateField $StateFile 'oldest_open_po_date'
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($oldest, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$d) -and $d.Year -ge 2000) { $c += $d.AddDays(-7) }
    return ($c | Sort-Object | Select-Object -First 1).ToString('yyyy-MM-dd')
}

# One text field from the head of a state JSON file ('' when the file or the field is missing). The file is large and
# its keys come from K-System, so it is not parsed as a whole here.
function Read-StateField([string]$Path, [string]$Name) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return '' }
    try { $t = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8) } catch { return '' }
    $end = $t.IndexOf('"items"')
    if ($end -ge 0) { $t = $t.Substring(0, $end) }
    $m = [regex]::Match($t, '"' + [regex]::Escape($Name) + '"\s*:\s*"([^"]*)"')
    if ($m.Success) { return $m.Groups[1].Value }
    return ''
}

# Korean warning when an earlier report was never committed (pending_state.json is still there), else ''.
function Get-PendingWarning([string]$StateDir) {
    $p = Join-Path $StateDir 'pending_state.json'
    if (-not (Test-Path -LiteralPath $p)) { return '' }
    $at = Read-StateField $p 'run_at'; $last = Read-StateField (Join-Path $StateDir 'last_state.json') 'run_at'
    $w = "경고: 지난 보고서(실행 $at, stamp $(Read-StateField $p 'stamp'))가 확정되지 않은 채 남아 있습니다. Slack에 올라갔는지 확인하세요. 그 보고서의 새입고는 이번 보고서에도 다시 나옵니다"
    if ($at -and $last -and [string]::CompareOrdinal($at, $last) -lt 0) { $w += " (마지막 확정 $last 보다도 오래된 상태입니다)" }
    return $w
}

# Runs a native command and judges it by its exit code only. In Windows PowerShell 5.1 a single stderr line (a Python
# warning) becomes a terminating error under $ErrorActionPreference = 'Stop', so it is 'Continue' here.
# Returns Code, Out (stdout lines), Err (every stderr line).
function Invoke-Native([string]$Exe, [string[]]$Arguments) {
    $ErrorActionPreference = 'Continue'
    $out = New-Object System.Collections.Generic.List[string]
    $err = New-Object System.Collections.Generic.List[string]
    $enc = [Console]::OutputEncoding
    $py = $env:PYTHONUTF8
    try {
        [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false
        $env:PYTHONUTF8 = '1'
        & $Exe @Arguments 2>&1 | ForEach-Object {
            if ($_ -is [System.Management.Automation.ErrorRecord]) { $err.Add([string]$_.Exception.Message) } else { $out.Add([string]$_) }
        }
        $code = $LASTEXITCODE
    } finally { [Console]::OutputEncoding = $enc; $env:PYTHONUTF8 = $py }
    return [pscustomobject]@{ Code = $code; Out = $out.ToArray(); Err = $err.ToArray() }
}

# Only one run at a time (same user session). Returns the held mutex, or $null when another run holds it.
function Enter-LunchMutex([string]$Name = 'Local\ErpLunchReceiptRun') {
    $m = New-Object System.Threading.Mutex $false, $Name
    try { $got = $m.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $got = $true }   # the previous run was killed
    if ($got) { return $m }
    $m.Dispose()
    return $null
}

# Deletes this tool's own old files: screenshots and dumps after 7 days, exports / reports / logs after 30 days.
# Only known names directly in input\ and 출력\ are touched; state\ (with its backups) never is. Returns deleted names.
function Remove-LunchOldFiles([string]$Root, [datetime]$Now = (Get-Date), [int]$DiagDays = 7, [int]$RunDays = 30) {
    $gone = New-Object System.Collections.Generic.List[string]
    $sweep = {
        param([string]$Dir, [string]$Pattern, [int]$Days, [bool]$Folders)
        $path = Join-Path $Root $Dir
        if (-not (Test-Path -LiteralPath $path)) { return }
        Get-ChildItem -LiteralPath $path -Force | Where-Object {
            $_.PSIsContainer -eq $Folders -and $_.Name -match $Pattern -and $_.LastWriteTime -lt $Now.AddDays(-$Days) -and
            -not ($_.Attributes -band [IO.FileAttributes]::ReparsePoint)
        } | ForEach-Object {
            try { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction Stop; $gone.Add("$Dir\$($_.Name)") } catch { }
        }
    }
    & $sweep '출력' '^(export_menu_\d+|followup_\d+|export_plan)\.png$|^(export|front|ui)_dump\.txt$' $DiagDays $false
    & $sweep 'input' '^lunch_\d{8}_\d{6}$' $RunDays $true
    & $sweep 'input' '^(Excel_\d{14}|발주품목_.+)\.xlsx$' $RunDays $false
    & $sweep '출력' '^점심_입고현황_.+\.(xlsx|txt)$|^.+_입고현황\.xlsx$|^.+_슬랙용\.txt$' $RunDays $false
    & $sweep '출력\logs' '^lunch_.+\.log$' $RunDays $false
    return , $gone.ToArray()
}

# slack_channel.txt: first line that is not blank and not a '#' comment = the place ref (slack:T...:C...). Throws when missing.
function Read-SlackPlace([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { throw "Slack 채널 설정 파일이 없습니다: $Path (첫 줄에 slack:T...:C... 형식의 채널 ref를 적으세요)" }
    foreach ($raw in [System.IO.File]::ReadAllLines($Path, [System.Text.Encoding]::UTF8)) {
        $line = ($raw -replace '^﻿', '' -replace '\s+#.*$', '').Trim()
        if ($line -eq '' -or $line.StartsWith('#')) { continue }
        if ($line -notmatch '^(slack:[A-Za-z0-9]+:[A-Za-z0-9]+(:[0-9.]+)*|#\S+)$') { throw "slack_channel.txt의 채널 ref 형식이 이상합니다: $line" }
        return $line
    }
    throw "slack_channel.txt에 채널 ref가 없습니다: $Path"
}

# Default runner: calls the orca CLI. It only works from a bot's chat or an automation run; from a plain shell orca
# refuses ("This isn't a bot's chat") with a non-zero exit code, which makes the post fail (and nothing is committed).
function Invoke-OrcaCli([string[]]$CliArgs) {
    if (-not (Get-Command orca -ErrorAction SilentlyContinue)) { return [pscustomobject]@{ Code = 127; Output = 'orca 명령을 찾지 못했습니다' } }
    $r = Invoke-Native 'orca' $CliArgs
    return [pscustomobject]@{ Code = $r.Code; Output = ((@($r.Out) + @($r.Err)) -join "`n") }
}

# Posts every text part, then attaches the xlsx. The state commit runs ONLY when all calls succeeded.
# Commands (one per call): orca slack post <place> --text-file <part>   /   orca slack attach <place> --file <xlsx> --text <comment>
# Returns [pscustomobject]@{ Posted; Committed; Message }. Never throws for a failed call (the report files already exist).
function Invoke-LunchSlackPost {
    param(
        [Parameter(Mandatory)][string]$Place,
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$TextFiles,
        [Parameter(Mandatory)][string]$Xlsx,
        [scriptblock]$Runner = { param($CliArgs) Invoke-OrcaCli $CliArgs },
        [scriptblock]$Commit = { },
        [string]$Comment = '입고현황 상세(품목별) 엑셀'
    )
    $fail = { param($what, $r) [pscustomobject]@{ Posted = $false; Committed = $false; Message = ('Slack {0} 실패(코드 {1}): {2}. 상태는 확정하지 않았습니다' -f $what, $r.Code, $r.Output) } }
    if ($TextFiles.Count -eq 0) { return (& $fail '글 파일 없음' ([pscustomobject]@{ Code = -1; Output = '' })) }
    foreach ($t in $TextFiles) {
        $r = & $Runner @('slack', 'post', $Place, '--text-file', $t)
        if ($r.Code -ne 0) { return (& $fail "post($([IO.Path]::GetFileName($t)))" $r) }
    }
    $r = & $Runner @('slack', 'attach', $Place, '--file', $Xlsx, '--text', $Comment)
    if ($r.Code -ne 0) { return (& $fail "attach($([IO.Path]::GetFileName($Xlsx)))" $r) }
    & $Commit
    return [pscustomobject]@{ Posted = $true; Committed = $true; Message = "Slack 게시 성공(글 $($TextFiles.Count)개 + 엑셀 1개), 새입고 상태를 확정했습니다" }
}

# ---- Orca webhook: wakes the Slack bot after the report files exist. The URL is a SECRET (anyone who has it can start
# a run): it is read from webhook_url.txt only, never printed, never logged, and masked in every message.
$script:MASKED_URL = 'webhook://...'

function Read-WebhookUrl([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    foreach ($raw in [System.IO.File]::ReadAllLines($Path, [System.Text.Encoding]::UTF8)) {
        $line = ($raw -replace '^\uFEFF', '').Trim()
        if ($line -eq '' -or $line.StartsWith('#')) { continue }
        if ($line -notmatch '^https?://\S+$') { return $null }
        return $line
    }
    return $null
}

function New-LunchWebhookBody([string[]]$TextFiles, [string]$Xlsx) {
    $names = @($TextFiles | ForEach-Object { [IO.Path]::GetFileName($_) }) + [IO.Path]::GetFileName($Xlsx)
    $stamp = ''
    if ([IO.Path]::GetFileName($Xlsx) -match '^점심_입고현황_(.+)\.xlsx$') { $stamp = $Matches[1] }
    return (ConvertTo-Json -Compress -InputObject ([ordered]@{ source = 'lunch'; status = 'ok'; stamp = $stamp; files = $names }))
}

# Body for a failed run: fixed texts only, never the real error (it may name files, screens or business data).
function New-LunchFailBody([ValidateSet('export', 'report', 'webhook')][string]$Stage, [string]$Stamp) {
    $text = switch ($Stage) {
        'export' { 'K-System 조회·엑셀 내보내기 단계에서 실패했습니다. 담당자 PC의 실행 로그를 확인하세요.' }
        'report' { '보고서 만들기 단계에서 실패했습니다. 담당자 PC의 실행 로그를 확인하세요.' }
        'webhook' { '보고서는 만들었지만 게시 요청 단계에서 실패했습니다. 담당자 PC의 실행 로그를 확인하세요.' }
    }
    return (ConvertTo-Json -Compress -InputObject ([ordered]@{ source = 'lunch'; status = 'fail'; stamp = $Stamp; stage = $Stage; message = $text }))
}

# Tells the bot that the run failed. Never throws; the URL never reaches the log.
function Send-LunchFail {
    param([Parameter(Mandatory)][string]$UrlFile, [Parameter(Mandatory)][string]$Stage, [string]$Stamp = '', [Parameter(Mandatory)]$Log, [scriptblock]$Sender, [scriptblock]$Pause)
    try {
        $url = Read-WebhookUrl $UrlFile
        if (-not $url) { $Log.Add('webhook_url.txt가 비어 있어 실패를 Slack 봇에 알리지 못했습니다'); return }
        $a = @{ Url = $url; Json = (New-LunchFailBody $Stage $Stamp) }
        if ($Sender) { $a.Sender = $Sender }
        if ($Pause) { $a.Pause = $Pause }
        $r = Send-LunchWebhook @a
        $Log.Add("실패 알림($script:MASKED_URL, 단계 $Stage): " + $(if ($r.Ok) { '보냄' } else { '보내지 못함 - ' + $r.Message }))
    } catch { $Log.Add("실패 알림($script:MASKED_URL)을 보내지 못했습니다") }
}

# Default sender: one POST, JSON body as UTF-8 bytes. Returns the HTTP status code; throws on a non-2xx answer or network error.
function Send-WebhookOnce([string]$Url, [string]$Json, [int]$TimeoutSec) {
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Json)
    $r = Invoke-WebRequest -Uri $Url -Method Post -ContentType 'application/json; charset=utf-8' -Body $bytes -TimeoutSec $TimeoutSec -UseBasicParsing
    return [int]$r.StatusCode
}

# POSTs the body; 1 try + 2 retries. Never throws; every message is scrubbed of the URL.
function Send-LunchWebhook {
    param(
        [Parameter(Mandatory)][string]$Url, [Parameter(Mandatory)][string]$Json,
        [int]$TimeoutSec = 20, [int]$Retries = 2, [int]$RetryWaitMs = 1500,
        [scriptblock]$Sender = { param($u, $j, $t) Send-WebhookOnce $u $j $t },
        [scriptblock]$Pause = { param($ms) Start-Sleep -Milliseconds $ms }
    )
    $last = ''
    for ($i = 1; $i -le $Retries + 1; $i++) {
        try {
            $code = [int](& $Sender $Url $Json $TimeoutSec)
            if ($code -ge 200 -and $code -lt 300) { return [pscustomobject]@{ Ok = $true; Tries = $i; Message = "HTTP $code, ${i}번째 시도" } }
            $last = "HTTP $code"
        } catch { $last = [string]$_.Exception.Message }
        $last = $last.Replace($Url, $script:MASKED_URL)
        if ($i -le $Retries) { & $Pause $RetryWaitMs }
    }
    return [pscustomobject]@{ Ok = $false; Tries = $Retries + 1; Message = "$($Retries + 1)번 시도 모두 실패(마지막: $last)" }
}

# The whole local side: read URL -> body -> send -> log. Never throws (a failed webhook must not stop the PC lock).
function Invoke-LunchWebhook {
    param(
        [Parameter(Mandatory)][string]$UrlFile, [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$TextFiles, [Parameter(Mandatory)][string]$Xlsx,
        [Parameter(Mandatory)]$Log, [scriptblock]$Sender, [scriptblock]$Pause
    )
    try {
        $url = Read-WebhookUrl $UrlFile
        if (-not $url) {
            $Log.Add('webhook_url.txt가 없거나 비어 있어 Slack 게시를 자동으로 시작하지 않습니다(웹훅 주소를 그 파일에 한 줄로 붙여 넣으면 다음 실행부터 자동 게시)')
            return [pscustomobject]@{ Ok = $false; Skipped = $true }
        }
        $args2 = @{ Url = $url; Json = (New-LunchWebhookBody $TextFiles $Xlsx) }
        if ($Sender) { $args2.Sender = $Sender }
        if ($Pause) { $args2.Pause = $Pause }
        $r = Send-LunchWebhook @args2
        if ($r.Ok) { $Log.Add("Slack 게시 요청 보냄($script:MASKED_URL): $($r.Message). 봇이 게시하고 상태를 확정합니다") }
        else { $Log.Add("Slack 게시 요청 실패($script:MASKED_URL): $($r.Message). 보고서 파일은 출력\에 있으니 직접 올리거나 다시 실행하세요") }
        return [pscustomobject]@{ Ok = $r.Ok; Skipped = $false }
    } catch {
        $Log.Add("Slack 게시 요청 중 오류($script:MASKED_URL): $([string]$_.Exception.Message)")
        return [pscustomobject]@{ Ok = $false; Skipped = $false }
    }
}

# Non-blocking notice: a hidden helper process shows a balloon/toast in the tray (takes no keyboard focus,
# so the K-System foreground check is not disturbed). Failing to show it never stops the run.
function Show-LunchNotice([string]$Kind, [bool]$WillLock) {
    try {
        $script = Join-Path (Split-Path $PSScriptRoot -Parent) 'lunch_notice.ps1'
        Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList @(
            '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$script`"", '-Kind', $Kind, '-WillLock', [int]$WillLock) | Out-Null
    } catch { Write-Host "알림을 띄우지 못했습니다: $($_.Exception.Message)" }
}

function Lock-LunchPc { & rundll32.exe user32.dll,LockWorkStation }

# Runs Steps, always writes the log, shows the end notice, then locks the PC unless -NoLock.
# A failing step is logged (message + stack), OnFail runs (failure signal) and the PC is still locked. Returns $true on
# success. HistoryPath: one log file per run; LogPath always holds a copy of the latest one.
function Invoke-LunchFlow {
    param(
        [Parameter(Mandatory)][scriptblock]$Steps,
        [Parameter(Mandatory)][string]$LogPath,
        [string]$HistoryPath = '',
        [scriptblock]$OnFail = { param($Log) },
        [switch]$NoLock,
        [int]$LockDelaySec = 5,
        [scriptblock]$Notify = { param($kind, $willLock) Show-LunchNotice $kind $willLock },
        [scriptblock]$Lock = { Lock-LunchPc }
    )
    $log = New-Object System.Collections.Generic.List[string]
    $log.Add(('{0} 시작 (잠금 {1})' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $(if ($NoLock) { '안 함' } else { '함' })))
    $ok = $true
    try { & $Notify 'start' (-not $NoLock) } catch { $log.Add("시작 알림 실패: $($_.Exception.Message)") }
    try { & $Steps $log }
    catch {
        $ok = $false
        $log.Add("실패: $($_.Exception.Message)")
        if ($_.ScriptStackTrace) { $log.Add($_.ScriptStackTrace) }
        try { & $OnFail $log } catch { $log.Add('실패 알림 처리 중 오류가 났습니다') }
    }
    $log.Add(('{0} {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $(if ($ok) { '끝 (성공)' } else { '끝 (실패)' })))
    foreach ($p in @($HistoryPath, $LogPath | Where-Object { $_ })) {
        try {
            New-Item -ItemType Directory -Force (Split-Path $p -Parent) | Out-Null
            [System.IO.File]::WriteAllLines($p, $log, (New-Object System.Text.UTF8Encoding $true))
        } catch { Write-Host "로그를 쓰지 못했습니다: $($_.Exception.Message)" }
    }
    try { & $Notify $(if ($ok) { 'end' } else { 'fail' }) (-not $NoLock) } catch { }
    if (-not $NoLock) {
        if ($LockDelaySec -gt 0) { Start-Sleep -Seconds $LockDelaySec }
        & $Lock
    }
    return $ok
}

Export-ModuleMember -Function Read-WebhookUrl, New-LunchWebhookBody, Send-LunchWebhook, Invoke-LunchWebhook, Read-SlackPlace, Invoke-OrcaCli, Invoke-LunchSlackPost, New-LunchFailBody, Send-LunchFail, Invoke-Native, Enter-LunchMutex, Remove-LunchOldFiles, Read-StateField, Get-PendingWarning, Read-ProjectList, Get-LunchProjects, Get-LunchDefaultFrom, Show-LunchNotice, Lock-LunchPc, Invoke-LunchFlow
