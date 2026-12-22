# Picks up the workbook that K-System opens in an already RUNNING Excel after "Excel로 전송하기".
# Only the one new workbook named Excel_<14 digits> is saved (xlsx) and closed. Other open workbooks are never
# saved, closed, activated or modified. All COM calls are injectable so tests can run without Excel.

$script:BOOK_RE = '^Excel_\d{14}(\.xlsx?)?$'
$script:RPC_REJECTED = @(-2147418111, -2147417846)   # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
$script:XLSX = 51                                      # xlOpenXMLWorkbook

function Test-ExportBookName([string]$Name) { return [bool]($Name -match $script:BOOK_RE) }

function Get-ExportStamp([string]$Text) {
    # 14-digit timestamp in a workbook name or window title ("Excel_20261222121025 - Excel"); '' if none
    $m = [regex]::Match([string]$Text, 'Excel_(\d{14})')
    if ($m.Success) { return $m.Groups[1].Value }
    return ''
}

function Invoke-ExcelRetry {
    # Runs $Action; when Excel is busy (call rejected) waits and retries, up to $Max tries in total. Other errors are rethrown.
    param([Parameter(Mandatory)][scriptblock]$Action, [int]$Max = 10, [int]$WaitMs = 400, [scriptblock]$Pause = { param($ms) Start-Sleep -Milliseconds $ms }, [scriptblock]$Log = { param($s) })
    for ($i = 1; $i -le $Max; $i++) {
        try { return (& $Action) }
        catch {
            $ex = $_.Exception
            while ($ex.InnerException -and -not ($ex -is [System.Runtime.InteropServices.COMException])) { $ex = $ex.InnerException }
            $busy = ($ex -is [System.Runtime.InteropServices.COMException]) -and ($script:RPC_REJECTED -contains $ex.HResult)
            if (-not $busy) { throw }
            if ($i -ge $Max) { throw "엑셀이 계속 바빠서($Max 번 시도) 요청이 거절되었습니다. 엑셀에서 열려 있는 입력창이나 셀 편집을 끝내고 다시 실행하세요" }
            & $Log "엑셀이 바쁩니다(RPC_E_CALL_REJECTED). 잠시 후 다시 시도합니다 ($i/$Max)"
            & $Pause $WaitMs
        }
    }
}

function Get-RunningExcel {
    # $null when Excel is not running
    try { return [System.Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') }
    catch [System.Runtime.InteropServices.COMException] { if ($_.Exception.HResult -eq -2147221021) { return $null }; throw }   # MK_E_UNAVAILABLE
}

function Get-OpenWorkbookNames {
    # Names of all workbooks in the running Excel (read-only). Empty array when Excel is not running.
    param([scriptblock]$GetApp = { Get-RunningExcel }, [scriptblock]$ListBooks, [int]$Max = 10, [scriptblock]$Pause = { param($ms) Start-Sleep -Milliseconds $ms }, [scriptblock]$Log = { param($s) })
    if (-not $ListBooks) {
        $ListBooks = {
            $app = & $GetApp
            if (-not $app) { return @() }
            $n = $app.Workbooks.Count
            $out = @()
            for ($i = 1; $i -le $n; $i++) { $out += $app.Workbooks.Item($i) }
            return , $out
        }
    }
    $books = Invoke-ExcelRetry -Action $ListBooks -Max $Max -Pause $Pause -Log $Log
    $names = @()
    foreach ($b in @($books)) {
        if (-not $b) { continue }
        $getName = { $b.Name }.GetNewClosure()
        $names += [string](Invoke-ExcelRetry -Action $getName -Max $Max -Pause $Pause -Log $Log)
    }
    return , @($names)
}

function Save-ExportedWorkbook {
    <# Waits up to $WaitSec for exactly one NEW workbook Excel_<14 digits> (not in $Before), SaveAs xlsx into $TargetDir,
       closes only that workbook and returns the saved path. Throws (without saving) when none or several appear. #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Before,
        [Parameter(Mandatory)][string]$TargetDir,
        [string]$Title = '',
        [int]$WaitSec = 15, [int]$Retries = 10, [int]$MaxAgeSec = 90, [int]$TieSec = 2,
        [scriptblock]$ListBooks, [scriptblock]$SaveAs, [scriptblock]$CloseBook, [scriptblock]$GetApp = { Get-RunningExcel },
        [scriptblock]$Pause = { param($ms) Start-Sleep -Milliseconds $ms }, [scriptblock]$Log = { param($s) }, [scriptblock]$Now = { Get-Date }
    )
    if (-not $ListBooks) {
        $ListBooks = {
            $app = & $GetApp
            if (-not $app) { return @() }
            $n = $app.Workbooks.Count
            $out = @(); for ($i = 1; $i -le $n; $i++) { $out += $app.Workbooks.Item($i) }
            return , $out
        }
    }
    if (-not $SaveAs) { $SaveAs = { param($wb, $path) $wb.SaveAs($path, 51) } }
    if (-not $CloseBook) { $CloseBook = { param($wb) $wb.Close($false) } }
    $retry = { param($a) Invoke-ExcelRetry -Action $a -Max $Retries -Pause $Pause -Log $Log }
    $titleStamp = Get-ExportStamp $Title
    $beforeSet = @{}   # names with and without extension; the hashtable is case-insensitive
    foreach ($b in $Before) { $beforeSet[[string]$b] = $true; $beforeSet[[IO.Path]::GetFileNameWithoutExtension([string]$b)] = $true }
    & $Log ("기준(클릭 전) 통합문서 {0}개: {1}" -f @($Before).Count, (@($Before) -join ', '))
    $ignored = @{}       # each ignored name is logged once only
    $lastCand = ''
    $note = { param($name, $why) if (-not $ignored.ContainsKey($name)) { $ignored[$name] = $true; & $Log "무시: '$name' ($why)" } }

    $cands = @(); $deadline = (& $Now).AddSeconds($WaitSec); $settleUntil = $null; $books = @()
    while ($true) {
        $books = @(& $retry $ListBooks)
        $nowT = & $Now
        $cands = @()
        foreach ($b in $books) {
            $getName = { $b.Name }.GetNewClosure()
            $name = [string](& $retry $getName)
            if ($beforeSet.ContainsKey($name) -or $beforeSet.ContainsKey([IO.Path]::GetFileNameWithoutExtension($name))) { continue }   # already listed once in the baseline log line
            if (-not (Test-ExportBookName $name)) { & $note $name '이름이 Excel_14자리숫자 형식이 아님'; continue }
            $when = $null
            try { $when = [datetime]::ParseExact((Get-ExportStamp $name), 'yyyyMMddHHmmss', [Globalization.CultureInfo]::InvariantCulture) } catch { }
            if (-not $when) { & $note $name '이름의 시각을 읽을 수 없음'; continue }
            $age = [math]::Abs(($nowT - $when).TotalSeconds)
            if ($age -gt $MaxAgeSec) { & $note $name ("이름의 시각이 지금과 {0:N0}초 차이(허용 {1}초)" -f $age, $MaxAgeSec); continue }
            $cands += [pscustomobject]@{ Name = $name; Book = $b; When = $when }
        }
        $candText = (@($cands | ForEach-Object { $_.Name }) -join ', ')
        if ($candText -ne $lastCand) { $lastCand = $candText; if ($candText) { & $Log "후보: $candText" } }
        if ($cands.Count -ge 1) {
            if (-not $settleUntil) { $settleUntil = $nowT.AddSeconds(2) }   # keep looking 2 s so a newer or competing workbook is noticed
            elseif ($nowT -ge $settleUntil) { break }
            & $Pause 500
            continue
        }
        if ($nowT -ge $deadline) { break }
        & $Pause 500
    }
    if ($cands.Count -eq 0) {
        throw "'Excel로 전송하기' 뒤 ${WaitSec}초 안에 새 Excel_ 통합문서(시각이 지금 ±${MaxAgeSec}초)가 보이지 않습니다(열린 통합문서 $(@($books).Count)개, 클릭 전 $(@($Before).Count)개). 저장하지 않고 멈춥니다. 다른 엑셀 프로그램(별도 인스턴스)에서 열렸을 수 있습니다"
    }
    if ($titleStamp) {
        $byTitle = @($cands | Where-Object { (Get-ExportStamp $_.Name) -eq $titleStamp })
        if ($byTitle.Count -eq 0) {
            throw "후보 통합문서($candText)의 시각이 엑셀 창 제목 '$Title'과 다릅니다. 저장하지 않고 멈춥니다"
        }
        $cands = $byTitle
    }
    $sorted = @($cands | Sort-Object When -Descending)
    if ($sorted.Count -ge 2 -and ($sorted[0].When - $sorted[1].When).TotalSeconds -lt $TieSec) {
        throw ("새 Excel_ 통합문서 {0}개의 시각이 {1}초 안에 겹쳐 어느 것인지 구분할 수 없습니다({2}). 저장하지 않고 멈춥니다. 엑셀은 닫지 않았습니다" -f $sorted.Count, $TieSec, (($sorted | ForEach-Object { $_.Name }) -join ', '))
    }
    $hit = $sorted[0]
    if ($sorted.Count -ge 2) { & $Log "후보가 여럿이라 가장 최근 시각의 '$($hit.Name)'을(를) 고릅니다" }
    $stem = [IO.Path]::GetFileNameWithoutExtension($hit.Name)
    New-Item -ItemType Directory -Force $TargetDir | Out-Null
    $target = Join-Path $TargetDir ($stem + '.xlsx')
    $n = 2
    while (Test-Path -LiteralPath $target) { $target = Join-Path $TargetDir ("{0}_{1}.xlsx" -f $stem, $n); $n++ }   # never overwrite (SaveAs would ask)
    & $Log "통합문서 '$($hit.Name)'을(를) 저장합니다: $target"
    $book = $hit.Book
    $doSave = { & $SaveAs $book $target }.GetNewClosure()
    try { [void](& $retry $doSave) }
    catch { throw "'$($hit.Name)'을(를) xlsx로 저장하지 못했습니다: $($_.Exception.Message) (파일 형식이 xlsx로 바뀌지 않는 통합문서일 수 있습니다). 엑셀은 닫지 않았습니다" }
    & $Log "저장 완료. 이 통합문서만 닫습니다(변경 저장 안 함, 다른 통합문서는 그대로)"
    $doClose = { & $CloseBook $book }.GetNewClosure()
    [void](& $retry $doClose)
    return $target
}

Export-ModuleMember -Function Test-ExportBookName, Get-ExportStamp, Invoke-ExcelRetry, Get-RunningExcel, Get-OpenWorkbookNames, Save-ExportedWorkbook
