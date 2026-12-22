# K-System 프로젝트구매발주품목조회(S) 조회 후 화면의 엑셀 내보내기로 xlsx 저장 (읽기 전용 화면).
# 누르는 버튼: 조회, 엑셀 내보내기(그리드 우클릭 메뉴), 파일 저장창의 [저장] 뿐이다.
# 절대 누르지 않는 것: 구매납품(JumpOutDelv_Link), 저장/전표/삭제 등 ERP 쓰기 버튼.
#
#   -CheckOnly   화면과 컨트롤만 확인하고 아무것도 누르지 않는다 (첫 실행 전 점검)
#   -NoExport    조건 입력과 조회까지만 한다
#   -ExportPlan  내보내기에서 누를 위치(모서리 셀, 우클릭 위치)를 계산해 그림으로만 보여 주고 아무것도 누르지 않는다
#   -OpenOnly    화면이 현재 탭이 아니면 왼쪽 메뉴(발주 > 프로젝트구매발주품목조회(S))에서 열고 곧바로 끝낸다 (날짜 불필요)
#   (기본) 화면이 없으면 왼쪽 메뉴 항목을 더블클릭해 연다. -NoMenuDoubleClick이면 Enter만 쓴다(실제로는 Enter로 열린 적이 없다)
# 화면이 안 열려 있으면 -CheckOnly 외의 실행은 위 방법으로 화면을 먼저 연다. -CheckOnly는 아무것도 누르지 않으므로 열지 않는다.
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')][Parameter(ParameterSetName = 'Open')][ValidatePattern('^\d{4}-\d{2}-\d{2}$')][string]$From,
    [Parameter(Mandatory, ParameterSetName = 'Run')][Parameter(ParameterSetName = 'Open')][ValidatePattern('^\d{4}-\d{2}-\d{2}$')][string]$To,
    [string]$Emp = '',          # 발주담당자 (비우면 전체)
    [string]$PjtNo = '',        # 프로젝트번호 (비우면 전체)
    [string]$OutDir = '',       # 기본: 입고현황\input
    [int]$WaitQuerySec = 4,
    [string]$ExportMenuPattern = '*Excel*|*엑셀*',
    [int]$CornerOffsetX = 20, [int]$CornerOffsetY = 12,          # 그리드 왼쪽 위에서 모서리 셀 안쪽으로 (px)
    [int]$RightClickOffsetX = 240, [int]$RightClickOffsetY = 60,  # 우클릭 위치: 첫 데이터 행(초록 합계 줄 아래)의 납품예정일 칸 (그리드 왼쪽 위 기준 px)
    [string]$MenuText = '프로젝트구매발주품목조회(S)',
    [switch]$MenuDoubleClick,       # (이전 호환) 이제 기본 동작이라 아무 일도 하지 않는다
    [switch]$NoMenuDoubleClick,     # 메뉴 항목 더블클릭 대신 Enter만 쓴다
    [Parameter(ParameterSetName = 'Run')][switch]$CheckOnly,
    [Parameter(ParameterSetName = 'Run')][switch]$NoExport,
    [Parameter(ParameterSetName = 'Run')][switch]$ExportPlan,
    [Parameter(Mandatory, ParameterSetName = 'Open')][switch]$OpenOnly
)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\ksys.psm1') -Force
$FORM_ID = 'FrmPUORDPOItemList_PMSPur_uni'
$AE = [System.Windows.Automation.AutomationElement]
$TS = [System.Windows.Automation.TreeScope]
$CT = [System.Windows.Automation.ControlType]
if (-not $OutDir) { $OutDir = Join-Path $PSScriptRoot 'input' }
New-Item -ItemType Directory -Force $OutDir | Out-Null
$logDir = Join-Path $PSScriptRoot '출력'
New-Item -ItemType Directory -Force $logDir | Out-Null

if ($OpenOnly) {
    [void](Open-KsysScreen $FORM_ID $MenuText -AllowDoubleClick:(-not $NoMenuDoubleClick) -SkipEnter:(-not $NoMenuDoubleClick))
    Write-Host "-OpenOnly: 화면($FORM_ID)이 열려 있습니다. 조건 입력·조회는 하지 않고 끝냅니다."
    return
}

if ([datetime]::ParseExact($From, 'yyyy-MM-dd', $null) -gt [datetime]::ParseExact($To, 'yyyy-MM-dd', $null)) {
    throw "발주일 시작($From)이 종료($To)보다 늦습니다"
}

# 조건을 비워야 하는 칸 (이전에 남은 값이 조회 결과를 몰래 줄이지 않도록)
$CLEAR_IDS = 'txtPONo', 'txtDeptName', 'txtItemNo', 'txtItemName', 'txtSpec', 'cmbImpType', 'txtCustName', 'txtWHName',
    'cmbAssetType', 'cmbCurrStatus', 'cmbDelvIn', 'txtPJTName', 'datDelvDateFr', 'datDelvDateTo'

function Show-Filters($form) {
    $ids = @('datPODateFr', 'datPODateTo', 'txtEmpName', 'txtPJTNo') + $CLEAR_IDS
    foreach ($id in $ids) { '  {0} = [{1}]' -f $id, (Get-FieldText $form $id) }
}

if ($CheckOnly) { $form = Get-KsysForm $FORM_ID }
else { $form = Open-KsysScreen $FORM_ID $MenuText -AllowDoubleClick:(-not $NoMenuDoubleClick) -SkipEnter:(-not $NoMenuDoubleClick) }
Write-Host "화면 찾음: $FORM_ID"
[void](Find-ById $form 'Query')
[void](Find-ById $form 'SS')
Write-Host '조회 버튼과 그리드(SS) 확인'
if ($CheckOnly) {
    Write-Host '--- 현재 조회조건 (읽기만 함)'
    Show-Filters $form
    Write-Host '-CheckOnly: 아무것도 누르지 않고 끝냅니다.'
    return
}

[void](Initialize-KsysWindow $form)   # restore if minimized, front, laid out
$form = Get-KsysForm $FORM_ID
if ($ExportPlan) {
    Import-Module (Join-Path $PSScriptRoot 'rpa\gridexport.psm1') -Force -DisableNameChecking
    $pl = Get-GridPlan (Find-ById $form 'SS').Current.BoundingRectangle $CornerOffsetX $CornerOffsetY $RightClickOffsetX $RightClickOffsetY
    $png = Join-Path $logDir 'export_plan.png'
    Save-PlanImage $png $pl
    Write-Host ('그리드 영역: {0},{1} {2}x{3}' -f $pl.Grid.X, $pl.Grid.Y, $pl.Grid.Width, $pl.Grid.Height)
    Write-Host ('모서리 셀 클릭 예정(빨강 십자): {0}, {1}' -f $pl.Corner.X, $pl.Corner.Y)
    Write-Host ('우클릭 예정(파랑 십자): {0}, {1}' -f $pl.RightClick.X, $pl.RightClick.Y)
    Write-Host ("그림: $png  (십자가 모서리 셀과 데이터 행 위인지 눈으로 확인하세요)")
    Write-Host '-ExportPlan: 아무것도 누르지 않고 끝냅니다.'
    return
}
Set-FieldText $form 'datPODateFr' $From
Set-FieldText $form 'datPODateTo' $To
Set-FieldText $form 'txtEmpName' $Emp
Set-FieldText $form 'txtPJTNo' $PjtNo
foreach ($id in $CLEAR_IDS) { Set-FieldText $form $id '' }

# 입력이 실제로 들어갔는지 확인한다 (안 들어갔으면 엉뚱한 범위를 내려받게 된다)
$expect = @{ datPODateFr = $From; datPODateTo = $To; txtEmpName = $Emp; txtPJTNo = $PjtNo }
foreach ($id in $CLEAR_IDS) { $expect[$id] = '' }
foreach ($id in $expect.Keys) {
    $now = (Get-FieldText $form $id).Trim()
    if ($now -ne $expect[$id]) { throw "조회조건 '$id'가 '$($expect[$id])'로 바뀌지 않았습니다 (현재 '$now')" }
}
Write-Host '--- 조회조건'
Show-Filters $form

Assert-KsysFront
$baseWin = @((Get-KsysExtraWindows $form) | ForEach-Object { $_.Hwnd })   # 조회 전에 이미 떠 있던 창은 대기 대상이 아니다
$gridRect = (Find-ById $form 'SS').Current.BoundingRectangle
Invoke-ById $form 'Query'
Start-Sleep -Seconds $WaitQuerySec
# 조회가 끝날 때까지 기다린다: 새 창(진행/메시지)이 없고, 로딩바가 숨고, 그리드 화면이 3번 연속 그대로일 때 (최대 60초, 넘으면 실패)
$q = Wait-KsysQueryDone -MaxSec 60 `
    -ExtraWindows { @(Get-KsysExtraWindows $form | Where-Object { $baseWin -notcontains $_.Hwnd -and $_.Title -ne 'Message' }) } `
    -ProgressVisible { $pb = $form.FindFirst($TS::Descendants, (New-Object System.Windows.Automation.PropertyCondition($AE::AutomationIdProperty, 'PART_ProgLoading'))); [bool]($pb -and -not $pb.Current.IsOffscreen) } `
    -GridHash { Get-RegionHash $gridRect } `
    -MessageUp { [bool](Find-KsysWindow 'Message') }
Write-Host ("조회 대기: {0} ({1} ms)" -f $q.Reason, $q.WaitedMs)
if ($q.Reason -eq 'Timeout') { throw '60초 안에 조회가 끝난 것을 확인하지 못했습니다. 이전 조회 결과나 덜 채워진 표를 내보내지 않도록 중단합니다' }
$msg = Find-KsysWindow 'Message'
if ($msg) {
    $text = & (Get-Module ksys) { param($w) Get-KsysMessageText $w } $msg
    $closed = if (Confirm-KsysMessage) { '' } else { " (버튼이 [확인] 하나가 아니어서 누르지 않았습니다. 직접 닫으세요)" }
    throw "조회 후 K-System 메시지가 떴습니다: $text$closed"
}
Write-Host '조회 완료'
if ($NoExport) { return }

$form = Get-KsysForm $FORM_ID
$grid = Find-ById $form 'SS'
Import-Module (Join-Path $PSScriptRoot 'rpa\gridexport.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'rpa\excelgrab.psm1') -Force -DisableNameChecking

# ---- 엑셀 내보내기: 그리드 왼쪽 위 모서리 셀 클릭(전체 선택) -> 그리드 우클릭 -> "Excel로 전송하기" ----
# 그리드와 우클릭 메뉴는 UI Automation에 보이지 않으므로 그리드 영역(UIA)과 창 목록(Win32)으로 찾는다. 자세한 설명: README.
$dump = New-Object System.Collections.Generic.List[string]
$dump.Add('=== export dump {0} ===' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
$log = { param($s) Write-Host $s; $dump.Add([string]$s) }
$dumpPath = Join-Path $logDir 'export_dump.txt'
$writeDump = { [System.IO.File]::WriteAllLines($dumpPath, $dump, (New-Object System.Text.UTF8Encoding $true)) }

$plan = Get-GridPlan $grid.Current.BoundingRectangle $CornerOffsetX $CornerOffsetY $RightClickOffsetX $RightClickOffsetY
& $log ('그리드 영역: {0},{1} {2}x{3}' -f $plan.Grid.X, $plan.Grid.Y, $plan.Grid.Width, $plan.Grid.Height)
$script:attempt = 0
$shots = New-Object System.Collections.Generic.List[string]   # menu screenshots: kept only when this run fails
$dropShots = { foreach ($f in $shots) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
$rightClickAndShoot = {
    param($x, $y)
    Invoke-ScreenRightClick $x $y
    Start-Sleep -Milliseconds 400
    $script:attempt++
    $shot = Join-Path $logDir ('export_menu_{0}.png' -f $script:attempt)
    try { Save-ScreenImage $shot; $shots.Add($shot) } catch { }
}

# K-System이 저장창 대신 이미 떠 있는 엑셀에 새 통합문서(Excel_14자리숫자)를 여는 경우를 위해, 누르기 전에 열려 있는 통합문서 이름만 읽어 둔다(읽기 전용).
$booksBefore = $null
try { $booksBefore = @(Get-OpenWorkbookNames -Log $log); & $log ("지금 열려 있는 엑셀 통합문서 {0}개(이름만 기록, 건드리지 않음)" -f $booksBefore.Count) }
catch { & $log "열린 엑셀 통합문서 목록을 읽지 못했습니다: $($_.Exception.Message)" }

Enable-KsysForeground $form   # 클릭 직전에 K-System 창을 다시 앞으로 (실패하면 front_dump.txt를 쓰고 중단)
try {
    $res = Invoke-GridExportMenu -Activate { Enable-KsysForeground $form } -Plan $plan -MenuPatterns $ExportMenuPattern -Log $log -RightClick $rightClickAndShoot
} catch {
    & $log "실패: $($_.Exception.Message)"
    & $writeDump
    throw
}
if ($res.Popup) { foreach ($l in (Get-WindowDump $res.Popup '팝업 메뉴')) { $dump.Add($l) } } else { $dump.Add('팝업 메뉴 창: 감지 못함') }
foreach ($l in (Get-WindowDump $res.Window "후속 창($($res.Kind))")) { $dump.Add($l) }
& $log ("내보내기 메뉴 방법: {0} / 후속 창: {1} '{2}'" -f $res.Method, $res.Kind, $res.Window.Title)
& $writeDump

if ($res.Kind -notin 'SaveDialog', 'Excel') {
    # 예상 밖 창: 멈추기 전에 사진과 화면에 보이는 모든 글(목록의 행/칸 포함)을 남긴다. 이 창의 버튼은 누르지 않는다.
    $fu = Join-Path $logDir 'followup_1.png'
    try { if (Save-WindowImage $res.Window $fu) { & $log "후속 창 사진: $fu" } } catch { & $log "후속 창 사진을 못 찍었습니다: $($_.Exception.Message)" }
    foreach ($l in (Get-WindowTextDump $res.Window)) { $dump.Add($l) }
    & $writeDump
}
if ($res.Kind -eq 'Excel') {
    # 저장창 없이 엑셀이 직접 열렸다: 실행 중인 엑셀에 붙어 새로 생긴 Excel_<14자리> 통합문서 하나만 xlsx로 저장하고 그것만 닫는다.
    if ($null -eq $booksBefore) {
        throw "'Excel로 전송하기' 뒤 엑셀이 열렸지만 클릭 전 통합문서 목록을 읽지 못해 새 통합문서를 가려낼 수 없습니다. 저장하지 않고 멈춥니다(엑셀은 닫지 않았습니다)"
    }
    try {
        $saved = Save-ExportedWorkbook -Before $booksBefore -TargetDir $OutDir -Title $res.Window.Title -Log $log
    } catch {
        & $log "엑셀 통합문서 저장 실패: $($_.Exception.Message)"
        & $writeDump
        throw
    }
    $size = (Get-Item -LiteralPath $saved).Length
    & $log "엑셀 통합문서를 저장하고 닫았습니다: $saved ($size bytes)"
    & $writeDump
    & $dropShots
    Write-Host "저장 완료: $saved ($size bytes)"
    return $saved
}
if ($res.Kind -eq 'ErrorList') {
    throw "'Excel로 전송하기' 대신 '오류메시지 보기'가 눌렸습니다(잘못된 항목, lstError 창). 아무것도 더 누르지 않고 멈춥니다. 그 창은 자동으로 닫지 않았으니 직접 [Close]로 닫으세요. 팝업 크기와 클릭 위치는 출력\export_dump.txt와 export_menu_*.png에 있습니다"
}
if ($res.Kind -ne 'SaveDialog') {
    $msg = ''
    if ($res.Kind -eq 'Message') { $mw = Find-KsysWindow 'Message'; if ($mw) { $msg = & (Get-Module ksys) { param($w) Get-KsysMessageText $w } $mw } }
    throw "'Excel로 전송하기' 뒤에 예상한 저장창이 아닌 창($($res.Kind) '$($res.Window.Title)')이 떴습니다 $msg 아무것도 누르지 않고 멈춥니다. 출력\export_dump.txt를 확인하세요"
}

# ---- 파일 저장창: 이름을 넣고 [저장] ----
$target = Join-Path $OutDir ('발주품목_{0}_{1}_{2}.xlsx' -f $From.Replace('-', ''), $To.Replace('-', ''), (Get-Date -Format 'HHmmss'))
Save-ExportDialog $res.Window $target
& $log "저장창에 이름을 넣고 [저장]을 눌렀습니다: $target"

# 저장 완료 대기: 파일이 생기고 크기가 안정될 때까지
$deadline = (Get-Date).AddSeconds(60)
$last = -1
while ((Get-Date) -lt $deadline) {
    Start-Sleep -Milliseconds 800
    $note = Find-KsysWindow 'Message'
    if ($note) {   # 보이는 버튼이 [확인] 하나뿐인 안내창이면 닫는다. 취소·아니오가 있으면 누르지 않고 멈춘다
        $t = & (Get-Module ksys) { param($w) Get-KsysMessageText $w } $note
        & $log "저장 중 K-System 메시지: $t"
        if (-not (Confirm-KsysMessage)) {
            & $writeDump
            throw "저장 중 K-System 질문 창이 떴습니다. 버튼이 [확인] 하나가 아니어서 누르지 않고 중단합니다. 직접 확인하고 닫으세요: $t"
        }
    }
    if (Test-Path -LiteralPath $target) {
        $size = (Get-Item -LiteralPath $target).Length
        if ($size -gt 0 -and $size -eq $last) { Write-Host "저장 완료: $target ($size bytes)"; & $writeDump; & $dropShots; return $target }
        $last = $size
    }
}
$recent = @(Get-ChildItem -LiteralPath $OutDir -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -gt (Get-Date).AddMinutes(-3) } | ForEach-Object { $_.Name }) -join ', '
& $log "60초 안에 $target 이(가) 만들어지지 않았습니다. 최근 3분 내 변경된 파일: $recent"
& $writeDump
throw "60초 안에 파일이 만들어지지 않았습니다: $target (저장창에서 형식이 .xls 등으로 바뀌었는지 확인하세요. 최근 변경 파일: $recent)"