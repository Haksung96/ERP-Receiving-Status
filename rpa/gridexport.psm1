# Excel export from the FarPoint grid (class AKSpreadFP) of the K-System screen.
# The grid and its right-click popup are NOT exposed by UI Automation, so this module works from the grid's
# bounding rectangle plus Win32 window snapshots. Owner-described sequence (seen on screen):
#   1) left-click the small corner cell at the TOP-LEFT of the grid (row-number header, left of the 선택 header): selects all rows
#   2) right-click in the grid: popup menu, top to bottom
#        항목추가, 정렬, 시트설정, 시트초기화 | 차트설정, 차트로 보기 | 오류메시지 보기, Excel로 전송하기, 컬럼 필터, 검색
#   3) choose "Excel로 전송하기" (the 8th selectable item), then handle whatever window follows.
# Nothing here presses save/slip/delivery/delete; clicks are limited to the corner cell, the grid body and that menu.
Set-StrictMode -Version 3
Import-Module (Join-Path $PSScriptRoot 'ksys.psm1') -DisableNameChecking
Add-Type -AssemblyName System.Drawing

if (-not ('KsysWin' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public class KsysWinInfo { public long Hwnd; public uint Pid; public string Class; public string Title; public int L, T, R, B; }
public static class KsysWin {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc p, IntPtr l);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);
    public static List<KsysWinInfo> ListVisible() {
        var list = new List<KsysWinInfo>();
        EnumWindows((h, l) => {
            if (!IsWindowVisible(h)) return true;
            RECT r; if (!GetWindowRect(h, out r)) return true;
            if (r.Right - r.Left <= 0 || r.Bottom - r.Top <= 0) return true;
            uint pid; GetWindowThreadProcessId(h, out pid);
            var c = new StringBuilder(256); GetClassName(h, c, 256);
            var t = new StringBuilder(256); GetWindowText(h, t, 256);
            list.Add(new KsysWinInfo { Hwnd = h.ToInt64(), Pid = pid, Class = c.ToString(), Title = t.ToString(), L = r.Left, T = r.Top, R = r.Right, B = r.Bottom });
            return true;
        }, IntPtr.Zero);
        return list;
    }
    public static void RightClick() { mouse_event(0x0008, 0, 0, 0, UIntPtr.Zero); mouse_event(0x0010, 0, 0, 0, UIntPtr.Zero); }
}
'@
}

# Two popup menus exist (seen live). Right-click on a HEADER cell -> SHORT menu (항목추가, 정렬, 시트설정, 시트초기화 |
# 차트설정, 차트로 보기 | 오류메시지 보기, Excel로 전송하기, 컬럼 필터, 검색), about 234 px high.
# Right-click on an editable DATA cell -> LONG menu (잘라내기, 복사, 붙여넣기, 전체선택, 정렬, 차트설정, 차트로 보기, 합계,
# 반복삽입, 자동증가, 오류메시지 보기, Excel로 전송하기, 컬럼 필터, 검색), 324 px high (measured 166x324).
# In BOTH the target is the 3rd item from the bottom: popup bottom - 59 px (pitch ~22 px; 검색 at -15, 컬럼 필터 at -37, 오류메시지 보기 at -81).
$script:EXPORT_MENU = @('항목추가', '정렬', '시트설정', '시트초기화', '-', '차트설정', '차트로 보기', '-', '오류메시지 보기', 'Excel로 전송하기', '컬럼 필터', '검색')
$script:MENU_HEIGHT_PX = 234            # short menu height (menu top y~258, Excel item y~433 => bottom 492 - 59)
$script:MENU_HEIGHTS = @{ Short = 234; Long = 324 }
$script:MENU_HEIGHT_TOL = 12
$script:ITEM_FROM_BOTTOM = 59
$script:ITEM_FROM_LEFT = 80
$script:IGNORED_CLASSES = 'tooltips_class32', 'SysShadow', 'IME', 'MSCTFIME UI', 'CiceroUIWndFrame', 'ForegroundStaging'

# ---- pure helpers (unit-tested) ----

# 1-based position of the item among the SELECTABLE items (separators skipped): 8 for Excel로 전송하기.
function Get-MenuOrdinal([string]$Text = 'Excel로 전송하기') {
    $n = 0
    foreach ($m in $script:EXPORT_MENU) {
        if ($m -eq '-') { continue }
        $n++
        if ($m -eq $Text) { return $n }
    }
    throw "메뉴 목록에 '$Text'가 없습니다"
}

# Click points derived from the grid's UI Automation rectangle. Every point must lie inside the grid.
# The right click goes on a DATA cell of a read-only text column in the first data row below the green sum row
# (measured on screen: 납품예정일 column about 240 px from the grid's left edge, first data row about 60 px from its top).
# Never the 선택/확정/중단 checkbox columns, never the header row (a header right-click opened no popup). RightX -1 = grid middle.
function Get-GridPlan($Rect, [int]$CornerX = 20, [int]$CornerY = 12, [int]$RightX = 240, [int]$RightY = 60) {
    if ($Rect.Width -lt 200 -or $Rect.Height -lt 120 -or $Rect.X -lt -10000) { throw "그리드 영역이 비정상입니다 ($($Rect.X),$($Rect.Y),$($Rect.Width)x$($Rect.Height)). 창이 최소화되어 있지 않은지 확인하세요" }
    $plan = @{
        Grid = $Rect
        Corner = @{ X = [int]($Rect.X + $CornerX); Y = [int]($Rect.Y + $CornerY) }
        RightClick = @{ X = [int]$(if ($RightX -lt 0) { $Rect.X + $Rect.Width / 2 } else { $Rect.X + $RightX }); Y = [int]($Rect.Y + $RightY) }
    }
    foreach ($k in 'Corner', 'RightClick') {
        $p = $plan[$k]
        if ($p.X -lt $Rect.X -or $p.X -gt $Rect.X + $Rect.Width -or $p.Y -lt $Rect.Y -or $p.Y -gt $Rect.Y + $Rect.Height) { throw "$k 위치가 그리드 밖입니다" }
    }
    return $plan
}

# 'Short' | 'Long' when the popup height matches one of the two known menus, else $null.
function Get-MenuKind($Win) {
    $h = $Win.B - $Win.T; $w = $Win.R - $Win.L
    if ($w -lt 100 -or $w -gt 300) { return $null }
    foreach ($k in 'Short', 'Long') { if ([Math]::Abs($h - $script:MENU_HEIGHTS[$k]) -le $script:MENU_HEIGHT_TOL) { return $k } }
    return $null
}

# Click point of "Excel로 전송하기": measured from the popup BOTTOM (not a ratio), the same in both menus. $null for an unknown popup.
function Get-BottomMenuPoint($Win) {
    if (-not (Get-MenuKind $Win)) { return $null }
    return @{ X = [int][Math]::Min($Win.L + $script:ITEM_FROM_LEFT, $Win.R - 10); Y = [int]($Win.B - $script:ITEM_FROM_BOTTOM) }
}

# Windows present in After but not in Before (by handle).
function Get-NewWindows($Before, $After) {
    $seen = @{}
    foreach ($w in @($Before)) { if ($w) { $seen[[string]$w.Hwnd] = $true } }
    return @(@($After) | Where-Object { $_ -and -not $seen.ContainsKey([string]$_.Hwnd) })
}

# Menu | Message | SaveDialog | Dialog | Other (K-System windows), Excel (a spreadsheet program), Ignore.
function Get-WindowKind($W) {
    if ($script:IGNORED_CLASSES -contains $W.Class) { return 'Ignore' }
    if ($W.Proc -match '^(EXCEL|ET|wps|WPS)$') { return 'Excel' }
    if ($W.Proc -ne 'Angkor.Ylw.Main.MainWin45') { return 'Ignore' }
    if ($W.Class -eq '#32768') { return 'Menu' }
    if ($W.Title -eq 'Message') { return 'Message' }
    if ($W.Class -eq '#32770' -and $W.Title -match '저장|Save|다른 이름') { return 'SaveDialog' }
    if ($W.Class -eq '#32770') { return 'Dialog' }
    if ($W.Title) { return 'Other' }
    return 'Ignore'
}

# Which new window looks like the popup menu: a #32768 menu, else a K-System window of menu-like size without a title.
function Find-PopupCandidate($NewWindows) {
    $ks = @(@($NewWindows) | Where-Object { $_ -and $_.Proc -eq 'Angkor.Ylw.Main.MainWin45' -and ($script:IGNORED_CLASSES -notcontains $_.Class) })
    $menu = @($ks | Where-Object { $_.Class -eq '#32768' })
    if ($menu.Count) { return $menu[0] }
    $sized = @($ks | Where-Object { $_.Class -ne '#32770' -and -not $_.Title -and ($_.R - $_.L) -ge 60 -and ($_.R - $_.L) -le 500 -and ($_.B - $_.T) -ge 100 -and ($_.B - $_.T) -le 450 })
    if ($sized.Count) { return $sized[0] }
    return $null
}

# Item whose text matches one of the patterns ('*Excel*|*엑셀*'); '&' accelerators and spaces ignored.
function Select-MenuItemByText($Items, [string]$Patterns = '*Excel*|*엑셀*') {
    foreach ($it in @($Items)) {
        if (-not $it) { continue }
        $t = ([string]$it.Text) -replace '[&\s]', ''
        foreach ($p in ($Patterns -split '\|')) { if ($t -like $p) { return $it } }
    }
    return $null
}

# ---- real-system steps (default implementations; the orchestrator can run on fakes instead) ----

function Get-TopWindows {
    $names = @{}
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($w in [KsysWin]::ListVisible()) {
        if (-not $names.ContainsKey($w.Pid)) {
            $p = Get-Process -Id $w.Pid -ErrorAction SilentlyContinue
            $names[$w.Pid] = if ($p) { $p.ProcessName } else { '' }
        }
        $out.Add([pscustomobject]@{ Hwnd = $w.Hwnd; Pid = $w.Pid; Proc = $names[$w.Pid]; Class = $w.Class; Title = $w.Title
            L = $w.L; T = $w.T; R = $w.R; B = $w.B })
    }
    return $out.ToArray()
}

function Invoke-ScreenRightClick([int]$X, [int]$Y) {
    $pt = New-Object KsysNative+POINT
    $pt.X = $X; $pt.Y = $Y
    if (-not (Test-KsysWindow ([KsysNative]::WindowFromPoint($pt)))) { throw "우클릭 위치($X, $Y)에 K-System이 아닌 창이 있어 중단합니다" }
    [void][KsysNative]::SetCursorPos($X, $Y)
    [KsysWin]::RightClick()
}

# Items readable through UI Automation for a window handle (empty when the popup exposes nothing).
function Read-PopupItems($W) {
    try {
        $root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr][long]$W.Hwnd)
        $items = @()
        foreach ($e in $root.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) {
            $c = $e.Current
            if (-not $c.Name -or $c.IsOffscreen) { continue }
            $r = $c.BoundingRectangle
            $items += [pscustomobject]@{ Text = $c.Name; Type = $c.ControlType.ProgrammaticName; L = [int]$r.X; T = [int]$r.Y; R = [int]($r.X + $r.Width); B = [int]($r.Y + $r.Height) }
        }
        return $items
    } catch { return @() }
}

# The K-System 'Message' window with the error list (lstError) = the WRONG menu item (오류메시지 보기) was pressed.
function Test-ErrorListWindow($W) {
    try {
        $root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr][long]$W.Hwnd)
        $e = $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'lstError')))
        return [bool]$e
    } catch { return $false }
}

# True when the window has the common save-dialog controls (file name edit id 1001 + button id 1).
function Test-SaveDialogControls($W) {
    try {
        $root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr][long]$W.Hwnd)
        $ae = [System.Windows.Automation.AutomationElement]
        $edit = $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.AndCondition(
            (New-Object System.Windows.Automation.PropertyCondition($ae::AutomationIdProperty, '1001')),
            (New-Object System.Windows.Automation.PropertyCondition($ae::ControlTypeProperty, [System.Windows.Automation.ControlType]::Edit)))))
        $btn = $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.AndCondition(
            (New-Object System.Windows.Automation.PropertyCondition($ae::AutomationIdProperty, '1')),
            (New-Object System.Windows.Automation.PropertyCondition($ae::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)))))
        return [bool]($edit -and $btn)
    } catch { return $false }
}

function Send-KsysKeys([string]$Keys) {
    Assert-KsysFront
    [System.Windows.Forms.SendKeys]::SendWait($Keys)
}

# ---- orchestrator ----

# corner click (+ selection check) -> right click on a data cell -> verified popup -> click "Excel로 전송하기" -> wait for the next window.
# ONE attempt, no blind fallbacks: when no popup of a verified height (324 long / 234 short) shows up, nothing is pressed
# (ESC only when a popup exists) and the run stops with the screenshot/dump as evidence.
# Returns [pscustomobject]@{ Method; Window; Kind; Popup } or throws with everything seen logged through -Log.
function Invoke-GridExportMenu {
    param(
        [Parameter(Mandatory)]$Plan,
        [string]$MenuPatterns = '*Excel*|*엑셀*',
        [int]$WaitSec = 20,
        [int]$PopupWaitMs = 1500,
        [scriptblock]$Snapshot = { Get-TopWindows },
        [scriptblock]$ClickCorner = { param($x, $y) Invoke-ScreenClick $x $y },
        [scriptblock]$RightClick = { param($x, $y) Invoke-ScreenRightClick $x $y },
        [scriptblock]$LeftClick = { param($x, $y) Invoke-ScreenClick $x $y },
        [scriptblock]$Keys = { param($k) Send-KsysKeys $k },
        [scriptblock]$ReadItems = { param($w) Read-PopupItems $w },
        [scriptblock]$IsSaveDialog = { param($w) Test-SaveDialogControls $w },
        [scriptblock]$IsErrorList = { param($w) Test-ErrorListWindow $w },
        [scriptblock]$RegionHash = { param($r) Get-RegionHash $r },   # screen hash of the data rows: a change = rows got selected
        [scriptblock]$Activate = { },   # called right before the corner click and the right click
        [scriptblock]$Pause = { param($ms) Start-Sleep -Milliseconds $ms },
        [scriptblock]$Log = { param($s) Write-Host $s }
    )
    $g = $Plan.Grid
    $area = [pscustomobject]@{ X = $g.X + 40; Y = $g.Y + 50; Width = [Math]::Max(1, [Math]::Min(600, $g.Width - 80)); Height = [Math]::Max(1, [Math]::Min(200, $g.Height - 60)) }
    & $Activate
    $h0 = & $RegionHash $area
    & $Log ("[내보내기] 모서리 셀 클릭 ({0}, {1}) - 전체 행 선택" -f $Plan.Corner.X, $Plan.Corner.Y)
    & $ClickCorner $Plan.Corner.X $Plan.Corner.Y
    & $Pause 300
    $h1 = & $RegionHash $area
    if (-not $h0 -or -not $h1) { & $Log '  행 선택 확인: 화면을 비교하지 못해 확인 불가(그대로 진행)' }
    elseif ($h1 -ne $h0) { & $Log '  행 선택 확인: 데이터 행 화면이 바뀜(선택된 것으로 봄)' }
    else {
        & $Log '  행 선택 확인: 화면 변화 없음 -> 모서리 셀을 한 번만 다시 클릭'
        & $Activate
        & $ClickCorner $Plan.Corner.X $Plan.Corner.Y
        & $Pause 300
        $h2 = & $RegionHash $area
        if ($h2 -and $h2 -ne $h1) { & $Log '  두 번째 클릭 뒤 데이터 행 화면이 바뀜(선택된 것으로 봄)' }
        else { & $Log '  두 번째에도 화면 변화 없음(이미 전체 선택이었을 수 있음). 그대로 진행' }
    }
    & $Pause 100

    & $Activate
    $before = & $Snapshot
    & $Log ("[내보내기] 데이터 셀 우클릭 ({0}, {1})" -f $Plan.RightClick.X, $Plan.RightClick.Y)
    & $RightClick $Plan.RightClick.X $Plan.RightClick.Y
    $popup = $null; $new = @()
    $polls = [Math]::Max(1, [int][Math]::Ceiling($PopupWaitMs / 250.0))
    for ($i = 0; $i -lt $polls -and -not $popup; $i++) {
        & $Pause 250
        $new = @(Get-NewWindows $before (& $Snapshot))
        $popup = Find-PopupCandidate $new
    }
    foreach ($w in $new) { & $Log ("  새 창: proc={0} class={1} title='{2}' rect={3},{4},{5},{6}" -f $w.Proc, $w.Class, $w.Title, $w.L, $w.T, $w.R, $w.B) }
    if (-not $popup) {
        & $Log '  팝업 창을 찾지 못했습니다. 아무것도 누르지 않고 멈춥니다(키보드·상대 위치 대체 없음)'
        throw '우클릭 팝업 메뉴가 나타나지 않아 아무것도 누르지 않고 멈춥니다. 출력\export_menu_1.png와 export_dump.txt를 확인하세요'
    }
    $kind0 = Get-MenuKind $popup
    if (-not $kind0) {
        & $Log ("  팝업 크기 {0}x{1}이 예상(짧은 메뉴 {2}px / 긴 메뉴 {3}px 높이)과 달라 아무것도 누르지 않고 멈춥니다" -f ($popup.R - $popup.L), ($popup.B - $popup.T), $script:MENU_HEIGHTS.Short, $script:MENU_HEIGHTS.Long)
        & $Keys '{ESC}'   # a popup exists: close it
        throw '우클릭 팝업 메뉴가 예상한 크기가 아니어서 항목을 누르지 않고 멈춥니다. 출력\export_dump.txt와 export_menu_1.png를 확인하세요'
    }
    & $Log ("  팝업 종류: {0} 메뉴 ({1}px)" -f $(if ($kind0 -eq 'Short') { '짧은' } else { '긴(데이터 셀 우클릭)' }), ($popup.B - $popup.T))
    $items = @(& $ReadItems $popup)
    $hit = Select-MenuItemByText $items $MenuPatterns
    if ($hit) { $pt = @{ X = [int](($hit.L + $hit.R) / 2); Y = [int](($hit.T + $hit.B) / 2) }; $how = 'Popup-UIA' }
    else { $pt = Get-BottomMenuPoint $popup; $how = 'Popup-하단기준' }
    & $Log ("  메뉴 항목 클릭 ({0}, {1}) [{2}]" -f $pt.X, $pt.Y, $how)
    & $LeftClick $pt.X $pt.Y

    # wait for the window that follows the click
    $deadline = (Get-Date).AddSeconds($WaitSec)
    $skip = @($new | ForEach-Object { [string]$_.Hwnd })
    do {
        & $Pause 400
        $after = & $Snapshot
        foreach ($w in (Get-NewWindows $before $after)) {
            if ($skip -contains [string]$w.Hwnd) { continue }
            $kind = Get-WindowKind $w
            if ($kind -eq 'Dialog' -and (& $IsSaveDialog $w)) { $kind = 'SaveDialog' }
            if ($kind -eq 'Message' -and (& $IsErrorList $w)) {
                $kind = 'ErrorList'
                & $Log ("[내보내기] 잘못된 항목을 눌렀습니다: '오류메시지 보기' 창(lstError)이 열렸습니다. 방법 '{0}'. 이 창은 자동으로 닫지 않습니다" -f $how)
            }
            if ($kind -in 'SaveDialog', 'Excel', 'Message', 'Dialog', 'ErrorList') {
                & $Log ("[내보내기] 방법 '{0}' 성공: 새 창 {1} '{2}' ({3})" -f $how, $kind, $w.Title, $w.Class)
                return [pscustomobject]@{ Method = $how; Window = $w; Kind = $kind; Popup = $popup }
            }
        }
    } while ((Get-Date) -lt $deadline)
    & $Log ("  '{0}' 클릭 뒤에 저장창/엑셀 창이 나타나지 않았습니다" -f $how)
    if (@(& $Snapshot | Where-Object { [string]$_.Hwnd -eq [string]$popup.Hwnd }).Count) { & $Keys '{ESC}' }   # only if the popup is still there
    throw "'Excel로 전송하기'를 눌렀지만 저장창이나 엑셀 창이 나타나지 않았습니다. 출력\export_dump.txt와 export_menu_1.png를 확인하세요"
}

# Save-as dialog: file name + [저장]. Only the dialog's own two controls are used.
function Save-ExportDialog($W, [string]$Target) {
    $root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr][long]$W.Hwnd)
    $ae = [System.Windows.Automation.AutomationElement]; $ts = [System.Windows.Automation.TreeScope]; $ct = [System.Windows.Automation.ControlType]
    $nameBox = $root.FindFirst($ts::Descendants, (New-Object System.Windows.Automation.AndCondition(
        (New-Object System.Windows.Automation.PropertyCondition($ae::AutomationIdProperty, '1001')),
        (New-Object System.Windows.Automation.PropertyCondition($ae::ControlTypeProperty, $ct::Edit)))))
    $saveBtn = $root.FindFirst($ts::Descendants, (New-Object System.Windows.Automation.AndCondition(
        (New-Object System.Windows.Automation.PropertyCondition($ae::AutomationIdProperty, '1')),
        (New-Object System.Windows.Automation.PropertyCondition($ae::ControlTypeProperty, $ct::Button)))))
    if (-not $nameBox -or -not $saveBtn) { throw '저장창에서 파일 이름 칸 또는 [저장] 버튼을 찾지 못했습니다' }
    (Get-Pattern $nameBox ([System.Windows.Automation.ValuePattern]::Pattern)).SetValue($Target)
    (Get-Pattern $saveBtn ([System.Windows.Automation.InvokePattern]::Pattern)).Invoke()
}

# Text lines describing a window and (for K-System windows) its UI Automation controls, for export_dump.txt.
function Get-WindowDump($W, [string]$Label) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add(("{0}: proc={1} class={2} title='{3}' rect={4},{5},{6},{7} ({8}x{9})" -f $Label, $W.Proc, $W.Class, $W.Title, $W.L, $W.T, $W.R, $W.B, ($W.R - $W.L), ($W.B - $W.T)))
    try {
        $root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr][long]$W.Hwnd)
        foreach ($e in $root.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) {
            $c = $e.Current
            if (-not $c.Name -and -not $c.AutomationId) { continue }
            $lines.Add(("    {0} id='{1}' name='{2}' class='{3}' rect={4}" -f $c.ControlType.ProgrammaticName, $c.AutomationId, $c.Name, $c.ClassName, $c.BoundingRectangle))
        }
    } catch { $lines.Add("    (UI Automation으로 읽지 못함: $($_.Exception.Message))") }
    return $lines.ToArray()
}

# One text line per UI Automation element that has any text (name / value), used to record what a window said.
function Format-UiaTextLine([string]$Type, [string]$Id, [string]$Name, [string]$Value, [string]$Class) {
    if (-not $Name -and -not $Value) { return $null }
    $v = if ($Value -and $Value -ne $Name) { " value='$($Value -replace '\s+', ' ')'" } else { '' }
    return ("    {0} id='{1}' class='{2}' text='{3}'{4}" -f ($Type -replace 'ControlType\.', ''), $Id, $Class, ($Name -replace '\s+', ' '), $v)
}

# Every text a window shows (list rows/cells, labels, edit values), read with UI Automation. Reads only; never presses anything.
function Get-WindowTextDump($W, [int]$Max = 3000) {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add(("--- 창 내용 hwnd={0} proc={1} class={2} title='{3}'" -f $W.Hwnd, $W.Proc, $W.Class, $W.Title))
    try {
        $root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr][long]$W.Hwnd)
        $n = 0
        foreach ($e in $root.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) {
            if (++$n -gt $Max) { $lines.Add("    ... ($Max개에서 자름)"); break }
            try {
                $c = $e.Current
                $val = ''
                $vp = $null
                if ($e.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$vp)) { $val = [string]$vp.Current.Value }
                $l = Format-UiaTextLine $c.ControlType.ProgrammaticName $c.AutomationId $c.Name $val $c.ClassName
                if ($l) { $lines.Add($l) }
            } catch { }
        }
        if ($n -eq 0) { $lines.Add('    (읽을 수 있는 요소가 없음)') }
    } catch { $lines.Add("    (UI Automation으로 읽지 못함: $($_.Exception.Message))") }
    return $lines.ToArray()
}

# Screenshot of one window's rectangle (screen read only).
function Save-WindowImage($W, [string]$Path) {
    $v = [System.Windows.Forms.SystemInformation]::VirtualScreen
    $l = [Math]::Max($W.L, $v.Left); $t = [Math]::Max($W.T, $v.Top)
    $w = [Math]::Min($W.R, $v.Right) - $l; $h = [Math]::Min($W.B, $v.Bottom) - $t
    if ($w -le 0 -or $h -le 0) { return $false }
    $bmp = New-Object System.Drawing.Bitmap $w, $h
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($l, $t, 0, 0, $bmp.Size)
    $bmp.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose(); $bmp.Dispose()
    return $true
}

# Dry run helper: screenshot with the planned click points marked (reads the screen only).
function Save-PlanImage([string]$Path, $Plan) {
    $b = [System.Windows.Forms.SystemInformation]::VirtualScreen
    $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($b.X, $b.Y, 0, 0, $bmp.Size)
    $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::Red), 3
    $blue = New-Object System.Drawing.Pen ([System.Drawing.Color]::Blue), 3
    $r = $Plan.Grid
    $g.DrawRectangle($pen, [int]($r.X - $b.X), [int]($r.Y - $b.Y), [int]$r.Width, [int]$r.Height)
    foreach ($pair in @(@($Plan.Corner, $pen), @($Plan.RightClick, $blue))) {
        $p = $pair[0]; $x = [int]($p.X - $b.X); $y = [int]($p.Y - $b.Y)
        $g.DrawEllipse($pair[1], $x - 8, $y - 8, 16, 16)
        $g.DrawLine($pair[1], $x - 14, $y, $x + 14, $y); $g.DrawLine($pair[1], $x, $y - 14, $x, $y + 14)
    }
    $bmp.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose(); $bmp.Dispose()
}

Export-ModuleMember -Function Get-MenuOrdinal, Get-GridPlan, Get-MenuKind, Get-BottomMenuPoint, Get-NewWindows, Get-WindowKind,
    Find-PopupCandidate, Select-MenuItemByText, Get-TopWindows, Invoke-ScreenRightClick, Read-PopupItems, Test-SaveDialogControls, Test-ErrorListWindow,
    Invoke-GridExportMenu, Save-ExportDialog, Get-WindowDump, Save-PlanImage, Format-UiaTextLine, Get-WindowTextDump, Save-WindowImage
