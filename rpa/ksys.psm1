# K-System (KSystem ver.5 Genuine, WPF) UI Automation helpers.
# Controls are located by AutomationId (found by inspecting the live UI), never by screen position,
# except inside FarPoint grids which expose no cells to UI Automation.
Set-StrictMode -Version 3
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName WindowsBase

$script:AE = [System.Windows.Automation.AutomationElement]
$script:TS = [System.Windows.Automation.TreeScope]
$script:CT = [System.Windows.Automation.ControlType]
$script:ProcessName = 'Angkor.Ylw.Main.MainWin45'

if (-not ('KsysNative' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class KsysNative {
    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X; public int Y; }
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);
    [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int cmd);
    [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(POINT p);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
    public const uint LEFTDOWN = 0x0002, LEFTUP = 0x0004, KEYUP = 0x0002;
    public const byte VK_MENU = 0x12;
    public const int SW_RESTORE = 9;
}
'@
}

function New-IdCondition([string]$Id) {
    New-Object System.Windows.Automation.PropertyCondition($script:AE::AutomationIdProperty, $Id)
}

function Get-KsysWindows {
    $result = @()
    foreach ($p in (Get-Process -Name $script:ProcessName -ErrorAction SilentlyContinue)) {
        $pc = New-Object System.Windows.Automation.PropertyCondition($script:AE::ProcessIdProperty, $p.Id)
        $result += @($script:AE::RootElement.FindAll($script:TS::Children, $pc))
    }
    return $result
}

# The form exists in the UI tree only while its tab is selected.
function Find-KsysForm([string]$FormId) {
    foreach ($w in Get-KsysWindows) {
        $f = $w.FindFirst($script:TS::Descendants, (New-IdCondition $FormId))
        if ($f) { return $f }
    }
    return $null
}

function Get-KsysForm([string]$FormId) {
    $f = Find-KsysForm $FormId
    if ($f) { return $f }
    throw "K-System 화면($FormId)을 찾지 못했습니다. 해당 탭을 열어 두세요."
}

# ---- Open a screen from the left menu tree (navigation only; no data is written) ----
# Seen live: the tab strip is NOT in the UI Automation tree, but the left menu is ('treeview' > TreeItem).
# TreeItems offer Select / Expand only (no Invoke), and the caption is a Text child of the item.

function Find-KsysMenuItem([string]$MenuText) {
    $textCond = New-Object System.Windows.Automation.AndCondition(
        (New-Object System.Windows.Automation.PropertyCondition($script:AE::ControlTypeProperty, $script:CT::Text)),
        (New-Object System.Windows.Automation.PropertyCondition($script:AE::NameProperty, $MenuText)))
    $itemCond = New-Object System.Windows.Automation.PropertyCondition($script:AE::ControlTypeProperty, $script:CT::TreeItem)
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    foreach ($w in Get-KsysWindows) {
        $tree = $w.FindFirst($script:TS::Descendants, (New-IdCondition 'treeview'))
        if (-not $tree) { continue }
        for ($round = 0; $round -lt 6; $round++) {
            $t = $tree.FindFirst($script:TS::Descendants, $textCond)
            if ($t) {
                $node = $walker.GetParent($t)
                while ($node -and $node.Current.ControlType -ne $script:CT::TreeItem) { $node = $walker.GetParent($node) }
                if ($node) { return $node }
            }
            # Not visible: unfold collapsed menu groups (view only), then look again.
            $unfolded = $false
            foreach ($ti in $tree.FindAll($script:TS::Descendants, $itemCond)) {
                $ec = $null
                if ($ti.TryGetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern, [ref]$ec) -and
                    $ec.Current.ExpandCollapseState -eq [System.Windows.Automation.ExpandCollapseState]::Collapsed) {
                    $ec.Expand(); $unfolded = $true
                }
            }
            if (-not $unfolded) { break }
            Start-Sleep -Milliseconds 300
        }
    }
    return $null
}

# Select a menu item and open it: Enter key (default) or a double click on the item's own UI Automation rectangle.
# The Enter key is sent only when keyboard focus is verified to be that very menu item.
function Invoke-KsysMenuItem($Item, [switch]$DoubleClick) {
    [void](Initialize-KsysWindow $Item)   # restores a minimized window, brings it to the front
    $sp = $null
    if ($Item.TryGetCurrentPattern([System.Windows.Automation.ScrollItemPattern]::Pattern, [ref]$sp)) { $sp.ScrollIntoView() }
    (Get-Pattern $Item ([System.Windows.Automation.SelectionItemPattern]::Pattern)).Select()
    Start-Sleep -Milliseconds 200
    if ($DoubleClick) {
        $c = $Item.Current
        if ($c.IsOffscreen -or $c.BoundingRectangle.Width -le 0) { throw '메뉴 항목이 화면에 보이지 않아 더블클릭하지 않습니다' }
        $p = Get-CenterPoint $Item
        if (-not (Test-PointOnElement $Item $p)) { throw '더블클릭 위치가 메뉴 항목이 아니어서 중단합니다' }
        Invoke-ScreenClick $p.X $p.Y -Double
        return
    }
    $Item.SetFocus()
    Start-Sleep -Milliseconds 150
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    $onItem = $false
    for ($n = $script:AE::FocusedElement; $n; $n = $walker.GetParent($n)) {
        if ([System.Windows.Automation.Automation]::Compare($n, $Item)) { $onItem = $true; break }
    }
    if (-not $onItem) { throw '키보드 포커스가 메뉴 항목이 아니어서 Enter를 보내지 않습니다' }
    Assert-KsysFront
    [System.Windows.Forms.SendKeys]::SendWait('{ENTER}')
}

# Return the form element, opening its screen from the left menu when it is not the open tab.
# FindForm / FindMenu / Activate are replaceable so the decision flow can be tested without K-System.
function Open-KsysScreen([string]$FormId, [string]$MenuText, [switch]$AllowDoubleClick, [switch]$SkipEnter, [int]$WaitSec = 10,
    [scriptblock]$FindForm = { param($id) Find-KsysForm $id },
    [scriptblock]$FindMenu = { param($text) Find-KsysMenuItem $text },
    [scriptblock]$Activate = { param($item, $double) Invoke-KsysMenuItem $item -DoubleClick:$double }) {
    $wait = {
        $deadline = (Get-Date).AddSeconds($WaitSec)
        do {
            $f = & $FindForm $FormId
            if ($f) { return $f }
            Start-Sleep -Milliseconds 300
        } while ((Get-Date) -lt $deadline)
        return $null
    }
    $form = & $FindForm $FormId
    if ($form) { return $form }
    Write-Host "화면($FormId)이 현재 탭이 아닙니다. 왼쪽 메뉴에서 '$MenuText'를 엽니다."
    $item = & $FindMenu $MenuText
    if (-not $item) { throw "왼쪽 메뉴에서 '$MenuText'를 찾지 못했습니다. 메뉴 패널이 접혀 있거나 이름이 다릅니다. 직접 탭을 열어 두세요." }
    if ($SkipEnter) {   # Enter never opened the screen in live runs: go straight to the double click
        & $Activate $item $true
        $form = & $wait
        if ($form) { return $form }
        throw "'$MenuText'를 열지 못했습니다(메뉴 항목 더블클릭 후 화면이 나타나지 않음). 출력\ui_dump.txt(dump_ui.ps1)로 화면 상태를 확인하세요."
    }
    & $Activate $item $false
    $form = & $wait
    if ($form) { return $form }
    if (-not $AllowDoubleClick) {
        throw "Enter로는 '$MenuText'가 열리지 않았습니다. 직접 탭을 열어 두거나, 메뉴 항목 더블클릭을 허용하려면 -MenuDoubleClick을 붙여 다시 실행하세요."
    }
    Write-Host 'Enter로 열리지 않아 메뉴 항목을 더블클릭합니다.'
    & $Activate $item $true
    $form = & $wait
    if ($form) { return $form }
    throw "'$MenuText'를 열지 못했습니다. 출력\ui_dump.txt(dump_ui.ps1)로 화면 상태를 확인하세요."
}

function Find-ById($Root, [string]$Id) {
    $e = $Root.FindFirst($script:TS::Descendants, (New-IdCondition $Id))
    if (-not $e) { throw "컨트롤 '$Id'를 찾지 못했습니다" }
    return $e
}

function Find-FirstOfType($Root, $ControlType) {
    $c = New-Object System.Windows.Automation.PropertyCondition($script:AE::ControlTypeProperty, $ControlType)
    $e = $Root.FindFirst($script:TS::Descendants, $c)
    if (-not $e) { throw "하위 $($ControlType.ProgrammaticName)를 찾지 못했습니다" }
    return $e
}

function Get-Pattern($Element, $Pattern) {
    $obj = $null
    if ($Element.TryGetCurrentPattern($Pattern, [ref]$obj)) { return $obj }
    throw "'$($Element.Current.AutomationId)'에서 $($Pattern.ProgrammaticName)를 쓸 수 없습니다"
}

# Keys and clicks go to whatever window is in front, so every keyboard/mouse step first checks it is K-System.
function Test-KsysWindow([IntPtr]$Hwnd) {
    if ($Hwnd -eq [IntPtr]::Zero) { return $false }
    $procId = [uint32]0
    [KsysNative]::GetWindowThreadProcessId($Hwnd, [ref]$procId) | Out-Null
    $p = Get-Process -Id $procId -ErrorAction SilentlyContinue
    return [bool]($p -and $p.ProcessName -eq $script:ProcessName)
}

# ---- Foreground diagnostics and activation (own type: KsysNative may already be loaded from an older copy) ----
if (-not ('KsysFront' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class KsysFront {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc p, IntPtr l);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder sb, int n);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool attach);
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    // "hwnd|pid|class|title|l,t,r,b" for one window (hwnd 0 -> "0||||")
    public static string Describe(IntPtr h) {
        if (h == IntPtr.Zero) return "0||||";
        uint pid; GetWindowThreadProcessId(h, out pid);
        var c = new StringBuilder(256); GetClassName(h, c, 256);
        var t = new StringBuilder(256); GetWindowText(h, t, 256);
        RECT r; GetWindowRect(h, out r);
        return h.ToInt64() + "|" + pid + "|" + c + "|" + t.ToString().Replace("|", "/") + "|" + r.Left + "," + r.Top + "," + r.Right + "," + r.Bottom;
    }
    public static string Foreground() { return Describe(GetForegroundWindow()); }
    // visible top-level windows, topmost first (z-order)
    public static List<string> ListVisible() {
        var list = new List<string>();
        EnumWindows((h, l) => { if (IsWindowVisible(h)) list.Add(Describe(h)); return true; }, IntPtr.Zero);
        return list;
    }
    // SetForegroundWindow with the AttachThreadInput trick (a background process may not take the foreground otherwise)
    public static bool Activate(IntPtr h) {
        IntPtr fg = GetForegroundWindow(); uint p;
        uint fgThread = fg == IntPtr.Zero ? 0 : GetWindowThreadProcessId(fg, out p);
        uint target = GetWindowThreadProcessId(h, out p);
        uint me = GetCurrentThreadId();
        if (IsIconic(h)) ShowWindow(h, 9);
        bool a1 = fgThread != 0 && fgThread != me && AttachThreadInput(me, fgThread, true);
        bool a2 = target != me && target != fgThread && AttachThreadInput(me, target, true);
        BringWindowToTop(h);
        SetForegroundWindow(h);
        if (a2) AttachThreadInput(me, target, false);
        if (a1) AttachThreadInput(me, fgThread, false);
        return GetForegroundWindow() == h;
    }
}
'@
}

$script:FrontDumpPath = Join-Path (Split-Path $PSScriptRoot -Parent) '출력\front_dump.txt'
$script:IgnoredWinClasses = 'tooltips_class32', 'SysShadow', 'IME', 'MSCTFIME UI', 'CiceroUIWndFrame', 'ForegroundStaging'

# Parsed "hwnd|pid|class|title|rect" line -> object (Proc filled from the pid).
function ConvertFrom-WinLine([string]$Line, [hashtable]$ProcCache) {
    $f = $Line.Split('|')
    $procId = [int]$f[1]
    if ($procId -and -not $ProcCache.ContainsKey($procId)) {
        $p = Get-Process -Id $procId -ErrorAction SilentlyContinue
        $ProcCache[$procId] = if ($p) { $p.ProcessName } else { '' }
    }
    $r = if ($f[4]) { $f[4].Split(',') } else { @(0, 0, 0, 0) }
    [pscustomobject]@{ Hwnd = [long]$f[0]; Pid = $procId; Proc = $(if ($procId) { $ProcCache[$procId] } else { '' }); Class = $f[2]; Title = $f[3]
        L = [int]$r[0]; T = [int]$r[1]; R = [int]$r[2]; B = [int]$r[3] }
}

# Why the front check failed: the real foreground window and every visible top-level window (topmost first).
function Write-FrontDump([string]$Path = $script:FrontDumpPath) {
    try {
        $cache = @{}
        $fg = ConvertFrom-WinLine ([KsysFront]::Foreground()) $cache
        $out = New-Object System.Collections.Generic.List[string]
        $out.Add(('=== front dump {0} ===' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')))
        $out.Add(('foreground: hwnd={0} proc={1} class={2} title=''{3}'' rect={4},{5},{6},{7}' -f $fg.Hwnd, $fg.Proc, $fg.Class, $fg.Title, $fg.L, $fg.T, $fg.R, $fg.B))
        $out.Add('called from: ' + ((Get-PSCallStack | Select-Object -Skip 1 -First 4 | ForEach-Object { "$($_.Command):$($_.ScriptLineNumber)" }) -join ' <- '))
        $out.Add('--- visible top-level windows, topmost first (K-System process: ' + $script:ProcessName + ')')
        foreach ($l in [KsysFront]::ListVisible()) {
            $w = ConvertFrom-WinLine $l $cache
            if ($w.R - $w.L -le 0 -and -not $w.Title) { continue }
            $out.Add(('{0}hwnd={1} proc={2} class={3} title=''{4}'' rect={5},{6},{7},{8}' -f $(if ($w.Proc -eq $script:ProcessName) { '* ' } else { '  ' }), $w.Hwnd, $w.Proc, $w.Class, $w.Title, $w.L, $w.T, $w.R, $w.B))
        }
        New-Item -ItemType Directory -Force (Split-Path $Path -Parent) | Out-Null
        [System.IO.File]::WriteAllLines($Path, $out, (New-Object System.Text.UTF8Encoding $true))
    } catch { }
}

# Passes as soon as IsFront is true; a window switch can leave the foreground empty for a moment, so it re-checks for
# GraceMs before it gives up (OnFail writes the diagnostics, then this throws: the abort-if-not-front safety stays).
function Invoke-FrontCheck([scriptblock]$IsFront, [scriptblock]$OnFail, [int]$GraceMs = 1500, [int]$PollMs = 100) {
    $deadline = (Get-Date).AddMilliseconds($GraceMs)
    do {
        if (& $IsFront) { return }
        Start-Sleep -Milliseconds $PollMs
    } while ((Get-Date) -lt $deadline)
    try { & $OnFail } catch { }
    throw 'K-System이 맨 앞 창이 아니어서 중단합니다 (실행 중에는 마우스·키보드를 건드리지 마세요). 실제 앞 창은 출력\front_dump.txt에 기록했습니다'
}

function Assert-KsysFront([int]$GraceMs = 1500) {
    Invoke-FrontCheck -IsFront { Test-KsysWindow ([KsysNative]::GetForegroundWindow()) } -OnFail { Write-FrontDump } -GraceMs $GraceMs
}

# Bring the K-System main window to the front right before clicks/keys (no-op when a K-System window is already in front),
# then verify with Assert-KsysFront. -Activate/-IsFront are replaceable for tests.
function Enable-KsysForeground($Element, [scriptblock]$IsFront = { Test-KsysWindow ([KsysNative]::GetForegroundWindow()) },
    [scriptblock]$Activate = { param($e) [KsysFront]::Activate([IntPtr]$e.Current.NativeWindowHandle) | Out-Null }, [int]$GraceMs = 1500,
    [scriptblock]$GetTop = { param($e) Get-KsysTopWindow $e }, [scriptblock]$OnFail = { Write-FrontDump }) {
    if (-not (& $IsFront)) {
        $top = & $GetTop $Element
        for ($i = 0; $i -lt 3; $i++) {
            & $Activate $top
            Start-Sleep -Milliseconds 250
            if (& $IsFront) { break }
        }
    }
    Invoke-FrontCheck -IsFront $IsFront -OnFail $OnFail -GraceMs $GraceMs
}

# Visible top-level windows of the K-System process other than its main window (modal / progress / message boxes).
function Get-KsysExtraWindows($Element) {
    $main = [long]((Get-KsysTopWindow $Element).Current.NativeWindowHandle)
    $cache = @{}
    $out = @()
    foreach ($l in [KsysFront]::ListVisible()) {
        $w = ConvertFrom-WinLine $l $cache
        if ($w.Proc -ne $script:ProcessName -or $w.Hwnd -eq $main -or $script:IgnoredWinClasses -contains $w.Class) { continue }
        if ($w.R - $w.L -lt 60 -or $w.B - $w.T -lt 30) { continue }
        $out += $w
    }
    return $out
}

# Hash of what is on screen inside a rectangle: unchanged hash = the grid stopped redrawing (row count is not exposed to UIA).
function Get-RegionHash($Rect) {
    try {
        Add-Type -AssemblyName System.Drawing
        $w = [int][Math]::Min($Rect.Width, 900); $h = [int][Math]::Min($Rect.Height, 500)
        if ($w -le 0 -or $h -le 0) { return '' }
        $bmp = New-Object System.Drawing.Bitmap $w, $h
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.CopyFromScreen([int]$Rect.X, [int]$Rect.Y, 0, 0, $bmp.Size)
        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Bmp)
        $g.Dispose(); $bmp.Dispose()
        return [BitConverter]::ToString([System.Security.Cryptography.MD5]::Create().ComputeHash($ms.ToArray()))
    } catch { return '' }
}

# Poll until the query has finished: no new K-System window (loading / progress / message), the loading bar is hidden and
# the grid area stopped changing for StableCount polls in a row. Gives up after MaxSec (the caller's front check still guards).
# Reason: Stable | Message (a message box is up, caller reports it) | Timeout.
function Wait-KsysQueryDone([int]$MaxSec = 20, [int]$PollMs = 500, [int]$StableCount = 3,
    [scriptblock]$ExtraWindows, [scriptblock]$ProgressVisible, [scriptblock]$GridHash, [scriptblock]$MessageUp) {
    $deadline = (Get-Date).AddSeconds($MaxSec)
    $start = Get-Date
    $stable = 0; $last = $null
    do {
        if (& $MessageUp) { return [pscustomobject]@{ Done = $true; Reason = 'Message'; WaitedMs = [int]((Get-Date) - $start).TotalMilliseconds } }
        $extra = @(& $ExtraWindows)
        if ($extra.Count -gt 0 -or (& $ProgressVisible)) { $stable = 0; $last = $null }
        else {
            $h = & $GridHash
            if ($stable -gt 0 -and $h -eq $last) { $stable++ } else { $stable = 1; $last = $h }
            if ($stable -ge $StableCount) { return [pscustomobject]@{ Done = $true; Reason = 'Stable'; WaitedMs = [int]((Get-Date) - $start).TotalMilliseconds } }
        }
        Start-Sleep -Milliseconds $PollMs
    } while ((Get-Date) -lt $deadline)
    return [pscustomobject]@{ Done = $false; Reason = 'Timeout'; WaitedMs = [int]((Get-Date) - $start).TotalMilliseconds }
}

function Set-KsysForeground($Element) {
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    $node = $Element
    while ($node -and $node.Current.ControlType -ne $script:CT::Window) { $node = $walker.GetParent($node) }
    if (-not $node) { throw 'K-System 창을 찾지 못했습니다' }
    $h = [IntPtr]$node.Current.NativeWindowHandle
    for ($i = 0; $i -lt 3; $i++) {
        if ([KsysNative]::IsIconic($h)) { [KsysNative]::ShowWindow($h, [KsysNative]::SW_RESTORE) | Out-Null }
        if ($i -gt 0) {
            # Windows refuses SetForegroundWindow from a background process unless a key was just pressed.
            [KsysNative]::keybd_event([KsysNative]::VK_MENU, 0, 0, [UIntPtr]::Zero)
            [KsysNative]::keybd_event([KsysNative]::VK_MENU, 0, [KsysNative]::KEYUP, [UIntPtr]::Zero)
        }
        [KsysNative]::SetForegroundWindow($h) | Out-Null
        Start-Sleep -Milliseconds 300
        if (Test-KsysWindow ([KsysNative]::GetForegroundWindow())) { return }
    }
    Assert-KsysFront
}

# The top-level K-System window that contains Element.
function Get-KsysTopWindow($Element) {
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    $top = $null
    for ($n = $Element; $n; $n = $walker.GetParent($n)) {
        if ($n.Current.ControlType -eq $script:CT::Window -and $n.Current.NativeWindowHandle -ne 0) { $top = $n }
    }
    if (-not $top) { throw 'K-System 창을 찾지 못했습니다' }
    return $top
}

# Restore a minimized window, bring it to the front, and wait until it is really in front and laid out
# (a minimized WPF window reports a 160x28 rectangle at -32000 and its controls refuse focus).
# The steps are scriptblocks so the sequence can be tested without K-System. Returns $true when it had to restore.
function Invoke-KsysRestore([scriptblock]$IsIconic, [scriptblock]$Restore, [scriptblock]$Foreground,
    [scriptblock]$IsFront, [scriptblock]$IsLaidOut, [int]$TimeoutSec = 6, [int]$SettleMs = 600, [int]$PollMs = 100) {
    $wait = {
        param([scriptblock]$Cond)
        $deadline = (Get-Date).AddSeconds($TimeoutSec)
        do {
            if (& $Cond) { return $true }
            Start-Sleep -Milliseconds $PollMs
        } while ((Get-Date) -lt $deadline)
        return $false
    }
    $restored = $false
    if (& $IsIconic) {
        & $Restore
        $restored = $true
        if (-not (& $wait { -not (& $IsIconic) })) { throw 'K-System 창이 최소화에서 복원되지 않습니다' }
    }
    & $Foreground
    if (-not (& $wait $IsFront)) { throw 'K-System이 맨 앞 창이 되지 않아 중단합니다 (실행 중에는 마우스·키보드를 건드리지 마세요)' }
    if (-not (& $wait $IsLaidOut)) { throw 'K-System 창 화면이 펼쳐지지 않아 중단합니다' }
    if ($restored) { Start-Sleep -Milliseconds $SettleMs }
    return $restored
}

# Call before any input into K-System.
function Initialize-KsysWindow($Element) {
    $top = Get-KsysTopWindow $Element
    $h = [IntPtr]$top.Current.NativeWindowHandle
    $restored = Invoke-KsysRestore `
        -IsIconic { [KsysNative]::IsIconic($h) } `
        -Restore { [KsysNative]::ShowWindow($h, [KsysNative]::SW_RESTORE) | Out-Null } `
        -Foreground { Set-KsysForeground $top } `
        -IsFront { Test-KsysWindow ([KsysNative]::GetForegroundWindow()) } `
        -IsLaidOut { $r = $top.Current.BoundingRectangle; ($r.X -gt -20000 -and $r.Width -ge 400 -and $r.Height -ge 300) }
    if ($restored) { Write-Host '  K-System 창이 최소화되어 있어 복원했습니다' }
    return $restored
}

# AK* custom controls wrap a WPF TextBox; set it and move focus away so the binding commits.
# A field that already shows the value is left alone (saves a round trip per field).
function Set-FieldText($Form, [string]$CustomId, [string]$Text) {
    $cc = Find-ById $Form $CustomId
    $edit = Find-FirstOfType $cc $script:CT::Edit
    $vp = Get-Pattern $edit ([System.Windows.Automation.ValuePattern]::Pattern)
    if ($vp.Current.Value -eq $Text) { return }
    [void](Initialize-KsysWindow $Form)   # restored / in front and laid out, otherwise SetFocus is refused
    $old = $vp.Current.Value
    $method = Invoke-FieldCommit -Id $CustomId `
        -Enter { Enter-KsysField -TryFocus { $edit.SetFocus() } -TryClick { Test-ClickFocusesField $cc } } `
        -SetValue { param($v) $vp.SetValue($v) } -Text $Text -Old $old `
        -Commit { Assert-KsysFront; [System.Windows.Forms.SendKeys]::SendWait('{TAB}') }
    Write-Host "  [입력] $CustomId : $method"
    Start-Sleep -Milliseconds 200
}

# Focus -> value -> TAB. The TAB commits the binding, so a value without it would be shown but not used by 조회:
# no focus = nothing is typed and it throws; TAB not possible = the old text is put back (otherwise the next run would
# see the wanted text, skip the field, and query with the old condition) and it throws.
function Invoke-FieldCommit([string]$Id, [scriptblock]$Enter, [scriptblock]$SetValue, [string]$Text, [string]$Old, [scriptblock]$Commit) {
    $method = & $Enter
    if ($method -eq 'None') { throw "조회조건 '$Id'에 포커스를 줄 수 없어 값을 확정할 수 없습니다. 이전 조건으로 조회되지 않도록 중단합니다" }
    & $SetValue $Text
    try { & $Commit }
    catch {
        try { & $SetValue $Old } catch { }
        throw
    }
    return $method
}

# Try SetFocus a few times (a window that was just restored needs a moment before its controls take focus),
# then a mouse click on the field, then give up. Returns 'SetFocus' | 'Click' | 'None'.
function Enter-KsysField([scriptblock]$TryFocus, [scriptblock]$TryClick, [int]$Retries = 3, [int]$DelayMs = 400) {
    for ($i = 0; $i -lt $Retries; $i++) {
        try { & $TryFocus; return 'SetFocus' } catch { if ($i -lt $Retries - 1) { Start-Sleep -Milliseconds $DelayMs } }
    }
    try { if (& $TryClick) { return 'Click' } } catch { }
    return 'None'
}

# Click the middle of an input control (K-System only, point verified to be on the control) and check it took the focus.
function Test-ClickFocusesField($Control) {
    $c = $Control.Current
    if ($c.IsOffscreen -or $c.BoundingRectangle.Width -le 0) { return $false }
    $p = Get-CenterPoint $Control
    if (-not (Test-PointOnElement $Control $p)) { return $false }
    Invoke-ScreenClick $p.X $p.Y
    Start-Sleep -Milliseconds 200
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    for ($n = $script:AE::FocusedElement; $n; $n = $walker.GetParent($n)) {
        if ([System.Windows.Automation.Automation]::Compare($n, $Control)) { return $true }
    }
    return $false
}

function Get-FieldText($Form, [string]$CustomId) {
    $edit = Find-FirstOfType (Find-ById $Form $CustomId) $script:CT::Edit
    return (Get-Pattern $edit ([System.Windows.Automation.ValuePattern]::Pattern)).Current.Value
}

function Invoke-ById($Root, [string]$Id) {
    $e = Find-ById $Root $Id
    if ($e.Current.ControlType -ne $script:CT::Button) { $e = Find-FirstOfType $e $script:CT::Button }
    (Get-Pattern $e ([System.Windows.Automation.InvokePattern]::Pattern)).Invoke()
}

# Mouse click at screen coordinates (FarPoint grids only). Refuses to click any window that is not K-System.
function Invoke-ScreenClick([int]$X, [int]$Y, [switch]$Double) {
    $pt = New-Object KsysNative+POINT
    $pt.X = $X; $pt.Y = $Y
    if (-not (Test-KsysWindow ([KsysNative]::WindowFromPoint($pt)))) {
        throw "클릭 위치($X, $Y)에 K-System이 아닌 창이 있어 중단합니다"
    }
    [KsysNative]::SetCursorPos($X, $Y) | Out-Null
    $times = if ($Double) { 2 } else { 1 }
    for ($i = 0; $i -lt $times; $i++) {
        [KsysNative]::mouse_event([KsysNative]::LEFTDOWN, 0, 0, 0, [UIntPtr]::Zero)
        [KsysNative]::mouse_event([KsysNative]::LEFTUP, 0, 0, 0, [UIntPtr]::Zero)
        Start-Sleep -Milliseconds 80
    }
}

# First K-System window (top-level or nested) whose title matches, or $null.
function Find-KsysWindow([string]$NameLike) {
    $wc = New-Object System.Windows.Automation.PropertyCondition($script:AE::ControlTypeProperty, $script:CT::Window)
    foreach ($w in Get-KsysWindows) {
        if ($w.Current.Name -like $NameLike) { return $w }
        foreach ($c in $w.FindAll($script:TS::Descendants, $wc)) { if ($c.Current.Name -like $NameLike) { return $c } }
    }
    return $null
}

function Get-CenterPoint($Element) {
    $r = $Element.Current.BoundingRectangle
    return @{ X = [int]($r.X + $r.Width / 2); Y = [int]($r.Y + $r.Height / 2) }
}

function Save-ScreenImage([string]$Path) {
    Add-Type -AssemblyName System.Drawing
    $b = [System.Windows.Forms.SystemInformation]::VirtualScreen
    $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($b.X, $b.Y, 0, 0, $bmp.Size)
    $bmp.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose(); $bmp.Dispose()
}

# True when the element at screen point P is Element itself or lies inside it.
function Test-PointOnElement($Element, $P) {
    $hit = $script:AE::FromPoint((New-Object System.Windows.Point($P.X, $P.Y)))
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    for ($n = $hit; $n; $n = $walker.GetParent($n)) {
        if ([System.Windows.Automation.Automation]::Compare($n, $Element)) { return $true }
    }
    return $false
}

# Press a button only if it is on screen and enabled.
# K-System message boxes keep hidden 예/아니오 buttons (e.g. btnNo) next to the visible [확인], and their buttons
# expose no InvokePattern: those get a mouse click, but only after checking the click point is that very button.
function Invoke-VisibleButton($Button) {
    $c = $Button.Current
    if ($c.IsOffscreen -or -not $c.IsEnabled -or $c.BoundingRectangle.Width -le 0) { return $false }
    $ip = $null
    if ($Button.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$ip)) {
        $ip.Invoke()
        return $true
    }
    Set-KsysForeground $Button
    $p = Get-CenterPoint $Button
    if (-not (Test-PointOnElement $Button $p)) { return $false }
    Invoke-ScreenClick $p.X $p.Y
    return $true
}

function Get-ButtonCaption($Button) {
    if ($Button.Current.Name) { return $Button.Current.Name }
    $c = New-Object System.Windows.Automation.PropertyCondition($script:AE::ControlTypeProperty, $script:CT::Text)
    $t = $Button.FindFirst($script:TS::Descendants, $c)
    if ($t) { return $t.Current.Name }
    return ''
}

# K-System message box (seen live): a window titled 'Message' whose text sits in a TextBox (txtMessage),
# with 확인 = btnYes and hidden No / Cancel / More buttons, all offering only TogglePattern.
$script:MESSAGE_TITLE = 'Message'

function Get-KsysMessageText($Window) {
    $e = $Window.FindFirst($script:TS::Descendants, (New-IdCondition 'txtMessage'))
    $vp = $null
    if (-not $e -or -not $e.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$vp)) { return '' }
    return (($vp.Current.Value -replace '\s+', ' ').Trim())
}

# Index of the only visible button when it is [확인], else -1. Buttons: objects with Caption and Visible.
# With 취소, 아니오 or any other second button on screen the box is a question, and 확인 would be an answer to it.
function Get-SoleConfirmIndex([object[]]$Buttons) {
    $seen = @(for ($i = 0; $i -lt $Buttons.Count; $i++) { if ($Buttons[$i].Visible) { $i } })
    if ($seen.Count -ne 1 -or $Buttons[$seen[0]].Caption -ne '확인') { return -1 }
    return $seen[0]
}

# Close the message box by pressing [확인], only when that is the single visible button. Returns $true when pressed.
# Only that box's own buttons are searched, so no other 확인 is ever pressed.
function Confirm-KsysMessage {
    $box = Find-KsysWindow $script:MESSAGE_TITLE
    if (-not $box) { return $false }
    $bc = New-Object System.Windows.Automation.PropertyCondition($script:AE::ControlTypeProperty, $script:CT::Button)
    $all = @($box.FindAll($script:TS::Descendants, $bc))
    $i = Get-SoleConfirmIndex @($all | ForEach-Object {
        [pscustomobject]@{ Caption = (Get-ButtonCaption $_); Visible = (-not $_.Current.IsOffscreen -and $_.Current.BoundingRectangle.Width -gt 0) } })
    if ($i -lt 0) { return $false }
    return (Invoke-VisibleButton $all[$i])
}

Export-ModuleMember -Function Get-KsysForm, Find-KsysForm, Find-KsysMenuItem, Invoke-KsysMenuItem, Open-KsysScreen, Find-ById, Find-FirstOfType, Get-Pattern, Test-KsysWindow, Test-PointOnElement, Invoke-FrontCheck, Write-FrontDump, Enable-KsysForeground, Get-KsysExtraWindows, Get-RegionHash, Wait-KsysQueryDone, Set-KsysForeground, Initialize-KsysWindow, Invoke-KsysRestore, Enter-KsysField, Invoke-FieldCommit, Get-KsysTopWindow, Assert-KsysFront, Set-FieldText,
    Get-FieldText, Invoke-ById, Invoke-ScreenClick, Find-KsysWindow, Get-KsysWindows, Get-CenterPoint, Save-ScreenImage, Get-SoleConfirmIndex, Confirm-KsysMessage
