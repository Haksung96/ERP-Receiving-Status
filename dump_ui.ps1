# Read-only dump of the K-System UI Automation tree (no click, no key, no mouse move).
# Open the target tab first, then run:  powershell -ExecutionPolicy Bypass -File dump_ui.ps1
# Output: 출력\ui_dump.txt  (AutomationId / name / class / patterns of every element that has an id or a name)
param([string]$OutFile = '')
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\ksys.psm1') -Force
$AE = [System.Windows.Automation.AutomationElement]
$TS = [System.Windows.Automation.TreeScope]
if (-not $OutFile) {
    $outDir = Join-Path $PSScriptRoot '출력'
    New-Item -ItemType Directory -Force $outDir | Out-Null
    $OutFile = Join-Path $outDir 'ui_dump.txt'
}
$lines = New-Object System.Collections.Generic.List[string]
foreach ($w in Get-KsysWindows) {
    foreach ($e in $w.FindAll($TS::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) {
        try {
            $c = $e.Current
            if (-not $c.AutomationId -and -not $c.Name) { continue }
            if ($c.IsOffscreen) { continue }
            $pats = ($e.GetSupportedPatterns() | ForEach-Object { $_.ProgrammaticName -replace 'Identifiers\.Pattern', '' }) -join ','
            $lines.Add(("{0} id='{1}' name='{2}' class='{3}' rect={4} [{5}]" -f $c.ControlType.ProgrammaticName, $c.AutomationId, $c.Name, $c.ClassName, $c.BoundingRectangle, $pats))
        } catch { }
    }
}
[System.IO.File]::WriteAllLines($OutFile, $lines, (New-Object System.Text.UTF8Encoding $true))
"저장: $OutFile ($($lines.Count)줄)"
