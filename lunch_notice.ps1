# Shows one tray balloon (toast) and exits. Started hidden by rpa\lunch.psm1; it never takes keyboard focus.
param(
    [Parameter(Mandatory)][ValidateSet('start', 'end', 'fail', 'busy', 'pending')][string]$Kind,
    [int]$WillLock = 1
)
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$lockText = if ($WillLock) { '곧 PC가 잠깁니다.' } else { 'PC는 잠그지 않습니다(-NoLock).' }
switch ($Kind) {
    'start' { $title = '점심 입고현황 자동 실행 중'; $text = '끝날 때까지 마우스와 키보드를 만지지 마세요. (약 몇 분)'; $icon = 'Warning' }
    'end'   { $title = '점심 입고현황 완료'; $text = "출력 폴더에 결과가 저장되었습니다. $lockText"; $icon = 'Info' }
    'busy'  { $title = '점심 입고현황이 이미 실행 중'; $text = '먼저 시작한 실행이 끝날 때까지 기다리세요. 이번 실행은 아무것도 하지 않고 끝냈습니다.'; $icon = 'Warning' }
    'pending' { $title = '지난 입고현황이 확정되지 않음'; $text = '지난 보고서가 Slack에 올라갔는지 확인하세요. 이번 실행은 계속합니다.'; $icon = 'Warning' }
    'fail'  { $title = '점심 입고현황 실패'; $text = "출력\last_run.log를 확인하세요. $lockText"; $icon = 'Error' }
}
$n = New-Object System.Windows.Forms.NotifyIcon
$n.Icon = [System.Drawing.SystemIcons]::Information
$n.Visible = $true
$n.BalloonTipTitle = $title
$n.BalloonTipText = $text
$n.BalloonTipIcon = $icon
$n.ShowBalloonTip(15000)
Start-Sleep -Seconds 16
$n.Visible = $false
$n.Dispose()
