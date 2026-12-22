# Tests for rpa\gridexport.psm1 (corner click -> right click -> "Excel로 전송하기" -> follow-up window).
# K-System is NOT touched: windows, clicks and keys are fakes.
#   powershell -ExecutionPolicy Bypass -File test_gridexport.ps1
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\gridexport.psm1') -Force -DisableNameChecking
$script:fail = 0; $script:pass = 0
function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Host "  ok   $Name" } else { $script:fail++; Write-Host "  FAIL $Name" -ForegroundColor Red }
}
function Win($h, $proc, $cls, $title = '', $l = 0, $t = 0, $r = 100, $b = 100) {
    [pscustomobject]@{ Hwnd = $h; Pid = 1; Proc = $proc; Class = $cls; Title = $title; L = $l; T = $t; R = $r; B = $b }
}
$KS = 'Angkor.Ylw.Main.MainWin45'

Write-Host '[1] 순수 함수'
Check '메뉴 순서: Excel로 전송하기는 선택 가능한 항목 8번째' ((Get-MenuOrdinal) -eq 8 -and (Get-MenuOrdinal '항목추가') -eq 1 -and (Get-MenuOrdinal '차트설정') -eq 5)
$rect = New-Object System.Windows.Rect(100, 200, 900, 500)
$p = Get-GridPlan $rect
Check '모서리 셀은 왼쪽 위 안쪽(+20,+12)' ($p.Corner.X -eq 120 -and $p.Corner.Y -eq 212)
Check '우클릭은 첫 데이터 행의 읽기 전용 칸(왼쪽에서 240, 위에서 60) - 머리글 줄이 아님' ($p.RightClick.X -eq 340 -and $p.RightClick.Y -eq 260)
$p2 = Get-GridPlan $rect 8 8 200 80
Check '우클릭 오프셋을 직접 주면 그 값' ($p2.RightClick.X -eq 300 -and $p2.RightClick.Y -eq 280)
$p3 = Get-GridPlan $rect 8 8 -1 60
Check 'X에 -1이면 그리드 가로 가운데(호환)' ($p3.RightClick.X -eq 550)
$threw = { param($r) try { Get-GridPlan $r | Out-Null; $false } catch { $true } }
Check '창이 최소화된 좌표(-32000)면 거부' (& $threw (New-Object System.Windows.Rect(-32000, -32000, 160, 28)))
Check '너무 작은 그리드면 거부' (& $threw (New-Object System.Windows.Rect(0, 0, 100, 50)))
$far = $false; try { Get-GridPlan $rect 8 8 5000 60 | Out-Null } catch { $far = $true }
Check '우클릭 오프셋이 그리드 밖이면 거부' $far
$short = Win 150 $KS '#32768' '' 388 258 554 492      # 166x234: 머리글 우클릭(짧은 메뉴)
$long = Win 151 $KS '#32768' '' 388 440 554 764        # 166x324: 실제로 측정한 긴 메뉴
Check '팝업 종류: 234 = Short, 324 = Long' ((Get-MenuKind $short) -eq 'Short' -and (Get-MenuKind $long) -eq 'Long')
Check '허용 오차(+-12) 안이면 인정' ((Get-MenuKind (Win 1 $KS 'x' '' 0 0 166 240)) -eq 'Short' -and (Get-MenuKind (Win 1 $KS 'x' '' 0 0 166 330)) -eq 'Long')
Check '예상 밖 높이/너비는 null' ($null -eq (Get-MenuKind (Win 1 $KS 'x' '' 0 0 166 280)) -and $null -eq (Get-MenuKind (Win 1 $KS 'x' '' 0 0 400 324)) -and $null -eq (Get-MenuKind (Win 1 $KS 'x' '' 0 0 166 120)))
$bp = Get-BottomMenuPoint $long
Check '긴 메뉴: 팝업 아래에서 59px 위(764 -> 705), 왼쪽에서 80px' ($bp.Y -eq 705 -and $bp.X -eq 468)
$bp2 = Get-BottomMenuPoint $short
Check '짧은 메뉴: 같은 규칙(492 -> 433, 화면에서 본 위치와 같음)' ($bp2.Y -eq 433 -and $bp2.X -eq 468)
Check '크기가 이상한 팝업은 클릭 지점 없음' ($null -eq (Get-BottomMenuPoint (Win 1 $KS 'X' '' 0 0 100 40)))
Check '새 창 비교(핸들 기준)' ((Get-NewWindows @((Win 1 $KS 'a'), (Win 2 $KS 'b')) @((Win 1 $KS 'a'), (Win 2 $KS 'b'), (Win 3 $KS 'c'))).Hwnd -eq 3)
$kinds = @{
    Excel = (Win 1 'EXCEL' 'XLMAIN' 'Book1'); Menu = (Win 2 $KS '#32768'); Message = (Win 3 $KS 'WindowsForms10.Window' 'Message')
    SaveDialog = (Win 4 $KS '#32770' '다른 이름으로 저장'); Dialog = (Win 5 $KS '#32770' '옵션'); Other = (Win 6 $KS 'Foo' '진행'); Ignore = (Win 7 'chrome' 'Chrome_WidgetWin_1' 'x')
}
foreach ($k in $kinds.Keys) { Check "창 종류 $k" ((Get-WindowKind $kinds[$k]) -eq $k) }
Check '툴팁 창은 무시' ((Get-WindowKind (Win 8 $KS 'tooltips_class32' 'x')) -eq 'Ignore')
Check '#32768 팝업을 우선 후보로' ((Find-PopupCandidate @((Win 1 $KS 'Foo' '' 0 0 200 230), (Win 2 $KS '#32768'))).Hwnd -eq 2)
Check '제목 없고 메뉴 크기인 창을 후보로' ((Find-PopupCandidate @((Win 1 $KS 'Foo' '' 0 0 200 230))).Hwnd -eq 1)
Check '후보 없음 -> null' ($null -eq (Find-PopupCandidate @((Win 1 $KS '#32770' '저장'))))
$items = @([pscustomobject]@{ Text = '정렬' }, [pscustomobject]@{ Text = '&Excel로 전송하기' }, [pscustomobject]@{ Text = '검색' })
Check '이름으로 항목 찾기(&와 공백 무시)' ((Select-MenuItemByText $items).Text -eq '&Excel로 전송하기')
Check '항목 이름이 없으면 null' ($null -eq (Select-MenuItemByText @([pscustomobject]@{ Text = '정렬' })))
Check '창 글 기록 줄: 목록 행의 글과 값이 한 줄로' ((Format-UiaTextLine 'ControlType.ListItem' '' '3  2  오류  숫자 아님' '' 'ListViewItem') -match "ListItem id='' class='ListViewItem' text='3 2 오류 숫자 아님'")
Check '글이 없는 요소는 기록 안 함' ($null -eq (Format-UiaTextLine 'ControlType.Pane' 'x' '' '' 'Pane'))
Check '값이 이름과 다르면 value로 같이 기록' ((Format-UiaTextLine 'ControlType.Edit' 'e' 'lbl' 'abc' 'TextBox') -match "text='lbl' value='abc'")

Write-Host '[2] 실행 흐름 (가짜 창)'
# world: windows currently visible; scripted reactions to right click / left click / keys
function New-World($PopupOnRightClick = $null, $Result = $null, $Items = @(), $PopupStays = $false) {
    $script:w = @{ base = @((Win 100 $KS 'MainWin' '(주)유니테스트')); extra = @(); calls = New-Object System.Collections.Generic.List[string]
                   popup = $PopupOnRightClick; result = $Result; items = $Items; stays = $PopupStays; hashes = New-Object System.Collections.Generic.Queue[string] }
}
$snap = { @($script:w.base) + @($script:w.extra) }
$cc = { param($x, $y) $script:w.calls.Add("corner:$x,$y") }
$rc = { param($x, $y) $script:w.calls.Add("right:$x,$y"); $script:w.extra = @(); if ($script:w.popup) { $script:w.extra = @($script:w.popup) } }
$lc = { param($x, $y) $script:w.calls.Add("left:$x,$y"); $script:w.extra = @(); if ($script:w.stays -and $script:w.popup) { $script:w.extra = @($script:w.popup) }; if ($script:w.result) { $script:w.extra = @($script:w.extra) + @($script:w.result) } }
$keys = { param($k) $script:w.calls.Add("keys:$k"); if ($k -eq '{ESC}') { $script:w.extra = @() } }
$read = { param($win) @($script:w.items) }
$pause = { param($ms) }
$rhash = { param($r) $script:w.calls.Add('hash'); if ($script:w.hashes.Count) { $script:w.hashes.Dequeue() } else { 'same' } }
$logs = New-Object System.Collections.Generic.List[string]
$log = { param($s) $logs.Add($s) }
$plan = Get-GridPlan (New-Object System.Windows.Rect(100, 200, 900, 500))
$rcCall = 'right:340,260'
function Run-Flow($SaveProbe = { $true }, $ErrProbe = { $false }, $Plan = $plan) {
    Invoke-GridExportMenu -Plan $Plan -WaitSec 0 -PopupWaitMs 500 -Snapshot $snap -ClickCorner $cc -RightClick $rc -LeftClick $lc `
        -Keys $keys -ReadItems $read -IsSaveDialog $SaveProbe -IsErrorList $ErrProbe -RegionHash $rhash -Pause $pause -Log $log
}
function Set-Hashes($list) { foreach ($h in $list) { $script:w.hashes.Enqueue($h) } }
$save = Win 200 $KS '#32770' '다른 이름으로 저장' 300 300 800 600
$sPop = Win 150 $KS '#32768' '' 560 212 726 446     # short menu, bottom 446 -> item at (640, 387)
$lPop = Win 151 $KS '#32768' '' 388 440 554 764     # long menu (measured 166x324), item at (468, 705)
$xItem = @([pscustomobject]@{ Text = 'Excel로 전송하기'; L = 560; T = 380; R = 726; B = 400 })
$noKeys = { -not ($script:w.calls -match 'keys') }

New-World $sPop $save $xItem
Set-Hashes 'a', 'b'
$r = Run-Flow
Check 'UIA로 항목을 읽으면 그 중앙(643,390) 클릭: 모서리 -> 우클릭 -> 클릭' ($r.Method -eq 'Popup-UIA' -and $r.Kind -eq 'SaveDialog' -and (($script:w.calls | Where-Object { $_ -ne 'hash' }) -join '|') -eq "corner:120,212|$rcCall|left:643,390")

New-World $sPop $save @(); Set-Hashes 'a', 'b'
$r = Run-Flow
Check '짧은 메뉴: 팝업 아래에서 59px(446-59=387), 왼쪽에서 80px' ($r.Method -eq 'Popup-하단기준' -and $script:w.calls -contains 'left:640,387')
New-World $lPop $save @(); Set-Hashes 'a', 'b'
$r = Run-Flow
Check '긴 메뉴(측정값 764): 705 지점 클릭' ($r.Method -eq 'Popup-하단기준' -and $script:w.calls -contains 'left:468,705')

Write-Host '  -- 대체 수단 없음 --'
New-World $null $save @(); Set-Hashes 'a', 'b'
$msg = ''; try { Run-Flow | Out-Null } catch { $msg = $_.Exception.Message }
Check '팝업이 없으면 아무것도 누르지 않고 멈춤(키·클릭·ESC 없음)' ($msg -like '*팝업 메뉴가 나타나지 않아 아무것도 누르지 않고*' -and -not ($script:w.calls -match '^left:') -and (& $noKeys))
Check '팝업이 없어도 우클릭은 한 번뿐(재시도 안 함)' (@($script:w.calls | Where-Object { $_ -like 'right:*' }).Count -eq 1)
$badPop = Win 152 $KS '#32768' '' 560 212 726 412     # 200 px high: neither menu
New-World $badPop $save @(); Set-Hashes 'a', 'b'
$msg = ''; try { Run-Flow | Out-Null } catch { $msg = $_.Exception.Message }
Check '예상 밖 높이 팝업: 항목은 안 누르고 팝업이 있으니 ESC만' ($msg -like '*예상한 크기가 아니어서*' -and -not ($script:w.calls -match '^left:') -and ($script:w.calls -match '^keys:').Count -eq 1 -and $script:w.calls[-1] -eq 'keys:{ESC}')
New-World $sPop $null @(); Set-Hashes 'a', 'b'
$msg = ''; try { Run-Flow | Out-Null } catch { $msg = $_.Exception.Message }
Check '항목을 눌렀는데 후속 창이 없고 팝업도 닫혔으면 ESC 없이 멈춤' ($msg -like '*나타나지 않았습니다*' -and (& $noKeys) -and @($script:w.calls | Where-Object { $_ -like 'left:*' }).Count -eq 1)
New-World $sPop $null @() $true; Set-Hashes 'a', 'b'
$msg = ''; try { Run-Flow | Out-Null } catch { $msg = $_.Exception.Message }
Check '팝업이 아직 남아 있으면 ESC 한 번' ($msg -ne '' -and $script:w.calls[-1] -eq 'keys:{ESC}')
$src = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\gridexport.psm1')
$srcCode = ($src -replace '(?m)^\s*#.*$', '')
Check '코드에 키보드 방향키/Enter 대체와 상대 위치 클릭이 없음' (-not ($srcCode -match "\{UP|\{DOWN|\{ENTER|Get-OffsetMenuPoint|'Keyboard'|'Offset'|Fallback"))

Write-Host '  -- 모서리 클릭 뒤 행 선택 확인 --'
New-World $sPop $save @(); Set-Hashes 'before', 'after'
$null = Run-Flow
Check '화면이 바뀌면 모서리는 한 번만 클릭' (@($script:w.calls | Where-Object { $_ -like 'corner:*' }).Count -eq 1 -and ($logs -join "`n") -match '선택된 것으로 봄')
New-World $sPop $save @(); Set-Hashes 'same', 'same', 'changed'
$null = Run-Flow
Check '변화 없으면 모서리를 딱 한 번만 다시 클릭' (@($script:w.calls | Where-Object { $_ -like 'corner:*' }).Count -eq 2)
New-World $sPop $save @(); Set-Hashes 'same', 'same', 'same'
$logs.Clear(); $null = Run-Flow
Check '두 번째도 같으면 더 클릭하지 않고 진행(총 2번)' (@($script:w.calls | Where-Object { $_ -like 'corner:*' }).Count -eq 2 -and ($logs -join "`n") -match '이미 전체 선택')
New-World $sPop $save @(); Set-Hashes '', ''
$logs.Clear(); $null = Run-Flow
Check '화면 비교가 불가능하면 확인 불가로 적고 한 번만 클릭' (@($script:w.calls | Where-Object { $_ -like 'corner:*' }).Count -eq 1 -and ($logs -join "`n") -match '확인 불가')

Write-Host '  -- 후속 창 --'
New-World $sPop (Win 300 'EXCEL' 'XLMAIN' 'Book1 - Excel') $xItem; Set-Hashes 'a', 'b'
$r = Run-Flow
Check '엑셀이 직접 열리면 Kind=Excel로 돌려주고 더 누르지 않음' ($r.Kind -eq 'Excel' -and (& $noKeys))
New-World $sPop (Win 301 $KS '#32770' '옵션') $xItem; Set-Hashes 'a', 'b'
$r = Run-Flow -SaveProbe { $false }
Check '저장창 컨트롤이 없는 대화상자는 Kind=Dialog(저장 시도 안 함)' ($r.Kind -eq 'Dialog')
New-World $sPop (Win 301 $KS '#32770' '옵션') $xItem; Set-Hashes 'a', 'b'
$r = Run-Flow -SaveProbe { $true }
Check '저장창 컨트롤(1001/1)이 있으면 SaveDialog' ($r.Kind -eq 'SaveDialog')
$errWin = Win 302 $KS 'WindowsForms10.Window.8.app' 'Message' 400 300 900 600
New-World $sPop $errWin $xItem; Set-Hashes 'a', 'b'
$logs.Clear()
$r = Run-Flow -ErrProbe { $true }
Check 'Message 창에 lstError가 있으면 잘못된 항목(Kind=ErrorList)으로 알리고 멈춤' ($r.Kind -eq 'ErrorList' -and ($logs -join "`n") -match '잘못된 항목' -and (& $noKeys))
Check '그 창은 자동으로 닫지 않음(클릭은 메뉴 항목 한 번뿐)' (@($script:w.calls | Where-Object { $_ -like 'left:*' }).Count -eq 1)
New-World $sPop $errWin $xItem; Set-Hashes 'a', 'b'
$r = Run-Flow -ErrProbe { $false }
Check 'lstError가 없는 Message 창은 그냥 Message' ($r.Kind -eq 'Message')

# re-activation hook: before the corner click and before the right click
New-World $sPop $save @(); Set-Hashes 'a', 'b'
$actHook = { $script:w.calls.Add('activate') }
$null = Invoke-GridExportMenu -Plan $plan -WaitSec 0 -PopupWaitMs 500 -Snapshot $snap -ClickCorner $cc -RightClick $rc -LeftClick $lc -Keys $keys -ReadItems $read -RegionHash $rhash -Pause $pause -Log $log -Activate $actHook
Check '모서리 클릭 전과 우클릭 전에 K-System 재활성화 호출' ((($script:w.calls | Where-Object { $_ -ne 'hash' }) -join '|') -like 'activate|corner:*|activate|right:*|left:*')

Write-Host '[3] 코드 배치'
$exp = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'export_po_items.ps1')
Check 'export: -ExportPlan은 누르는 코드(Invoke-GridExportMenu)보다 앞' ($exp.IndexOf('if ($ExportPlan)') -gt 0 -and $exp.IndexOf('if ($ExportPlan)') -lt $exp.IndexOf('Invoke-GridExportMenu'))
Check 'export: 열린 통합문서 목록은 우클릭 메뉴를 누르는 코드보다 먼저 읽음' ($exp.IndexOf('Get-OpenWorkbookNames') -gt 0 -and $exp.IndexOf('Get-OpenWorkbookNames') -lt $exp.IndexOf('Invoke-GridExportMenu'))
Check 'export: 엑셀이 열리면 그 새 통합문서만 저장(목록을 못 읽었으면 멈춤)' ($exp -match 'Kind -eq ''Excel''[\s\S]{0,300}-eq \$booksBefore[\s\S]{0,400}throw[\s\S]{0,600}Save-ExportedWorkbook -Before \$booksBefore')
Check 'export: 저장창이 아닌 후속 창이면 멈추기 전에 사진과 글 기록' ($exp -match "Kind -notin 'SaveDialog', 'Excel'[\s\S]{0,300}Save-WindowImage[\s\S]{0,300}Get-WindowTextDump[\s\S]{0,120}writeDump")
Check 'export: 오류메시지 보기(ErrorList)는 잘못된 항목으로 알리고 닫지 않음' ($exp -match "Kind -eq 'ErrorList'[\s\S]{0,200}throw[\s\S]{0,200}자동으로 닫지 않았으니")
Check 'export: 기본이 메뉴 더블클릭(Enter 건너뜀), -NoMenuDoubleClick으로 끔' ($exp -match '-AllowDoubleClick:\(-not \$NoMenuDoubleClick\) -SkipEnter:\(-not \$NoMenuDoubleClick\)')
$g = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\gridexport.psm1')
Check '내보내기 코드는 후속 창의 버튼(Close 등)을 누르지 않음' (-not ($g -replace '(?m)^\s*#.*$', '' -match 'CloseDlg|btnClose|Invoke-VisibleButton|Confirm-KsysMessage'))
Check '그리드 내보내기 코드는 쓰기 버튼(구매납품/저장/전표/삭제) 컨트롤을 참조하지 않음' (-not ($g -replace '(?m)^\s*#.*$', '' -match 'JumpOutDelv|구매납품|btnSave|전표|삭제'))

Write-Host ("`n통과 {0}, 실패 {1}" -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
