# Tests for rpa\excelgrab.psm1 with a fake Excel (no COM, no K-System, nothing is touched).
#   powershell -ExecutionPolicy Bypass -File test_excelgrab.ps1
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'rpa\excelgrab.psm1') -Force
$script:fail = 0; $script:pass = 0
function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Host "  ok   $Name" } else { $script:fail++; Write-Host "  FAIL $Name" -ForegroundColor Red }
}
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('xlgrab_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $tmp | Out-Null
$busy = { New-Object System.Runtime.InteropServices.COMException('busy', -2147418111) }

# fake world: $w.books = current books; $w.appear = @{ seconds = @(names) } added after N fake seconds
function New-World([string[]]$Open, $Appear = @{}) {
    $script:w = @{ books = @(); calls = New-Object System.Collections.Generic.List[string]; t = [datetime]'2026-12-22 12:10:00'; appear = $Appear; start = [datetime]'2026-12-22 12:10:00'
                   saveFail = 0; saveErr = $null; listFail = 0 }
    foreach ($n in $Open) { $script:w.books += [pscustomobject]@{ Name = $n } }
}
$list = {
    if ($script:w.listFail -gt 0) { $script:w.listFail--; throw (New-Object System.Runtime.InteropServices.COMException('busy', -2147418111)) }
    $sec = ($script:w.t - $script:w.start).TotalSeconds
    foreach ($k in @($script:w.appear.Keys)) { if ($sec -ge [double]$k) { foreach ($n in $script:w.appear[$k]) { $script:w.books += [pscustomobject]@{ Name = $n } }; $script:w.appear.Remove($k) } }
    , @($script:w.books)
}
$saveas = { param($wb, $path)
    if ($script:w.saveFail -gt 0) { $script:w.saveFail--; throw (New-Object System.Runtime.InteropServices.COMException('busy', -2147418111)) }
    if ($script:w.saveErr) { throw $script:w.saveErr }
    $script:w.calls.Add("saveas:$($wb.Name)->$(Split-Path $path -Leaf)") }
$close = { param($wb) $script:w.calls.Add("close:$($wb.Name)"); $script:w.books = @($script:w.books | Where-Object { $_.Name -ne $wb.Name }) }
$pause = { param($ms) $script:w.t = $script:w.t.AddMilliseconds($ms) }
$now = { $script:w.t }
$logs = New-Object System.Collections.Generic.List[string]
$log = { param($s) $logs.Add($s) }
function Grab($Before, $Title = '', $Dir = $tmp) {
    Save-ExportedWorkbook -Before $Before -TargetDir $Dir -Title $Title -ListBooks $list -SaveAs $saveas -CloseBook $close -Pause $pause -Now $now -Log $log
}
$others = @('기구물진행현황.xlsx', 'PCB 현황배포 - 261217.xlsx')

Write-Host '[1] 이름 규칙'
Check 'Excel_14자리.xlsx 통과' (Test-ExportBookName 'Excel_20261222121025.xlsx')
Check '확장자 없는 이름도 통과' (Test-ExportBookName 'Excel_20261222121025')
Check '.xls도 통과' (Test-ExportBookName 'Excel_20261222121025.xls')
Check '자릿수가 다르면 거부' (-not (Test-ExportBookName 'Excel_2026122212.xlsx'))
Check '사용자 파일 거부' (-not (Test-ExportBookName '기구물진행현황.xlsx'))
Check '앞뒤에 글자가 붙으면 거부' (-not (Test-ExportBookName 'My_Excel_20261222121025.xlsx') -and -not (Test-ExportBookName 'Excel_20261222121025 - 복사본.xlsx'))
Check '창 제목에서 시각 추출' ((Get-ExportStamp 'Excel_20261222121025 - Excel') -eq '20261222121025' -and (Get-ExportStamp 'Book1 - Excel') -eq '')

Write-Host '[2] 정상: 새 통합문서만 저장하고 닫음'
New-World ($others + 'Excel_20261222121025.xlsx')   # 클릭 후 상태
$r = Grab $others 'Excel_20261222121025 - Excel'
Check '반환 경로는 입력폴더\이름.xlsx' ($r -eq (Join-Path $tmp 'Excel_20261222121025.xlsx'))
Check 'SaveAs와 Close는 그 통합문서에만 한 번씩' (($w.calls -join '|') -eq 'saveas:Excel_20261222121025.xlsx->Excel_20261222121025.xlsx|close:Excel_20261222121025.xlsx')
Check '다른 통합문서는 그대로 열려 있음' (@($w.books | Where-Object { $others -contains $_.Name }).Count -eq 2)

Write-Host '[3] 기다렸다가 나타남 / 안 나타남'
New-World $others @{ 6 = @('Excel_20261222121025.xlsx') }
$r = Grab $others
Check '6초 뒤 나타나도 저장' ($w.calls.Count -eq 2 -and $r)
New-World $others
$msg = ''; try { Grab $others | Out-Null } catch { $msg = $_.Exception.Message }
Check '15초 동안 없으면 저장 없이 멈춤' ($msg -like '*15초 안에 새 Excel_ 통합문서*보이지 않습니다*' -and $w.calls.Count -eq 0)
New-World $others @{ 20 = @('Excel_20261222121025.xlsx') }
$msg = ''; try { Grab $others | Out-Null } catch { $msg = $_.Exception.Message }
Check '20초 뒤에 나타나면 이미 늦음(저장 안 함)' ($msg -ne '' -and $w.calls.Count -eq 0)

Write-Host '[4] 후보 고르기(시각 ±90초, 가장 최근)'
New-World ($others + 'Excel_20261222121025.xlsx', 'Excel_20261222121026.xlsx')
$msg = ''; try { Grab $others | Out-Null } catch { $msg = $_.Exception.Message }
Check '시각이 2초 안에 겹치는 후보 2개는 구분 불가라 저장 없이 멈춤' ($msg -like '*구분할 수 없습니다*' -and $w.calls.Count -eq 0)
New-World ($others + 'Excel_20261222121025.xlsx', 'Excel_20261222121100.xlsx')
$logs.Clear(); $r = Grab $others
Check '둘 다 ±90초 안이면 가장 최근(12:11:00) 것만 저장·닫음' ($r -like '*Excel_20261222121100.xlsx' -and ($w.calls -join '|') -eq 'saveas:Excel_20261222121100.xlsx->Excel_20261222121100.xlsx|close:Excel_20261222121100.xlsx' -and @($w.books | Where-Object { $_.Name -eq 'Excel_20261222121025.xlsx' }).Count -eq 1)
New-World ($others + 'Excel_20261222120800.xlsx', 'Excel_20261222121005.xlsx')
$logs.Clear(); $r = Grab $others
Check '전에 남은 오래된 Excel_ 통합문서(120초 전)는 무시하고 새 것(5초 전)만 저장' ($r -like '*Excel_20261222121005.xlsx' -and ($w.calls -join '|') -like 'saveas:Excel_20261222121005.xlsx*' -and ($logs -join "`n") -match "무시: 'Excel_20261222120800.xlsx'")
New-World ($others + 'Excel_20261222120800.xlsx')
$msg = ''; try { Grab $others | Out-Null } catch { $msg = $_.Exception.Message }
Check '오래된 것만 있으면 후보 없음으로 저장 없이 멈춤' ($msg -like '*±90초*보이지 않습니다*' -and $w.calls.Count -eq 0)
New-World ($others + 'Excel_20261222121025.xlsx', 'Excel_20261222121005.xlsx')
$r = Grab ($others + 'Excel_20261222121025') '' 
Check '기준 목록에 확장자 없이 있어도 같은 것으로 보고 무시' ($r -like '*Excel_20261222121005.xlsx' -and $w.calls.Count -eq 2)
New-World ($others + 'Excel_20261222121025.xlsx', 'Excel_20261222121005.xlsx', '새 통합문서1.xlsx')
$logs.Clear(); $r = Grab ($others + 'Excel_20261222121025.xlsx')
$ign = @($logs | Where-Object { $_ -like "무시: '*" })
Check '무시한 이름은 한 번씩만 기록, 기준 목록 항목은 따로 반복 기록하지 않음' (@($ign | Where-Object { $_ -like "*Excel_20261222121025.xlsx*" }).Count -eq 0 -and @($ign | Where-Object { $_ -like "*새 통합문서1.xlsx*" }).Count -eq 1 -and @($ign | Where-Object { $_ -like '*PCB*' }).Count -eq 0)
Check '기준 목록과 후보를 기록' (($logs -join "`n") -match '기준\(클릭 전\) 통합문서 \d+개' -and ($logs -join "`n") -match '후보: Excel_20261222121005.xlsx')
$w2 = $w
New-World $others @{ 0 = @('Excel_20261222121005.xlsx'); 1 = @('Excel_20261222121100.xlsx') }
$r = Grab $others
Check '정착 대기 중 더 최근 후보가 나오면 그것을 고름' ($r -like '*Excel_20261222121100.xlsx')
New-World ($others + '새 통합문서1.xlsx')
$msg = ''; try { Grab $others | Out-Null } catch { $msg = $_.Exception.Message }
Check '새로 열린 일반 통합문서는 건드리지 않음' ($msg -like '*보이지 않습니다*' -and $w.calls.Count -eq 0)
$ok = $false; New-World ($others + 'Excel_20261222121005.xlsx')
try { Grab ($others + 'Excel_20261222121005.xlsx') | Out-Null } catch { $ok = $true }
Check '실행 전부터 열려 있던 Excel_ 통합문서는 대상이 아님' ($ok -and $w.calls.Count -eq 0)

Write-Host '[5] 창 제목 확인'
New-World ($others + 'Excel_20261222121025.xlsx')
$msg = ''; try { Grab $others 'Excel_20261222121099 - Excel' | Out-Null } catch { $msg = $_.Exception.Message }
Check '창 제목 시각과 다르면 저장 없이 멈춤' ($msg -like '*제목*다릅니다*' -and $w.calls.Count -eq 0)
New-World ($others + 'Excel_20261222121025.xlsx')
$r = Grab $others 'Book1 - Excel'
Check '제목에 시각이 없으면 이름 규칙만으로 진행' ($r -and $w.calls.Count -eq 2)

Write-Host '[6] 엑셀이 바쁠 때 재시도'
New-World ($others + 'Excel_20261222121025.xlsx'); $w.saveFail = 3; $w.listFail = 2
$logs.Clear(); $r = Grab $others
Check '목록·저장이 거절돼도 재시도해 성공' ($r -and ($logs -join "`n") -match '엑셀이 바쁩니다' -and $w.calls.Count -eq 2)
New-World ($others + 'Excel_20261222121025.xlsx'); $w.saveFail = 10
$msg = ''; try { Grab $others | Out-Null } catch { $msg = $_.Exception.Message }
Check '10번 모두 거절이면 멈추고 닫지 않음' ($msg -like '*저장하지 못했습니다*' -and $msg -like '*10 번 시도*' -and @($w.calls | Where-Object { $_ -like 'close:*' }).Count -eq 0)
New-World ($others + 'Excel_20261222121025.xlsx'); $w.saveErr = 'Excel 파일 형식이 맞지 않습니다'
$msg = ''; try { Grab $others | Out-Null } catch { $msg = $_.Exception.Message }
Check '다른 오류는 재시도 없이 알리고 닫지 않음' ($msg -like '*xlsx로 저장하지 못했습니다*' -and $msg -like '*형식이 맞지 않습니다*' -and $w.calls.Count -eq 0)

Write-Host '[7] 파일이 이미 있을 때'
New-World ($others + 'Excel_20261222121025.xlsx')
New-Item -ItemType Directory (Join-Path $tmp 'exists') | Out-Null
Set-Content (Join-Path $tmp 'exists\Excel_20261222121025.xlsx') 'old'
$r = Grab $others '' (Join-Path $tmp 'exists')
Check '덮어쓰지 않고 _2를 붙임' ($r -like '*Excel_20261222121025_2.xlsx' -and (Get-Content (Join-Path $tmp 'exists\Excel_20261222121025.xlsx')) -eq 'old')
New-World ($others + 'Excel_20261222121025.xlsx')
$r = Grab $others '' (Join-Path $tmp 'newsub')
Check '대상 폴더가 없으면 만든다' (Test-Path (Join-Path $tmp 'newsub'))

Write-Host '[8] 열려 있는 통합문서 이름 읽기(읽기 전용)'
New-World $others
$n = Get-OpenWorkbookNames -ListBooks $list -Pause $pause
Check '이름만 읽는다' (($n -join ',') -eq ($others -join ',') -and $w.calls.Count -eq 0)
$n = Get-OpenWorkbookNames -GetApp { $null } -Pause $pause
Check '엑셀이 안 떠 있으면 빈 목록(오류 아님)' (@($n).Count -eq 0)
$n = Get-OpenWorkbookNames -GetApp { $null } -Pause $pause
$src = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'rpa\excelgrab.psm1')
$code = ($src -replace '(?m)^\s*#.*$', '')
Check '코드에 Activate/Select/Quit/다른 통합문서 변경이 없음' (-not ($code -match '\.Activate\(|\.Quit\(|\.Select\(|DisplayAlerts|CloseAll|Workbooks\.Close'))
Check 'SaveAs는 xlsx(51)' ($code -match 'SaveAs\(\$path, 51\)')

Remove-Item -Recurse -Force $tmp
Write-Host ("`n통과 {0}, 실패 {1}" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
