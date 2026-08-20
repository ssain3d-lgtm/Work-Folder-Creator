<#
    업무현황판.xlsx 를 읽어서 업무 폴더를 한 번에 만든다.
    직접 실행하지 말고 «폴더만들기.bat» 을 더블클릭하세요.

    폴더명에 대괄호 [ ] 가 들어가므로 경로는 반드시 .NET 메서드로 다룬다.
    (PowerShell 의 -Path 는 [ ] 를 와일드카드로 해석한다)
#>
param([string]$Xlsx)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

$ROW_FIRST = 6
$ROW_LAST  = 105
$COL_PATH  = 9        # I열 : 전체 경로 (자동)
$SUB_FIRST = 6
$SUB_LAST  = 25
$SUB_COL   = 3        # 하위폴더 시트 C열

function Write-Head($text) { Write-Host ""; Write-Host $text -ForegroundColor Cyan }

$root = Split-Path -Parent $PSScriptRoot
if (-not $Xlsx) { $Xlsx = Join-Path $root '업무현황판.xlsx' }

$Xlsx = [System.IO.Path]::GetFullPath($Xlsx)

if (-not [System.IO.File]::Exists($Xlsx)) {
    Write-Host "엑셀 파일을 찾을 수 없습니다:" -ForegroundColor Red
    Write-Host "  $Xlsx"
    Write-Host ""
    Write-Host "«폴더만들기.bat» 과 «업무현황판.xlsx» 가 같은 폴더에 있어야 합니다."
    exit 1
}

Write-Head "업무 폴더를 만듭니다"
Write-Host "  엑셀 파일 : $Xlsx"

$excel = $null; $wb = $null
$made = 0; $skipped = 0; $failed = 0
$warnings = New-Object System.Collections.ArrayList

try {
    try {
        $excel = New-Object -ComObject Excel.Application
    } catch {
        Write-Host ""
        Write-Host "엑셀을 실행할 수 없습니다. 엑셀이 설치되어 있는지 확인해 주세요." -ForegroundColor Red
        Write-Host "엑셀이 없다면 [실행스크립트] 시트를 복사해서 .bat 으로 저장하는 방법을 쓰세요."
        exit 1
    }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    # 읽기 전용으로 연다 — 엑셀에서 파일을 열어 둔 채로 실행해도 된다
    $wb = $excel.Workbooks.Open($Xlsx, $false, $true)
    $ws = $wb.Worksheets.Item('업무현황판')

    $base = [string]$ws.Range('C2').Value2
    Write-Host "  만드는 곳 : $base"

    # 하위 폴더 목록
    $subs = New-Object System.Collections.ArrayList
    foreach ($sheet in $wb.Worksheets) {
        if ($sheet.Name -eq '하위폴더') {
            for ($r = $SUB_FIRST; $r -le $SUB_LAST; $r++) {
                $v = [string]$sheet.Cells.Item($r, $SUB_COL).Value2
                if ($v -and $v.Trim()) { [void]$subs.Add($v.Trim().Trim('\', '/')) }
            }
        }
    }
    if ($subs.Count -gt 0) { Write-Host "  하위 폴더 : $($subs -join ', ')" }

    # 만들 경로 모으기
    $targets = New-Object System.Collections.ArrayList
    for ($r = $ROW_FIRST; $r -le $ROW_LAST; $r++) {
        $p = [string]$ws.Cells.Item($r, $COL_PATH).Value2
        if ($p -and $p.Trim()) { [void]$targets.Add(@{ Row = $r; Path = $p.Trim() }) }
    }

    Write-Host "  만들 폴더 : $($targets.Count) 개"
    Write-Host ("-" * 64)

    if ($targets.Count -eq 0) {
        Write-Host "만들 폴더가 없습니다. 작업명을 입력했는지 확인해 주세요." -ForegroundColor Yellow
    }

    foreach ($t in $targets) {
        $path = $t.Path
        try {
            if ([System.IO.Directory]::Exists($path)) {
                $skipped++
            } else {
                [void][System.IO.Directory]::CreateDirectory($path)
                $made++
                Write-Host "  [생성] $([System.IO.Path]::GetFileName($path))"
            }
            foreach ($s in $subs) {
                [void][System.IO.Directory]::CreateDirectory(
                    [System.IO.Path]::Combine($path, $s))
            }
        } catch {
            $failed++
            [void]$warnings.Add("$($t.Row)행 : $($_.Exception.Message)")
        }
    }
}
finally {
    if ($wb)    { try { $wb.Close($false) } catch { } }
    if ($excel) { try { $excel.Quit() } catch { } }
    foreach ($o in @($wb, $excel)) {
        if ($o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch { } }
    }
}

Write-Host ("-" * 64)
Write-Host "새로 만든 폴더 $made 개 · 이미 있어서 건너뛴 폴더 $skipped 개"

if ($warnings.Count -gt 0) {
    Write-Host ""
    Write-Host "만들지 못한 폴더 $failed 개" -ForegroundColor Yellow
    foreach ($w in $warnings) { Write-Host "  ! $w" }
}

if ($made -gt 0 -and [System.IO.Directory]::Exists($base)) {
    Start-Process explorer.exe -ArgumentList "`"$base`""
}
