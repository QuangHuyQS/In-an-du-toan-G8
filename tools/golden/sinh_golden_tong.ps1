# sinh_golden_tong.ps1 - chay ban golden noi bo cua loi 7.1 tren 1 FILE TONG (bang THC) nhu phan mem 7.1 tab 2:
#   APP_TongSheets -> chon sheet nhieu link nhat -> APP_Tong (quet, dry) + API_TongItems -> APP_Tong (xuat that).
# Mac dinh nhu phan mem 7.1: sheet tick = THKP, GTH, DGCT, GT, TB (defOn) -> sel1 = 8,1,2,3,5 ; selN = 6,1,2,3,5 ; rowSel = "" ; khong in cot Tong cong.
# Ra <Out>\ : sheets.txt, quet.txt (bao cao quet), items.tsv (danh sach muc n x 13), xuat.txt (bao cao xuat),
#            cac PDF 7.1 + <pdf>.golden.<ext> + <pdf>.sheets.txt (theo cau truc thu muc 7.1 tu tao).
# Chay tren 1 Excel rieng, tat han khi xong. File nguon chi doc.
param(
    [Parameter(Mandatory)][string]$Sum,
    [Parameter(Mandatory)][string]$Out,
    [string]$Tool = '',
    [string]$Sel1 = '8,1,2,3,5',
    [string]$SelN = '6,1,2,3,5'
)
$ErrorActionPreference = 'Stop'
if (-not $Tool) { $Tool = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'build\FILE_TONG_IN_G8_V7.1_golden.xlsm' }
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class P5 { [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid); }
'@
$Out = [IO.Path]::GetFullPath($Out); New-Item -ItemType Directory -Force $Out | Out-Null
$utf8 = New-Object Text.UTF8Encoding $false
$toolName = Split-Path -Leaf $Tool
$xl = New-Object -ComObject Excel.Application
$xlPid = 0; [void][P5]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
    [void]$xl.Workbooks.Open($Tool, 0, $true)
    [void]$xl.Run("'$toolName'!APP_SetGoldenDir", '1')
    $t0 = Get-Date
    $sh = [string]$xl.Run("'$toolName'!APP_TongSheets", $Sum)
    [IO.File]::WriteAllText((Join-Path $Out 'sheets.txt'), $sh, $utf8)
    $sheet = $sh.Split("`n")[0].Split("`t")[0]
    Write-Host ("sheet nhieu link nhat: {0}" -f $sheet)
    [void]$xl.Run("'$toolName'!API_SetTongTen", '', '')
    [void]$xl.Run("'$toolName'!API_SetHmRename", '')
    $dry = Join-Path $Out '_quet'; New-Item -ItemType Directory -Force $dry | Out-Null
    $r = [string]$xl.Run("'$toolName'!APP_Tong", $Sum, $dry, $sheet, $true, $Sel1, $SelN, '', $false)
    [IO.File]::WriteAllText((Join-Path $Out 'quet.txt'), $r, $utf8)
    $items = $xl.Run("'$toolName'!API_TongItems")
    $sb = New-Object Text.StringBuilder
    if ($items -is [Array]) {
        $r0 = $items.GetLowerBound(0); $r1 = $items.GetUpperBound(0); $c0 = $items.GetLowerBound(1); $c1 = $items.GetUpperBound(1)
        for ($i = $r0; $i -le $r1; $i++) {
            $row = for ($k = $c0; $k -le $c1; $k++) { ([string]$items[$i, $k]).Replace("`t", ' ').Replace("`r", ' ').Replace("`n", '\n') }
            [void]$sb.AppendLine(($row -join "`t"))
        }
    }
    [IO.File]::WriteAllText((Join-Path $Out 'items.tsv'), $sb.ToString(), $utf8)
    Write-Host ("quet xong {0:0}s: {1}" -f ((Get-Date) - $t0).TotalSeconds, $r.Split("`t")[0])
    $t1 = Get-Date
    [void]$xl.Run("'$toolName'!API_SetTongTen", '', '')
    $pdfDir = Join-Path $Out 'PDF'; New-Item -ItemType Directory -Force $pdfDir | Out-Null
    $r = [string]$xl.Run("'$toolName'!APP_Tong", $Sum, $pdfDir, $sheet, $false, $Sel1, $SelN, '', $false)
    [IO.File]::WriteAllText((Join-Path $Out 'xuat.txt'), $r, $utf8)
    [IO.File]::WriteAllText((Join-Path $Out 'tham_so.txt'), "sum=$Sum`nsheet=$sheet`nsel1=$Sel1`nselN=$SelN`nrowSel=`ntongCot=0`n", $utf8)
    Write-Host ("xuat xong {0:0}s: {1} PDF" -f ((Get-Date) - $t1).TotalSeconds, $r.Split("`t")[0])
} finally {
    try { foreach ($w in @($xl.Workbooks)) { $w.Close($false) } } catch {}
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); Start-Sleep 2
    if ($xlPid -and (Get-Process -Id $xlPid -ErrorAction SilentlyContinue)) { Stop-Process -Id $xlPid -Force; Write-Host "da tat Excel nen $xlPid" }
}
