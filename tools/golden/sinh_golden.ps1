# sinh_golden.ps1 - chay ban golden noi bo cua loi 7.1 (v7.1-261115 + GoldenDump) tren 1 thu muc file du toan
# Ra <Out>\<ten file>\ : PDF 7.1 + <pdf>.golden.<ext> (ban chep DA DAN TRANG) + <pdf>.sheets.txt + detect.txt
# Tham so mac dinh nhu phan mem 7.1 (InitDefaults): sel1 = 8,1,2,3,4,5 (8 chi khi HM lap dat/thiet bi), selN = 6,1,2,3,4,5,
# custN theo luat TB + Gia thang di HM cuoi. Mo moi file CHI DOC; chay tren 1 Excel rieng, tat han khi xong.
param(
    [Parameter(Mandatory)][string]$Src,
    [Parameter(Mandatory)][string]$Out,
    [string]$Tool = '',
    # Thu ten tren ban in (FR-027): ten du an / cong trinh chung + doi ten HM "1=TEN|2=TEN" (rong = giu)
    [string]$DuAn = '', [string]$CongTrinh = '', [string]$HmRename = ''
)
$ErrorActionPreference = 'Stop'
if (-not $Tool) { $Tool = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'build\FILE_TONG_IN_G8_V7.1_golden.xlsm' }
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class P { [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid); }
'@
function NormUp([string]$s) {
    $d = $s.Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object Text.StringBuilder
    foreach ($c in $d.ToCharArray()) { if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne 'NonSpacingMark') { [void]$sb.Append($c) } }
    return $sb.ToString().Replace([char]0x0110, 'D').Replace([char]0x0111, 'd').ToUpperInvariant()
}
function IsTB([string]$n) { $u = NormUp $n; return $u.Contains('LAP DAT') -or $u.Contains('THIET BI') }

$Out = [IO.Path]::GetFullPath($Out); New-Item -ItemType Directory -Force $Out | Out-Null
$utf8 = New-Object Text.UTF8Encoding $false
$toolName = Split-Path -Leaf $Tool
$xl = New-Object -ComObject Excel.Application
$xlPid = 0; [void][P]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
    [void]$xl.Workbooks.Open($Tool, 0, $true)
    [void]$xl.Run("'$toolName'!APP_SetGoldenDir", '1')
    $files = Get-ChildItem $Src -File | Where-Object { $_.Extension -in '.xls', '.xlsx', '.xlsm' }
    foreach ($f in $files) {
        $od = Join-Path $Out $f.BaseName; New-Item -ItemType Directory -Force $od | Out-Null
        $t0 = Get-Date
        $det = [string]$xl.Run("'$toolName'!APP_Detect", $f.FullName)
        [IO.File]::WriteAllText((Join-Path $od 'detect.txt'), $det, $utf8)
        $p = $det.Split("`t")
        $kind = [int]$p[0]
        if ($kind -eq 0) { Write-Host "BO QUA (khong nhan dang) $($f.Name)"; continue }
        $hm = @(); if ($p.Length -gt 2 -and $p[2]) { $hm = $p[2].Split('|') }
        $ex1 = if ($p.Length -gt 3) { $p[3] } else { '' }
        $ex2 = if ($p.Length -gt 4) { $p[4] } else { '' }
        $sel1 = @(); $custN = ''
        $hmName1 = if ($hm.Count -gt 0) { $hm[0] } else { $f.BaseName }
        foreach ($k in 8, 1, 2, 3, 4, 5) { if ($ex1.Length -ge $k -and $ex1[$k - 1] -eq '1' -and ($k -ne 8 -or (IsTB $hmName1))) { $sel1 += $k } }
        if ($kind -eq 2) {
            $parts = @()
            for ($h = 0; $h -lt $hm.Count; $h++) {
                $ids = @()
                foreach ($k in 6, 1, 2, 3, 4, 5) {
                    $on = $ex2.Length -ge $k -and $ex2[$k - 1] -eq '1'
                    if ($k -eq 5) { $on = $on -and ($h -eq $hm.Count - 1) }
                    if ($k -eq 6) { $on = $on -and (IsTB $hm[$h]) }
                    if ($on) { $ids += $k }
                }
                $parts += $(if ($ids.Count) { $ids -join ',' } else { '0' })
            }
            $custN = $parts -join ';'
        }
        [void]$xl.Run("'$toolName'!API_SetTongTen", $DuAn, $CongTrinh)
        [void]$xl.Run("'$toolName'!API_SetHmRename", $HmRename.Replace('|', "`n"))
        $r = [string]$xl.Run("'$toolName'!APP_Run", $f.FullName, $od, $true, ($sel1 -join ','), '6,1,2,3,4,5', $custN, '', $false, $false, $false)
        $args1 = "sel1=$($sel1 -join ',')`nselN=6,1,2,3,4,5`ncustN=$custN`nten_duan=$DuAn`nten_congtrinh=$CongTrinh`nhm_rename=$HmRename`nket_qua=$r"
        [IO.File]::WriteAllText((Join-Path $od 'tham_so.txt'), $args1, $utf8)
        $n = (Get-ChildItem $od -Filter *.pdf).Count
        Write-Host ("{0}  kind={1} HM={2}  PDF={3}  {4:N0}s" -f $f.Name, $kind, $hm.Count, $n, ((Get-Date) - $t0).TotalSeconds)
    }
}
finally {
    try { foreach ($w in @($xl.Workbooks)) { $w.Close($false) } } catch {}
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Start-Sleep 2
    if ($xlPid -and (Get-Process -Id $xlPid -ErrorAction SilentlyContinue)) { Stop-Process -Id $xlPid -Force; Write-Host "da tat Excel nen $xlPid" }
}
