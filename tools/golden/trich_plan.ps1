# trich_plan.ps1 (INAN-T005) - trich "ke hoach in" (PrintPlan JSON, contracts/print-plan.schema.json) tu cac ban chep
# DA DAN TRANG cua loi 7.1 (*.golden.xls*) - dap an cho pha DOC cua ban 8 (P1).
# Doc bang Excel (chi doc), ghi <pdf>.plan.json canh moi ban golden. Chay tren 1 Excel rieng, tat han khi xong.
param([Parameter(Mandatory)][string]$Root)
$ErrorActionPreference = 'Stop'
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class P4 { [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid); }
'@
function Ranges([int[]]$xs) {
    $out = New-Object System.Collections.ArrayList
    if (-not $xs -or $xs.Count -eq 0) { return ,@() }
    $s = $xs[0]; $p = $xs[0]
    for ($i = 1; $i -lt $xs.Count; $i++) { if ($xs[$i] -eq $p + 1) { $p = $xs[$i] } else { [void]$out.Add(@($s, $p)); $s = $xs[$i]; $p = $xs[$i] } }
    [void]$out.Add(@($s, $p)); return ,$out.ToArray()
}
$utf8 = New-Object Text.UTF8Encoding $false
$xl = New-Object -ComObject Excel.Application; $xp = 0; [void][P4]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xp)
try {
    $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.ScreenUpdating = $false
    $golds = Get-ChildItem -LiteralPath $Root -Recurse -File | Where-Object { $_.Name -like '*.golden.xls*' }
    foreach ($g in $golds) {
        $pdf = $g.FullName.Substring(0, $g.FullName.IndexOf('.golden.'))
        $idx = (Get-Content -LiteralPath ($pdf + '.sheets.txt')).Split(',') | ForEach-Object { [int]$_ }
        $wb = $xl.Workbooks.Open($g.FullName, 0, $true)
        $parts = @()
        foreach ($i in $idx) {
            $ws = $wb.Sheets.Item($i); $ps = $ws.PageSetup
            $pa = [string]$ps.PrintArea
            $rg = $ws.UsedRange
            if ($pa) { $rg = $ws.Range($pa) }
            $r1 = [int]$rg.Row; $r2 = [int]($rg.Row + $rg.Rows.Count - 1)
            $c1 = [int]$rg.Column; $c2 = [int]($rg.Column + $rg.Columns.Count - 1)
            $hr = @(); for ($r = $r1; $r -le $r2; $r++) { if ($ws.Rows.Item($r).Hidden) { $hr += $r } }
            $hc = @(); for ($c = $c1; $c -le $c2; $c++) { if ($ws.Columns.Item($c).Hidden) { $hc += $c } }
            $fw = $ps.FitToPagesWide; $ft = $ps.FitToPagesTall; $zoom = $ps.Zoom
            $parts += [ordered]@{
                sheet       = [string]$ws.Name
                printArea   = $pa
                hideRows    = (Ranges $hr)
                hideCols    = (Ranges $hc)
                titleRows   = $(if ($ps.PrintTitleRows) { [string]$ps.PrintTitleRows } else { $null })
                orientation = $(if ($ps.Orientation -eq 2) { 'landscape' } else { 'portrait' })
                paper       = [int]$ps.PaperSize
                zoom        = $(if ($zoom -is [bool]) { $null } else { [int]$zoom })
                fitToWide   = $(if ($fw -is [bool]) { $null } else { [int]$fw })
                fitToTall   = $(if ($ft -is [bool]) { $null } else { [int]$ft })
                marginsPt   = @([math]::Round($ps.LeftMargin, 1), [math]::Round($ps.RightMargin, 1), [math]::Round($ps.TopMargin, 1), [math]::Round($ps.BottomMargin, 1))
                centerH     = [bool]$ps.CenterHorizontally
                blackWhite  = [bool]$ps.BlackAndWhite
                footer      = [string]$ps.CenterFooter + '|' + [string]$ps.RightFooter
            }
        }
        $wb.Close($false)
        $plan = [ordered]@{ version = 1; source = (Split-Path -Leaf $g.FullName); output = (Split-Path -Leaf $pdf); parts = $parts }
        [IO.File]::WriteAllText($pdf + '.plan.json', ($plan | ConvertTo-Json -Depth 6), $utf8)
        Write-Host ("{0}  {1} sheet" -f (Split-Path -Leaf $pdf), $parts.Count)
    }
} finally {
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); Start-Sleep 1
    if ($xp -and (Get-Process -Id $xp -ErrorAction SilentlyContinue)) { Stop-Process -Id $xp -Force }
}
