# Đóng gói bộ cài In ấn G8 bản 8: publish tự chứa win-x64 → nén video H.264 → Inno Setup.
# Chạy: powershell -ExecutionPolicy Bypass -File installer\dong_goi.ps1 [-Video <mp4 gốc>]
# Ra:   dist\InAnG8_CaiDat_<phiên bản>.exe
param([string]$Video = "", [int]$Lan = 0)   # -Lan 2: bản thứ 2 trong ngày → 8.yy.MMdd.2
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

$iscc = @("$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe", "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe", "$env:ProgramFiles\Inno Setup 6\ISCC.exe") |
    Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) { throw "Chưa có Inno Setup 6 (winget install JRSoftware.InnoSetup --scope user)." }

# 0. phiên bản 8.yy.MMdd (mỗi phần ≤ 65535), vd 8.26.1204
$d = Get-Date
$ver = "8.{0}.{1}" -f [int]$d.ToString("yy"), [int]$d.ToString("MMdd")
$label = "8." + $d.ToString("yy") + "." + $d.ToString("MMdd")
if ($Lan -gt 1) { $ver += ".$Lan"; $label += ".$Lan" }

# 1. app tự chứa (không cần cài .NET), ghi phiên bản vào app (màn chào hiện «Bản 8.yy.MMdd»)
if (Test-Path dist\app) { Remove-Item dist\app -Recurse -Force }
# công cụ dòng lệnh inang8.exe + skill cho Claude Code (INAN-F33): publish trước, app chép đè sau (cùng bộ .NET)
dotnet publish src\InAnG8.Lenh -c Release -r win-x64 --self-contained true -o dist\app -v q "-p:Version=$ver"
if ($LASTEXITCODE -ne 0) { throw "publish inang8 lỗi" }
dotnet publish src\InAnG8.App -c Release -r win-x64 --self-contained true -o dist\app -v q "-p:Version=$ver"
if ($LASTEXITCODE -ne 0) { throw "publish lỗi" }
# giấy phép: LICENSE của phần mềm + giấy phép thư viện bên thứ ba vào dist\app\Licenses
Copy-Item LICENSE.txt dist\app\LICENSE.txt
py -I tools\gom_giay_phep.py dist\app
if ($LASTEXITCODE -ne 0) { throw "gom giấy phép lỗi" }

# 2. video (nén lại H.264 nếu đưa mp4 gốc)
New-Item -ItemType Directory -Force dist\video | Out-Null
$vOut = "dist\video\Huong dan su dung InAnG8.mp4"
if ($Video) {
    ffmpeg -y -loglevel error -i $Video -c:v libx264 -preset slow -crf 24 -pix_fmt yuv420p -movflags +faststart -an $vOut
}
if (-not (Test-Path $vOut)) { throw "Thiếu video $vOut – chạy lại với -Video <mp4>." }

# 3. đóng bộ cài
& $iscc /Q "/DAppVer=$ver" "/DVerLabel=$label" installer\InAnG8.iss
if ($LASTEXITCODE -ne 0) { throw "ISCC lỗi" }
Get-Item "dist\InAnG8_CaiDat_$label.exe" | Select-Object Name, @{n = "MB"; e = { [math]::Round($_.Length / 1MB, 1) } }
