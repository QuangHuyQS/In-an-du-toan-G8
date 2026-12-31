; Bộ cài In ấn dự toán G8 – bản 8 (Inno Setup 6). Dựng bằng installer\dong_goi.ps1.
; Một nút «Cài đặt», không cần quyền quản trị (cài vào %LOCALAPPDATA%\Programs), có gỡ cài đặt trong Settings > Apps.

#ifndef AppVer
  #define AppVer "8.0.0"
#endif
#ifndef VerLabel
  #define VerLabel AppVer
#endif
#define AppName "In ấn dự toán G8"
#define AppExe  "InAnG8.App.exe"
#define VideoName "Hướng dẫn sử dụng In ấn G8.mp4"

[Setup]
AppId={{6F3C1B52-8E2A-4D7B-9C41-3A9E5D0F7B18}
AppName={#AppName}
AppVersion={#AppVer}
AppVerName={#AppName} – bản {#VerLabel}
AppPublisher=Nguyễn Quang Huy
AppContact=ĐT 0969087360
AppCopyright=Bản quyền © 2026 Nguyễn Quang Huy – ĐT 0969087360
LicenseFile=..\LICENSE.txt
DefaultDirName={autopf}\InAnG8
DefaultGroupName={#AppName}
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableWelcomePage=yes
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=no
DisableFinishedPage=no
CloseApplications=yes
RestartApplications=no
UninstallDisplayName={#AppName} – bản 8
UninstallDisplayIcon={app}\{#AppExe}
WizardStyle=modern
Compression=lzma2/ultra64
SolidCompression=yes
OutputDir=..\dist
OutputBaseFilename=InAnG8_CaiDat_{#VerLabel}
VersionInfoVersion={#AppVer}
VersionInfoDescription=Bộ cài {#AppName} – bản 8
VersionInfoCopyright=Bản quyền © 2026 Nguyễn Quang Huy
VersionInfoCompany=Nguyễn Quang Huy

[Languages]
Name: "vi"; MessagesFile: "compiler:Default.isl"

[Messages]
; Chỉ những trang / hộp thoại người dùng thấy, viết lại tiếng Việt
SetupAppTitle=Cài đặt
SetupWindowTitle=Cài đặt %1
UninstallAppTitle=Gỡ cài đặt
UninstallAppFullTitle=Gỡ cài đặt %1
ButtonBack=< &Quay lại
ButtonNext=&Tiếp >
ButtonInstall=&Cài đặt
ButtonOK=Đồng ý
ButtonCancel=Hủy
ButtonYes=&Có
ButtonNo=&Không
ButtonFinish=&Hoàn tất
ButtonClose=&Đóng
ExitSetupTitle=Thoát cài đặt
ExitSetupMessage=Chưa cài xong. Thoát bây giờ thì phần mềm chưa được cài.%n%nVẫn thoát?
WizardReady=Sẵn sàng cài đặt
ReadyLabel1=Bấm «Cài đặt» để cài [name] vào máy.
ReadyLabel2a=Bấm «Cài đặt» để cài [name] vào máy. Không cần chọn gì thêm.
ReadyLabel2b=Bấm «Cài đặt» để cài [name] vào máy. Không cần chọn gì thêm.
ReadyMemoDir=Thư mục cài:
WizardPreparing=Đang chuẩn bị
PreparingDesc=Đang chuẩn bị cài [name].
ApplicationsFound=Phần mềm cũ đang mở. Cần đóng nó trước khi cài.
ApplicationsFound2=Phần mềm cũ đang mở. Cần đóng nó trước khi cài.
CloseApplications=&Tự đóng phần mềm đang mở
DontCloseApplications=&Không đóng
WizardInstalling=Đang cài đặt
InstallingLabel=Đang cài [name], chờ chút…
StatusExtractFiles=Đang chép tệp…
StatusCreateIcons=Đang tạo lối tắt…
StatusCreateRegistryEntries=Đang ghi thông tin gỡ cài đặt…
StatusRollback=Đang hoàn tác…
FinishedHeadingLabel=Đã cài xong [name]
FinishedLabelNoIcons=Đã cài xong [name].
FinishedLabel=Đã cài xong [name].%n%nMở phần mềm từ biểu tượng «[name]» trên màn hình Desktop hoặc menu Start.
ClickFinish=Bấm «Hoàn tất» để đóng.
SetupAlreadyRunning=Bộ cài đang chạy rồi.
ConfirmUninstall=Gỡ %1 khỏi máy?%n%n(Thiết lập riêng của anh/chị và các file PDF đã xuất vẫn giữ nguyên.)
UninstallStatusLabel=Đang gỡ %1…
UninstalledAll=Đã gỡ xong %1.
UninstalledMost=Đã gỡ xong %1.%n%nMột vài tệp không xóa được, có thể xóa tay.
WizardUninstalling=Đang gỡ cài đặt
OnlyOnTheseArchitectures=Phần mềm chỉ chạy trên Windows 64-bit (x64).
WindowsVersionNotSupported=Phiên bản Windows này không chạy được phần mềm.

WizardLicense=Giấy phép sử dụng
LicenseLabel=Đọc kỹ trước khi cài.
LicenseLabel3=Đọc giấy phép dưới đây. Phải đồng ý mới cài được.
LicenseAccepted=Tôi &đồng ý
LicenseNotAccepted=Tôi &không đồng ý

[CustomMessages]
RunApp=Mở {#AppName} ngay
WatchVideo=Xem video hướng dẫn (7 phút)
SkillClaude=Chép hướng dẫn cho Claude Code (để Claude trên máy này tự in dự toán)
VideoLink=Video hướng dẫn In ấn G8

[Files]
Source: "..\dist\app\*"; DestDir: "{app}"; Excludes: "*.pdb"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\dist\video\Huong dan su dung InAnG8.mp4"; DestDir: "{app}\Video"; DestName: "{#VideoName}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{app}"
Name: "{autoprograms}\{cm:VideoLink}"; Filename: "{app}\Video\{#VideoName}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{app}"
Name: "{autodesktop}\{cm:VideoLink}"; Filename: "{app}\Video\{#VideoName}"

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:RunApp}"; Flags: nowait postinstall skipifsilent
Filename: "{app}\Video\{#VideoName}"; Description: "{cm:WatchVideo}"; Flags: shellexec nowait postinstall skipifsilent
; Chỉ hiện khi máy có Claude Code, mặc định không tích: không tự ghi vào cấu hình Claude của người dùng
Filename: "{app}\inang8.exe"; Parameters: "cai-skill"; Description: "{cm:SkillClaude}"; Flags: postinstall skipifsilent unchecked runhidden; Check: CoClaude

[Code]
function CoClaude: Boolean;
begin
  Result := DirExists(ExpandConstant('{%USERPROFILE}\.claude'));
end;
