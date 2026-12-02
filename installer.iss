; Inno Setup Script for Tran Le Payslip Automation
#define MyAppName "Phiếu lương Trần Lê"
#define MyAppFullName "Hệ thống Tự động Xuất & Phát hành Phiếu lương — Trần Lê"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "Công ty Cổ phần Thiết bị Điện Trần Lê"
#define MyAppExeName "PayslipAutomation.exe"

[Setup]
AppId={{8F4B9E21-6C74-4D3A-9B85-2E51C7A09412}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppFullName}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\PayslipAutomation
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
DisableDirPage=no
DisableReadyPage=no
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=dist
OutputBaseFilename=PayslipAutomation_Setup
SetupIconFile=assets\app_icon.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
CloseApplications=yes
CloseApplicationsFilter=*.exe,*.dll,*.pyd
Compression=lzma2/fast
LZMAUseSeparateProcess=yes
SolidCompression=no
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "vn"; MessagesFile: "compiler:Default.isl"

[Messages]
SetupAppTitle=Cài đặt — {#MyAppName}
SetupWindowTitle=Cài đặt — %1
UninstallAppTitle=Gỡ cài đặt
UninstallAppFullTitle=Gỡ cài đặt %1
ButtonBack=< &Quay lại
ButtonNext=&Tiếp tục >
ButtonInstall=&Cài đặt
ButtonCancel=Hủy bỏ
ButtonFinish=&Hoàn tất
ButtonBrowse=&Chọn thư mục...
ButtonWizardBrowse=&Chọn thư mục...
ButtonNewFolder=&Tạo thư mục mới
BrowseDialogTitle=Chọn thư mục lưu phần mềm
BrowseDialogLabel=Chọn vị trí thư mục bạn muốn lưu phần mềm bên dưới, sau đó bấm OK.
NewFolderName=PayslipAutomation
WelcomeLabel1=Chào mừng bạn đến với Trình cài đặt [name]
WelcomeLabel2=Trình cài đặt sẽ thiết lập [name/ver] lên máy tính của bạn.%n%nBạn có thể tùy chọn thư mục lưu phần mềm và tạo biểu tượng ngoài màn hình Desktop ở bước tiếp theo.
WizardSelectDir=Chọn vị trí lưu phần mềm
SelectDirDesc=Bạn muốn cài đặt và lưu [name] ở đâu?
SelectDirLabel3=Trình cài đặt sẽ lưu [name] vào thư mục sau đây.
SelectDirBrowseLabel=Bấm Tiếp tục để giữ vị trí mặc định. Nếu muốn đổi sang ổ đĩa hoặc thư mục khác, hãy bấm Chọn thư mục...
DiskSpaceMBLabel=Cần tối thiểu [mb] MB dung lượng ổ cứng trống.
DiskSpaceGBLabel=Cần tối thiểu [gb] GB dung lượng ổ cứng trống.
DirExistsTitle=Thư mục đã tồn tại
DirExists=Thư mục:%n%n%1%n%nđã tồn tại. Bạn có muốn tiếp tục cài đặt vào thư mục này không? (Dữ liệu lịch sử gửi lương và cấu hình cũ sẽ được giữ nguyên).
DirDoesntExistTitle=Tạo thư mục mới
DirDoesntExist=Thư mục:%n%n%1%n%nchưa tồn tại. Bạn có muốn tạo mới thư mục này không?
WizardSelectTasks=Tùy chọn lối tắt truy cập
SelectTasksDesc=Chọn các tiện ích bổ sung khi cài đặt
SelectTasksLabel2=Tích chọn các lối tắt bạn muốn tạo cho [name], sau đó bấm Tiếp tục.
WizardReady=Sẵn sàng cài đặt
ReadyLabel1=Trình cài đặt đã sẵn sàng chép bộ phần mềm [name] vào máy tính của bạn.
ReadyLabel2a=Bấm Cài đặt để bắt đầu, hoặc bấm Quay lại nếu bạn muốn đổi thư mục lưu hoặc tùy chọn Desktop.
ReadyMemoDir=Thư mục lưu phần mềm:
ReadyMemoTasks=Tùy chọn bổ sung:
WizardInstalling=Đang cài đặt...
InstallingLabel=Vui lòng đợi trong giây lát trong khi [name] đang được cài đặt vào máy tính.
FinishedHeadingLabel=Hoàn tất cài đặt [name]
FinishedLabel=Đã cài đặt thành công [name] lên máy tính của bạn. Bạn có thể mở phần mềm bất cứ lúc nào từ biểu tượng ngoài màn hình Desktop hoặc Start Menu.
ClickFinish=Bấm Hoàn tất để đóng trình cài đặt.
SetupAppRunningError=Phát hiện %1 đang chạy.%n%nVui lòng đóng cửa sổ phần mềm đang mở trước, sau đó bấm OK để tiếp tục.
UninstallAppRunningError=Phát hiện %1 đang chạy.%n%nVui lòng đóng cửa sổ phần mềm đang mở trước khi gỡ cài đặt.
PrivilegesRequiredOverrideTitle=Chọn chế độ cài đặt
PrivilegesRequiredOverrideInstruction=Chọn phạm vi cài đặt trên máy tính
PrivilegesRequiredOverrideText2=%1 có thể cài đặt riêng cho tài khoản của bạn (không cần quyền Admin), hoặc cài cho mọi người dùng trên máy.
PrivilegesRequiredOverrideCurrentUser=Chỉ cài cho tài khoản hiện tại (Khuyên dùng)
PrivilegesRequiredOverrideCurrentUserRecommended=Chỉ cài cho tài khoản hiện tại (Khuyên dùng)
PrivilegesRequiredOverrideAllUsers=Cài cho tất cả người dùng trên máy (Cần quyền Admin)

[Tasks]
Name: "desktopicon"; Description: "Tạo biểu tượng ngoài màn hình Desktop ({#MyAppName})"; GroupDescription: "Biểu tượng màn hình:"

[Dirs]
Name: "{app}\payslips"

[Files]
Source: "dist\PayslipAutomation\*"; DestDir: "{app}"; Excludes: "*.db*,company_config.json,.env,.server_port,payslips\*"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; Description: "Mở phần mềm {#MyAppName} ngay bây giờ"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: files; Name: "{app}\.server_port"

[Code]
procedure StopRunningApp();
var
  ResultCode: Integer;
begin
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /T /IM {#MyAppExeName}', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Sleep(400);
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  StopRunningApp();
  Result := '';
end;

function InitializeUninstall(): Boolean;
begin
  StopRunningApp();
  Result := True;
end;