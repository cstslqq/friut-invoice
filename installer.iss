[Setup]
; 软件名称
AppName=FruitInvoice
; v1.1.1：版本号同步更新
AppVersion=1.1.1
; 默认安装目录
DefaultDirName={autopf}\FruitInvoice
; 开始菜单组名
DefaultGroupName=FruitInvoice
OutputDir=installer_output
; 最终生成的安装包名称（v1.1.1 同步）
OutputBaseFilename=FruitInvoice_Setup_v1.1.1
Compression=lzma2
SolidCompression=yes
; 修复弃用警告，使用 x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog

[Files]
; 源路径已同步修改为 dist\FruitInvoice\*
Source: "dist\FruitInvoice\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
; 快捷方式目标已同步修改为 FruitInvoice.exe
Name: "{group}\FruitInvoice"; Filename: "{app}\FruitInvoice.exe"
Name: "{autodesktop}\FruitInvoice"; Filename: "{app}\FruitInvoice.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务："

[Run]
; 启动目标已同步修改为 FruitInvoice.exe
Filename: "{app}\FruitInvoice.exe"; Description: "启动 FruitInvoice"; Flags: nowait postinstall skipifsilent