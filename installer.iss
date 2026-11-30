[Setup]
AppName=Offline OCR Paste
AppVersion=1.0.0
DefaultDirName={autopf}\OfflineOCR
DefaultGroupName=Offline OCR Paste
OutputDir=installer_output
OutputBaseFilename=OfflineOCR_Setup_v1.0.0
Compression=lzma2
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog

[Files]
Source: "dist\OfflineOCR\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Offline OCR Paste"; Filename: "{app}\OfflineOCR.exe"
Name: "{autodesktop}\Offline OCR Paste"; Filename: "{app}\OfflineOCR.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务："

[Run]
Filename: "{app}\OfflineOCR.exe"; Description: "启动 Offline OCR Paste"; Flags: nowait postinstall skipifsilent