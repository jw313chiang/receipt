; Inno Setup 6 安裝檔腳本（由 build_windows.bat 或 GitHub Actions 呼叫）
#define AppName "核銷憑證管理系統"
#define AppVer GetEnv("APP_VERSION")
#if AppVer == ""
  #define AppVer "1.7.0"
#endif

[Setup]
AppId={{6D3E4B7A-2F51-4C8E-9A1D-7B0C5E2F8A13}
AppName={#AppName}
AppVersion={#AppVer}
AppPublisher={#AppName}
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=..\dist
OutputBaseFilename={#AppName}-v{#AppVer}-Windows-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayName={#AppName}

[Tasks]
Name: "desktopicon"; Description: "建立桌面捷徑"; GroupDescription: "其他選項："

[Files]
Source: "..\dist\{#AppName}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
#if FileExists("..\使用說明與安裝手冊.html")
Source: "..\使用說明與安裝手冊.html"; DestDir: "{app}"; Flags: ignoreversion
#endif
#if FileExists("..\使用說明.txt")
Source: "..\使用說明.txt"; DestDir: "{app}"; Flags: ignoreversion
#endif

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppName}.exe"
#if FileExists("..\使用說明與安裝手冊.html")
Name: "{group}\使用說明與安裝手冊"; Filename: "{app}\使用說明與安裝手冊.html"
#endif
Name: "{group}\資料夾（資料庫與輸出檔）"; Filename: "{userdocs}\{#AppName}"
Name: "{group}\解除安裝 {#AppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppName}.exe"; Tasks: desktopicon

[Dirs]
Name: "{userdocs}\{#AppName}"; Flags: uninsneveruninstall

[Run]
Filename: "{app}\{#AppName}.exe"; Description: "立即啟動 {#AppName}"; Flags: nowait postinstall skipifsilent

; 注意：解除安裝不會刪除「文件\核銷憑證管理系統」內的資料庫與輸出檔
