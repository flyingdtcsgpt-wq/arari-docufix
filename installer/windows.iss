; Arari DocuFix 설치 파일 (Inno Setup 6)
#define AppName "Arari DocuFix"
#define AppVersion "1.0.0"

[Setup]
AppId={{5D0C7A3E-9B21-4F6A-8E44-1C2B3D4E5F67}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=Arari
DefaultDirName={autopf}\ArariDocuFix
DefaultGroupName={#AppName}
OutputDir=..\dist
OutputBaseFilename=ArariDocuFix-Setup
SetupIconFile=..\assets\icon.ico
UninstallDisplayIcon={app}\ArariDocuFix.exe
Compression=lzma2/max
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequiredOverridesAllowed=dialog
WizardStyle=modern
ChangesAssociations=yes

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"

[Tasks]
Name: "desktopicon"; Description: "바탕화면에 바로가기 만들기"; Flags: unchecked
Name: "contextmenu"; Description: "탐색기 우클릭 메뉴에 'Arari DocuFix로 열기' 추가 (한글·워드·엑셀·파워포인트·PDF)"

[Files]
Source: "..\dist\ArariDocuFix\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion
Source: "..\LICENSE"; DestDir: "{app}"
Source: "..\THIRD_PARTY_NOTICES.txt"; DestDir: "{app}"

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\ArariDocuFix.exe"
Name: "{group}\{#AppName} 제거"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\ArariDocuFix.exe"; Tasks: desktopicon

[Registry]
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hwp\shell\ArariDocuFix"; ValueType: string; ValueName: ""; ValueData: "Arari DocuFix로 열기"; Tasks: contextmenu; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hwp\shell\ArariDocuFix"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\ArariDocuFix.exe"; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hwp\shell\ArariDocuFix\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ArariDocuFix.exe"" ""%1"""; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hwpx\shell\ArariDocuFix"; ValueType: string; ValueName: ""; ValueData: "Arari DocuFix로 열기"; Tasks: contextmenu; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hwpx\shell\ArariDocuFix"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\ArariDocuFix.exe"; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hwpx\shell\ArariDocuFix\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ArariDocuFix.exe"" ""%1"""; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.docx\shell\ArariDocuFix"; ValueType: string; ValueName: ""; ValueData: "Arari DocuFix로 열기"; Tasks: contextmenu; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.docx\shell\ArariDocuFix"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\ArariDocuFix.exe"; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.docx\shell\ArariDocuFix\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ArariDocuFix.exe"" ""%1"""; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.xlsx\shell\ArariDocuFix"; ValueType: string; ValueName: ""; ValueData: "Arari DocuFix로 열기"; Tasks: contextmenu; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.xlsx\shell\ArariDocuFix"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\ArariDocuFix.exe"; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.xlsx\shell\ArariDocuFix\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ArariDocuFix.exe"" ""%1"""; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pptx\shell\ArariDocuFix"; ValueType: string; ValueName: ""; ValueData: "Arari DocuFix로 열기"; Tasks: contextmenu; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pptx\shell\ArariDocuFix"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\ArariDocuFix.exe"; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pptx\shell\ArariDocuFix\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ArariDocuFix.exe"" ""%1"""; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\ArariDocuFix"; ValueType: string; ValueName: ""; ValueData: "Arari DocuFix로 열기"; Tasks: contextmenu; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\ArariDocuFix"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\ArariDocuFix.exe"; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\ArariDocuFix\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ArariDocuFix.exe"" ""%1"""; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hml\shell\ArariDocuFix"; ValueType: string; ValueName: ""; ValueData: "Arari DocuFix로 열기"; Tasks: contextmenu; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hml\shell\ArariDocuFix"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\ArariDocuFix.exe"; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.hml\shell\ArariDocuFix\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ArariDocuFix.exe"" ""%1"""; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.odt\shell\ArariDocuFix"; ValueType: string; ValueName: ""; ValueData: "Arari DocuFix로 열기"; Tasks: contextmenu; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.odt\shell\ArariDocuFix"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\ArariDocuFix.exe"; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.odt\shell\ArariDocuFix\command"; ValueType: string; ValueName: ""; ValueData: """{app}\ArariDocuFix.exe"" ""%1"""; Tasks: contextmenu

[Run]
Filename: "{app}\ArariDocuFix.exe"; Description: "Arari DocuFix 실행"; Flags: nowait postinstall skipifsilent
