; ---------------------------------------------------------------------------
;  Papyra - Inno Setup script
;
;  Compile with:  "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" Papyra.iss
;  (run build.bat first so dist\Papyra exists)
;
;  Installs per-user by default, so no administrator prompt is needed, and
;  registers Papyra as an "Open with" handler for document and spreadsheet files
;  without stealing whatever the current default app is.
; ---------------------------------------------------------------------------

#define AppName      "Papyra"
#define AppVersion   "1.0.0"
#define AppPublisher "Papyra"
#define AppExe       "Papyra.exe"

[Setup]
AppId={{9F2C1A64-7E3B-4B18-9C2D-1B7E5A0D4C31}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppPublisher}
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=Output
OutputBaseFilename=Papyra-{#AppVersion}-Setup
SetupIconFile=..\assets\papyra.ico
UninstallDisplayIcon={app}\{#AppExe}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64compatible
AllowNoIcons=yes

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional shortcuts:"
Name: "fileassoc"; Description: "Add Papyra to the ""Open with"" menu for documents, spreadsheets and PDFs"; GroupDescription: "File types:"
Name: "defaultdocx"; Description: "Also make Papyra the default app for .docx and .xlsx"; GroupDescription: "File types:"; Flags: unchecked

[Files]
Source: "..\dist\Papyra\{#AppExe}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\dist\Papyra\*";         DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\assets\papyra.ico";     DestDir: "{app}\assets"; Flags: ignoreversion
Source: "..\README.md";             DestDir: "{app}"; Flags: ignoreversion isreadme

[Icons]
Name: "{group}\{#AppName}";                 Filename: "{app}\{#AppExe}"
Name: "{group}\{#AppName} Writer";          Filename: "{app}\{#AppExe}"; Parameters: "--new-doc"
Name: "{group}\{#AppName} Sheets";          Filename: "{app}\{#AppExe}"; Parameters: "--new-sheet"
Name: "{group}\Uninstall {#AppName}";       Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}";           Filename: "{app}\{#AppExe}"; Tasks: desktopicon

; ---------------------------------------------------------------------------
;  File associations.
;
;  The Applications\Papyra.exe key is what puts the app in the "Open with"
;  list; OpenWithProgids advertises it per extension without changing the
;  user's current default.  The optional "defaultdocx" task additionally
;  points the extension's default ProgID at Papyra.
; ---------------------------------------------------------------------------
[Registry]
; --- the "Open with" application entry ---
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}"; ValueType: string; ValueName: "FriendlyAppName"; ValueData: "Papyra Editor"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".pdf";  ValueData: ""; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".docx"; ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".doc";  ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".docm"; ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".rtf";  ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".odt";  ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".txt";  ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".xlsx"; ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".xls";  ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".xlsm"; ValueData: ""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExe}\SupportedTypes"; ValueType: string; ValueName: ".csv";  ValueData: ""; Tasks: fileassoc

; --- ProgIDs (one per extension) ---
Root: HKA; Subkey: "Software\Classes\Papyra.pdf"; ValueType: string; ValueName: ""; ValueData: "PDF Document"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.pdf\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.pdf\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\.pdf\OpenWithProgids"; ValueType: none; ValueName: "Papyra.pdf"; Flags: uninsdeletevalue; Tasks: fileassoc

Root: HKA; Subkey: "Software\Classes\Papyra.docx"; ValueType: string; ValueName: ""; ValueData: "Papyra Document"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.docx\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.docx\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\.docx\OpenWithProgids"; ValueType: none; ValueName: "Papyra.docx"; Flags: uninsdeletevalue; Tasks: fileassoc

Root: HKA; Subkey: "Software\Classes\Papyra.doc"; ValueType: string; ValueName: ""; ValueData: "Papyra Document (Legacy)"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.doc\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.doc\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\.doc\OpenWithProgids"; ValueType: none; ValueName: "Papyra.doc"; Flags: uninsdeletevalue; Tasks: fileassoc

Root: HKA; Subkey: "Software\Classes\Papyra.xlsx"; ValueType: string; ValueName: ""; ValueData: "Papyra Workbook"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.xlsx\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.xlsx\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\.xlsx\OpenWithProgids"; ValueType: none; ValueName: "Papyra.xlsx"; Flags: uninsdeletevalue; Tasks: fileassoc

Root: HKA; Subkey: "Software\Classes\Papyra.xls"; ValueType: string; ValueName: ""; ValueData: "Papyra Workbook (Legacy)"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.xls\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.xls\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\.xls\OpenWithProgids"; ValueType: none; ValueName: "Papyra.xls"; Flags: uninsdeletevalue; Tasks: fileassoc

Root: HKA; Subkey: "Software\Classes\Papyra.csv"; ValueType: string; ValueName: ""; ValueData: "Comma Separated Values"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\Papyra.csv\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Tasks: fileassoc
Root: HKA; Subkey: "Software\Classes\.csv\OpenWithProgids"; ValueType: none; ValueName: "Papyra.csv"; Flags: uninsdeletevalue; Tasks: fileassoc

; --- Settings > Default apps ---
Root: HKA; Subkey: "Software\Papyra\Capabilities"; ValueType: string; ValueName: "ApplicationName"; ValueData: "Papyra Editor"; Flags: uninsdeletekey; Tasks: fileassoc
Root: HKA; Subkey: "Software\Papyra\Capabilities"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Open, read, edit and convert documents, spreadsheets and PDFs."; Tasks: fileassoc
Root: HKA; Subkey: "Software\Papyra\Capabilities\FileAssociations"; ValueType: string; ValueName: ".pdf";  ValueData: "Papyra.pdf"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Papyra\Capabilities\FileAssociations"; ValueType: string; ValueName: ".docx"; ValueData: "Papyra.docx"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Papyra\Capabilities\FileAssociations"; ValueType: string; ValueName: ".doc";  ValueData: "Papyra.doc"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Papyra\Capabilities\FileAssociations"; ValueType: string; ValueName: ".xlsx"; ValueData: "Papyra.xlsx"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Papyra\Capabilities\FileAssociations"; ValueType: string; ValueName: ".xls";  ValueData: "Papyra.xls"; Tasks: fileassoc
Root: HKA; Subkey: "Software\Papyra\Capabilities\FileAssociations"; ValueType: string; ValueName: ".csv";  ValueData: "Papyra.csv"; Tasks: fileassoc
Root: HKA; Subkey: "Software\RegisteredApplications"; ValueType: string; ValueName: "Papyra"; ValueData: "Software\Papyra\Capabilities"; Flags: uninsdeletevalue; Tasks: fileassoc

; --- optional: become the default handler ---
Root: HKA; Subkey: "Software\Classes\.docx"; ValueType: string; ValueName: ""; ValueData: "Papyra.docx"; Tasks: defaultdocx
Root: HKA; Subkey: "Software\Classes\.xlsx"; ValueType: string; ValueName: ""; ValueData: "Papyra.xlsx"; Tasks: defaultdocx

[Run]
Filename: "{app}\{#AppExe}"; Description: "Launch Papyra"; Flags: nowait postinstall skipifsilent

[UninstallRun]
Filename: "{app}\{#AppExe}"; Parameters: "--unregister"; Flags: runhidden; RunOnceId: "PapyraUnregister"
