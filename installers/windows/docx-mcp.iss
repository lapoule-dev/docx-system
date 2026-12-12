; Inno Setup Script for DocX MCP Server
; Single installer for Windows x64/arm64: docx-mcp, docx-cli, docx-word-bridge and
; the Word add-in (live mirror). Per-user by default (no admin rights, required by
; the add-in: HKCU sideload + user certificate store); "all users" on request.

#define MyAppName "DocX MCP Server"
#define MyAppPublisher "DocX MCP Team"
#define MyAppURL "https://github.com/valdo404/docx-mcp"
#define MyAppExeName "docx-mcp.exe"
#define MyCliExeName "docx-cli.exe"
#define BridgeExeName "docx-word-bridge.exe"

; Version will be passed via command line: /DMyAppVersion=1.0.0
#ifndef MyAppVersion
  #define MyAppVersion "0.0.0"
#endif

; Extract numeric version for VersionInfo (X.X.X format only)
#define NumericVersion Copy(MyAppVersion, 1, Pos("-", MyAppVersion + "-") - 1)

; Architecture will be passed via command line: /DMyAppArch=x64
#ifndef MyAppArch
  #define MyAppArch "x64"
#endif

; Word add-in manifest Id (/DAddinId=...), read from website/public/word-addin/manifest.xml
#ifndef AddinId
  #error AddinId (the <Id> of the Word add-in manifest) must be passed with /DAddinId=...
#endif

; ArchitecturesAllowed value (x64compatible for x64, arm64 for arm64)
#if MyAppArch == "x64"
  #define ArchAllowed "x64compatible"
#else
  #define ArchAllowed "arm64"
#endif

[Setup]
AppId={{B8F4E3A2-7C91-4D5E-A6B3-9E8F1C2D4A5B}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}/issues
AppUpdatesURL={#MyAppURL}/releases
DefaultDirName={autopf}\DocxMcp
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
LicenseFile=..\..\LICENSE
OutputDir=..\..\dist\installers
OutputBaseFilename=docx-mcp-{#MyAppVersion}-{#MyAppArch}-setup
SetupIconFile=docx-mcp.ico
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ChangesEnvironment=yes
CloseApplications=yes
ArchitecturesAllowed={#ArchAllowed}
ArchitecturesInstallIn64BitMode={#MyAppArch}
UninstallDisplayIcon={app}\{#MyAppExeName}
VersionInfoVersion={#NumericVersion}
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription=MCP Server for Microsoft Word Document Manipulation
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion={#NumericVersion}
;
; Authenticode: with /DSignInstaller, Inno signs the setup and its uninstaller through
; the "signhook" tool, defined on the command line, e.g.
;   iscc /DSignInstaller "/Ssignhook=pwsh.exe -NoProfile -File $q<repo>\.github\scripts\sign-windows.ps1$q $f" ...
#ifdef SignInstaller
SignTool=signhook
SignedUninstaller=yes
#endif

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"
Name: "french"; MessagesFile: "compiler:Languages\French.isl"
Name: "german"; MessagesFile: "compiler:Languages\German.isl"
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"
Name: "japanese"; MessagesFile: "compiler:Languages\Japanese.isl"

[Messages]
english.FinishedLabel=Setup has installed [name].%n%nWord add-in: restart Microsoft Word, then open Home > docx-mcp > Live mirror in the document to show live.
french.FinishedLabel=[name] est installé.%n%nComplément Word : redémarrez Microsoft Word, puis ouvrez Accueil > docx-mcp > Miroir en direct dans le document à afficher en direct.

[CustomMessages]
english.WordAddinTask=Install the Word add-in (show docx-mcp edits live in Word)
french.WordAddinTask=Installer le complément Word (modifications docx-mcp en direct dans Word)
german.WordAddinTask=Install the Word add-in (show docx-mcp edits live in Word)
spanish.WordAddinTask=Instalar el complemento de Word (cambios de docx-mcp en directo en Word)
japanese.WordAddinTask=Install the Word add-in (show docx-mcp edits live in Word)
english.TrustCa=Trusting the local docx-mcp certificate (confirm the Windows security prompt)...
french.TrustCa=Approbation du certificat local docx-mcp (confirmez l'avertissement de sécurité Windows)...
german.TrustCa=Trusting the local docx-mcp certificate (confirm the Windows security prompt)...
spanish.TrustCa=Trusting the local docx-mcp certificate (confirm the Windows security prompt)...
japanese.TrustCa=Trusting the local docx-mcp certificate (confirm the Windows security prompt)...

[Tasks]
Name: "addtopath"; Description: "Add to PATH (recommended for CLI usage)"; GroupDescription: "Additional options:"
Name: "wordaddin"; Description: "{cm:WordAddinTask}"; GroupDescription: "Additional options:"
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "..\..\dist\windows-{#MyAppArch}\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\..\dist\windows-{#MyAppArch}\{#MyCliExeName}"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
; Live Word mirror: docx-mcp finds the bridge next to itself and starts it on demand.
Source: "..\..\dist\windows-{#MyAppArch}\{#BridgeExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\..\website\public\word-addin\manifest.xml"; DestDir: "{app}\word-addin"; DestName: "manifest.xml"; Flags: ignoreversion; Tasks: wordaddin
Source: "..\..\README.md"; DestDir: "{app}"; Flags: ignoreversion; DestName: "README.txt"
Source: "..\..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\DocX CLI"; Filename: "{app}\{#MyCliExeName}"
Name: "{group}\Documentation"; Filename: "{app}\README.txt"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Registry]
; Register application path for easy command-line access
Root: HKA; Subkey: "SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\docx-mcp.exe"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyAppExeName}"; Flags: uninsdeletekey
Root: HKA; Subkey: "SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\docx-cli.exe"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyCliExeName}"; Flags: uninsdeletekey
; Sideload the Word add-in for this user (Word reads this key at startup).
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\WEF\Developer"; ValueType: string; ValueName: "{#AddinId}"; ValueData: "{app}\word-addin\manifest.xml"; Flags: uninsdeletevalue; Tasks: wordaddin

[Code]
const
  SystemEnvironmentKey = 'SYSTEM\CurrentControlSet\Control\Session Manager\Environment';
  UserEnvironmentKey = 'Environment';

function EnvRoot(): Integer;
begin
  if IsAdminInstallMode then Result := HKEY_LOCAL_MACHINE else Result := HKEY_CURRENT_USER;
end;

function EnvironmentKey(): string;
begin
  if IsAdminInstallMode then Result := SystemEnvironmentKey else Result := UserEnvironmentKey;
end;

procedure AddToPath();
var
  OldPath: string;
  NewPath: string;
begin
  if not RegQueryStringValue(EnvRoot(), EnvironmentKey(), 'Path', OldPath) then
    OldPath := '';

  if Pos(ExpandConstant('{app}'), OldPath) = 0 then
  begin
    if OldPath <> '' then
      NewPath := OldPath + ';' + ExpandConstant('{app}')
    else
      NewPath := ExpandConstant('{app}');

    RegWriteExpandStringValue(EnvRoot(), EnvironmentKey(), 'Path', NewPath);
  end;
end;

procedure RemoveFromPath();
var
  OldPath: string;
  NewPath: string;
  AppPath: string;
  P: Integer;
begin
  if RegQueryStringValue(EnvRoot(), EnvironmentKey(), 'Path', OldPath) then
  begin
    AppPath := ExpandConstant('{app}');
    NewPath := OldPath;

    P := Pos(';' + AppPath, NewPath);
    if P > 0 then
      Delete(NewPath, P, Length(AppPath) + 1)
    else
    begin
      P := Pos(AppPath + ';', NewPath);
      if P > 0 then
        Delete(NewPath, P, Length(AppPath) + 1)
      else
      begin
        P := Pos(AppPath, NewPath);
        if P > 0 then
          Delete(NewPath, P, Length(AppPath));
      end;
    end;

    if NewPath <> OldPath then
      RegWriteExpandStringValue(EnvRoot(), EnvironmentKey(), 'Path', NewPath);
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    if WizardIsTaskSelected('addtopath') then
      AddToPath();
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usPostUninstall then
  begin
    RemoveFromPath();
    // Bridge data (token, local certificates) of the user running the uninstaller.
    DelTree(ExpandConstant('{localappdata}\docx-mcp\word-bridge'), True, True, True);
  end;
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
end;

[Run]
; Trust the bridge's local CA for the logged-in user (Windows asks for confirmation).
Filename: "{app}\{#BridgeExeName}"; Parameters: "cert install"; StatusMsg: "{cm:TrustCa}"; Flags: runhidden waituntilterminated runasoriginaluser; Tasks: wordaddin
Filename: "{app}\{#MyAppExeName}"; Description: "Launch DocX MCP Server"; Flags: nowait postinstall skipifsilent unchecked

[UninstallRun]
Filename: "{sys}\taskkill.exe"; Parameters: "/F /IM {#BridgeExeName}"; Flags: runhidden; RunOnceId: "StopBridge"
Filename: "{app}\{#BridgeExeName}"; Parameters: "cert uninstall"; Flags: runhidden waituntilterminated; RunOnceId: "UntrustCa"
