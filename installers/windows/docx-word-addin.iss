; Inno Setup script: docx-mcp Word add-in (live mirror through Office.js)
; Per-user install, no admin rights:
;   - docx-word-bridge.exe (local WSS relay between docx-mcp and the add-in)
;   - the add-in manifest, sideloaded into Word desktop (HKCU ...\WEF\Developer)
;   - the local CA trusted for the current user (docx-word-bridge cert install)
;   - DOCX_WORD_BRIDGE_PATH, so docx-mcp / docx-cli find and start the bridge
;
; Build: iscc /DMyAppVersion=1.2.3 /DMyAppArch=x64 /DAddinId=<manifest Id> docx-word-addin.iss
; Expects dist\windows-<arch>\docx-word-bridge.exe and website\public\word-addin\manifest.xml.

#define MyAppName "docx-mcp Word add-in"
#define MyAppPublisher "lapoule.dev"
#define MyAppURL "https://docx.lapoule.dev"
#define BridgeExe "docx-word-bridge.exe"

#ifndef MyAppVersion
  #define MyAppVersion "0.0.0"
#endif
#define NumericVersion Copy(MyAppVersion, 1, Pos("-", MyAppVersion + "-") - 1)

#ifndef MyAppArch
  #define MyAppArch "x64"
#endif
#if MyAppArch == "x64"
  #define ArchAllowed "x64compatible"
#else
  #define ArchAllowed "arm64"
#endif

#ifndef AddinId
  #error AddinId (the <Id> of the add-in manifest) must be passed with /DAddinId=...
#endif

[Setup]
AppId={{85AC8CA3-7349-4DDD-A94A-11F70003367A}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
DefaultDirName={autopf}\DocxWordAddin
DisableProgramGroupPage=yes
DisableDirPage=auto
PrivilegesRequired=lowest
ChangesEnvironment=yes
CloseApplications=yes
LicenseFile=..\..\LICENSE
OutputDir=..\..\dist\installers
OutputBaseFilename=docx-word-addin-{#MyAppVersion}-{#MyAppArch}-setup
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed={#ArchAllowed}
ArchitecturesInstallIn64BitMode={#ArchAllowed}
UninstallDisplayName={#MyAppName}
UninstallDisplayIcon={app}\{#BridgeExe}
VersionInfoVersion={#NumericVersion}
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription=docx-mcp live mirror for Microsoft Word (Office.js add-in + local bridge)
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion={#NumericVersion}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"
Name: "french"; MessagesFile: "compiler:Languages\French.isl"

[CustomMessages]
english.TrustCa=Trusting the local docx-mcp certificate (confirm the Windows security prompt)...
french.TrustCa=Approbation du certificat local docx-mcp (confirmez l'avertissement de sécurité Windows)...

[Messages]
english.FinishedLabel=Setup has installed [name].%n%nRestart Microsoft Word, then open Home > docx-mcp > Live mirror in the document to show live. The bridge starts by itself when docx-mcp needs it.
french.FinishedLabel=[name] est installé.%n%nRedémarrez Microsoft Word, puis ouvrez Accueil > docx-mcp > Miroir en direct dans le document à afficher en direct. Le bridge démarre tout seul quand docx-mcp en a besoin.

[Files]
Source: "..\..\dist\windows-{#MyAppArch}\{#BridgeExe}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\..\website\public\word-addin\manifest.xml"; DestDir: "{app}"; DestName: "manifest.xml"; Flags: ignoreversion
Source: "..\..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
; Sideload the add-in into Word desktop for this user (Office reads this key at startup).
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\WEF\Developer"; ValueType: string; ValueName: "{#AddinId}"; ValueData: "{app}\manifest.xml"; Flags: uninsdeletevalue
; Let docx-mcp / docx-cli find the bridge (they start it on demand).
Root: HKCU; Subkey: "Environment"; ValueType: string; ValueName: "DOCX_WORD_BRIDGE_PATH"; ValueData: "{app}\{#BridgeExe}"; Flags: uninsdeletevalue

[Run]
Filename: "{app}\{#BridgeExe}"; Parameters: "cert install"; StatusMsg: "{cm:TrustCa}"; Flags: runhidden waituntilterminated

[UninstallRun]
Filename: "{sys}\taskkill.exe"; Parameters: "/F /IM {#BridgeExe}"; Flags: runhidden; RunOnceId: "StopBridge"
Filename: "{app}\{#BridgeExe}"; Parameters: "cert uninstall"; Flags: runhidden waituntilterminated; RunOnceId: "UntrustCa"

[Code]
procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  // Bridge data (token, certificates) lives under %LOCALAPPDATA%\docx-mcp\word-bridge.
  if CurUninstallStep = usPostUninstall then
    DelTree(ExpandConstant('{localappdata}\docx-mcp\word-bridge'), True, True, True);
end;
