; SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#define MyAppName "OutlookAI"
#define MyAppPublisher "SixFive7"
; The page the failure messages send a person to. The VSTO runtime itself is inside this installer ([Files], InstallVstoRuntime):
; the add-in cannot load without it, and an address to download it from can change what it gives.
#define VstoRuntimeManualUrl "https://www.microsoft.com/download/details.aspx?id=105890"
; The mail server runs on a private copy of Microsoft's .NET 11 runtime in {localappdata}\OutlookAI\dotnet: Microsoft.NETCore.App
; alone, without the Desktop runtime. Its programs look there first, and then for a machine-wide .NET 11
; (McpServer\Directory.Build.props). SetUpServerRuntime fills that folder on every install and every silent update, for this user
; and without administrator rights. The runtime is not inside this installer: Microsoft's package is nearly 40 MB, and the updater of
; version 3.1.0.325 refuses a download over 50 MB.
; This is the page to install it from by hand. Tools/Checks/check-pinned-constants.ps1 holds it to the page of the server's .NET.
#define ServerRuntimeManualUrl "https://dotnet.microsoft.com/download/dotnet/11.0"
; The compromised signing certificate: it signed v1.0.0.1 to v2.3.1.111, and its private key became public. On every install,
; update and uninstall RemoveCompromisedCertificate removes it, by its SHA-1 thumbprint, from these stores: the user's always, the
; computer's when setup runs with administrator rights. The test InstallerCompromisedCertificateTests holds all three values.
#define CompromisedCertThumbprint "E205060633DD7062D4F90033130542948A69D068"
#define CompromisedCertUserStores "TrustedPublisher TrustedPeople CA Root"
#define CompromisedCertMachineStores "TrustedPublisher TrustedPeople CA AuthRoot Root"
; Its public key, for the VSTO trust entries, which name the key and not the certificate: the RSA modulus, 1024 bits, as base64 in
; the form .NET writes it in the <Modulus> of the <RSAKeyValue> the VSTO runtime stores. A public key names nobody.
; RemoveCompromisedTrustEntries removes those entries on every install, update and uninstall, and the test
; InstallerCompromisedTrustEntryTests holds the key by its SHA-256.
#define CompromisedKeyModulus "uG6emg3rYVFe+OpNdO5oBsRtIb5MLBiCOKamIZ0V3QntBawNEC7948U8KeGAeiuUZwZ4pqGCRh4vIZ/Yv0GIz8DBjvuleWcckI+MSL1LZheVyBcBPm7UOmfd/i2aYAKqxdvtQrODDb81000zefQg4owVdYaweuT/uOvgryhnXjk="

[Setup]
AppId={{78AF2871-0CEB-4451-B80D-455552E37C91}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\{#MyAppName}\Setup
UninstallDisplayName={#MyAppName}
DisableWelcomePage=yes
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=yes
DisableFinishedPage=yes
OutputDir=.
OutputBaseFilename=OutlookAI-v{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
PrivilegesRequired=lowest
; While anybody holds this name, setup or the uninstaller is at work. Setup takes it here and the uninstaller in
; InitializeUninstall, and neither starts while the other has it. Three others look for it, through
; McpServer/OutlookAI.Core.AddIn/InstallerRunning.cs: the add-in at an Outlook start, which waits until it is gone; the updater's
; hidden launcher, which then starts no setup; and the mail server, which then starts no Outlook.
; Tools/Checks/check-pinned-constants.ps1 holds the name there to the one here.
SetupMutex=OutlookAISetup
; Setup stops OutlookAI's own servers itself, and says so when another program is in the way (NewAppFolder). Inno Setup would ask
; first, on a page that names OutlookAI.McpServer and OutlookAI.ComHost.
CloseApplications=no
CreateAppDir=yes
; Every Log line below, and what Inno Setup itself says, into a file in %TEMP%: "Setup Log <date> #<n>.txt" and
; "Uninstall Log <date> #<n>.txt". Without the two, a log is written only for /LOG, which neither the add-in's updater nor
; Windows Settings passes, and a silent update that goes wrong would leave nothing to read.
SetupLogging=yes
UninstallLogging=yes

[Messages]
; The one page an install by hand shows, before anything is written. DisableReadyPage does not hide it there, because
; every other page is off and Inno Setup shows one.
ReadyLabel2b=OutlookAI registers its mail server in the AI apps on this PC and lets them use its tools, sending mail included, without asking each time. You change both in OutlookAI Settings, under AI apps, and what you chose there stays.%n%nWhen Outlook starts with OutlookAI for the first time, it asks whether to install it, because its publisher cannot be verified. Choose Install.%n%nClick Install to continue with the installation.
; What the uninstaller says at its end.
UninstalledAll=%1 was successfully removed from your computer.%n%nAn Outlook that is open keeps it until you close that Outlook.
; The same when something was in use, which ClearUpAfterUninstall leaves to Windows.
UninstalledMost=%1 was removed from your computer.%n%nA program still uses some of its files. Windows deletes those the next time you sign in.%n%nAn Outlook that is open keeps %1 until you close that Outlook.

[Dirs]
; NewAppFolder, in [Code], sets the version that is there aside and leaves an empty {app} for the new one. Setup reads this
; constant just before it writes its first file.
;
; uninsalwaysuninstall: the uninstaller removes the folders setup made, and this one was there already where an uninstall
; had to leave it behind. With this flag it goes once it is empty.
Name: "{code:NewAppFolder|{app}}"; Flags: uninsalwaysuninstall

[Files]
; The whole payload, as Testbed/host/Publish-AddInPayload.ps1 lays it out: the add-in at the top, the mail server in McpServer\,
; the helper that sets up its runtime in RuntimeSetup\ and RegisterAI in RegisterAI\. The last three have no entry of their own:
; the testbed's installer can be built without them, and the compiler stops at an entry that finds no file. Only the server's
; own program has one, at the end of this section.
Source: "publish\*"; DestDir: "{app}"; Excludes: "\McpServer\OutlookAI.McpServer.exe"; Flags: ignoreversion recursesubdirs createallsubdirs

; OutlookAI's licence and the licence notices of the packages the payload bundles, beside the programs they cover. LICENSE
; becomes LICENSE.txt there, so that a double-click opens it. Testbed/host/Publish-AddInPayload.ps1 refuses a program file in the
; payload that THIRD-PARTY-NOTICES.txt does not name, or names with another version. It also copies the notices of other people's
; code that the packages carry into publish\package-notices, which the publish\* line above installs.
Source: "LICENSE"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion
Source: "THIRD-PARTY-NOTICES.txt"; DestDir: "{app}"; Flags: ignoreversion

; The last file setup puts there is the mail server's own program. NewAppFolder sets the old one aside with its folder, so until
; this line an AI app that starts the server finds none: a server started half-way would run on part of its files.
Source: "publish\McpServer\OutlookAI.McpServer.exe"; DestDir: "{app}\McpServer"; Flags: ignoreversion skipifsourcedoesntexist; AfterInstall: AllFilesAreThere

; Microsoft's Visual Studio 2010 Tools for Office Runtime, vstor_redist.exe 10.0.60917.00 (41,828,424 bytes, SHA-256
; CFE1A40BBE4A50022DB2164ABDB0154984E2CECB761A23CDC81CB5754F6E0A18). It registers the key IsVstoInstalled looks for.
;
; dontcopy: it is unpacked into {tmp}, only on a PC that needs it, and never lands in {app}. It stands last because of
; SolidCompression: a file is unpacked by decompressing everything before it, so every install would pay for it if it stood first.
;
; It is not in git (Testbed/MEDIA.md). Testbed/host/Publish-AddInPayload.ps1 holds it to that hash and length before it compiles.
; No skipifsourcedoesntexist here: without the file the compile has to stop, or it makes an installer that cannot install the
; runtime and says nothing about it.
Source: "Redist\vstor_redist.exe"; Flags: dontcopy

[Registry]
; Where OutlookAI is installed, so that the add-in finds {app}\McpServer\OutlookAI.McpServer.exe. It cannot go by its own place,
; which for a developer build is the build's folder.
;
; uninsdeletevalue, not uninsdeletekey: the uninstaller removes only this value, which is setup's own. The rest of
; Software\OutlookAI holds the person's own prompts and buttons and their settings. They stay, and are there again after a
; reinstall. On a PC that ever had v3.1.0.325 this flag is not enough: SetSettingsAside, in [Code], keeps them there.
;
; What the add-in wrote in Outlook's own settings (Office\16.0\Outlook\Search, Cached Mode and PST) stays as well: that is how the
; person's Outlook is set up, and uninstalling does not turn it back.
Root: HKCU; Subkey: "Software\OutlookAI"; ValueType: string; ValueName: "InstallDir"; ValueData: "{app}"; Flags: uninsdeletevalue

; Values v3.1.0.325 wrote about its registration with Claude Code. Nothing reads them, and left behind they would show a state
; that is no longer true.
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Status"; Flags: deletevalue dontcreatekey
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Detail"; Flags: deletevalue dontcreatekey
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Command"; Flags: deletevalue dontcreatekey
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "ResolvedServerPath"; Flags: deletevalue dontcreatekey
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Healed"; Flags: deletevalue dontcreatekey

; The add-in, registered with Outlook. `|vstolocal` loads it from {app} itself, without ClickOnce: the VSTO runtime then looks for
; the assemblies in the folder of the .vsto, not in ClickOnce's `Application Files\<version>\`, and does not undo the `.deploy`
; rename. So OutlookAI.vsto, OutlookAI.dll.manifest and the assemblies under their own names have to stand side by side in {app},
; which Testbed/host/Publish-AddInPayload.ps1 sees to. Otherwise the add-in fails to load with FileNotFoundException, and Outlook
; sets LoadBehavior to 2.
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: string; ValueName: "Manifest"; ValueData: "file:///{app}\OutlookAI.vsto|vstolocal"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"; Flags: uninsdeletekey; Check: AddInGoesOn
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: string; ValueName: "FriendlyName"; ValueData: "OutlookAI"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: string; ValueName: "Description"; ValueData: "OutlookAI"; Flags: uninsdeletekey

; Keeps Outlook from switching the add-in off after a slow start or a crash. What counts is that the value's name, the add-in's
; id, is in this list; its number is only a flag.
;
; 16.0 is OfficeSettingKeys.OfficeVersion (McpServer\OutlookAI.Core.AddIn\OfficeSettingKeys.cs): every Outlook that OutlookAI
; supports, 2016 and later, keeps its settings there. Tools/Checks/check-pinned-constants.ps1 compares the two. v3.1.0.325 and
; earlier wrote the value under 15.0 and 17.0 as well, and an uninstall takes those away too: they stand in the uninstall list,
; to which every update adds.
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"; ValueType: dword; ValueName: "OutlookAI"; ValueData: "1"; Flags: uninsdeletevalue

[UninstallDelete]
; The mail server's private .NET runtime, which SetUpServerRuntime's helper puts beside {app}, any work folder a run of the
; helper left behind, and its log.
Type: filesandordirs; Name: "{localappdata}\OutlookAI\dotnet"
Type: filesandordirs; Name: "{localappdata}\OutlookAI\dotnet.setup-*"
Type: files; Name: "{localappdata}\OutlookAI\dotnet-setup.log"
; What OutlookAI wrote there for itself: the texts of drafts on their way to Outlook, the empty folders Claude Code is
; run in, its note of the Outlooks it uses, and the copies of changed contacts. Those hold what stands in address books;
; OutlookAI deletes each after 90 days itself, and after an uninstall nothing would. The rest there stays, for the user to
; read or keep: the audit log, the start log, the backups of signatures and the saved attachments.
Type: filesandordirs; Name: "{localappdata}\OutlookAI\tmp"
Type: dirifempty; Name: "{localappdata}\OutlookAI\claude-work*"
Type: files; Name: "{localappdata}\OutlookAI\outlook-sessions.txt"
Type: filesandordirs; Name: "{localappdata}\OutlookAI\contacts"
; What a setup that was ended by force left: the version it was replacing, and what was on its way out (NewAppFolder).
Type: filesandordirs; Name: "{app}.previous"
Type: filesandordirs; Name: "{app}.unwanted"
; The copy of itself that a refused update left for the updater.
Type: files; Name: "{app}.update.exe"

[UninstallRun]
; OutlookAI's own certificate. CurUninstallStepChanged removes the compromised one, and the VSTO trust entries for its key.
; Every update adds its uninstall list to the one that is there, and a line without a RunOnceId runs once for each.
Filename: "{sys}\certutil.exe"; Parameters: "-user -delstore TrustedPublisher OutlookAI"; Flags: runhidden; RunOnceId: "OutlookAICertificate"

[Code]
// Windows' own programs are started by their full path: Windows looks for a bare name beside the program that asks, and in the
// current folder, before it looks in its own.

// Setup is a 32-bit process, so Windows turns these HKLM reads to SOFTWARE\Wow6432Node, which is where the VSTO runtime registers
// on 64-bit Windows and where Microsoft says to look. The 64-bit view has no such key, also on a PC where 64-bit Outlook runs on
// that runtime, so a look there as well could find nothing that is not found here. A version without a text is what a removal that
// went wrong leaves, and no runtime.
function IsVstoInstalled: Boolean;
var
  version: string;
begin
  Result :=
    (RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R', 'Version', version) and (version <> '')) or
    (RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4', 'Version', version) and (version <> ''));
end;

function IsNetFramework48Installed: Boolean;
var
  release: Cardinal;
begin
  Result := RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', release)
    and (release >= 528040);
end;

// Whether a program holds a file: runs from it, has it loaded, or keeps others from writing to it. Windows does not delete such a
// file, and lets nobody write to it, which is the question asked here.
function IsHeld(const FileName: String): Boolean;
begin
  Result := False;
  if FileExists(FileName) then
    try
      TFileStream.Create(FileName, fmOpenReadWrite or fmShareDenyNone).Free;
    except
      Result := True;
    end;
end;

// RegisterAI may still be writing in an app's configuration when setup or the uninstaller arrives: it gives itself 30
// seconds, and OutlookAI's own programs let it be after that. An update could not set the old version aside then, and an
// uninstall would leave that file and two folders behind. So its program is waited for, up to 35 seconds.
procedure WaitForRegisterAi;
var
  Exe: String;
  Second: Integer;
begin
  Exe := ExpandConstant('{app}\RegisterAI\RegisterAI.exe');
  for Second := 1 to 35 do
  begin
    if not IsHeld(Exe) then
      exit;
    if Second = 1 then
      Log('RegisterAI is still running, or something else holds its file. Waiting up to 35 s for it.');
    Sleep(1000);
  end;
  Log('RegisterAI is still running.');
end;

// A text between the quotes of a PowerShell command. A user folder's name can hold an apostrophe, which PowerShell reads as
// the end of the text; two of them are one. It takes the four typographic ones, U+2018 to U+201B, for the same character.
function ForPowerShell(Text: String): String;
var
  Quote: Integer;
begin
  StringChangeEx(Text, #39, #39#39, True);
  for Quote := $2018 to $201B do
    StringChangeEx(Text, Chr(Quote), Chr(Quote) + Chr(Quote), True);
  Result := #39 + Text + #39;
end;

// Every AI chat has a mail server of its own, which runs from {app}\McpServer, and each server can have a COM host beside it. While
// one of them runs, {app} cannot be renamed, so all of them are stopped. They are found by their path under {app}, never by name
// alone: a developer's build elsewhere is left alone. An open chat loses what its server had in memory: the ids of what it found,
// and which drafts are its own to throw away. README.md says how it gets its mail tools back. Where this fails, NewAppFolder finds
// the files in use and changes nothing.
//
// The third name is the helper that sets up the server's .NET runtime. The add-in starts it too when setup could not, and it can
// still be downloading after Outlook has closed. Stopped half-way it leaves a work folder, which setup's own run of it removes
// before it starts over, and the uninstaller with the runtime.
procedure StopRunningMcpServers;
var
  ResultCode: Integer;
  CmdLine: string;
  AppDir: string;
begin
  AppDir := AddBackslash(ExpandConstant('{app}'));

  // The COM host goes first: stopped after its server, it would run on for a moment without one and hold its file.
  //
  // -OperationTimeoutSec: setup waits for this call, and an update by the updater has no Cancel (/NOCANCEL). On a PC whose WMI
  // service hangs, a query without a limit would hang setup, and nobody could stop it. With the limit the servers run on.
  CmdLine := 'try { Get-CimInstance Win32_Process -OperationTimeoutSec 30 '
    + '| Where-Object { ($_.Name -in ''OutlookAI.ComHost.exe'', ''OutlookAI.McpServer.exe'', ''OutlookAI.RuntimeSetup.exe'') '
    + '-and $_.ExecutablePath -and $_.ExecutablePath.StartsWith(' + ForPowerShell(AppDir) + ', '
    + '[StringComparison]::OrdinalIgnoreCase) } '
    + '| Sort-Object { if ($_.Name -eq ''OutlookAI.ComHost.exe'') { 0 } else { 1 } } '
    + '| ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue } } catch { }';

  Exec(ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe'),
    '-NoProfile -ExecutionPolicy Bypass -Command "' + CmdLine + '"',
    '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
end;

// An uninstall takes the server's own program first, so that no AI app starts one while the rest goes. When it cannot be
// deleted a server was started after the others were stopped, and is stopped as well.
procedure TakeMailServerAway;
var
  Server: String;
  Round: Integer;
begin
  Server := ExpandConstant('{app}\McpServer\OutlookAI.McpServer.exe');
  for Round := 1 to 2 do
  begin
    StopRunningMcpServers;
    if (not FileExists(Server)) or DeleteFile(Server) then
      exit;
  end;
end;

procedure SayVstoRuntimeIsMissing(const Why: String);
begin
  MsgBox(Why + #13#10 + #13#10 +
    'Please install it manually from:' + #13#10 +
    '{#VstoRuntimeManualUrl}' + #13#10 + #13#10 +
    'Then restart the OutlookAI installer.', mbError, MB_OK);
end;

// From the copy inside this installer, without a download.
procedure InstallVstoRuntime;
var
  TempPath: string;
  ErrorCode: Integer;
  ErrorDetail: string;
  Extracted: Boolean;
begin
  TempPath := ExpandConstant('{tmp}\vstor_redist.exe');

  WizardForm.StatusLabel.Caption := 'Preparing VSTO Runtime...';
  WizardForm.ProgressGauge.Style := npbstMarquee;

  // ExtractTemporaryFile raises when it fails, and an exception that is not caught here would abort the whole install.
  Extracted := False;
  try
    ExtractTemporaryFile('vstor_redist.exe');
    Extracted := True;
  except
    ErrorDetail := GetExceptionMessage;
  end;

  if not Extracted then
  begin
    WizardForm.ProgressGauge.Style := npbstNormal;
    SayVstoRuntimeIsMissing('Could not unpack the VSTO Runtime installer:' + #13#10 + ErrorDetail);
    exit;
  end;

  WizardForm.StatusLabel.Caption := 'Installing VSTO Runtime...';

  if not ShellExec('runas', TempPath, '/q /norestart', '', SW_HIDE, ewWaitUntilTerminated, ErrorCode) then
  begin
    WizardForm.ProgressGauge.Style := npbstNormal;
    SayVstoRuntimeIsMissing('OutlookAI needs Microsoft''s VSTO Runtime, which lets Outlook load it, and it could not be installed (error ' + IntToStr(ErrorCode) + ').');
    exit;
  end;

  WizardForm.ProgressGauge.Style := npbstNormal;

  if not IsVstoInstalled then
    SayVstoRuntimeIsMissing('OutlookAI needs Microsoft''s VSTO Runtime, which lets Outlook load it, and its installation did not finish.');
end;

// TrustedPublisher only: the store in which Office looks to decide whether an add-in may install without asking.
//
// Not the user's Root store as well. In there this self-signed certificate would complete its own chain and end Office's
// "Publisher cannot be verified" question. But Root is a protected store: Windows puts up a "Security Warning" that installing a
// certificate with an unconfirmed thumbprint is a security risk, and waits, and -f does not hold that back (seen on Windows 11:
// still waiting after 30 seconds, and no certificate added). That is a worse question in place of a mild one, and in a silent
// update nobody is there to answer it.
procedure InstallCertificate;
var
  ResultCode: Integer;
begin
  if Exec(ExpandConstant('{sys}\certutil.exe'), ExpandConstant('-f -user -addstore TrustedPublisher "{app}\OutlookAI.cer"'), '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0) then
    exit;
  Log('The signing certificate could not be installed, certutil: ' + IntToStr(ResultCode));
  if not WizardSilent then
    MsgBox('Setup could not add OutlookAI''s certificate to the publishers you trust (error ' + IntToStr(ResultCode) + ').' + #13#10 + #13#10 +
      'OutlookAI works without it. The first time Outlook starts with OutlookAI, it asks whether to install it, as it always does. Choose Install.', mbInformation, MB_OK);
end;

// The compromised signing certificate signed v1.0.0.1 to v2.3.1.111, and its private key became public. So it is removed from every
// trust store setup can write, on every install, update and uninstall.
//
//  * By its thumbprint, never by its subject: that is the name of the computer and user it was made on, which no file here may
//    carry. No copy of the certificate may enter the repository.
//  * The user's stores always, the computer's only when setup runs with administrator rights. Only stores that give trust:
//    TrustedPublisher, TrustedPeople, CA (intermediates, from which chains are built), Root, and the computer's AuthRoot. It is
//    never added to Disallowed on anybody's PC.
//  * The computer's Root and AuthRoot only when the certificate is there, and not waited for.
//  * The user's Root store asks. Windows puts every removal from it to the user, in a window titled "Root Certificate Store":
//    "Do you want to DELETE the following certificate from the Root Store?", Yes and No, with No the default. It shows also when
//    certutil runs hidden, and certutil waits for the answer (still waiting after two minutes). Yes removes the certificate
//    (certutil exits 0), No keeps it (0x800704C7, ERROR_CANCELLED). Docs/live-tier-on-the-vm.md section 4.8 has the
//    measurement. So that store has a procedure of its own, RemoveCompromisedCertificateFromUserRoot.
//  * In nearly every store "not found" is the normal answer, so no result is looked at.
const
  UserRootCertificateKey = 'Software\Microsoft\SystemCertificates\Root\Certificates\{#CompromisedCertThumbprint}';

// The user's Root store, only when the certificate is in it, and only when somebody is there to answer Windows' question.
//
//  * In it means under UserRootCertificateKey, where Windows keeps a certificate the user added to Root. The user's view of Root
//    also lists the computer's roots, which this user cannot remove, and the question must not come up about one of those.
//  * An interactive install or uninstall says why first, then lets Windows ask, and waits for the answer.
//  * A silent run, such as an update by the add-in, never asks: it leaves the certificate for the next interactive install or
//    uninstall. Without an explanation, after an update nobody watched, Windows' question would look like an attack, and it would
//    come back at every update.
procedure RemoveCompromisedCertificateFromUserRoot;
var
  ResultCode: Integer;
  Silent: Boolean;
begin
  if not RegKeyExists(HKCU, UserRootCertificateKey) then
    exit;
  if IsUninstaller then
    Silent := UninstallSilent
  else
    Silent := WizardSilent;
  if Silent then
  begin
    Log('The compromised certificate is in the user''s Root store. A silent run leaves it for the next interactive install or uninstall, which asks.');
    exit;
  end;
  MsgBox('Windows now asks whether to delete an old OutlookAI certificate (thumbprint ' + Copy('{#CompromisedCertThumbprint}', 1, 8) + '...) from your trusted root certificates. Please answer Yes: its private key has leaked. The window that asks is titled Root Certificate Store.', mbInformation, MB_OK);
  if Exec(ExpandConstant('{sys}\certutil.exe'), '-user -delstore Root {#CompromisedCertThumbprint}', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    Log('certutil -user -delstore Root exited ' + IntToStr(ResultCode) + ': 0 removed, -2147023673 (ERROR_CANCELLED) kept.');
end;

procedure DeleteCompromisedCertificate(const Scope, Store: String);
var
  ResultCode: Integer;
  Wait: TExecWait;
begin
  if (Scope = '-user ') and (Store = 'Root') then
  begin
    RemoveCompromisedCertificateFromUserRoot;
    exit;
  end;
  Wait := ewWaitUntilTerminated;
  if (Store = 'Root') or (Store = 'AuthRoot') then
  begin
    // certutil -store exits 0 when it lists the certificate, and non-zero when it is not there.
    if not Exec(ExpandConstant('{sys}\certutil.exe'), Scope + '-store ' + Store + ' {#CompromisedCertThumbprint}', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
      exit;
    if ResultCode <> 0 then
      exit;
    Wait := ewNoWait;
  end;
  if not Exec(ExpandConstant('{sys}\certutil.exe'), Scope + '-delstore ' + Store + ' {#CompromisedCertThumbprint}', '', SW_HIDE, Wait, ResultCode) then
    exit;
end;

// Each store in a space-separated list, in order.
procedure DeleteCompromisedCertificateFromStores(const Scope, Stores: String);
var
  Names: TArrayOfString;
  I: Integer;
begin
  Names := StringSplit(Stores, [' '], stExcludeEmpty);
  for I := 0 to GetArrayLength(Names) - 1 do
    DeleteCompromisedCertificate(Scope, Names[I]);
end;

procedure RemoveCompromisedCertificate;
begin
  DeleteCompromisedCertificateFromStores('-user ', '{#CompromisedCertUserStores}');
  if IsAdmin then
    DeleteCompromisedCertificateFromStores('', '{#CompromisedCertMachineStores}');
end;

// VSTO's trust entries for the compromised key. A click on Install at Office's "Publisher cannot be verified" question for v1.0.0.1
// to v2.3.1.111 left an entry under VstoInclusionKey\<guid>: Url, the place of the .vsto, and PublicKey, the key that signed it, as
// <RSAKeyValue>. From then on the VSTO runtime loads any add-in at that place whose manifests are signed with that key, without a
// question: it compares the place and the key, and never looks at the certificate. So every entry with the compromised key goes,
// wherever it points, on every install, update and uninstall. Docs/live-tier-on-the-vm.md section 4.8 has the evidence.
//
//  * Found by the modulus of the key, once the white space is out of the value. The runtime reads the value with .NET's
//    FromXmlString and compares the keys' bytes, so a namespace, a prefix, another element order or a line break inside the
//    base64 is still this key to it, and so it is here. Never by the Url, which names a user's folders.
//  * Only this key: the entry of the current release for the same folder stays, and so does every other add-in's. An entry removed
//    costs at most one more question of Office's. One that stays lets anything signed with the leaked key load from that folder
//    unasked.
const
  VstoInclusionKey = 'Software\Microsoft\VSTO\Security\Inclusion';

// S with every space, tab, carriage return and line feed taken out - the white space .NET's
// base64 decoder skips.
function WithoutWhiteSpace(const S: String): String;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(S) do
    if (S[I] <> ' ') and (S[I] <> #9) and (S[I] <> #10) and (S[I] <> #13) then
      Result := Result + S[I];
end;

procedure RemoveCompromisedTrustEntries;
var
  Names: TArrayOfString;
  PublicKey: String;
  I: Integer;
begin
  if not RegGetSubkeyNames(HKCU, VstoInclusionKey, Names) then
    exit;
  for I := 0 to GetArrayLength(Names) - 1 do
    if RegQueryStringValue(HKCU, VstoInclusionKey + '\' + Names[I], 'PublicKey', PublicKey) then
      if Pos('{#CompromisedKeyModulus}', WithoutWhiteSpace(PublicKey)) > 0 then
        if RegDeleteKeyIncludingSubkeys(HKCU, VstoInclusionKey + '\' + Names[I]) then
          Log('Removed the VSTO trust entry ' + Names[I] + ', which trusted the compromised key.');
end;

var
  HelpersLastLine: String;

// What the helper prints is for the person who waits: how much of the runtime is in, that the download stands still, and at the
// end why there is no runtime. Each line takes the place of the text above the bar, in a silent update too, which shows the same
// window.
procedure ShowHelperLine(const S: String; const Error, FirstLine: Boolean);
begin
  WizardForm.StatusLabel.Caption := S;
  HelpersLastLine := S;
end;

// The helper, hidden, with every line it prints given to OnLine, or to the log for nil. -1 when it did not run.
function RunHelper(const Helper, Parameters: String; const OnLine: TOnLog): Integer;
begin
  try
    if not ExecAndLogOutput(Helper, Parameters, '', SW_HIDE, ewWaitUntilTerminated, Result, OnLine) then
      Result := -1;
  except
    Log(GetExceptionMessage);
    Result := -1;
  end;
end;

// The mail server's private .NET runtime, on every install and every silent update: the helper needs no administrator rights.
// It does nothing when the runtime is in place. Otherwise it takes Microsoft's package from beside this installer, when it is there
// under Microsoft's own name, or downloads it, holds it to the pinned length and SHA-512, and unpacks it into
// {localappdata}\OutlookAI\dotnet (McpServer\OutlookAI.RuntimeSetup\PrivateRuntime.cs). It exits with 0 when the mail server has a
// runtime; otherwise its last line is the sentence on what went wrong (RuntimeSetupTool.Sentence), and its log,
// {localappdata}\OutlookAI\dotnet-setup.log, has the details. The add-in works without the mail server, so a failure stops nothing: an
// install by hand says it, a silent one logs it, OutlookAI Settings says what is missing, and the add-in runs the helper again at
// every Outlook start until the runtime is there (McpServer\OutlookAI.Core.AddIn\RuntimeSetupTool.cs).
// The folder goes in as '<src>\.' so that no backslash stands before the closing quote, where the command line would read it as an
// escaped quote.
procedure SetUpServerRuntime;
var
  Helper: string;
  ResultCode: Integer;
  Reason: string;
  LogFile: string;
begin
  Helper := ExpandConstant('{app}\RuntimeSetup\OutlookAI.RuntimeSetup.exe');
  if not FileExists(Helper) then
  begin
    Log('No ' + Helper + ': this installer carries no mail server, so it sets up no runtime for one.');
    exit;
  end;

  WizardForm.StatusLabel.Caption := 'Setting up the mail server''s .NET runtime...';
  WizardForm.ProgressGauge.Style := npbstMarquee;
  ResultCode := RunHelper(Helper, '--from "' + AddBackslash(ExpandConstant('{src}')) + '."', @ShowHelperLine);
  WizardForm.ProgressGauge.Style := npbstNormal;

  if ResultCode = 0 then
  begin
    Log('The mail server has a .NET runtime to run on.');
    exit;
  end;

  // 10 to 15 are the helper's own failures (PrivateRuntime.ExitCode). One that did not start, or that somebody ended, has no last
  // word.
  if (ResultCode >= 10) and (ResultCode <= 15) and (HelpersLastLine <> '') then
    Reason := HelpersLastLine
  else
    Reason := 'Setting it up failed (code ' + IntToStr(ResultCode) + ').';
  LogFile := ExpandConstant('{localappdata}\OutlookAI\dotnet-setup.log');
  Log('The mail server''s .NET runtime is not in place: ' + Reason + ' The helper''s log: ' + LogFile);

  if not WizardSilent then
    MsgBox('The .NET runtime the mail server needs could not be set up. ' + Reason + #13#10 + #13#10 +
      'The Outlook add-in will still work. The mail server that lets AI apps ' +
      'search and read your mail needs it, and will not start without it.' + #13#10 + #13#10 +
      'OutlookAI tries again at every Outlook start. You can also run the ' +
      'installer again, or install the .NET 11 runtime from:' + #13#10 +
      '{#ServerRuntimeManualUrl}' + #13#10 + #13#10 +
      'The log is ' + LogFile, mbError, MB_OK);
end;

// The mail server in the AI apps. The helper that set up the server's runtime registers it through RegisterAI
// ({app}\RegisterAI\RegisterAI.exe), in every app RegisterAI knows and finds, but one a person switched off in OutlookAI Settings;
// nothing here names an app. RegisterAI writes only where an entry differs, and leaves alone an entry OutlookAI did not write. The
// add-in does the same at every Outlook start, and the uninstaller removes only entries of OutlookAI's. The helper writes a line per
// app, with RegisterAI's own error and advice, which goes into this log, and into the uninstaller's; its exit code is the worst of
// them (McpServer\OutlookAI.RuntimeSetup\McpClientsStep.cs). The same sentences are recorded under
// HKCU\Software\OutlookAI\Mcp\Clients, which OutlookAI Settings and outlook_health show.
//
// An update is this same setup, started silently by the updater, so install and update are one step: WasInstalled only names which
// it was. Beside the registration the helper starts the server once, for Windows' virus scanner to see its files before an AI app
// waits for it, and waits for that at most 15 s longer (McpServer\OutlookAI.RuntimeSetup\ServerWarmUp.cs).
//
// Setup shows no message box about it: every app is optional, and Settings says what happened. After an uninstall there are no
// Settings, so the uninstaller says it itself (UnregisterFromClients).
var
  WasInstalled: Boolean;
  AppsThatKeepTheEntry: String;
  AppsThatKeepTheApproval: String;

// The updater of v3.1.0.325 waits for Outlook to close, and then only looks whether OutlookAI is there. A person can have installed a
// later version by hand meanwhile.
function ALaterVersionIsThere: Boolean;
var
  Installed: String;
  There, This: Int64;
begin
  Result := RegQueryStringValue(HKCU, ExpandConstant('Software\Microsoft\Windows\CurrentVersion\Uninstall\{#SetupSetting("AppId")}_is1'), 'DisplayVersion', Installed) and
    StrToVersion(Installed, There) and StrToVersion('{#MyAppVersion}', This) and (ComparePackedVersion(There, This) > 0);
end;

// The updater starts setup silently, and so can a script of somebody who knows what it installs. Only the script passes
// /SUPPRESSMSGBOXES.
function IsTheUpdaters: Boolean;
begin
  Result := WizardSilent and (Pos('/SUPPRESSMSGBOXES', Uppercase(GetCmdTail)) = 0);
end;

function InitializeSetup: Boolean;
begin
  Result := True;
  // Inno Setup looks for the name itself only after this, and its box says "Setup has detected that Setup is currently running".
  // An update by itself would wait there for an answer; the next Outlook start brings it again.
  while Result and CheckForMutexes('{#SetupSetting("SetupMutex")}') do
    if WizardSilent then
    begin
      Log('OutlookAI is being installed, updated or uninstalled already, so this setup does not start.');
      Result := False;
    end
    else
      Result := MsgBox('OutlookAI is being installed, updated or uninstalled already.' + #13#10 + #13#10 +
        'Please wait until that has finished, or close its window, then click Retry.', mbInformation, MB_RETRYCANCEL) = IDRETRY;

  // By hand a person can go back to an earlier version, and so can a script.
  if Result and IsTheUpdaters and ALaterVersionIsThere then
  begin
    Log('A later version of OutlookAI is installed, so this setup does not start.');
    Result := False;
  end;

  // Read before anything is written: setup's own InstallDir value is there exactly when OutlookAI is,
  // because the uninstaller deletes it.
  WasInstalled := RegValueExists(HKCU, 'Software\OutlookAI', 'InstallDir');
end;

procedure AddApp(var Apps: String; const App: String);
begin
  if Apps <> '' then
    Apps := Apps + ', ';
  Apps := Apps + App;
end;

// One line of the helper's, "<app>: <word>: <what happened>", into the log. The app goes on a list when it keeps its entry, or only
// the approval of OutlookAI's tools.
procedure NoteClientLine(const S: String; const Error, FirstLine: Boolean);
var
  P: Integer;
  Word: String;
begin
  Log(S);
  P := Pos(': ', S);
  Word := Copy(S, P + 2, Length(S));
  if (P > 0) and ((Pos('failed: ', Word) = 1) or (Pos('refused: ', Word) = 1) or (Pos('not_attempted: ', Word) = 1)) then
    AddApp(AppsThatKeepTheEntry, Copy(S, 1, P - 1))
  else if (P > 0) and (Pos('settings_not_set: ', Word) = 1) then
    AddApp(AppsThatKeepTheApproval, Copy(S, 1, P - 1));
end;

// Runs the helper with its lines in the log, says there what its exit code means, and returns whether every entry is as asked.
function RunClientsPass(const Verb: String; const What: String): Boolean;
var
  Helper: string;
  ResultCode: Integer;
begin
  Helper := ExpandConstant('{app}\RuntimeSetup\OutlookAI.RuntimeSetup.exe');
  if not FileExists(Helper) then
  begin
    // The testbed's installer can be built without the mail server, and then without the helper.
    Result := not FileExists(ExpandConstant('{app}\McpServer\OutlookAI.McpServer.exe'));
    if Result then
      Log('No ' + Helper + ': this OutlookAI has no mail server, so there is nothing to ' + What + ' in the AI apps.')
    else
      Log('AI apps, ' + What + ': failed - ' + Helper + ' is missing.');
    exit;
  end;

  ResultCode := RunHelper(Helper, Verb, @NoteClientLine);
  Result := (ResultCode = 0) or (ResultCode = 23);
  case ResultCode of
    0: Log('AI apps, ' + What + ': done - each is as OutlookAI Settings say, or is not installed for this user.');
    20: Log('AI apps, ' + What + ': refused - an outlookai entry OutlookAI did not write, or a configuration that could not be read. Nothing was changed there.');
    21: Log('AI apps, ' + What + ': failed - a change was not made, or RegisterAI gave no answer.');
    22: Log('AI apps, ' + What + ': not attempted - RegisterAI, the mail server or its runtime is not installed, or another OutlookAI was still at it.');
    23: Log('AI apps, ' + What + ': the entries are done, and an approval or a time limit on one is not as OutlookAI asked.');
  else
    Log('AI apps, ' + What + ': the helper ended with code ' + IntToStr(ResultCode) + '.');
  end;
end;

procedure ReconcileClients;
begin
  WizardForm.StatusLabel.Caption := 'Registering the mail server in the AI apps and getting it ready...';
  WizardForm.ProgressGauge.Style := npbstMarquee;

  if WasInstalled then
    RunClientsPass('--reconcile-clients update', 'register at an update')
  else
    RunClientsPass('--reconcile-clients install', 'register at an install');

  WizardForm.ProgressGauge.Style := npbstNormal;
end;

// An entry that stays names a program that is gone, and the app goes on trying to start it. An approval that stays counts again for
// the next mail server of that name. InstallDir goes first: an Outlook start's pass that waits for this one then finds no OutlookAI to
// register, where it would have put the entry back.
procedure UnregisterFromClients;
begin
  UninstallProgressForm.StatusLabel.Caption := 'Taking OutlookAI''s mail server out of the AI apps on this PC...';
  RegDeleteValue(HKCU, 'Software\OutlookAI', 'InstallDir');
  if (not RunClientsPass('--unregister-clients', 'unregister')) and (not UninstallSilent) then
  begin
    if AppsThatKeepTheEntry = '' then
      AppsThatKeepTheEntry := 'every AI app on this PC';
    MsgBox('OutlookAI could not take its mail server out of ' + AppsThatKeepTheEntry + '.' + #13#10 + #13#10 +
      'The entry there is called outlookai, and the program it names is being removed. Please remove the entry yourself.', mbInformation, MB_OK);
  end;
  if (AppsThatKeepTheApproval <> '') and (not UninstallSilent) then
    MsgBox('OutlookAI took its mail server out of ' + AppsThatKeepTheApproval + ', but not the permission to use its tools without asking.' + #13#10 + #13#10 +
      'It stands there under the name outlookai and does nothing while OutlookAI is not installed. Please remove it yourself.', mbInformation, MB_OK);
  WaitForRegisterAi;
end;

// The person's settings through an uninstall. An update adds its uninstall list to the one that is already there
// (UninstallLogMode=append, Inno Setup's default), and the uninstaller carries out the whole of it. The list v3.1.0.325 wrote
// deletes the key Software\OutlookAI, with the person's own prompts in it, and that line stands in the list of every PC that ever had
// that release. Nothing Inno Setup offers takes a line out of a list. UninstallLogMode=overwrite starts a new one, but then the files
// and folders only an earlier version installed stay behind for good.
//
// So the uninstaller renames the key before the list is carried out, and gives it its name back after. A rename is one step for
// Windows, so there is one copy of the settings at any moment, under one name or the other. An uninstall that is broken off in
// between, by a power cut say, leaves them under KeptSettingsKey, and the next setup or uninstall puts them back. Every uninstall
// does this, because the script cannot read whether its list has that line.
const
  SettingsKey = 'Software\OutlookAI';
  SettingsName = 'OutlookAI';
  KeptSettingsKey = 'Software\OutlookAI.KeptByUninstall';
  KeptSettingsName = 'OutlookAI.KeptByUninstall';

// Inno Setup writes an import as function, at sign, file: with the file's name in place that reads as
// an e-mail address to Tools/Checks/check-personal-data.ps1, so the name comes from a define.
#define RegistryFunctionsDll "advapi32.dll"
function RegRenameKey(RootKey: Integer; SubKeyName, NewKeyName: String): Integer;
external 'RegRenameKey@{#RegistryFunctionsDll} stdcall delayload';

function RenameSettingsKey(const FromKey, ToName: String): Boolean;
var
  Error: Integer;
begin
  try
    Error := RegRenameKey(HKCU, FromKey, ToName);
  except
    Log(GetExceptionMessage);
    Error := -1;
  end;
  Result := Error = 0;
  if Result then
    Log('Settings: HKCU\' + FromKey + ' is now called ' + ToName + '.')
  else
    Log('Settings: HKCU\' + FromKey + ' could not be renamed to ' + ToName + ' (error ' + IntToStr(Error) + ').');
end;

// Nothing to do on nearly every run. When the key is there again, something wrote settings after the uninstall had set the others
// aside - an Outlook that was still open - and those are the newer: they go over the ones set aside, value by value. Not the
// tuning: an OutlookAI Settings that opens while the key is gone writes all its defaults there, and they are nobody's choice. When
// a step here fails, both keys stay.
procedure PutSettingsBack;
var
  ResultCode: Integer;
begin
  if not RegKeyExists(HKCU, KeptSettingsKey) then
    exit;

  if RegKeyExists(HKCU, SettingsKey) then
  begin
    if RegKeyExists(HKCU, KeptSettingsKey + '\Tuning') then
      RegDeleteKeyIncludingSubkeys(HKCU, SettingsKey + '\Tuning');

    if not Exec(ExpandConstant('{sys}\reg.exe'), 'copy "HKCU\' + SettingsKey + '" "HKCU\' + KeptSettingsKey + '" /s /f', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
      ResultCode := -1;
    if ResultCode <> 0 then
    begin
      Log('Settings: the newer ones could not be added to the ones set aside (reg.exe: ' + IntToStr(ResultCode) + '), so both keys stay.');
      exit;
    end;
    if not RegDeleteKeyIncludingSubkeys(HKCU, SettingsKey) then
    begin
      Log('Settings: the newer ones are added to the ones set aside, and their own key could not be deleted, so both keys stay.');
      exit;
    end;
  end;

  RenameSettingsKey(KeptSettingsKey, SettingsName);
end;

// Before setup changes anything. With settings still set aside it would go on as on a PC where nobody ever chose anything, and put
// OutlookAI back into the AI apps that a person switched off. A text given back here stops setup, which shows it.
function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  WaitForRegisterAi;
  PutSettingsBack;
  Result := '';
  if RegKeyExists(HKCU, KeptSettingsKey) then
    Result := 'An uninstall that did not finish had set your OutlookAI settings aside, and setup could not put them back. So it stopped before it installed anything.' + #13#10 + #13#10 +
      'Please restart Windows and run the installer again. Your settings are in the registry, under HKEY_CURRENT_USER\' + KeptSettingsKey + '.';
end;

// Without the rename the list would delete the settings, so the uninstall stops there unless the person
// says otherwise; Abort at usUninstall ends it before anything is removed. The AI apps have lost their
// entry by then, which the next Outlook start puts back, for which InstallDir has to be there again.
procedure SetSettingsAside;
begin
  if not RegKeyExists(HKCU, SettingsKey) then
    exit;

  if not RenameSettingsKey(SettingsKey, KeptSettingsName) then
  begin
    if UninstallSilent or (MsgBox('OutlookAI could not keep a copy of your settings: your own prompts and buttons, and your choices.' + #13#10 + #13#10 +
        'Uninstalling now can delete them. Uninstall anyway?', mbConfirmation, MB_YESNO or MB_DEFBUTTON2) <> IDYES) then
    begin
      Log('Settings: they could not be set aside, so the uninstall stops here.');
      RegWriteStringValue(HKCU, SettingsKey, 'InstallDir', ExpandConstant('{app}'));
      Abort;
    end;
  end;
end;

// An update keeps the version it replaces until its own is complete. Before the first file is written, {app} is renamed to
// {app}.previous. The new version goes into a new {app}, and only when all of it is there does the old one go. A setup that ends
// before that, by Cancel or a full disk, puts the old one back.
//
// Windows renames a folder in one step, and refuses that while a program runs from it, has a file in it open, or works in a
// folder in it. So the rename is also the question whether OutlookAI is in use, and a refusal has changed nothing.
//
// An open Outlook does not hold it. Office's runtime loads an add-in from copies it makes in %LOCALAPPDATA%\assembly\dl3, and
// Outlook has those open, never the files here. So neither setup nor the uninstaller needs Outlook closed. An open one goes on
// with the version it has loaded, and both say so.
//
// {app}.previous is there while an update is at work, and it is whole. {app} is whole once its last file is there, the mail
// server's program. {app}.unwanted holds what nobody needs any more; it goes whenever setup or the uninstaller sees it.
//
// Only a setup that is ended by force while it copies - a power cut, Task Manager - leaves {app} half laid down. Outlook then
// shows no OutlookAI and nothing says why, until the person runs the installer again, which finishes it (README.md,
// "Troubleshooting"). That can happen in the 0.6 to 2.3 seconds from the rename to the registration in Outlook (twelve setups on
// the test machines). Nothing runs setup again by itself after it, by RunOnce for example: that brings more ways to go wrong than
// it closes.
//
// The slow steps come last. Before the rename, an Outlook that is opened while the runtime downloads would take up the old
// version and keep it until it is closed again.
//
// A silent update that is refused leaves a copy of itself at {app}.update.exe, for the updater, which then downloads nothing
// (McpServer/OutlookAI.Core.AddIn/UpdateInstaller.cs). The copy also tells the next one that this is not the first time: that
// one says what is in its way.
const
  AtNextSignIn = 'Software\Microsoft\Windows\CurrentVersion\RunOnce';
  AtNextSignInName = 'OutlookAI leftovers';
  AddInKey = 'Software\Microsoft\Office\Outlook\Addins\OutlookAI';
  AddInIsOn = 3;
  AddInIsOff = 2;
  MegabytesNeeded = 64;

var
  PreviousIsAside: Boolean;
  LoadBehaviorBefore: Cardinal;

// A message that ends by itself. Windows has it in every version since XP, without documenting it.
#define UserDll "user32.dll"
#define MB_ICONINFORMATION "$40"
#define MB_SETFOREGROUND "$10000"
function MessageBoxTimeout(Owner: HWND; Text, Caption: String; Kind: UINT; Language: Word; Milliseconds: DWORD): Integer;
external 'MessageBoxTimeoutW@{#UserDll} stdcall setuponly delayload';

function PreviousFolder: String;
begin
  Result := ExpandConstant('{app}.previous');
end;

function UnwantedFolder: String;
begin
  Result := ExpandConstant('{app}.unwanted');
end;

// A name in that folder that nothing has yet: a program that still runs can be in it.
function UnwantedPlace: String;
begin
  ForceDirectories(UnwantedFolder);
  Result := GenerateUniqueName(UnwantedFolder, '');
end;

procedure DeleteUnwanted;
begin
  if DirExists(UnwantedFolder) then
    if DelTree(UnwantedFolder, True, True, True) then
      RegDeleteValue(HKCU, AtNextSignIn, AtNextSignInName)
    else
      Log(UnwantedFolder + ' could not be deleted whole. The next setup or uninstall tries again.');
end;

// Windows deletes a file at its next start only for an administrator, but it carries out a command at this user's next
// sign-in for anybody. The command is Windows' own way to delete a folder without a window, and names the folder of what
// nobody needs any more, never {app}: OutlookAI may be installed again by then.
procedure DeleteUnwantedAtNextSignIn;
begin
  DeleteUnwanted;
  if DirExists(UnwantedFolder) then
    if RegWriteStringValue(HKCU, AtNextSignIn, AtNextSignInName, ExpandConstant('{sys}\rundll32.exe') + ' advpack.dll,DelNodeRunDLL32 "' + UnwantedFolder + '"') then
      Log('Windows deletes ' + UnwantedFolder + ' at your next sign-in.')
    else
      Log(UnwantedFolder + ' stays, and can be deleted once no program in it runs any more.');
end;

function RefusedCopy: String;
begin
  Result := ExpandConstant('{app}.update.exe');
end;

// Setup has stopped the mail servers by now. One is left when the app that started it runs as administrator, or where PowerShell or
// WMI did not do its work (StopRunningMcpServers).
function InUseText: String;
begin
  if IsHeld(ExpandConstant('{app}\McpServer\OutlookAI.McpServer.exe')) or IsHeld(ExpandConstant('{app}\McpServer\OutlookAI.ComHost.exe')) then
    Result := 'An AI app still uses its mail server.' + #13#10 + #13#10 +
      'Please close that app, then click Retry.'
  else
    Result := 'A program uses its folder, ' + ExpandConstant('{app}') + ': a window that shows a folder in it, for example, or a program that has a file from it open.' + #13#10 + #13#10 +
      'Please close it, then click Retry.';
end;

// A disk that is full half-way makes Inno Setup ask what to do, also in a silent setup, and wait for the answer with OutlookAI's
// folder set aside. So setup asks for more than it needs, which is about 20 MB, before it touches anything.
function RoomIsThere: Boolean;
var
  Free, Total: Int64;
begin
  Result := (not GetSpaceOnDisk64(ExpandConstant('{localappdata}'), Free, Total)) or (Free div (1024 * 1024) >= MegabytesNeeded);
end;

// Nobody may be at the PC when an update by itself asks, and until setup ends OutlookAI opens no Outlook for an AI app. So that
// message ends by itself, with the answer Cancel gives.
function RetryIsWanted: Boolean;
var
  Text: String;
begin
  if RoomIsThere then
    Text := InUseText
  else
    Text := 'Drive ' + ExtractFileDrive(ExpandConstant('{app}')) + ' has less than ' + IntToStr(MegabytesNeeded) + ' MB free.' + #13#10 + #13#10 +
      'Please make room there, then click Retry.';
  Text := 'OutlookAI cannot be updated yet. ' + Text + #13#10 + #13#10;
  Log(Text);
  if not WizardSilent then
    Result := MsgBox(Text + 'Cancel ends this update, and OutlookAI stays as it was.', mbInformation, MB_RETRYCANCEL) = IDRETRY
  else
    Result := IsTheUpdaters and
      (MessageBoxTimeout(WizardForm.Handle, Text + 'Cancel ends this update, and OutlookAI stays as it was. Without an answer it ends by itself after five minutes.',
        WizardForm.Caption, {#MB_ICONINFORMATION} or MB_RETRYCANCEL or {#MB_SETFOREGROUND}, 0, 5 * 60 * 1000) = IDRETRY);
end;

// Ten seconds, because Windows' virus scanner, or a mail server that was just stopped, lets go of a file a little later. One
// that an AI app started after setup stopped the others is stopped too.
function MoveFolder(const Source, Target: String): Boolean;
var
  Attempt: Integer;
begin
  for Attempt := 1 to 20 do
  begin
    if (Attempt mod 10 = 1) and IsHeld(Source + '\McpServer\OutlookAI.McpServer.exe') then
      StopRunningMcpServers;
    Result := RenameFile(Source, Target);
    if Result then
    begin
      Log(Source + ' is now called ' + Target + '.');
      exit;
    end;
    Sleep(500);
  end;
  Log(Source + ' cannot be renamed: a program runs from it, has a file in it open, or works in a folder in it.');
end;

function IsProgram(const FileName: String): Boolean;
begin
  Result := (CompareText(ExtractFileExt(FileName), '.dll') = 0) or (CompareText(ExtractFileExt(FileName), '.exe') = 0);
end;

// What Target has no namesake of goes there, also out of a folder that both have: it can be the person's own. Out of such a folder the
// programs of an earlier version do not go along, nor anything of Application Files, which has a folder for every version. The
// uninstaller's own files stay where they are: it may be running.
procedure MoveAcross(const Source, Target: String; const BothHaveIt: Boolean);
var
  Found: TFindRec;
begin
  ForceDirectories(Target);
  if FindFirst(Source + '\*', Found) then
  try
    repeat
      if (Found.Name <> '.') and (Found.Name <> '..') and (Pos('unins0', Found.Name) <> 1) and not (BothHaveIt and IsProgram(Found.Name)) then
        if RenameFile(Source + '\' + Found.Name, Target + '\' + Found.Name) then
          Log('Moved from ' + Source + ' to ' + Target + ': ' + Found.Name)
        else if (Found.Attributes and FILE_ATTRIBUTE_DIRECTORY <> 0) and DirExists(Target + '\' + Found.Name) and (Found.Name <> 'Application Files') then
          MoveAcross(Source + '\' + Found.Name, Target + '\' + Found.Name, True);
    until not FindNext(Found);
  finally
    FindClose(Found);
  end;
end;

function IsWhole(const App: String): Boolean;
begin
  Result := FileExists(App + '\McpServer\OutlookAI.McpServer.exe');
end;

// {app}.previous is there when the setup before this one was ended by force, or could not get rid of it. With {app} whole it
// is the older of two versions, and goes; otherwise it is the one that is whole, and stays until this setup is done.
function EmptyAppFolder(const App: String): Boolean;
begin
  if not DirExists(PreviousFolder) then
    Result := MoveFolder(App, PreviousFolder)
  else if IsWhole(App) then
  begin
    MoveAcross(PreviousFolder, App, False);
    Result := MoveFolder(PreviousFolder, UnwantedPlace) and MoveFolder(App, PreviousFolder);
  end
  else
  begin
    Log('The setup before this one was ended half-way. ' + PreviousFolder + ' holds the version from before it, and stays until this setup is done.');
    Result := MoveFolder(App, UnwantedPlace);
  end;
end;

// With the add-in on, an Outlook that is opened before the new files are there shows Office's error window, and switches the
// add-in off for good when that is closed. So it is off until they are, and such an Outlook starts without it. One that was
// about to load it has three seconds to copy its files: enough on the test machines, but for the first start of a new version, which
// only a second setup right behind the first could meet.
//
// The servers are stopped here, and not before setup knows that there is room: with too little, everything goes on as it was.
function SetAside(const App: String): Boolean;
var
  Before: Cardinal;
  WasOn: Boolean;
begin
  StopRunningMcpServers;
  WasOn := RegQueryDWordValue(HKCU, AddInKey, 'LoadBehavior', Before) and (Before = AddInIsOn);
  if WasOn then
  begin
    RegWriteDWordValue(HKCU, AddInKey, 'LoadBehavior', AddInIsOff);
    Sleep(3000);
  end;
  Result := EmptyAppFolder(App);
  if WasOn and not Result then
    RegWriteDWordValue(HKCU, AddInKey, 'LoadBehavior', AddInIsOn);
end;

// [Dirs] reads this constant once, just before the first file is written. Abort ends setup there; out of a Check or a
// BeforeInstall Inno Setup would catch it and go on. A silent setup that finds the folder in use for the first time ends
// without a message, and the updater of the next Outlook start tries again.
function NewAppFolder(App: String): String;
var
  Found: TFindRec;
  WasRefusedBefore: Boolean;
begin
  Result := App;
  DeleteUnwanted;
  if not RegQueryDWordValue(HKCU, AddInKey, 'LoadBehavior', LoadBehaviorBefore) or DirExists(PreviousFolder) then
    LoadBehaviorBefore := AddInIsOn;

  // An empty folder, which Inno Setup has just made on a PC without OutlookAI, holds nothing to keep.
  if not RemoveDir(App) then
    while (not RoomIsThere) or (not SetAside(App)) do
    begin
      if WizardSilent and RoomIsThere then
      begin
        WasRefusedBefore := FileExists(RefusedCopy);
        CopyFile(ExpandConstant('{srcexe}'), RefusedCopy, False);
        if not WasRefusedBefore then
        begin
          Log('So this update does not start, and OutlookAI stays as it was.');
          Abort;
        end;
      end;
      if not RetryIsWanted then
        Abort;
    end;

  PreviousIsAside := DirExists(PreviousFolder);
  DeleteUnwanted;

  // The uninstaller with its list, to which this setup adds its own.
  if PreviousIsAside and CreateDir(App) and FindFirst(PreviousFolder + '\unins0*', Found) then
  try
    repeat
      CopyFile(PreviousFolder + '\' + Found.Name, App + '\' + Found.Name, False);
    until not FindNext(Found);
  finally
    FindClose(Found);
  end;
end;

// After the last file, setup only registers what it laid down. A cancel from here on would take that registration away.
procedure AllFilesAreThere;
begin
  WizardForm.CancelButton.Enabled := False;
end;

// The new version is complete, so an installer that a refused update left goes too. What stood in the folder and has no
// namesake in the new version goes back into it: a file of the person's own, and a file only an earlier version had, which the
// uninstaller still knows.
procedure DropPreviousVersion;
var
  Old: String;
begin
  DeleteFile(RefusedCopy);
  if not PreviousIsAside then
    exit;
  PreviousIsAside := False;
  Old := UnwantedPlace;
  if not MoveFolder(PreviousFolder, Old) then
    exit;
  // What a first install that was ended by force was writing at that moment.
  DelTree(Old + '\is-*.tmp', False, True, False);
  MoveAcross(Old, ExpandConstant('{app}'), False);
  DeleteUnwanted;
end;

// Setup switches the add-in on, also where Outlook had switched it off because it could not load it. Only an update by the
// updater finds one that a person switched off: the updater runs in the add-in, so it was on when the update was fetched.
function AddInGoesOn: Boolean;
begin
  Result := (LoadBehaviorBefore = AddInIsOn) or not WizardSilent;
end;

// Windows does not delete a file that a program has loaded or runs from, and it does let the file be moved. So what is still
// in use leaves the folder, for the one of what nobody needs any more. Only programs: a document that is open there is
// somebody's own. A folder with nothing left in it goes.
procedure MoveHeldFiles(const Folder: String);
var
  Found: TFindRec;
  Path: String;
begin
  if FindFirst(Folder + '\*', Found) then
  try
    repeat
      Path := Folder + '\' + Found.Name;
      if Found.Attributes and FILE_ATTRIBUTE_DIRECTORY <> 0 then
      begin
        if (Found.Name <> '.') and (Found.Name <> '..') then
          MoveHeldFiles(Path);
      end
      else if IsProgram(Found.Name) and IsHeld(Path) and RenameFile(Path, UnwantedPlace) then
        Log('In use, and moved to ' + UnwantedFolder + ': ' + Path);
    until not FindNext(Found);
  finally
    FindClose(Found);
  end;
  RemoveDir(Folder);
end;

// This setup ends without a complete version of its own. InstallDir is the first value setup writes in the registry, and Inno
// Setup takes it away again when it undoes a setup that ended after that.
procedure PutPreviousVersionBack;
var
  App: String;
  Now: Cardinal;
begin
  PreviousIsAside := False;
  App := ExpandConstant('{app}');
  MoveHeldFiles(App);
  DelTree(App, True, True, True);
  if (not DirExists(App)) and MoveFolder(PreviousFolder, App) and ((not WasInstalled) or RegValueExists(HKCU, 'Software\OutlookAI', 'InstallDir')) then
  begin
    Log('This setup did not finish, and the version from before is back.');
    // SetAside switched it off.
    if RegQueryDWordValue(HKCU, AddInKey, 'LoadBehavior', Now) and (Now <> LoadBehaviorBefore) then
      RegWriteDWordValue(HKCU, AddInKey, 'LoadBehavior', LoadBehaviorBefore);
  end
  else
  begin
    Log('This setup did not finish, and the version from before is not whole.');
    SuppressibleMsgBox('OutlookAI was not updated, and the version you had is incomplete now.' + #13#10 + #13#10 +
      'Please run the OutlookAI installer again.', mbError, MB_OK, IDOK);
  end;
  DeleteUnwanted;
end;

// Inno Setup's last event, which every end of setup reaches but one by force.
procedure DeinitializeSetup;
begin
  if PreviousIsAside then
    PutPreviousVersionBack;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    // Every file is there, and the registration in Outlook.
    DropPreviousVersion;

    // Not in a silent update: nobody is there to read a message, or to allow the VSTO runtime's setup its administrator rights.
    if not WizardSilent then
    begin
      // Of the Windows versions that OutlookAI supports, Server 2019 and an older Windows 10 come without .NET Framework 4.8. Without
      // it the add-in does not load and nothing says why, so setup says it. Installing it is Windows Update's work.
      if not IsNetFramework48Installed then
        MsgBox('OutlookAI needs .NET Framework 4.8, which is not installed on this computer.' + #13#10 + #13#10 +
          'Windows 11, Windows 10 since version 1903 and Windows Server 2022 and later come with it. On an older one, ' +
          'install it from Windows Update or from' + #13#10 +
          'https://dotnet.microsoft.com/download/dotnet-framework/net48,' + #13#10 +
          'then run the OutlookAI installer again.', mbError, MB_OK);

      // Without .NET Framework 4.8 the add-in does not load, with the VSTO runtime or without it.
      if IsNetFramework48Installed and (not IsVstoInstalled) then
        InstallVstoRuntime;
    end;

    InstallCertificate;
    // On every install and every silent update, so that a PC that still trusts the exposed key is cleaned as it updates: first
    // its VSTO trust entries, then its certificate.
    RemoveCompromisedTrustEntries;
    RemoveCompromisedCertificate;

    // Only the mail server needs it, never the add-in, so after a failure setup still completes and Outlook gets the add-in. It may
    // wait on the network.
    SetUpServerRuntime;

    // After the runtime, which registering needs: the helper registers no server that could not start.
    ReconcileClients;
  end;
end;

// The page an install by hand shows says for whom. Setup that is run as administrator with another account's password installs
// for that account, and the person who ran it would look for OutlookAI in vain.
//
// It also says when Outlook is open. Setup leaves it open, so without this an update would look as if it had done nothing, and after
// a first install there would be no OutlookAI to be seen. Not in a message at the end: as long as that stands, setup is at work,
// and an Outlook that is opened then waits for it.
procedure CurPageChanged(CurPageID: Integer);
var
  First: String;
begin
  if CurPageID <> wpReady then
    exit;
  First := 'OutlookAI is installed for the Windows user ' + GetUserNameString + '.' + #13#10 + #13#10;
  if FindWindowByClassName('rctrl_renwnd32') <> 0 then
    First := First + 'Outlook is open. Close it and open it again afterwards: until then it goes on without this version of OutlookAI.' + #13#10 + #13#10;
  WizardForm.ReadyLabel.Caption := First + WizardForm.ReadyLabel.Caption;
  WizardForm.AdjustLabelHeight(WizardForm.ReadyLabel);
end;

// Setup and the uninstaller take turns (SetupMutex, above). An update that waited for Outlook to close could otherwise
// start beside an uninstall, give the settings their name back just before the list is carried out, and lose them all.
function InitializeUninstall: Boolean;
begin
  Result := not CheckForMutexes('{#SetupSetting("SetupMutex")}');
  if Result then
    CreateMutex('{#SetupSetting("SetupMutex")}')
  else
  begin
    Log('Setup is running, so this uninstall does not start.');
    if not UninstallSilent then
      MsgBox('OutlookAI is being installed or updated at this moment. Please uninstall it once that has finished.', mbInformation, MB_OK);
  end;
end;

// After a setup that was ended by force, the uninstaller's list is that of the version in {app}.previous, and the person's own
// files are there too. So that version goes back into its place, and what the setup laid down goes.
procedure TakeBackPreviousVersion;
var
  App: String;
begin
  App := ExpandConstant('{app}');
  if not DirExists(PreviousFolder) then
    exit;
  if not IsWhole(App) then
    MoveAcross(App, UnwantedPlace, False);
  MoveAcross(PreviousFolder, App, False);
end;

// What was in use when its turn came: by a mail server that Windows does not let this uninstaller stop, because the app that
// started it runs as administrator.
procedure ClearUpAfterUninstall;
var
  Runtime: String;
begin
  MoveHeldFiles(ExpandConstant('{app}'));
  Runtime := ExpandConstant('{localappdata}\OutlookAI\dotnet');
  MoveHeldFiles(Runtime);
  DelTree(Runtime, True, True, True);
  DeleteUnwantedAtNextSignIn;
end;

// An uninstall is no reason to go on trusting the compromised key, so its VSTO trust entries and its certificate go here too. And
// OutlookAI's entries go out of the AI apps while the helper and RegisterAI are still on disk.
procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
  begin
    // First of all, what an uninstall broken off before this one had set aside: which AI apps are
    // switched off is in it.
    PutSettingsBack;
    TakeBackPreviousVersion;
    RemoveCompromisedTrustEntries;
    RemoveCompromisedCertificate;
    UnregisterFromClients;
    // After everything that reads or writes the settings. This can still end the uninstall, so nothing of
    // OutlookAI is gone before it.
    SetSettingsAside;
    // The last thing before the uninstall list is carried out. By now no AI app starts a server any more.
    TakeMailServerAway;
  end;

  if CurUninstallStep = usPostUninstall then
  begin
    PutSettingsBack;
    ClearUpAfterUninstall;
  end;
end;

// Also when the uninstall ended in an error, which skips usPostUninstall.
procedure DeinitializeUninstall;
begin
  PutSettingsBack;
end;
