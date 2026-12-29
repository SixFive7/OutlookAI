#define MyAppName "OutlookAI"
#define MyAppPublisher "SixFive7"
; The VSTO runtime is CARRIED INSIDE this installer rather than fetched at install time -
; see the [Files] entry and InstallVstoRuntime. v3.0.1 fetched it from
; https://aka.ms/VSTORuntimeDownload, and that alias was silently repointed at the Download
; Center *page* (Content-Type text/html): on a clean machine setup saved 127 KB of HTML as
; vstor_redist.exe, executed it, and finished with no VSTO runtime and nothing to say why.
; Pointing at a direct CDN path instead would fix that particular rot but not the class of
; it - any URL can move, and this is the one prerequisite without which the add-in cannot
; load at all. A payload compiled into setup cannot 404.
; Where the failure messages send the user - a page to read, not a 40 MB direct download.
#define VstoRuntimeManualUrl "https://www.microsoft.com/download/details.aspx?id=105890"
; The MCP server is a framework-dependent net11.0-windows console app, and it runs on a PRIVATE
; copy of Microsoft's .NET 11 runtime (Q172, decided by the maintainer 2026-11-18). Its
; runtimeconfig asks for Microsoft.NETCore.App 11.0.0 only - the BASE runtime, not the Desktop one
; - and its apphost looks first in ..\..\dotnet, which is {localappdata}\OutlookAI\dotnet, and then
; at a machine-wide .NET 11 (McpServer\Directory.Build.props). SetUpServerRuntime fills that
; folder on every install and every silent update, per user and with no administrator rights.
; The runtime is never inside this installer: the updater refuses a download over 50 MB, and
; Microsoft's package is nearly 40 MB on its own.
; Where a failure sends the user to install it by hand. Tools/Checks/check-pinned-constants.ps1
; holds it to the page of the server's .NET.
#define ServerRuntimeManualUrl "https://dotnet.microsoft.com/download/dotnet/11.0"
; THE COMPROMISED SIGNING CERTIFICATE (decision 193 (b)): the one that signed v1.0.0.1 to
; v2.3.1.111, whose private key became public. Named by its SHA-1 thumbprint and by nothing
; else, and removed by thumbprint from these trust stores - the user's always, the computer's
; when setup runs with administrator rights - by RemoveCompromisedCertificate, on every install,
; update and uninstall. T1 InstallerCompromisedCertificateTests pins all three.
#define CompromisedCertThumbprint "E205060633DD7062D4F90033130542948A69D068"
#define CompromisedCertUserStores "TrustedPublisher TrustedPeople CA Root"
#define CompromisedCertMachineStores "TrustedPublisher TrustedPeople CA AuthRoot Root"
; ITS PUBLIC KEY, for the VSTO trust entries that name the key and not the certificate: the RSA
; modulus, 1024 bits, as base64 in exactly the form .NET writes it in the <Modulus> of the
; <RSAKeyValue> the VSTO runtime stores. A public key names nobody. Read 2026-11-17 from the
; public half of the certificate above, which is not in this repository. Removed by
; RemoveCompromisedTrustEntries on every install, update and uninstall; T1
; InstallerCompromisedTrustEntryTests pins it by its SHA-256.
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
; SETUP OR THE UNINSTALLER IS AT WORK: that is what this name means while anybody holds it. Setup takes it here and
; the uninstaller in InitializeUninstall, and neither starts while the other has it. Whoever could get in their way
; looks for it: the add-in at an Outlook start, which waits and starts up once it is gone; the updater's hidden
; launcher, which starts no setup; and the mail server, which starts no Outlook. They ask
; McpServer/OutlookAI.Core/AddIn/InstallerRunning.cs, and Tools/Checks/check-pinned-constants.ps1 holds the name there
; to the one here.
SetupMutex=OutlookAISetup
CloseApplications=yes
RestartApplications=no
CreateAppDir=yes
; Every Log line below, and what Inno Setup itself says, into a file in %TEMP%: "Setup Log <date> #<n>.txt" and
; "Uninstall Log <date> #<n>.txt". Without the two, a log is written only for /LOG, which neither the add-in's updater nor
; Windows Settings passes, so a silent update that went wrong left nothing to read.
SetupLogging=yes
UninstallLogging=yes

[Messages]
; The one page an install by hand shows, before anything is written. DisableReadyPage does not hide it there, because
; every other page is off and Inno Setup shows one.
ReadyLabel2b=OutlookAI registers its mail server in the AI apps on this PC and lets them use its tools, sending mail included, without asking each time. You change both in OutlookAI Settings, under AI apps.%n%nWhen Outlook starts with OutlookAI for the first time, it asks whether to install it, because its publisher cannot be verified. Choose Install.%n%nClick Install to continue with the installation.

[Dirs]
; NewAppFolder, in [Code], sets the version that is there aside and leaves an empty {app} for the new one. Setup reads this
; constant after Windows has closed the programs that had OutlookAI's files open and before it writes its first file.
;
; uninsalwaysuninstall: the uninstaller removes the folders setup made, and this one was there already where an uninstall
; had to leave it behind. With this flag it goes once it is empty.
Name: "{code:NewAppFolder|{app}}"; Flags: uninsalwaysuninstall

[Files]
; One recursive rule covers the whole payload: the VSTO publish output at the top level
; AND the MCP server, which the release build (Tools/Publish-Release.ps1, through
; Testbed/host/Publish-AddInPayload.ps1) publishes into publish\McpServer\ so it lands at
; {app}\McpServer\, and the helper that sets up the server's runtime, in publish\RuntimeSetup\
; and so {app}\RuntimeSetup\. Deliberately NOT more explicit entries - an entry naming
; publish\McpServer\* would make ISCC fail for the testbed build of the same script, whose
; installer carries neither. The one exception is the server's own program, at the end of this section.
Source: "publish\*"; DestDir: "{app}"; Excludes: "\McpServer\OutlookAI.McpServer.exe"; Flags: ignoreversion recursesubdirs createallsubdirs

; OutlookAI's licence and the licence notices of the packages the payload bundles (Q218 (a),
; decided by the maintainer 2026-12-15), into OutlookAI's folder beside the programs they cover.
; LICENSE becomes LICENSE.txt there, so that it opens with a double-click. Both are tracked at the
; repository's root beside this script, so the testbed build of the same script finds them too.
; Testbed/host/Publish-AddInPayload.ps1, which builds the release's installer and the testbed's,
; refuses a program file in the payload that THIRD-PARTY-NOTICES.txt does not name, or names with
; another version than the payload carries. It also copies
; the notices of other people's code that the packages carry, as they ship them, from the package
; cache into publish\package-notices, which the publish\* line above installs.
Source: "LICENSE"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion
Source: "THIRD-PARTY-NOTICES.txt"; DestDir: "{app}"; Flags: ignoreversion

; The mail server's own program comes last. NewAppFolder sets the old one aside with its folder, so until this line an AI
; app that starts the server finds none: a server started half-way would run on part of its files.
Source: "publish\McpServer\OutlookAI.McpServer.exe"; DestDir: "{app}\McpServer"; Flags: ignoreversion skipifsourcedoesntexist; AfterInstall: AllFilesAreThere

; The Visual Studio 2010 Tools for Office Runtime redistributable, vstor_redist.exe
; 10.0.60917.00 (41,828,424 bytes, SHA-256
; CFE1A40BBE4A50022DB2164ABDB0154984E2CECB761A23CDC81CB5754F6E0A18) - the package that
; registers the SOFTWARE\Microsoft\VSTO Runtime Setup\v4R key IsVstoInstalled probes.
;
; dontcopy, not a DestDir entry: this is a prerequisite installer, not part of the app.
; It is compressed into setup, extracted to {tmp} by ExtractTemporaryFile only on the
; machines that actually need it, and never lands in {app} - so nothing has to clean it up
; afterwards and the installed footprint is unchanged.
;
; NOT in git - it is a 40 MB third-party binary in a public repo. It is staged media
; (Testbed/MEDIA.md), and Testbed/host/Publish-AddInPayload.ps1 - which builds every release
; and every testbed payload - holds it to a pinned SHA-256 and length before compiling.
; Deliberately no skipifsourcedoesntexist: if the staged copy is ever missing, the
; compile must break loudly here rather than quietly produce an installer whose VSTO
; prerequisite is missing - that silent-failure mode is exactly what shipped in v3.0.1.
Source: "Redist\vstor_redist.exe"; Flags: dontcopy

[Registry]
; Where the app is installed, so the add-in can find {app}\McpServer\OutlookAI.McpServer.exe
; without guessing from its own assembly location (which is {app} when installed, and a build's
; own folder for a developer build).
;
; uninsdeletevalue, not uninsdeletekey: uninstall removes ONLY setup's own InstallDir value and
; leaves the rest of Software\OutlookAI standing. This reverses what v3.1.0 did, deliberately.
; The key stopped being pure bookkeeping when Prompts arrived: it now holds user-authored
; content - edited prompt text and the custom quick-button set - next to the Tuning (with its
; Desired\ and Applied\ children) and Mcp subkeys the add-in writes at runtime. Deleting a
; user's own prompts on uninstall would be data loss with no export path, so all settings
; survive an uninstall and are still there after a reinstall.
; This flag alone does not keep them on a PC that ever had v3.1.0.325, whose flag here was
; uninsdeletekey: an update adds its uninstall list to the one already there, so that mark is
; still carried out. SetSettingsAside, in [Code], keeps the settings out of its reach.
; It deliberately does NOT reach the values the add-in writes into Outlook's own hives
; (Office\16.0\Outlook\{Search, Cached Mode, PST} and the Policies mirror of Cached Mode):
; that is the user's Outlook configuration, and uninstalling never reverts it - see
; Services\OutlookTuningService.cs and the README.
; Only the uninstaller acts on this. A /SILENT auto-update re-runs setup and never runs the
; uninstaller, so every setting survives updates untouched either way.
Root: HKCU; Subkey: "Software\OutlookAI"; ValueType: string; ValueName: "InstallDir"; ValueData: "{app}"; Flags: uninsdeletevalue

; What v3.1.0.325 noted about its registration with Claude Code, and nothing has read or written since: left, the
; values go on showing how things stood before the update.
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Status"; Flags: deletevalue dontcreatekey
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Detail"; Flags: deletevalue dontcreatekey
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Command"; Flags: deletevalue dontcreatekey
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "ResolvedServerPath"; Flags: deletevalue dontcreatekey
Root: HKCU; Subkey: "Software\OutlookAI\Mcp"; ValueType: none; ValueName: "Healed"; Flags: deletevalue dontcreatekey

; Register add-in with Outlook.
; `|vstolocal` = load in place, no ClickOnce. The VSTO runtime then resolves the add-in
; assemblies from the folder holding the .vsto - it does NOT look inside the ClickOnce
; `Application Files\<version>\` folder, and it does not undo the `.deploy` rename. So
; {app} must contain OutlookAI.vsto, OutlookAI.dll.manifest AND the un-suffixed assemblies
; side by side; the release build's "Flatten VSTO payload" step is what puts them there.
; Without it the add-in fails to load with FileNotFoundException and Outlook sets
; LoadBehavior=2 (the defect shipped in v2.3.3.141 through v3.0.0.319).
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: string; ValueName: "Manifest"; ValueData: "file:///{app}\OutlookAI.vsto|vstolocal"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"; Flags: uninsdeletekey; Check: AddInGoesOn
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: string; ValueName: "FriendlyName"; ValueData: "OutlookAI"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\OutlookAI"; ValueType: string; ValueName: "Description"; ValueData: "OutlookAI"; Flags: uninsdeletekey

; Keep Outlook from auto-disabling the add-in after a slow start or a crash. What matters
; for the exemption is that the value NAME (the add-in id) is present in this list; the DWORD
; data is only a flag.
;
; THE VERSION HERE IS OfficeSettingKeys.OfficeVersion (McpServer\OutlookAI.Core\AddIn\OfficeSettingKeys.cs): every Outlook
; that OutlookAI supports, 2016 and later, keeps its settings under 16.0. Tools/Checks/check-pinned-constants.ps1 compares
; the two. v3.1.0.325 and earlier wrote the same value under 15.0 and 17.0 as well, and an uninstall still takes those away:
; they stand in the uninstall list that update after update adds to.
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"; ValueType: dword; ValueName: "OutlookAI"; ValueData: "1"; Flags: uninsdeletevalue

[UninstallDelete]
; The mail server's private .NET runtime (Q172), which SetUpServerRuntime's helper put beside
; {app} in OutlookAI's per-user folder: the runtime, any work folder a run left behind, and the
; helper's log.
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
Filename: "certutil"; Parameters: "-user -delstore TrustedPublisher OutlookAI"; Flags: runhidden
; The compromised certificate is removed by thumbprint from every trust store on uninstall as
; on install, and the VSTO trust entries for its key with it: CurUninstallStepChanged runs
; RemoveCompromisedTrustEntries and RemoveCompromisedCertificate.

[Code]
// Setup is a 32-bit process, so these HKLM reads pass through the WOW64 redirector and
// actually land in SOFTWARE\Wow6432Node\... - which is exactly where the VSTO runtime
// registers on 64-bit Windows, and what Microsoft's own detection guidance says to check.
// Hence no explicit 'Wow6432Node\' probe (it would name the same key a second time; the
// redirector does not redirect a path that already says Wow6432Node) and no HKLM64 probe:
// verified on a machine running 64-bit Outlook with the runtime installed and working, the
// native 64-bit view has no 'VSTO Runtime Setup' key at all, so a 64-bit-view probe could
// never turn a real miss into a hit - it could only ever add a false positive.
function IsVstoInstalled: Boolean;
var
  version: string;
begin
  Result :=
    RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R', 'Version', version) or
    RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4', 'Version', version);
end;

function IsNetFramework48Installed: Boolean;
var
  release: Cardinal;
begin
  Result := RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', release)
    and (release >= 528040);
end;

// Whether a program has a file open, so that Windows does not delete it: it lets nobody write to a file that a program runs
// from or has loaded, which is the question asked here.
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
// seconds, and OutlookAI's own programs let it be after that. Windows would end it in the middle of that write at an
// update, and an uninstall would leave its file and two folders behind. So its program is waited for, up to 35 seconds.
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

// Before Inno Setup asks Windows which programs hold the files it will replace, which it then ends.
function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  WaitForRegisterAi;
  Result := '';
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

// The MCP server is spawned once per agent session, so several copies of
// {app}\McpServer\OutlookAI.McpServer.exe are typically running and holding their own
// image file open when an update lands. Each of those may in turn have spawned an
// OutlookAI.ComHost.exe child, which holds ITS image open the same way - so both names
// must be stopped, or an update replaces the parent and silently leaves a stale child
// running the previous build. CloseApplications=yes alone does not reliably
// deal with them (Restart Manager has no window to ask), so stop them explicitly, BEFORE
// any file is replaced. Matching is by executable path under {app} - never by image name
// alone, so a developer build running from a source tree is left alone. A Claude Code chat
// that was open does not get its mail tools back by itself, by Claude Code's documentation:
// the person chooses Reconnect for outlookai in /mcp or starts a new chat, and only claude -p
// and the Agent SDK start a server again at the next call. Nothing is persisted in the server
// process, so no state is lost. Best effort throughout: where this fails, NewAppFolder finds the
// files in use and changes nothing.
//
// The third name is the helper that sets up the server's .NET runtime, which the add-in starts
// itself when setup could not: it can still be downloading after Outlook has closed. Stopped
// half-way it leaves a work folder, which setup's own run of it removes before it starts over,
// and the uninstaller with the runtime.
procedure StopRunningMcpServers;
var
  ResultCode: Integer;
  CmdLine: string;
  AppDir: string;
begin
  AppDir := ExpandConstant('{app}');
  if AppDir = '' then
    exit;

  // Every image name, still matched by path under {app} so a developer build running
  // from a source tree is left alone. The COM host is stopped FIRST: stopping the parent
  // first would orphan it briefly, and an orphan still holds the file we are about to
  // replace.
  //
  // -OperationTimeoutSec is not optional here. This Exec is synchronous
  // (ewWaitUntilTerminated), it runs at ssInstall before any file is written, and the
  // updater passes /NOCANCEL - so on a machine whose CIM/WMI service is wedged, an
  // unbounded query hangs setup with no progress bar moving and no way for the user to
  // stop it. Bounded, the worst case is that a stale server keeps running, which is the same
  // best-effort outcome every other failure here already has.
  CmdLine := 'try { Get-CimInstance Win32_Process -OperationTimeoutSec 30 '
    + '| Where-Object { ($_.Name -in ''OutlookAI.ComHost.exe'', ''OutlookAI.McpServer.exe'', ''OutlookAI.RuntimeSetup.exe'') '
    + '-and $_.ExecutablePath -and $_.ExecutablePath.StartsWith(' + ForPowerShell(AppDir) + ', '
    + '[StringComparison]::OrdinalIgnoreCase) } '
    + '| Sort-Object { if ($_.Name -eq ''OutlookAI.ComHost.exe'') { 0 } else { 1 } } '
    + '| ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue } } catch { }';

  Exec('powershell.exe',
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

// No download: the bytes are the ones compiled into this installer, verified by hash when the
// release was built, and covered by setup's own CRC check on extraction. There is no network
// step here to rot or to hand back a web page.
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

  // Unpacks the payload from setup into {tmp}; Inno removes {tmp} on exit, so the 40 MB
  // copy needs no cleanup of ours. It signals failure by raising rather than returning, and
  // an uncaught exception here would abort the entire install - so catch it and report it
  // the way every other prerequisite failure is reported. Only machines that actually lack
  // the runtime ever reach this, which is also why the [Files] entry is listed last: with
  // SolidCompression, extracting it means decompressing everything before it, and putting
  // it first would push that cost onto every install instead of just these.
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
    MsgBox('Could not unpack the VSTO Runtime installer:' + #13#10 +
      ErrorDetail + #13#10 + #13#10 +
      'Please install it manually from:' + #13#10 +
      '{#VstoRuntimeManualUrl}' + #13#10 + #13#10 +
      'Then restart the OutlookAI installer.', mbError, MB_OK);
    exit;
  end;

  WizardForm.StatusLabel.Caption := 'Installing VSTO Runtime...';

  if not ShellExec('runas', TempPath, '/q /norestart', '', SW_HIDE, ewWaitUntilTerminated, ErrorCode) then
  begin
    WizardForm.ProgressGauge.Style := npbstNormal;
    MsgBox('OutlookAI needs Microsoft''s VSTO Runtime, which lets Outlook load it, and it could not be installed (error ' + IntToStr(ErrorCode) + ').' + #13#10 + #13#10 +
      'Please install it manually from:' + #13#10 +
      '{#VstoRuntimeManualUrl}' + #13#10 + #13#10 +
      'Then restart the OutlookAI installer.', mbError, MB_OK);
    exit;
  end;

  WizardForm.ProgressGauge.Style := npbstNormal;

  if not IsVstoInstalled then
  begin
    MsgBox('OutlookAI needs Microsoft''s VSTO Runtime, which lets Outlook load it, and its installation did not finish.' + #13#10 + #13#10 +
      'Please install it manually from:' + #13#10 +
      '{#VstoRuntimeManualUrl}' + #13#10 + #13#10 +
      'Then restart the OutlookAI installer.', mbError, MB_OK);
  end;
end;

// TrustedPublisher only - the store Office's Customization Installer consults to decide
// whether an add-in may install without asking.
//
// Deliberately NOT the user's Root store as well. Adding this self-signed certificate there
// would complete its chain and retire Office's "Publisher cannot be verified" prompt, but
// Root is a protected store: certutil hands the import to crypt32, which puts up its own
// modal "Security Warning ... installing a certificate with an unconfirmed thumbprint is a
// security risk" dialog and waits, and -f does not suppress it. Measured on a clean Windows
// 11 VM: still blocked after 30 seconds, certificate never added. So it only trades one
// prompt for a more alarming one - and this runs on silent auto-updates too, where nobody is
// there to answer it, which would strand updates exactly the way v3.0.1 existed to fix.
procedure InstallCertificate;
var
  ResultCode: Integer;
begin
  if Exec('certutil', ExpandConstant('-f -user -addstore TrustedPublisher "{app}\OutlookAI.cer"'), '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0) then
    exit;
  Log('The signing certificate could not be installed, certutil: ' + IntToStr(ResultCode));
  if not WizardSilent then
    MsgBox('Setup could not add OutlookAI''s certificate to the publishers you trust (error ' + IntToStr(ResultCode) + ').' + #13#10 + #13#10 +
      'OutlookAI works without it. The first time Outlook starts with OutlookAI, it asks whether to install it, as it always does. Choose Install.', mbInformation, MB_OK);
end;

// THE COMPROMISED SIGNING CERTIFICATE - the one that signed v1.0.0.1 to v2.3.1.111, whose
// private key became public - must no longer be trusted anywhere, so it is removed from every
// certificate TRUST store setup can write (decision 193 (b), 2026-11-17). Before that, from the
// user's TrustedPublisher store only.
//
//  * By THUMBPRINT, its one identifier here, never by subject: its subject is not OutlookAI's but
//    the name of the computer and user it was made on, which no file here may carry. No copy of it
//    is shipped, and none may enter the repository.
//  * The user's stores always - this per-user installer can write them. The computer's stores
//    only when setup runs with administrator rights, the one case it can write them. Trust
//    stores only: TrustedPublisher, TrustedPeople, CA (intermediates, which chains are built
//    from), Root, and the computer's AuthRoot. Never added to Disallowed: that is for the
//    maintainer's own computer, where it is done by hand.
//  * The computer's Root and AuthRoot only when the certificate is there, and not waited for.
//  * THE USER'S ROOT STORE ASKS. Windows puts every removal from it to the user: a window titled
//    "Root Certificate Store" - "Do you want to DELETE the following certificate from the Root
//    Store?", the certificate's subject, issuer, validity, serial number and thumbprints, Yes and
//    No, No the default - shown even when certutil runs hidden, and certutil waits for the answer
//    (still waiting after two minutes). Yes removes it (certutil exits 0), No keeps it (0x800704C7,
//    ERROR_CANCELLED). Measured 2026-11-17, Docs/live-tier-on-the-vm.md section 4.8. So that store
//    has its own procedure, RemoveCompromisedCertificateFromUserRoot, below.
//  * Best effort throughout: on most machines it is in none of these stores, and "not found" is
//    the normal answer, so every result is ignored. Install and uninstall run the same removal.
const
  UserRootCertificateKey = 'Software\Microsoft\SystemCertificates\Root\Certificates\{#CompromisedCertThumbprint}';

// THE USER'S ROOT STORE: only when the certificate is in it, and only when somebody is there to
// answer Windows' question.
//
//  * In it means in the user's own Root store: the certificate's key under UserRootCertificateKey,
//    which is where a certificate the user added to Root is kept (measured). The user's view of Root
//    also lists the computer's roots, which this user cannot remove - so the question is never put
//    about one of those, and the normal machine, the certificate in no Root store, starts no
//    certutil here at all.
//  * An interactive install or uninstall says why in one sentence first, then lets Windows ask, and
//    waits for the answer: the user is at the screen, and the setup window waits behind the question.
//  * A silent run - the add-in's own updates are /SILENT - never asks and never waits: it leaves the
//    certificate for the next interactive install or uninstall, which asks again. Windows' question
//    unexplained, after an update nobody watched, would look like an attack, and it would come back
//    after every update while it stood unanswered.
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
  if Exec('certutil', '-user -delstore Root {#CompromisedCertThumbprint}', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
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
    if not Exec('certutil', Scope + '-store ' + Store + ' {#CompromisedCertThumbprint}', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
      exit;
    if ResultCode <> 0 then
      exit;
    Wait := ewNoWait;
  end;
  if not Exec('certutil', Scope + '-delstore ' + Store + ' {#CompromisedCertThumbprint}', '', SW_HIDE, Wait, ResultCode) then
    exit;
end;

// Each store in a space-separated list, in order.
procedure DeleteCompromisedCertificateFromStores(const Scope, Stores: String);
var
  Rest: String;
  Store: String;
  P: Integer;
begin
  Rest := Stores;
  while Rest <> '' do
  begin
    P := Pos(' ', Rest);
    if P = 0 then
    begin
      Store := Rest;
      Rest := '';
    end
    else
    begin
      Store := Copy(Rest, 1, P - 1);
      Rest := Copy(Rest, P + 1, Length(Rest));
    end;
    if Store <> '' then
      DeleteCompromisedCertificate(Scope, Store);
  end;
end;

procedure RemoveCompromisedCertificate;
begin
  DeleteCompromisedCertificateFromStores('-user ', '{#CompromisedCertUserStores}');
  if IsAdmin then
    DeleteCompromisedCertificateFromStores('', '{#CompromisedCertMachineStores}');
end;

// VSTO'S TRUST ENTRIES FOR THE COMPROMISED KEY. Clicking Install on Office's "Publisher cannot be
// verified" prompt for v1.0.0.1 to v2.3.1.111 left an entry under VstoInclusionKey\<guid>: Url, the
// location of the .vsto, and PublicKey, the key that signed it, as <RSAKeyValue>. From then on the
// VSTO runtime loads ANY add-in at that location whose manifests are signed with that key, with no
// prompt - it compares the location and the key and never looks at the certificate - and that key's
// private half is public. So every entry holding the compromised key goes, wherever it points, on
// every install, update and uninstall. Docs/live-tier-on-the-vm.md section 4.8 has the evidence.
//
//  * Matched on the public key alone: its modulus, found in the value once the value's white space
//    is out. The runtime reads the value with .NET's FromXmlString and compares the two keys'
//    bytes, so a namespace, a prefix, another element order or a line break inside the base64 is
//    still this key to it - and to this test. Never on the Url, which names a user's folders.
//  * Only this key: the entry the current release's own prompt wrote for the same folder, and every
//    other add-in's, stay. Removing an entry costs at most one more prompt; keeping this one lets
//    anything signed with the leaked key load from that folder unasked.
//  * Best effort: no key, no entry or no PublicKey is the normal case and changes nothing.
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

// THE MAIL SERVER'S PRIVATE .NET RUNTIME (Q172). Runs on every install AND every silent update:
// the helper copied with the server needs no administrator rights, so unlike the machine-wide
// .NET 10 runtime setup used to install, an update nobody watches gets it too. It does nothing
// when the runtime is already in place; otherwise it downloads Microsoft's runtime package - or
// takes it from beside this installer, when it is there under Microsoft's own name - holds it to
// the pinned length and SHA-512, and unpacks it into {localappdata}\OutlookAI\dotnet
// (McpServer\OutlookAI.RuntimeSetup\PrivateRuntime.cs). Its exit code says how it went; its log,
// {localappdata}\OutlookAI\dotnet-setup.log, says why. A failure is reported on an interactive
// install and logged on a silent one - the add-in works without the mail server, OutlookAI
// Settings says what is missing, and the add-in runs this same helper at every Outlook start until
// the runtime is there (McpServer\OutlookAI.Core\AddIn\RuntimeSetupTool.cs).
// The folder goes in as '<src>\.' so that no backslash stands before the closing quote, where the
// command line would read it as an escaped quote.
//
// What the helper prints is written for the person who waits, so each line takes the place of the
// text above the bar: how much of the runtime is in, or that the download stands still. A silent
// update shows the same window, and so the same text.
procedure ShowHelperLine(const S: String; const Error, FirstLine: Boolean);
begin
  WizardForm.StatusLabel.Caption := S;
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

procedure SetUpServerRuntime;
var
  Helper: string;
  ResultCode: Integer;
  Reason: string;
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

  case ResultCode of
    10: Reason := 'It could not be downloaded.';
    11: Reason := 'The download was not the file Microsoft publishes, so it was not used.';
    12: Reason := 'It could not be unpacked.';
    13: Reason := 'It could not be put in place.';
    15: Reason := 'There is no room for it on your disk.';
  else
    Reason := 'Setting it up failed (code ' + IntToStr(ResultCode) + ').';
  end;
  Log('The mail server''s .NET runtime is not in place: ' + Reason + ' The helper''s log: '
    + ExpandConstant('{localappdata}\OutlookAI\dotnet-setup.log'));

  if not WizardSilent then
    MsgBox('The .NET runtime the mail server needs could not be set up. ' + Reason + #13#10 + #13#10 +
      'The Outlook add-in will still work. The mail server that lets AI apps' + #13#10 +
      'search and read your mail needs it, and will not start without it.' + #13#10 + #13#10 +
      'OutlookAI tries again at every Outlook start. You can also run the' + #13#10 +
      'installer again, or install the .NET 11 runtime from:' + #13#10 +
      '{#ServerRuntimeManualUrl}', mbError, MB_OK);
end;

// THE MAIL SERVER IN THE AI APPS (Q246, decided by the maintainer 2026-12-15: "do it the same as
// browserai"; and his answer of the same day to Q250 and Q252: "I want registration (if enabled in the
// browserai settings and by default it is) to make sure the registration is re-done if need be on every
// install, update and launch so that it follows the settings as set in browserai").
// The helper that set up the server's runtime registers it through RegisterAI
// ({app}\RegisterAI\RegisterAI.exe, the maintainer's own registrar), in every app RegisterAI knows and
// finds, but one a person switched off in OutlookAI Settings; nothing here names an app (decided by the
// maintainer 2026-12-26). RegisterAI writes only where an entry differs, and never touches an entry
// OutlookAI did not write. The add-in does the same at every Outlook start. The uninstaller removes only
// entries of OutlookAI's. The helper writes a line per app, with RegisterAI's own error and advice, which
// goes into this log, and into the uninstaller's; its exit code is the worst of them, and the same
// sentences are recorded under HKCU\Software\OutlookAI\Mcp\Clients, which OutlookAI Settings and
// outlook_health show. McpServer\OutlookAI.RuntimeSetup\McpClientsStep.cs has the exit codes.
//
// Setup runs again for every update - the add-in's updater starts it silently - and nothing limits
// how long setup waits, so install and update are this one step: WasInstalled only names which it was.
// No message box on either path: every app is optional, and Settings says what happened. After an
// uninstall there are no Settings, so the uninstaller says it itself (UnregisterFromClients).
var
  WasInstalled: Boolean;
  AppsThatKeepTheEntry: String;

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

  // Read before anything is written: setup's own InstallDir value is there exactly when OutlookAI is,
  // because the uninstaller deletes it.
  WasInstalled := RegValueExists(HKCU, 'Software\OutlookAI', 'InstallDir');
end;

// One line of the helper's, "<app>: <word>: <what happened>", into the log. The app goes on the list when it keeps its entry.
procedure NoteClientLine(const S: String; const Error, FirstLine: Boolean);
var
  P: Integer;
  Word: String;
begin
  Log(S);
  P := Pos(': ', S);
  Word := Copy(S, P + 2, Length(S));
  if (P > 0) and ((Pos('failed: ', Word) = 1) or (Pos('refused: ', Word) = 1) or (Pos('not_attempted: ', Word) = 1)) then
  begin
    if AppsThatKeepTheEntry <> '' then
      AppsThatKeepTheEntry := AppsThatKeepTheEntry + ', ';
    AppsThatKeepTheEntry := AppsThatKeepTheEntry + Copy(S, 1, P - 1);
  end;
end;

// Runs the helper with its lines in the log, says there what its exit code means, and returns whether every entry is as asked.
function RunClientsPass(const Verb: String; const What: String): Boolean;
var
  Helper: string;
  ResultCode: Integer;
begin
  Result := True;
  Helper := ExpandConstant('{app}\RuntimeSetup\OutlookAI.RuntimeSetup.exe');
  if not FileExists(Helper) then
  begin
    Log('No ' + Helper + ': this OutlookAI has no mail server, so there is nothing to ' + What + ' in the AI apps.');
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
  WizardForm.StatusLabel.Caption := 'Registering the mail server in the AI apps on this PC...';
  WizardForm.ProgressGauge.Style := npbstMarquee;

  if WasInstalled then
    RunClientsPass('--reconcile-clients update', 'register at an update')
  else
    RunClientsPass('--reconcile-clients install', 'register at an install');

  WizardForm.ProgressGauge.Style := npbstNormal;
end;

// An entry that stays names a program that is gone, and the app goes on trying to start it. InstallDir goes first: an
// Outlook start's pass that waits for this one then finds no OutlookAI to register, where it would have put the entry back.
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
  WaitForRegisterAi;
end;

// THE PERSON'S SETTINGS THROUGH AN UNINSTALL. An update adds its uninstall list to the one that is
// already there (UninstallLogMode=append, Inno Setup's default), and the uninstaller carries out the
// whole of it. The list v3.1.0.325 wrote says "delete the key Software\OutlookAI", so on every PC that
// ever had that release an uninstall took all settings with it, the person's own prompts among them.
// Nothing Inno Setup offers takes a line out of a list. UninstallLogMode=overwrite starts a new one,
// which its documentation advises against: the files and folders only an earlier version installed
// would stay behind for good.
//
// So the uninstaller renames the key before the list is carried out, and gives it its name back after.
// A rename is one step for Windows, so there is one copy of the settings at any moment, under one name
// or the other. An uninstall that is broken off in between, by a power cut say, leaves them under
// KeptSettingsKey, and the next setup or uninstall puts them back. Every uninstall does this, not only
// one whose list has that line: the script cannot read the list.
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

// Nothing to do on nearly every run. When the key is there again, something wrote settings after the
// uninstall had set the others aside - an Outlook that was still open - and those are the newer: they
// go over the ones set aside, value by value. Not the tuning: an OutlookAI Settings that opens while the
// key is gone writes all its defaults there, and they are nobody's choice. When a step here fails, both
// keys stay.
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

// AN UPDATE KEEPS THE VERSION IT REPLACES UNTIL ITS OWN IS COMPLETE. The folder {app} is renamed to {app}.previous before
// the first file is written, the new version goes into a new {app}, and only when all of it is there does the old one go. A
// setup that ends before that - Cancel, a full disk - puts the old one back. Until 2026-12-29 setup deleted the old programs
// first, so an aborted update left no mail server, and files of two versions side by side.
//
// Windows renames a folder in one step, and refuses that while a program runs from it, has a file of it loaded, or works in
// it. So the rename is also the question whether OutlookAI is in use, and a refusal has changed nothing.
//
// {app}.previous is there while an update is at work, and it is whole. {app} is whole once its last file is there, the mail
// server's program. {app}.unwanted holds what nobody needs any more; it goes whenever setup or the uninstaller sees it.
//
// ONLY A SETUP ENDED BY FORCE IN THE SECONDS OF THE COPYING - a power cut, Task Manager - leaves {app} half laid down. Outlook
// then shows no OutlookAI and nothing says why, until the person runs the installer again, which finishes it (README.md,
// "Troubleshooting"). From the rename to the registration in Outlook took 0.6 to 2.3 seconds in the twelve setups measured on
// the test machines on 2026-12-28 and 29. Everything slow comes after that, and Windows does not shut down while setup runs
// unless the person tells it to. On 2026-12-29 setup had Windows run it again at the next sign-in for this, through RunOnce.
// That went the same day: it brought more ways to go wrong than it closed.
//
// The slow steps stay last. Before the rename, an Outlook that is opened again while the runtime downloads would hold the
// folder, and the update would not take place.
//
// A SILENT UPDATE THAT IS REFUSED LEAVES A COPY OF ITSELF AT {app}.update.exe, for the updater, which then downloads nothing
// (McpServer/OutlookAI.Core/AddIn/UpdateInstaller.cs). The copy also tells the next one that this is not the first time:
// that one says what is in its way.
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

// What uses a file, asked from Windows' Restart Manager.
#define RestartManagerDll "rstrtmgr.dll"
function RmStartSession(var Session: DWORD; Flags: DWORD; Key: String): DWORD;
external 'RmStartSession@{#RestartManagerDll} stdcall setuponly delayload';
function RmRegisterResources(Session, Files: DWORD; FileNames: TArrayOfString; Programs, NoPrograms, Services, NoServices: DWORD): DWORD;
external 'RmRegisterResources@{#RestartManagerDll} stdcall setuponly delayload';
function RmGetList(Session: DWORD; var Needed, Count: DWORD; Programs: String; var Reasons: DWORD): DWORD;
external 'RmGetList@{#RestartManagerDll} stdcall setuponly delayload';
function RmEndSession(Session: DWORD): DWORD;
external 'RmEndSession@{#RestartManagerDll} stdcall setuponly delayload';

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

// A name in that folder that nothing has yet: what an open Outlook holds can still be in it.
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
      Log(UnwantedFolder + ' stays, and can be deleted once Outlook is closed.');
end;

function RefusedCopy: String;
begin
  Result := ExpandConstant('{app}.update.exe');
end;

// What to do about a program that has OutlookAI's files open, for the two messages that ask for it.
function CloseOutlookText: String;
begin
  Result := 'Please close Outlook, then click Retry. If no Outlook window is open, an AI app is using Outlook: close that app.';
end;

// The name of a program that uses the add-in or a program of OutlookAI's, as Windows shows it; empty when there is none, or
// Windows does not say. RM_PROCESS_INFO is 334 characters long, and the name stands from its 7th on, closed by a zero.
function UserOfOurFiles: String;
var
  Session, Needed, Count, Reasons: DWORD;
  Files: TArrayOfString;
  Programs: String;
begin
  Result := '';
  Files := [ExpandConstant('{app}\OutlookAI.dll'), ExpandConstant('{app}\McpServer\OutlookAI.McpServer.exe'), ExpandConstant('{app}\McpServer\OutlookAI.ComHost.exe')];
  try
    if RmStartSession(Session, 0, StringOfChar(' ', 33)) <> 0 then
      exit;
    try
      Count := 16;
      Programs := StringOfChar(#0, 334 * Count);
      if (RmRegisterResources(Session, GetArrayLength(Files), Files, 0, 0, 0, 0) = 0)
        and (RmGetList(Session, Needed, Count, Programs, Reasons) = 0) and (Count > 0) then
      begin
        Result := Copy(Programs, 7, 256);
        Result := Copy(Result, 1, Pos(#0, Result) - 1);
      end;
    finally
      RmEndSession(Session);
    end;
  except
    Log('Windows did not say what uses OutlookAI''s files: ' + GetExceptionMessage);
  end;
end;

// Setup stopped every mail server it may stop, so one that is left was started by an app that runs as administrator.
function InUseText: String;
var
  User: String;
begin
  User := UserOfOurFiles;
  Log('In use by: ' + User);
  if Pos('OutlookAI', User) > 0 then
    Result := 'An AI app that runs as administrator uses its mail server.' + #13#10 + #13#10 +
      'Please close that app, then click Retry.'
  else if (User <> '') and (Pos('Outlook', User) = 0) then
    Result := User + ' has its files open.' + #13#10 + #13#10 +
      'Please close ' + User + ', then click Retry.'
  else if User <> '' then
    Result := 'Outlook has its files open.' + #13#10 + #13#10 + CloseOutlookText
  else
    Result := 'A program has its files open, most likely Outlook.' + #13#10 + #13#10 + CloseOutlookText + #13#10 + #13#10 +
      'An AI app that runs as administrator keeps them open too, and so does a window that shows a folder of ' + ExpandConstant('{app}') + '.';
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
    Result := (Pos('/SUPPRESSMSGBOXES', Uppercase(GetCmdTail)) = 0) and
      (MessageBoxTimeout(WizardForm.Handle, Text + 'Cancel ends this update, and OutlookAI stays as it was. Without an answer it ends by itself after five minutes.',
        WizardForm.Caption, {#MB_ICONINFORMATION} or MB_RETRYCANCEL or {#MB_SETFOREGROUND}, 0, 5 * 60 * 1000) = IDRETRY);
end;

// Ten seconds, because an Outlook that was just closed, or Windows' virus scanner, lets go of a file a little later. A mail
// server that an AI app started after setup stopped the others is stopped too.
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
  Log(Source + ' cannot be renamed: a program runs from it, has a file in it open, or works in it.');
end;

// What Target has no namesake of goes there. The uninstaller's own files stay where they are: it may be running.
procedure MoveAcross(const Source, Target: String);
var
  Found: TFindRec;
begin
  ForceDirectories(Target);
  if FindFirst(Source + '\*', Found) then
  try
    repeat
      if (Found.Name <> '.') and (Found.Name <> '..') and (Pos('unins0', Found.Name) <> 1) and RenameFile(Source + '\' + Found.Name, Target + '\' + Found.Name) then
        Log('Moved from ' + Source + ' to ' + Target + ': ' + Found.Name);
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
    MoveAcross(PreviousFolder, App);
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
// about to load it has three seconds to open its files, and then nothing is moved.
function SetAside(const App: String): Boolean;
var
  Before: Cardinal;
  WasOn: Boolean;
begin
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
// namesake in the new version goes back into it: a file of the person's own, which setup never deleted, and a file only an
// earlier version had, which the uninstaller still knows.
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
  MoveAcross(Old, ExpandConstant('{app}'));
  DeleteUnwanted;
end;

// Setup switches the add-in on, also where Outlook had switched it off because it could not load it. Only an update by the
// updater finds one that a person switched off: the updater runs in the add-in, so it was on when the update was fetched.
function AddInGoesOn: Boolean;
begin
  Result := (LoadBehaviorBefore = AddInIsOn) or not WizardSilent;
end;

function IsProgram(const FileName: String): Boolean;
begin
  Result := (CompareText(ExtractFileExt(FileName), '.dll') = 0) or (CompareText(ExtractFileExt(FileName), '.exe') = 0);
end;

// Windows does not delete a file that a program has loaded or runs from, and it does let the file be moved. So what is still
// in use leaves the folder, for the one of what nobody needs any more. Only programs: a document that is open there is
// somebody's own.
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
  if CurStep = ssInstall then
  begin
    // First of all: what an uninstall that was broken off had set aside.
    PutSettingsBack;
    // Before Windows closes the programs that have OutlookAI's files open: a server has no window
    // to ask.
    StopRunningMcpServers;
  end;

  if CurStep = ssPostInstall then
  begin
    // Every file is there, and the registration in Outlook.
    DropPreviousVersion;

    if not WizardSilent then
    begin
      // .NET Framework 4.8 ships in-box with Windows 10 1903 and with every Windows 11, so
      // on any machine this add-in supports it is already there and this check simply passes.
      // Checked anyway rather than assumed: the add-in targets net48 and cannot load without
      // it, so on a machine where it really is absent, saying so plainly beats installing an
      // add-in that would then silently never load. No download here - the branch that used
      // to fetch and install 4.8 could not have run on any supported OS, and servicing an
      // in-box Windows component is Windows Update's job, not setup's.
      if not IsNetFramework48Installed then
        MsgBox('OutlookAI needs .NET Framework 4.8, which is not installed on this computer.' + #13#10 + #13#10 +
          'It is part of Windows 10 version 1903 and later, and of every Windows 11, so this' + #13#10 +
          'normally means Windows is older than OutlookAI supports.' + #13#10 + #13#10 +
          'Install .NET Framework 4.8 from Windows Update or from' + #13#10 +
          'https://dotnet.microsoft.com/download/dotnet-framework/net48,' + #13#10 +
          'then run the OutlookAI installer again.', mbError, MB_OK);

      // VSTO Runtime requires .NET 4.8; skip if it is missing, since the runtime
      // would refuse to install anyway.
      if IsNetFramework48Installed and (not IsVstoInstalled) then
        InstallVstoRuntime;
    end;

    InstallCertificate;
    // Run on every install and every silent auto-update, so machines that still trust the
    // exposed key are cleaned up as they update: its VSTO trust entries, then its certificate.
    RemoveCompromisedTrustEntries;
    RemoveCompromisedCertificate;

    // Needed only by the mail server, never by the add-in itself, so a failure is reported and
    // then tolerated: setup still completes and Outlook still gets the add-in. It may wait on the
    // network.
    SetUpServerRuntime;

    // After the runtime, which registering needs: the helper registers no server that could not
    // start (Q246).
    ReconcileClients;
  end;
end;

// The page an install by hand shows says for whom. Setup that is run as administrator with another account's password installs
// for that account, and the person who ran it would look for OutlookAI in vain.
procedure CurPageChanged(CurPageID: Integer);
begin
  if CurPageID = wpReady then
    WizardForm.ReadyLabel.Caption := 'OutlookAI is installed for the Windows user ' + GetUserNameString + '.' + #13#10 + #13#10 + WizardForm.ReadyLabel.Caption;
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

// Windows does not delete what Outlook has open, so Outlook closes first. Inno Setup comes here after its own question and
// before its first step, so nothing has been changed yet, and Abort ends the uninstall. A silent uninstall goes on, and
// ClearUpAfterUninstall sees to what is still in use then.
procedure WaitForOutlookToClose;
var
  AddIn: String;
  Second: Integer;
begin
  AddIn := ExpandConstant('{app}\OutlookAI.dll');
  while IsHeld(AddIn) do
  begin
    if UninstallSilent then
    begin
      Log('Outlook is open and uses OutlookAI.');
      exit;
    end;
    if MsgBox('Outlook is open and uses OutlookAI.' + #13#10 + #13#10 +
        CloseOutlookText + #13#10 + #13#10 +
        'Cancel ends the uninstall. Nothing has been changed yet.', mbInformation, MB_RETRYCANCEL) <> IDRETRY then
      Abort;
    // An Outlook that was just closed still needs a moment.
    for Second := 1 to 10 do
      if IsHeld(AddIn) then
        Sleep(1000);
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
    MoveAcross(App, UnwantedPlace);
  MoveAcross(PreviousFolder, App);
end;

// What was in use when its turn came: by an Outlook that a silent uninstall found open or that was opened meanwhile, or by a
// mail server that Windows does not let this uninstaller stop.
procedure ClearUpAfterUninstall;
var
  App, Runtime: String;
begin
  App := ExpandConstant('{app}');
  Runtime := ExpandConstant('{localappdata}\OutlookAI\dotnet');
  MoveHeldFiles(App);
  // Only folders that are empty now.
  DelTree(App, True, False, True);
  MoveHeldFiles(Runtime);
  DelTree(Runtime, True, True, True);
  DeleteUnwantedAtNextSignIn;
end;

// Uninstalling removes the compromised key's VSTO trust entries and its certificate too: an
// uninstall is no reason to go on trusting it. And it takes OutlookAI's entries out of the AI apps
// while the helper and RegisterAI are still on disk (Q246).
procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usAppMutexCheck then
    WaitForOutlookToClose;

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
